"""
大事记收集与汇总导出系统
轻量级单文件后端：FastAPI + SQLite + Excel 导出（含图片嵌入）
启动：python main.py   →   访问 http://localhost:8000
"""
import io
import re
import sqlite3
import base64
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, HTTPException, UploadFile, File, Form, Query
from fastapi.responses import StreamingResponse, RedirectResponse, JSONResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, TwoCellAnchor
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
import uvicorn

# ============================================================
# 配置常量
# ============================================================
DB_PATH = Path(__file__).parent / "events.db"
STATIC_DIR = Path(__file__).parent / "static"
MAX_IMAGE_SIZE = 5 * 1024 * 1024   # 单张图片最大 5 MB
MAX_IMAGES = 2                     # 最多上传 2 张
THUMBNAIL_SIZE = (400, 300)        # Excel 中缩略图尺寸（保证清晰度）

DEPARTMENTS = [
    "校办", "党办", "德育处", "教学处", "教研室",
    "总务处", "安委办", "文信办",
]

# 部门 → 人员映射（选部门后自动填充人员列表）
DEPARTMENT_PERSONNEL = {
    "校办": ["陈宜妹"],
    "党办": ["莫梁栓"],
    "德育处": ["陈维刚", "江丽芳", "莫栩英"],
    "教学处": ["单刘颖", "张玥"],
    "教研室": ["陈月雄"],
    "总务处": ["林澍"],
    "安委办": ["刘尧东"],
    "文信办": ["肖春林"],
}

# 图片魔数签名 → 扩展名映射（防扩展名伪造）
MAGIC_SIGNATURES = {
    b'\xff\xd8\xff': '.jpg',
    b'\x89PNG':      '.png',
}


# ============================================================
# 数据库
# ============================================================
def get_db() -> sqlite3.Connection:
    """获取 SQLite 连接（WAL 模式，并发友好）"""
    conn = sqlite3.connect(str(DB_PATH))
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    return conn


def init_db():
    """建表（幂等）"""
    conn = get_db()
    conn.execute("""
        CREATE TABLE IF NOT EXISTS events (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            submitter   TEXT    NOT NULL,
            department  TEXT    NOT NULL,
            event_month TEXT    NOT NULL,
            content     TEXT    NOT NULL,
            image1      BLOB,
            image1_ext  TEXT,
            image2      BLOB,
            image2_ext  TEXT,
            created_at  TEXT    DEFAULT (datetime('now', 'localtime'))
        )
    """)
    conn.execute("CREATE INDEX IF NOT EXISTS idx_department ON events(department)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_event_month ON events(event_month)")
    conn.commit()
    conn.close()


# ============================================================
# FastAPI 应用
# ============================================================
app = FastAPI(title="大事记收集系统", version="1.0.0")


@app.on_event("startup")
def startup():
    init_db()


# 静态文件 + 根重定向
if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.get("/")
def root():
    """根路径直接返回 index.html 内容，避免重定向导致的路径前缀问题"""
    index_file = STATIC_DIR / "index.html"
    if index_file.exists():
        return FileResponse(str(index_file))
    return {"message": "大事记收集系统 API 运行中"}


@app.get("/submit")
def submit_page():
    """独立的提交页面"""
    submit_file = STATIC_DIR / "submit.html"
    if submit_file.exists():
        return FileResponse(str(submit_file))
    return {"message": "提交页面不存在"}


@app.get("/data")
def data_page():
    """数据总表页面 — 展示全部提交记录的固定数据表"""
    data_file = STATIC_DIR / "data.html"
    if data_file.exists():
        return FileResponse(str(data_file))
    return {"message": "数据页面不存在"}


# ============================================================
# 工具函数
# ============================================================
def detect_extension(file_bytes: bytes) -> str | None:
    """通过文件头魔数检测图片格式"""
    for magic, ext in MAGIC_SIGNATURES.items():
        if file_bytes.startswith(magic):
            return ext
    return None


def validate_image(file: UploadFile) -> tuple[bytes, str]:
    """校验上传图片：大小 → 魔数 → Pillow 完整性 → 返回 (bytes, ext)"""
    # 双重大小校验：file.size（声明）和实际读取字节数
    if file.size and file.size > MAX_IMAGE_SIZE:
        raise HTTPException(422, detail="图片大小不能超过 5MB，请压缩后重新上传")

    data = file.file.read()
    if len(data) > MAX_IMAGE_SIZE:
        raise HTTPException(422, detail="图片大小不能超过 5MB，请压缩后重新上传")

    ext = detect_extension(data)
    if ext is None:
        raise HTTPException(422, detail="不支持的图片格式，请上传 JPG 或 PNG 图片")

    try:
        img = PILImage.open(io.BytesIO(data))
        img.verify()
    except Exception:
        raise HTTPException(422, detail="图片文件已损坏或不支持，请重新上传")

    return data, ext


def serialize_event(row: sqlite3.Row) -> dict:
    """数据库行 → JSON（BLOB 转 base64 data URL）"""
    d = dict(row)
    for key in ("image1", "image2"):
        ext_key = f"{key}_ext"
        blob = d.get(key)
        ext_val = d.get(ext_key)
        if blob and ext_val:
            mime = "image/jpeg" if ext_val in (".jpg", ".jpeg") else "image/png"
            b64 = base64.b64encode(blob).decode("utf-8")
            d[key] = f"data:{mime};base64,{b64}"
        else:
            d[key] = None
    # 清理内部字段
    d.pop("image1_ext", None)
    d.pop("image2_ext", None)
    return d


def make_fill(hex_color: str) -> PatternFill:
    """快捷创建纯色填充"""
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def make_border() -> Border:
    """统一细线边框"""
    side = Side(style="thin")
    return Border(left=side, right=side, top=side, bottom=side)


# ============================================================
# NLP 自然语言解析器 — 将中文查询转为结构化过滤条件
# ============================================================
def nlp_parse(query: str) -> dict:
    """
    解析自然语言查询，提取部门、日期范围、关键词、动作等。
    支持模式示例：
      "查德育处3月的大事记"       → depts=[德育处], months=[2026-03]
      "德育处和教学处3月"         → depts=[德育处,教学处], months=[2026-03]
      "3月到5月德育处"            → depts=[德育处], month_start=03, month_end=05
      "最近三个月"                → month_start=当前-2, month_end=当前
      "关于项目的"                → keyword=项目
      "导出总务处"                → depts=[总务处], action=export
      "全选" / "全部"             → 无过滤
    """
    q = query.strip()
    result = {
        "departments": [],
        "months": [],
        "month_start": None,
        "month_end": None,
        "keyword": None,
        "submitter": None,
        "action": "query",  # query | export
        "raw": q,
    }

    if not q:
        return result

    # --- 1. 动作检测 ---
    if re.search(r"导出|下载|export|下载", q):
        result["action"] = "export"
    elif re.search(r"查|看|搜索|搜|找|显示|列出|有什么|有哪些|有没有|帮我", q):
        result["action"] = "query"

    # --- 2. 月份范围: "X月到Y月" → month_start / month_end ---
    range_match = re.search(r"(\d{1,2})\s*月\s*[到至\-~]\s*(\d{1,2})\s*月", q)
    if range_match:
        m1, m2 = int(range_match.group(1)), int(range_match.group(2))
        now = datetime.now()
        result["month_start"] = f"{now.year}-{m1:02d}"
        result["month_end"] = f"{now.year}-{m2:02d}"

    # --- 3. 相对时间: "最近X个月" / "本月" ---
    rel_match = re.search(r"最近\s*(\d+)\s*个?\s*月", q)
    if rel_match:
        n = int(rel_match.group(1))
        now = datetime.now()
        # 当前月-(n-1) ~ 当前月
        start_month = now.month - (n - 1)
        start_year = now.year
        if start_month <= 0:
            start_month += 12
            start_year -= 1
        result["month_start"] = f"{start_year}-{start_month:02d}"
        result["month_end"] = f"{now.year}-{now.month:02d}"
    elif re.search(r"本月|当月|这个月", q) and not result["month_start"]:
        now = datetime.now()
        result["month_start"] = f"{now.year}-{now.month:02d}"
        result["month_end"] = f"{now.year}-{now.month:02d}"
    elif re.search(r"上月|上个月", q) and not result["month_start"]:
        now = datetime.now()
        m = now.month - 1
        y = now.year
        if m <= 0:
            m += 12
            y -= 1
        result["month_start"] = f"{y}-{m:02d}"
        result["month_end"] = f"{y}-{m:02d}"

    # --- 4. 具体月份: "X月" / "X年X月" ---
    month_matches = re.findall(r"(\d{4})?\s*年\s*(\d{1,2})\s*月", q)
    for y, m in month_matches:
        year = int(y) if y else datetime.now().year
        result["months"].append(f"{year}-{int(m):02d}")
    # 单独匹配 "3月" (没有年份) — 但不要匹配 "3月到" / "3个月"
    if not month_matches and not result["month_start"]:
        simple_months = re.findall(r"(?<!\d)(\d{1,2})\s*月(?!\s*[到至\-~个])", q)
        for m in simple_months:
            month_val = int(m)
            if 1 <= month_val <= 12:
                result["months"].append(f"{datetime.now().year}-{month_val:02d}")

    # --- 5. 部门提取 ---
    dept_pattern = "|".join(re.escape(d) for d in DEPARTMENTS)
    dept_found = re.findall(dept_pattern, q)
    result["departments"] = list(dict.fromkeys(dept_found))  # 去重保序

    # --- 6. 填写人提取 ---
    all_personnel = []
    for names in DEPARTMENT_PERSONNEL.values():
        all_personnel.extend(names)
    for name in sorted(all_personnel, key=len, reverse=True):  # 长名优先
        if name in q:
            result["submitter"] = name
            break

    # --- 7. 关键词提取（引导内或去除了部门/日期/动作后的剩余文本）---
    kw_match = re.search(r"[「「](.+?)[」」]", q)
    if kw_match:
        result["keyword"] = kw_match.group(1)
    else:
        # 去掉已匹配的部门、月份、动作词
        remaining = q
        for d in result["departments"]:
            remaining = remaining.replace(d, "")
        if result["submitter"]:
            remaining = remaining.replace(result["submitter"], "")
        # 去掉数字+月 模式
        remaining = re.sub(r"\d{1,2}\s*个?\s*月", "", remaining)
        remaining = re.sub(r"\d{4}\s*年", "", remaining)
        # 去掉动作词
        remaining = re.sub(r"导出|下载|查|看一下|看|找|搜索|搜|显示|列出|有什么|有哪些|有没有|帮我|的|了|所有|全部|最近|最近|个|本|这个|上月|上个月|月|和|到|至", "", remaining)
        remaining = remaining.strip().strip("，,。.！!；;：:、 ")
        if remaining and len(remaining) >= 2:
            result["keyword"] = remaining

    # --- 8. "全部"/"所有" → 无过滤 ---
    if re.search(r"全部|所有|全选", q):
        result["departments"] = []

    return result


# ============================================================
# 构建动态 WHERE 子句（复用，避免 search/list/export 三处重复）
# ============================================================
def build_event_query(
    departments: list[str] | None = None,
    month_start: str | None = None,
    month_end: str | None = None,
    keyword: str | None = None,
    submitter: str | None = None,
    sort_by: str = "department",
    order: str = "asc",
) -> tuple[str, list]:
    """返回 (SQL, params)"""
    conditions = []
    params: list = []

    if departments:
        placeholders = ",".join("?" for _ in departments)
        conditions.append(f"department IN ({placeholders})")
        params.extend(departments)

    if month_start and month_end:
        conditions.append("event_month >= ? AND event_month <= ?")
        params.extend([month_start, month_end])
    elif month_start:
        conditions.append("event_month >= ?")
        params.append(month_start)
    elif month_end:
        conditions.append("event_month <= ?")
        params.append(month_end)

    if keyword:
        conditions.append("content LIKE ?")
        params.append(f"%{keyword}%")

    if submitter:
        conditions.append("submitter = ?")
        params.append(submitter)

    where = ""
    if conditions:
        where = "WHERE " + " AND ".join(conditions)

    ALLOWED_SORT = {"department", "event_month", "id", "submitter"}
    if sort_by not in ALLOWED_SORT:
        sort_by = "department"
    order_dir = "ASC" if order.lower() == "asc" else "DESC"
    secondary = "event_month ASC" if sort_by == "department" else "department ASC"

    sql = f"""SELECT * FROM events {where}
              ORDER BY {sort_by} {order_dir}, {secondary}"""
    return sql, params


# ============================================================
# API: 部门列表
# ============================================================
@app.get("/api/departments")
def get_departments():
    return {"departments": DEPARTMENTS, "personnel": DEPARTMENT_PERSONNEL}


# ============================================================
# API: 提交大事记
# ============================================================
@app.post("/api/events", status_code=201)
def create_event(
    submitter: str = Form(""),
    department: str = Form(""),
    event_month: str = Form(""),
    content: str = Form(""),
    image1: UploadFile | None = File(None),
    image2: UploadFile | None = File(None),
):
    # --- 必填项校验 ---
    submitter = submitter.strip()
    department = department.strip()
    event_month = event_month.strip()
    content = content.strip()

    if not all([submitter, department, event_month, content]):
        raise HTTPException(422, detail="请完善后再提交")

    # --- 月份格式校验 ---
    try:
        datetime.strptime(event_month, "%Y-%m")
    except ValueError:
        raise HTTPException(422, detail="时间格式不正确，请选择有效的月份")

    # --- 部门合法性 ---
    if department not in DEPARTMENTS:
        raise HTTPException(422, detail="请选择有效的部门")

    # --- 图片处理 ---
    images: list[tuple[bytes, str]] = []
    for img_file in (image1, image2):
        if img_file is not None and img_file.filename:
            data, ext = validate_image(img_file)
            images.append((data, ext))

    if len(images) > MAX_IMAGES:
        raise HTTPException(422, detail="最多上传 2 张照片")

    # --- 写入数据库 ---
    img1_data, img1_ext = images[0] if len(images) > 0 else (None, None)
    img2_data, img2_ext = images[1] if len(images) > 1 else (None, None)

    conn = get_db()
    try:
        cursor = conn.execute(
            """INSERT INTO events
               (submitter, department, event_month, content,
                image1, image1_ext, image2, image2_ext)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
            (submitter, department, event_month, content,
             img1_data, img1_ext, img2_data, img2_ext),
        )
        conn.commit()
        event_id = cursor.lastrowid
    finally:
        conn.close()

    return {"id": event_id, "message": "提交成功"}


# ============================================================
# API: Excel 批量导入大事记
# ============================================================
@app.post("/api/events/import", status_code=201)
def import_events(file: UploadFile = File(...)):
    """
    从 Excel 文件批量导入大事记。
    支持 .xlsx 格式。Excel 表头应为：填写人 | 部门 | 时间 | 大事记
    图片无法通过 Excel 导入，仅导入文本数据。
    返回：成功导入条数 + 跳过条数 + 错误详情。
    """
    if not file.filename or not file.filename.endswith(('.xlsx', '.xls')):
        raise HTTPException(422, detail="仅支持 .xlsx 格式的 Excel 文件，请检查文件格式")

    # 读取 Excel
    data = file.file.read()
    if len(data) > 10 * 1024 * 1024:
        raise HTTPException(422, detail="文件大小不能超过 10MB")

    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True)
    except Exception as e:
        raise HTTPException(422, detail=f"无法解析该文件：{str(e)[:100]}")

    ws = wb.active
    if ws is None:
        raise HTTPException(422, detail="Excel 文件为空，请检查文件内容")

    rows_iter = list(ws.iter_rows(min_row=1, values_only=True))
    if len(rows_iter) < 2:
        raise HTTPException(422, detail="Excel 文件中没有数据行，至少需要一行数据（不含表头）")

    # 解析表头（第一行），支持多种表头名称
    header = [str(c).strip() if c else "" for c in rows_iter[0]]
    col_map = {}
    for idx, h in enumerate(header):
        h_lower = h.lower().replace("（", "(").replace("）", ")")
        if any(kw in h_lower for kw in ["填写人", "提交人", "姓名", "submitter", "name"]):
            col_map["submitter"] = idx
        elif any(kw in h_lower for kw in ["部门", "department", "dept"]):
            col_map["department"] = idx
        elif any(kw in h_lower for kw in ["时间", "月份", "年月", "日期", "month", "date", "event_month"]):
            col_map["event_month"] = idx
        elif any(kw in h_lower for kw in ["大事记", "内容", "事件", "content", "event", "事项"]):
            col_map["content"] = idx

    if len(col_map) < 4:
        raise HTTPException(
            422,
            detail=f"未识别到完整的列标题。期望至少包含：填写人、部门、时间、大事记。\n实际识别到的列：{', '.join(col_map.keys())}",
        )

    success_count = 0
    skipped = 0
    errors = []

    conn = get_db()
    try:
        for row_idx, row in enumerate(rows_iter[1:], start=2):
            try:
                submitter = str(row[col_map["submitter"]]).strip() if row[col_map["submitter"]] else ""
                department = str(row[col_map["department"]]).strip() if row[col_map["department"]] else ""
                event_month_raw = str(row[col_map["event_month"]]).strip() if row[col_map["event_month"]] else ""
                content = str(row[col_map["content"]]).strip() if row[col_map["content"]] else ""

                # 跳过空行
                if not any([submitter, department, event_month_raw, content]):
                    skipped += 1
                    continue

                # 必填校验
                if not all([submitter, department, event_month_raw, content]):
                    errors.append(f"第{row_idx}行：存在空字段，已跳过")
                    skipped += 1
                    continue

                # 部门校验
                if department not in DEPARTMENTS:
                    errors.append(f"第{row_idx}行：部门「{department}」不在预设列表中，已跳过")
                    skipped += 1
                    continue

                # 月份格式标准化（兼容多种 Excel 日期格式）
                event_month = event_month_raw
                # 尝试从 datetime 对象提取
                if hasattr(row[col_map["event_month"]], "strftime"):
                    dt = row[col_map["event_month"]]
                    event_month = dt.strftime("%Y-%m")
                else:
                    # 纯文本清理
                    event_month = re.sub(r"\s+", "", event_month)
                    # 尝试 "2026年5月" → "2026-05"
                    ym = re.match(r"(\d{4})\s*年\s*(\d{1,2})\s*月?", event_month)
                    if ym:
                        event_month = f"{ym.group(1)}-{int(ym.group(2)):02d}"
                    # 尝试 "2026/05" → "2026-05"
                    elif re.match(r"\d{4}/\d{1,2}$", event_month):
                        event_month = event_month.replace("/", "-")
                        parts = event_month.split("-")
                        event_month = f"{parts[0]}-{int(parts[1]):02d}"

                try:
                    datetime.strptime(event_month, "%Y-%m")
                except ValueError:
                    errors.append(f"第{row_idx}行：时间「{event_month_raw}」格式无法识别，已跳过")
                    skipped += 1
                    continue

                conn.execute(
                    """INSERT INTO events (submitter, department, event_month, content)
                       VALUES (?, ?, ?, ?)""",
                    (submitter, department, event_month, content),
                )
                success_count += 1

            except Exception as e:
                errors.append(f"第{row_idx}行：处理异常 - {str(e)}")
                skipped += 1

        conn.commit()
    finally:
        conn.close()

    return {
        "message": f"导入完成：成功 {success_count} 条，跳过 {skipped} 条",
        "success": success_count,
        "skipped": skipped,
        "errors": errors,
    }


# ============================================================
# API: 查询大事记列表（增强：支持多部门、日期范围、关键词、填写人筛选）
# ============================================================
@app.get("/api/events")
def list_events(
    departments: str | None = Query(None),
    month_start: str | None = Query(None),
    month_end: str | None = Query(None),
    keyword: str | None = Query(None),
    submitter: str | None = Query(None),
    sort_by: str = Query("department"),
    order: str = Query("asc"),
):
    # 解析逗号分隔的部门列表
    dept_list = None
    if departments:
        dept_list = [d.strip() for d in departments.split(",") if d.strip()]

    sql, params = build_event_query(
        departments=dept_list,
        month_start=month_start,
        month_end=month_end,
        keyword=keyword,
        submitter=submitter,
        sort_by=sort_by,
        order=order,
    )

    conn = get_db()
    try:
        rows = conn.execute(sql, params).fetchall()
        events = [serialize_event(r) for r in rows]
    finally:
        conn.close()

    return {"events": events, "total": len(events)}


# ============================================================
# API: NLP 自然语言搜索
# ============================================================
@app.get("/api/search")
def search_events(q: str = Query("")):
    """自然语言查询大事记，返回解析后的过滤条件 + 匹配事件列表"""
    if not q.strip():
        return {"query": q, "filters": {}, "events": [], "total": 0}

    filters = nlp_parse(q)

    # 合并 months 和 month_start/month_end
    month_start = filters.get("month_start")
    month_end = filters.get("month_end")
    months = filters.get("months", [])
    if months and not month_start:
        months_sorted = sorted(months)
        month_start = months_sorted[0]
        month_end = months_sorted[-1]

    dept_list = filters.get("departments") or None
    keyword = filters.get("keyword")
    submitter_name = filters.get("submitter")

    sql, params = build_event_query(
        departments=dept_list,
        month_start=month_start,
        month_end=month_end,
        keyword=keyword,
        submitter=submitter_name,
    )

    conn = get_db()
    try:
        rows = conn.execute(sql, params).fetchall()
        events = [serialize_event(r) for r in rows]
    finally:
        conn.close()

    return {
        "query": q,
        "filters": {
            "departments": dept_list or [],
            "month_start": month_start,
            "month_end": month_end,
            "keyword": keyword,
            "submitter": submitter_name,
            "action": filters.get("action", "query"),
        },
        "events": events,
        "total": len(events),
    }



@app.delete("/api/events/{event_id}")
def delete_event(event_id: int):
    conn = get_db()
    try:
        row = conn.execute("SELECT id FROM events WHERE id = ?", (event_id,)).fetchone()
        if row is None:
            raise HTTPException(404, detail="记录不存在")
        conn.execute("DELETE FROM events WHERE id = ?", (event_id,))
        conn.commit()
    finally:
        conn.close()
    return {"message": "删除成功"}


# ============================================================
# API: 导出 Excel（核心功能）
# ============================================================
@app.get("/api/events/export")
def export_events(
    departments: str | None = Query(None),
    month_start: str | None = Query(None),
    month_end: str | None = Query(None),
    keyword: str | None = Query(None),
    submitter: str | None = Query(None),
):
    """
    生成 Excel 文件并返回下载流（支持多条件组合筛选）。
    列：填写人 | 部门 | 时间 | 大事记 | 图片
    图片以缩略图形式嵌入单元格，两张图在同行并排展示。
    """
    # 解析逗号分隔的部门列表
    dept_list = None
    if departments:
        dept_list = [d.strip() for d in departments.split(",") if d.strip()]

    # --- 查询数据 ---
    sql, params = build_event_query(
        departments=dept_list,
        month_start=month_start,
        month_end=month_end,
        keyword=keyword,
        submitter=submitter,
    )
    # 导出时强制按部门+时间排序
    sql = sql.replace(
        "ORDER BY department ASC, event_month ASC",
        "ORDER BY department ASC, event_month ASC",
    )
    # rebuild with fixed sort
    sql, params = build_event_query(
        departments=dept_list,
        month_start=month_start,
        month_end=month_end,
        keyword=keyword,
        submitter=submitter,
    )

    conn = get_db()
    try:
        rows = conn.execute(sql, params).fetchall()
    finally:
        conn.close()

    # --- 构建工作簿 ---
    wb = Workbook()
    ws = wb.active
    ws.title = "大事记汇总"

    header_font = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
    header_fill = make_fill("2563EB")
    header_align = Alignment(horizontal="center", vertical="center")
    cell_font = Font(name="微软雅黑", size=10)
    cell_align = Alignment(vertical="top", wrap_text=True)
    center_align = Alignment(horizontal="center", vertical="top")
    border = make_border()

    # 表头
    headers = ["填写人", "部门", "时间", "大事记", "图片"]
    col_widths = [14, 14, 12, 55, 34]
    for col_idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"       # 冻结首行
    ws.auto_filter.ref = f"A1:E{len(rows) + 1}"  # 自动筛选

    # 数据行
    for row_idx, row in enumerate(rows, start=2):
        d = dict(row)

        # 文本列
        for col_idx, key in enumerate(["submitter", "department", "event_month", "content"], start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=d[key])
            cell.font = cell_font
            cell.alignment = center_align if col_idx <= 3 else cell_align
            cell.border = border

        # 图片列（列 5）—— 嵌入并排缩略图
        image_blobs = []
        for img_key in ("image1", "image2"):
            blob = d.get(img_key)
            ext = d.get(f"{img_key}_ext")
            if blob and ext:
                image_blobs.append((blob, ext))

        if image_blobs:
            for i, (blob, ext) in enumerate(image_blobs):
                try:
                    pil_img = PILImage.open(io.BytesIO(blob))
                    pil_img.thumbnail(THUMBNAIL_SIZE, PILImage.LANCZOS)
                    w, h = pil_img.size  # 实际缩略后的像素尺寸
                    buf = io.BytesIO()
                    fmt = "JPEG" if ext.lower() in (".jpg", ".jpeg") else "PNG"
                    pil_img.save(buf, format=fmt)
                    buf.seek(0)

                    xl_img = XLImage(buf)

                    # 像素 → EMU 换算 (1px ≈ 9525 EMU)
                    EMU_PER_PX = 9525
                    img_w_emu = w * EMU_PER_PX
                    img_h_emu = h * EMU_PER_PX

                    # 第二张图向右偏移第一张的宽度 + 间距
                    col_off = 0 if i == 0 else (w + 6) * EMU_PER_PX

                    # 使用 TwoCellAnchor 明确指定图片范围，所有 Excel 版本都兼容
                    marker_from = AnchorMarker(col=4, colOff=col_off, row=row_idx - 1, rowOff=50000)
                    marker_to = AnchorMarker(col=4, colOff=col_off + img_w_emu, row=row_idx - 1, rowOff=50000 + img_h_emu)
                    xl_img.anchor = TwoCellAnchor(_from=marker_from, to=marker_to)
                    ws.add_image(xl_img)
                except Exception:
                    ws.cell(row=row_idx, column=5, value="[图片加载失败]")

            ws.row_dimensions[row_idx].height = 170
        else:
            ws.cell(row=row_idx, column=5, value="（无图片）")
            ws.row_dimensions[row_idx].height = 30

        # 图片列单元格也加边框（如果还没加过）
        img_cell = ws.cell(row=row_idx, column=5)
        img_cell.border = border
        img_cell.alignment = cell_align

    # --- 输出流 ---
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    filename = f"大事记_{datetime.now().strftime('%Y%m%d')}.xlsx"
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}",
            "X-Content-Type-Options": "nosniff",
        },
    )


# ============================================================
# 全局异常处理
# ============================================================
@app.exception_handler(HTTPException)
def http_exception_handler(request, exc: HTTPException):
    return JSONResponse(status_code=exc.status_code, content={"detail": exc.detail})


@app.exception_handler(Exception)
def generic_exception_handler(request, exc: Exception):
    return JSONResponse(
        status_code=500,
        content={"detail": "服务器内部错误，请稍后重试"},
    )


# ============================================================
# 启动入口
# ============================================================
if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=9004, log_level="info")
