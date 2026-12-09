# -*- coding: utf-8 -*-
"""
xlsx2db —— 台账 xlsx 与 SQLite 双向同步工具 (PySide6)  v0.1.0

功能模块
  1) 新建：选一个 xlsx -> 以文件名命名 .db -> 每个 sheet 建一张表
            -> 每页第一行作字段，其后全部为数据 -> 一次建成
  2) 导入：指定 xlsx 与 .db -> 比对 sheet<->table 与字段
            -> 有新 sheet 询问是否建表 / 有 sheet 新字段询问是否加列
            -> 两者任一选“否”即中止；全部“是”或无新增则继续
            -> 逐页按整行指纹做增量导入（已存在自动跳过）
  3) 导出：指定 .db 与输出 xlsx -> 每张表导出为一个 sheet
            -> 表头用列名，系统字段（__rowid / __digest / __src）默认不导出

配置可保存为 YAML，下次一键载入。

依赖：pip install PySide6 openpyxl PyYAML
运行：python xlsx2db.py
"""

from __future__ import annotations

import os
import re
import sys
import json
import hashlib
import sqlite3
import datetime as dt
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import load_workbook, Workbook

try:
    import yaml
except Exception:  # pragma: no cover
    yaml = None

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QTabWidget, QVBoxLayout, QHBoxLayout,
    QFormLayout, QLabel, QLineEdit, QPushButton, QFileDialog, QCheckBox,
    QSpinBox, QComboBox, QPlainTextEdit, QMessageBox, QGroupBox, QProgressBar,
    QTableWidget, QTableWidgetItem, QAbstractItemView,
)

APP_NAME = "xlsx2db"
APP_VERSION = "0.1.0"
APP_TITLE = f"台账同步 · {APP_NAME} v{APP_VERSION}  (xlsx ⇄ SQLite)"
CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.yaml")

DATE_HINTS = ("日期", "时间", "date", "time", "dt", "日")
NULLS = {"", "none", "null", "nan", "nat", "n/a", "na", "-", "—", "/", "无"}

# 系统字段：导入时由工具写入，导出回 xlsx 时默认剔除，保持台账干净。
SYS_COLUMNS = ("__rowid", "__digest", "__src")

# SQLite 关键字（保留字）：作列名时补一个下划线，避免语法冲突。
# 借鉴 planilha2sql 的处理思路，只挑最常见的一批，够台账场景用。
SQL_RESERVED = {
    "abort", "action", "add", "after", "all", "alter", "analyze", "and", "as",
    "asc", "attach", "autoincrement", "before", "begin", "between", "by",
    "cascade", "case", "cast", "check", "collate", "column", "commit",
    "conflict", "constraint", "create", "cross", "current", "current_date",
    "current_time", "current_timestamp", "database", "default", "deferrable",
    "deferred", "delete", "desc", "detach", "distinct", "drop", "each",
    "else", "end", "escape", "except", "exclusive", "exists", "explain",
    "fail", "for", "foreign", "from", "full", "glob", "group", "having",
    "if", "ignore", "immediate", "in", "index", "indexed", "initially",
    "inner", "insert", "instead", "intersect", "into", "is", "isnull",
    "join", "key", "left", "like", "limit", "match", "natural", "not",
    "notnull", "null", "of", "offset", "on", "or", "order", "outer",
    "plan", "pragma", "primary", "query", "raise", "recursive", "references",
    "regexp", "reindex", "release", "rename", "replace", "restrict",
    "returning", "right", "rollback", "row", "savepoint", "select", "set",
    "table", "temp", "temporary", "then", "to", "trigger", "truncate",
    "union", "unique", "update", "using", "vacuum", "values", "view",
    "virtual", "when", "where", "with", "without",
}


# ----------------------------------------------------------------------------
# 工具函数
# ----------------------------------------------------------------------------
def strip_accents(s: str) -> str:
    """去掉拉丁字母音标（Preço -> Preco），借鉴 planilha2sql。"""
    import unicodedata
    nfkd = unicodedata.normalize("NFKD", s)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def safe_ident(name: str, fallback: str = "col", used: Optional[set] = None,
               dedup: bool = True) -> str:
    """把 sheet / 表头文本变成合法的 sqlite 标识符。

    - 去音标、把非字母数字（保留中文）统一成下划线
    - 数字开头补下划线；空值用 fallback
    - 命中 SQL 保留字补一个下划线（amount -> amount_）
    - used 集合内去重：重名追加 _2 / _3（借鉴 planilha2sql 的 nome / nome_2）
    """
    s = strip_accents(str(name or "").strip())
    s = re.sub(r"[^\w\u4e00-\u9fa5]+", "_", s).strip("_")
    if not s:
        s = fallback
    if s[0].isdigit():
        s = "_" + s
    s = s.lower()
    if s in SQL_RESERVED:
        s = s + "_"
    if dedup and used is not None:
        base, i = s, 2
        while s in used:
            s = f"{base}_{i}"
            i += 1
        used.add(s)
    return s


def uniq(seq: List[str]) -> List[str]:
    seen, out = set(), []
    for x in seq:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out


def _is_int_text(s: str) -> bool:
    """纯整数且不带前导零（000123 不算，保持文本，避免丢编号前导零）。"""
    if not re.match(r"^-?\d+$", s):
        return False
    body = s[1:] if s.startswith("-") else s
    return not (len(body) > 1 and body[0] == "0")


def _is_num_text(s: str) -> bool:
    """整数或小数；兼容 12.5 与 12,5（巴西/欧式小数点，借鉴 planilha2sql）。"""
    if re.match(r"^-?0\d", s):     # 000123 这类编号保持文本
        return False
    t = s.replace(",", ".") if re.match(r"^-?\d+,\d+$", s) else s
    try:
        float(t)
        return True
    except ValueError:
        return False


def infer_col_type(values: List[Any], is_date: bool) -> str:
    """按列“数据内容”推断列类型：INTEGER / REAL / TEXT。

    - 日期列一律 TEXT（存 YYYY-MM-DD），这是 SQLite 官方推荐，也是本工具相对
      planilha2sql 的增强：它不认日期，这里认。
    - 全为无前导零整数 -> INTEGER；全为数值（含小数）-> REAL；否则 TEXT。
    - 空单元格不参与判定。
    """
    if is_date:
        return "TEXT"
    seen_any = False
    all_int = True
    all_num = True
    for v in values:
        cv = clean_val(v)
        if cv is None:
            continue
        if isinstance(cv, bool):
            all_int = all_num = False
            seen_any = True
            break
        if isinstance(cv, int):
            seen_any = True
            continue
        if isinstance(cv, float):
            all_int = False
            seen_any = True
            continue
        # 字符串
        s = str(cv).strip()
        if not _is_int_text(s):
            all_int = False
        if not _is_num_text(s):
            all_num = False
        seen_any = True
    if not seen_any:
        return "TEXT"
    if all_int:
        return "INTEGER"
    if all_num:
        return "REAL"
    return "TEXT"


def coerce_value(v: Any, col_type: str) -> Any:
    """按列类型把值转成合适的 Python 类型，交给 sqlite3 绑定。"""
    if v is None:
        return None
    if col_type == "INTEGER":
        if isinstance(v, bool):
            return None
        if isinstance(v, (int, float)):
            return int(v)
        s = str(v).strip()
        return int(float(s.replace(",", "."))) if _is_int_text(s) else None
    if col_type == "REAL":
        if isinstance(v, bool):
            return None
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).strip()
        return float(s.replace(",", ".")) if _is_num_text(s) else None
    return v


def norm_date(v: Any) -> Optional[str]:
    """尽力把各种日期写法统一成 YYYY-MM-DD；认不出返回 None。"""
    if v is None:
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        # Excel 日期序列号（1900 系统）
        try:
            n = float(v)
            if 20000 < n < 80000:
                base = dt.date(1899, 12, 30)
                return (base + dt.timedelta(days=int(n))).strftime("%Y-%m-%d")
        except Exception:
            return None
        return None
    s = str(v).strip()
    if not s or s.lower() in NULLS:
        return None
    s2 = s.replace("年", "-").replace("月", "-").replace("日", "")
    s2 = s2.replace("/", "-").replace(".", "-").replace("\\", "-")
    s2 = re.sub(r"\s+", " ", s2).strip()
    for fmt in ("%Y-%m-%d", "%y-%m-%d", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return dt.datetime.strptime(s2[:len(fmt) + 4].strip(), fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    if re.match(r"^\d{4}-\d{1,2}-\d{1,2}$", s2):
        y, m, d = s2.split("-")
        return f"{int(y):04d}-{int(m):02d}-{int(d):02d}"
    return None


def clean_val(v: Any) -> Any:
    if v is None:
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v
    s = str(v).strip()
    return None if s.lower() in NULLS else s


def row_digest(values: List[Any]) -> str:
    raw = json.dumps(values, ensure_ascii=False, default=str, sort_keys=True)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()


def read_sheet(path: str, sheet: str, header_row: int) -> Tuple[List[str], List[List[Any]]]:
    """读取一个 sheet：header_row 为 0 基表头行号，其后全部为数据。

    表头做合法化 + 去重音 + 保留字处理 + 重名加后缀（价格, 价格_2）。
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if header_row >= len(rows):
        return [], []
    header_raw = rows[header_row]
    used: set = set()
    cols: List[str] = []
    for i, h in enumerate(header_raw):
        cols.append(safe_ident(h, fallback=f"col{i + 1}", used=used))
    data = [list(r) for r in rows[header_row + 1:]]
    # 丢弃全空行
    data = [r for r in data if any(clean_val(x) is not None for x in r)]
    return cols, data


def col_types_for(cols: List[str], data: List[List[Any]], date_cols: List[str]) -> Dict[str, str]:
    """为每一列做类型推断，返回 {列名: 类型}。"""
    dset = set(date_cols)
    out: Dict[str, str] = {}
    for i, c in enumerate(cols):
        col_vals = [r[i] for r in data if i < len(r)]
        out[c] = infer_col_type(col_vals, c in dset)
    return out


def list_sheets(path: str) -> List[str]:
    wb = load_workbook(path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


# ----------------------------------------------------------------------------
# 数据库层
# ----------------------------------------------------------------------------
class DB:
    def __init__(self, path: str):
        self.path = path
        self.conn = sqlite3.connect(path)
        self.conn.execute("PRAGMA journal_mode=WAL")

    def close(self) -> None:
        self.conn.close()

    def tables(self) -> List[str]:
        cur = self.conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' "
            "AND name NOT LIKE 'sqlite_%' ORDER BY name"
        )
        return [r[0] for r in cur.fetchall()]

    def columns(self, table: str) -> List[str]:
        cur = self.conn.execute(f'PRAGMA table_info("{table}")')  # noqa: S608
        return [r[1] for r in cur.fetchall()]

    def create_table(self, table: str, cols: List[str],
                      types: Optional[Dict[str, str]] = None) -> None:
        types = types or {}
        defs = ['"__rowid" INTEGER PRIMARY KEY AUTOINCREMENT',
                '"__digest" TEXT', '"__src" TEXT']
        for c in cols:
            decl = types.get(c, "TEXT")
            defs.append(f'"{c}" {decl}')
        self.conn.execute(f'DROP TABLE IF EXISTS "{table}"')
        self.conn.execute(f'CREATE TABLE "{table}" (' + ", ".join(defs) + ")")
        for c in ("__digest", "__src"):
            self.conn.execute(f'CREATE INDEX IF NOT EXISTS "idx_{table}_{c.strip("_")}" '
                              f'ON "{table}"("{c}")')
        self.conn.commit()

    def add_column(self, table: str, col: str, col_type: str = "TEXT") -> None:
        self.conn.execute(f'ALTER TABLE "{table}" ADD COLUMN "{col}" {col_type}')
        self.conn.commit()

    def digests(self, table: str) -> set:
        cur = self.conn.execute(f'SELECT "__digest" FROM "{table}"')
        return {r[0] for r in cur.fetchall()}

    def insert(self, table: str, cols: List[str], date_cols: List[str],
               rows: List[List[Any]], src: Optional[str],
               types: Optional[Dict[str, str]] = None) -> int:
        if not rows:
            return 0
        types = types or {}
        all_cols = ["__digest", "__src"] + cols
        placeholders = ", ".join("?" for _ in all_cols)
        sql = (f'INSERT INTO "{table}" (' +
               ", ".join(f'"{c}"' for c in all_cols) + f") VALUES ({placeholders})")
        dcols = set(date_cols)
        payload = []
        for r in rows:
            digest = row_digest(list(r))
            vals: List[Any] = [digest, src]
            for i, c in enumerate(cols):
                v = clean_val(r[i]) if i < len(r) else None
                if c in dcols:
                    v = norm_date(v) or (str(v) if v is not None else None)
                else:
                    v = coerce_value(v, types.get(c, "TEXT"))
                vals.append(v)
            payload.append(vals)
        self.conn.executemany(sql, payload)
        self.conn.commit()
        return len(payload)


# ----------------------------------------------------------------------------
# 差异比对
# ----------------------------------------------------------------------------
def analyze(db: DB, xlsx: str, header_row: int, sheets: Optional[List[str]] = None,
            auto_date: bool = True) -> Dict[str, Any]:
    sheets = sheets or list_sheets(xlsx)
    existing = db.tables()
    plan_new_tables: List[str] = []
    plan_new_cols: Dict[str, List[str]] = {}
    plan_date_cols: Dict[str, List[str]] = {}
    plan_types: Dict[str, Dict[str, str]] = {}
    used_tables: set = set()  # 同批次内重名才加后缀；与库里同名页应对应同一张表
    for sh in sheets:
        cols, data = read_sheet(xlsx, sh, header_row)
        table = safe_ident(sh, fallback="sheet", used=used_tables)
        used_tables.add(table)
        dcols = [c for c in cols if auto_date and any(h in c.lower() for h in DATE_HINTS)]
        types = col_types_for(cols, data, dcols)
        plan_types[table] = types
        if table not in existing:
            plan_new_tables.append(table)
            plan_new_cols[table] = cols
            plan_date_cols[table] = dcols
        else:
            have = db.columns(table)
            newc = [c for c in cols if c not in have and not c.startswith("__")]
            plan_new_cols[table] = newc
            plan_date_cols[table] = [c for c in newc if c in dcols]
    return {
        "sheets": sheets,
        "existing_tables": existing,
        "new_tables": plan_new_tables,
        "new_cols": plan_new_cols,
        "date_cols": plan_date_cols,
        "types": plan_types,
    }


# ----------------------------------------------------------------------------
# 后台工作线程
# ----------------------------------------------------------------------------
class Worker(QThread):
    log = Signal(str)
    done = Signal(object)
    failed = Signal(str)

    def __init__(self, fn, *args, **kwargs):
        super().__init__()
        self._fn, self._args, self._kwargs = fn, args, kwargs

    def run(self) -> None:  # pragma: no cover - 线程调度
        try:
            res = self._fn(self.log.emit, *self._args, **self._kwargs)
            self.done.emit(res)
        except Exception as e:
            self.failed.emit(f"{type(e).__name__}: {e}")


# ----------------------------------------------------------------------------
# 新建模块
# ----------------------------------------------------------------------------
class CreateTab(QWidget):
    def __init__(self):
        super().__init__()
        self.worker: Optional[Worker] = None
        self._build()

    def _build(self) -> None:
        box = QGroupBox("① 新建数据库")
        form = QFormLayout(box)

        row = QHBoxLayout()
        self.ed_xlsx = QLineEdit()
        btn = QPushButton("选择 xlsx…")
        btn.clicked.connect(self.pick_xlsx)
        row.addWidget(self.ed_xlsx, 1)
        row.addWidget(btn)
        form.addRow("Excel 文件", row)

        row2 = QHBoxLayout()
        self.ed_db = QLineEdit()
        btn2 = QPushButton("保存为 db…")
        btn2.clicked.connect(self.pick_db)
        row2.addWidget(self.ed_db, 1)
        row2.addWidget(btn2)
        form.addRow("SQLite 库", row2)

        self.sp_header = QSpinBox()
        self.sp_header.setRange(1, 50)
        self.sp_header.setValue(1)
        self.sp_header.setSuffix("  (1 = 第一行是字段)")
        form.addRow("表头所在行", self.sp_header)

        self.cb_date = QCheckBox("自动识别日期列并转成 YYYY-MM-DD")
        self.cb_date.setChecked(True)
        form.addRow("日期处理", self.cb_date)

        self.cb_overwrite = QCheckBox("若库已存在则覆盖重建")
        self.cb_overwrite.setChecked(True)
        form.addRow("", self.cb_overwrite)

        self.lbl_sheets = QLabel("（选中 Excel 后显示）")
        form.addRow("页 → 表", self.lbl_sheets)

        self.btn_run = QPushButton("开始新建")
        self.btn_run.clicked.connect(self.run)
        form.addRow("", self.btn_run)

        self.prog = QProgressBar()
        self.prog.setValue(0)
        form.addRow("进度", self.prog)

        self.logv = QPlainTextEdit()
        self.logv.setReadOnly(True)
        self.logv.setMaximumBlockCount(500)

        lay = QVBoxLayout(self)
        lay.addWidget(box)
        lay.addWidget(QLabel("运行日志"))
        lay.addWidget(self.logv, 1)

    # ---- 交互 ----
    def pick_xlsx(self) -> None:
        p, _ = QFileDialog.getOpenFileName(self, "选择 Excel", "", "Excel (*.xlsx *.xlsm)")
        if not p:
            return
        self.ed_xlsx.setText(p)
        if not self.ed_db.text().strip():
            self.ed_db.setText(os.path.splitext(p)[0] + ".db")
        try:
            sheets = list_sheets(p)
            self.lbl_sheets.setText("  |  ".join(f"{s} → {safe_ident(s)}" for s in sheets))
        except Exception as e:
            QMessageBox.warning(self, "读取失败", str(e))

    def pick_db(self) -> None:
        p, _ = QFileDialog.getSaveFileName(self, "保存 SQLite 库", "", "SQLite (*.db *.sqlite)")
        if p:
            self.ed_db.setText(p)

    def log(self, msg: str) -> None:
        self.logv.appendPlainText(f"[{dt.datetime.now():%H:%M:%S}] {msg}")

    # ---- 执行 ----
    def run(self) -> None:
        xlsx, dbp = self.ed_xlsx.text().strip(), self.ed_db.text().strip()
        if not xlsx or not os.path.exists(xlsx):
            QMessageBox.information(self, "提示", "请先选择有效的 xlsx 文件")
            return
        if not dbp:
            QMessageBox.information(self, "提示", "请指定输出的 db 文件")
            return
        if os.path.exists(dbp) and not self.cb_overwrite.isChecked():
            QMessageBox.information(self, "提示", "库已存在且未勾选覆盖，已取消")
            return
        self.btn_run.setEnabled(False)
        self.worker = Worker(self._do, xlsx, dbp, self.sp_header.value() - 1,
                             self.cb_date.isChecked())
        self.worker.log.connect(self.log)
        self.worker.done.connect(self._ok)
        self.worker.failed.connect(self._err)
        self.worker.start()

    def _do(self, emit, xlsx, dbp, header_row, auto_date) -> Dict[str, Any]:
        if os.path.exists(dbp):
            os.remove(dbp)
        db = DB(dbp)
        sheets = list_sheets(xlsx)
        summary: Dict[str, int] = {}
        summary_keys: set = set()
        total = max(len(sheets), 1)
        for i, sh in enumerate(sheets, 1):
            cols, data = read_sheet(xlsx, sh, header_row)
            if not cols:
                emit(f"跳过空页：{sh}")
                continue
            table = safe_ident(sh, fallback="sheet", used=summary_keys)
            summary_keys.add(table)
            dcols = [c for c in cols if auto_date and any(h in c.lower() for h in DATE_HINTS)]
            types = col_types_for(cols, data, dcols)
            db.create_table(table, cols, types)
            n = db.insert(table, cols, dcols, data, os.path.basename(xlsx), types)
            summary[table] = n
            emit(f"建表 {table}（来自「{sh}」）：字段 {len(cols)} 个，写入 {n} 行")
        db.close()
        return {"db": dbp, "summary": summary, "total": total}

    def _ok(self, res: Dict[str, Any]) -> None:
        self.btn_run.setEnabled(True)
        self.prog.setValue(100)
        self.log(f"完成：库 {res['db']}，共 {sum(res['summary'].values())} 行")
        QMessageBox.information(self, "完成", "新建完成，可直接打开库查看。")

    def _err(self, msg: str) -> None:
        self.btn_run.setEnabled(True)
        self.log("失败：" + msg)
        QMessageBox.critical(self, "失败", msg)


# ----------------------------------------------------------------------------
# 导入模块
# ----------------------------------------------------------------------------
class ImportTab(QWidget):
    def __init__(self):
        super().__init__()
        self.worker: Optional[Worker] = None
        self.plan: Optional[Dict[str, Any]] = None
        self._build()

    def _build(self) -> None:
        box = QGroupBox("② 导入（增量同步）")
        form = QFormLayout(box)

        r1 = QHBoxLayout()
        self.ed_xlsx = QLineEdit()
        b1 = QPushButton("选择 xlsx…")
        b1.clicked.connect(self.pick_xlsx)
        r1.addWidget(self.ed_xlsx, 1)
        r1.addWidget(b1)
        form.addRow("Excel 文件", r1)

        r2 = QHBoxLayout()
        self.ed_db = QLineEdit()
        b2 = QPushButton("选择 db…")
        b2.clicked.connect(self.pick_db)
        r2.addWidget(self.ed_db, 1)
        r2.addWidget(b2)
        form.addRow("SQLite 库", r2)

        self.sp_header = QSpinBox()
        self.sp_header.setRange(1, 50)
        self.sp_header.setValue(1)
        form.addRow("表头所在行", self.sp_header)

        self.cb_date = QCheckBox("自动识别日期列并转成 YYYY-MM-DD")
        self.cb_date.setChecked(True)
        form.addRow("日期处理", self.cb_date)

        rowb = QHBoxLayout()
        self.btn_check = QPushButton("① 检查差异")
        self.btn_check.clicked.connect(self.check)
        self.btn_run = QPushButton("② 开始导入")
        self.btn_run.clicked.connect(self.run)
        self.btn_run.setEnabled(False)
        rowb.addWidget(self.btn_check)
        rowb.addWidget(self.btn_run)
        form.addRow("", rowb)

        self.prog = QProgressBar()
        form.addRow("进度", self.prog)

        self.tbl = QTableWidget(0, 3)
        self.tbl.setHorizontalHeaderLabels(["sheet / 表", "新增表", "新增字段"])
        self.tbl.horizontalHeader().setStretchLastSection(True)
        self.tbl.setEditTriggers(QAbstractItemView.NoEditTriggers)

        self.logv = QPlainTextEdit()
        self.logv.setReadOnly(True)
        self.logv.setMaximumBlockCount(500)

        lay = QVBoxLayout(self)
        lay.addWidget(box)
        lay.addWidget(QLabel("差异预览"))
        lay.addWidget(self.tbl, 1)
        lay.addWidget(QLabel("运行日志"))
        lay.addWidget(self.logv, 1)

    # ---- 交互 ----
    def pick_xlsx(self) -> None:
        p, _ = QFileDialog.getOpenFileName(self, "选择 Excel", "", "Excel (*.xlsx *.xlsm)")
        if p:
            self.ed_xlsx.setText(p)

    def pick_db(self) -> None:
        p, _ = QFileDialog.getOpenFileName(self, "选择 SQLite 库", "", "SQLite (*.db *.sqlite)")
        if p:
            self.ed_db.setText(p)

    def log(self, msg: str) -> None:
        self.logv.appendPlainText(f"[{dt.datetime.now():%H:%M:%S}] {msg}")

    # ---- 检查 ----
    def check(self) -> None:
        xlsx, dbp = self.ed_xlsx.text().strip(), self.ed_db.text().strip()
        if not (xlsx and os.path.exists(xlsx) and dbp and os.path.exists(dbp)):
            QMessageBox.information(self, "提示", "请先在两个路径上选好 xlsx 与 db")
            return
        try:
            db = DB(dbp)
            plan = analyze(db, xlsx, self.sp_header.value() - 1,
                           auto_date=self.cb_date.isChecked())
            db.close()
        except Exception as e:
            QMessageBox.critical(self, "检查失败", str(e))
            return
        self.plan = plan
        self._render(plan)
        self.btn_run.setEnabled(True)
        if plan["new_tables"] or any(plan["new_cols"].values()):
            self.log("发现结构变化，请确认后点「② 开始导入」")
        else:
            self.log("无新增表/字段，可直接增量导入")

    def _render(self, plan: Dict[str, Any]) -> None:
        self.tbl.setRowCount(0)
        for sh in plan["sheets"]:
            table = safe_ident(sh, fallback="sheet")
            is_new = table in plan["new_tables"]
            ncols = plan["new_cols"].get(table) or []
            r = self.tbl.rowCount()
            self.tbl.insertRow(r)
            self.tbl.setItem(r, 0, QTableWidgetItem(f"{sh}  →  {table}"))
            self.tbl.setItem(r, 1, QTableWidgetItem("是（新建）" if is_new else "否（已存在）"))
            self.tbl.setItem(r, 2, QTableWidgetItem("、".join(ncols) if ncols else "—"))

    # ---- 执行 ----
    def run(self) -> None:
        if not self.plan:
            return
        xlsx, dbp = self.ed_xlsx.text().strip(), self.ed_db.text().strip()
        plan = self.plan
        new_tables = plan["new_tables"]
        new_cols = {k: v for k, v in plan["new_cols"].items() if v}

        # 闸门 1：新 sheet -> 是否建表
        if new_tables:
            msg = ("以下 sheet 在库中还没有对应表：\n\n  • " + "\n  • ".join(new_tables) +
                   "\n\n是否新建这些表？（选“否”则中止导入）")
            if QMessageBox.question(self, "新表确认", msg) != QMessageBox.Yes:
                self.log("用户选择不新建表 → 中止导入")
                return
        # 闸门 2：新字段 -> 是否加列
        if new_cols:
            detail = "\n".join(f"  • {t}：{', '.join(cs)}" for t, cs in new_cols.items())
            msg = ("以下 sheet 出现了新字段：\n\n" + detail +
                   "\n\n是否在这些表中新增字段？（选“否”则中止导入）")
            if QMessageBox.question(self, "新字段确认", msg) != QMessageBox.Yes:
                self.log("用户选择不新建字段 → 中止导入")
                return

        self.btn_run.setEnabled(False)
        self.worker = Worker(self._do, xlsx, dbp, self.sp_header.value() - 1,
                             plan, self.cb_date.isChecked())
        self.worker.log.connect(self.log)
        self.worker.done.connect(self._ok)
        self.worker.failed.connect(self._err)
        self.worker.start()

    def _do(self, emit, xlsx, dbp, header_row, plan, auto_date) -> Dict[str, Any]:
        db = DB(dbp)
        existing = set(db.tables())
        seen: set = set()   # 仅同批次重名加后缀；与库里同名页对应同一张表
        total_ins = 0
        types_map = plan.get("types", {})
        for sh in plan["sheets"]:
            table = safe_ident(sh, fallback="sheet", used=seen)
            seen.add(table)
            cols, data = read_sheet(xlsx, sh, header_row)
            if not cols:
                continue
            dcols = [c for c in cols if auto_date and any(h in c.lower() for h in DATE_HINTS)]
            dcols += [c for c in plan.get("date_cols", {}).get(table, []) if c not in dcols]
            types = types_map.get(table) or col_types_for(cols, data, dcols)
            if table not in existing:
                existing.add(table)
                db.create_table(table, cols, types)
                emit(f"新建表 {table}")
            else:
                have = db.columns(table)
                for c in cols:
                    if c not in have and not c.startswith("__"):
                        db.add_column(table, c, types.get(c, "TEXT"))
                        emit(f"表 {table} 新增字段 {c}")
            # 只插增量：以库里已有指纹过滤
            known = db.digests(table)
            fresh = [r for r in data if row_digest(list(r)) not in known]
            n = db.insert(table, cols, dcols, fresh, os.path.basename(xlsx), types)
            total_ins += n
            emit(f"页「{sh}」→ 表 {table}：新增 {n} 行，跳过 {len(data) - n} 行")
        db.close()
        return {"inserted": total_ins}

    def _ok(self, res: Dict[str, Any]) -> None:
        self.btn_run.setEnabled(True)
        self.prog.setValue(100)
        self.log(f"导入完成，共新增 {res['inserted']} 行")
        QMessageBox.information(self, "完成", f"导入完成，新增 {res['inserted']} 行。")

    def _err(self, msg: str) -> None:
        self.btn_run.setEnabled(True)
        self.log("失败：" + msg)
        QMessageBox.critical(self, "失败", msg)


# ----------------------------------------------------------------------------
# 导出模块
# ----------------------------------------------------------------------------
class ExportTab(QWidget):
    def __init__(self):
        super().__init__()
        self.worker: Optional[Worker] = None
        self._build()

    def _build(self) -> None:
        box = QGroupBox("③ 导出数据库（db → xlsx）")
        form = QFormLayout(box)

        r1 = QHBoxLayout()
        self.ed_db = QLineEdit()
        b1 = QPushButton("选择 db…")
        b1.clicked.connect(self.pick_db)
        r1.addWidget(self.ed_db, 1)
        r1.addWidget(b1)
        form.addRow("SQLite 库", r1)

        r2 = QHBoxLayout()
        self.ed_xlsx = QLineEdit()
        b2 = QPushButton("保存为 xlsx…")
        b2.clicked.connect(self.pick_xlsx)
        r2.addWidget(self.ed_xlsx, 1)
        r2.addWidget(b2)
        form.addRow("Excel 文件", r2)

        self.cb_sys = QCheckBox("导出系统字段（__rowid / __digest / __src）")
        self.cb_sys.setChecked(False)
        form.addRow("系统字段", self.cb_sys)

        self.cb_overwrite = QCheckBox("若 xlsx 已存在则覆盖")
        self.cb_overwrite.setChecked(True)
        form.addRow("", self.cb_overwrite)

        self.lbl_tables = QLabel("（选中 db 后显示）")
        form.addRow("表 → 页", self.lbl_tables)

        self.btn_run = QPushButton("开始导出")
        self.btn_run.clicked.connect(self.run)
        form.addRow("", self.btn_run)

        self.prog = QProgressBar()
        self.prog.setValue(0)
        form.addRow("进度", self.prog)

        self.logv = QPlainTextEdit()
        self.logv.setReadOnly(True)
        self.logv.setMaximumBlockCount(500)

        lay = QVBoxLayout(self)
        lay.addWidget(box)
        lay.addWidget(QLabel("运行日志"))
        lay.addWidget(self.logv, 1)

    # ---- 交互 ----
    def pick_db(self) -> None:
        p, _ = QFileDialog.getOpenFileName(self, "选择 SQLite 库", "", "SQLite (*.db *.sqlite)")
        if not p:
            return
        self.ed_db.setText(p)
        if not self.ed_xlsx.text().strip():
            self.ed_xlsx.setText(os.path.splitext(p)[0] + "_导出.xlsx")
        try:
            db = DB(p)
            tables = db.tables()
            db.close()
            self.lbl_tables.setText("  |  ".join(f"{t} → {t}" for t in tables) or "（空库）")
        except Exception as e:
            QMessageBox.warning(self, "读取失败", str(e))

    def pick_xlsx(self) -> None:
        p, _ = QFileDialog.getSaveFileName(self, "保存 Excel", "", "Excel (*.xlsx)")
        if p:
            self.ed_xlsx.setText(p)

    def log(self, msg: str) -> None:
        self.logv.appendPlainText(f"[{dt.datetime.now():%H:%M:%S}] {msg}")

    # ---- 执行 ----
    def run(self) -> None:
        dbp, xlsx = self.ed_db.text().strip(), self.ed_xlsx.text().strip()
        if not dbp or not os.path.exists(dbp):
            QMessageBox.information(self, "提示", "请先选择有效的 db 文件")
            return
        if not xlsx:
            QMessageBox.information(self, "提示", "请指定输出的 xlsx 文件")
            return
        if os.path.exists(xlsx) and not self.cb_overwrite.isChecked():
            QMessageBox.information(self, "提示", "xlsx 已存在且未勾选覆盖，已取消")
            return
        self.btn_run.setEnabled(False)
        self.worker = Worker(self._do, dbp, xlsx, self.cb_sys.isChecked())
        self.worker.log.connect(self.log)
        self.worker.done.connect(self._ok)
        self.worker.failed.connect(self._err)
        self.worker.start()

    def _do(self, emit, dbp, xlsx, with_sys) -> Dict[str, Any]:
        db = DB(dbp)
        tables = db.tables()
        wb = Workbook()
        wb.remove(wb.active)  # 去掉默认空 Sheet
        summary: Dict[str, int] = {}
        total = max(len(tables), 1)
        for i, t in enumerate(tables, 1):
            cols = db.columns(t)
            if not with_sys:
                cols = [c for c in cols if c not in SYS_COLUMNS]
            cur = db.conn.execute(f'SELECT * FROM "{t}"')  # noqa: S608
            rows = cur.fetchall()
            # sheet 名合法化：Excel 不允许 : \ / ? * [ ]，长度 ≤ 31
            sheet_name = re.sub(r"[:\\/\?\*\[\]]", "_", str(t))[:31] or "sheet"
            ws = wb.create_sheet(title=sheet_name)
            ws.append(cols)
            for r in rows:
                # 按 cols 顺序取值；值可能是系统字段，with_sys 时才保留
                row_vals = []
                for c in cols:
                    idx = db.columns(t).index(c)
                    v = r[idx]
                    row_vals.append(_xl_value(v))
                ws.append(row_vals)
            summary[sheet_name] = len(rows)
            emit(f"导出表 {t} → 页「{sheet_name}」：字段 {len(cols)} 个，{len(rows)} 行")
        wb.save(xlsx)
        db.close()
        return {"xlsx": xlsx, "summary": summary, "total": total}

    def _ok(self, res: Dict[str, Any]) -> None:
        self.btn_run.setEnabled(True)
        self.prog.setValue(100)
        self.log(f"完成：导出到 {res['xlsx']}，共 {len(res['summary'])} 个表")
        QMessageBox.information(self, "完成", "导出完成，可直接打开 xlsx 查看。")

    def _err(self, msg: str) -> None:
        self.btn_run.setEnabled(True)
        self.log("失败：" + msg)
        QMessageBox.critical(self, "失败", msg)


def _xl_value(v: Any) -> Any:
    """把 SQLite 取出的值转成 openpyxl 能安全写入的类型。"""
    if v is None:
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (bytes, bytearray)):
        return v.hex()
    return v


# ----------------------------------------------------------------------------
# 主窗口
# ----------------------------------------------------------------------------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(760, 620)
        tabs = QTabWidget()
        self.create_tab = CreateTab()
        self.import_tab = ImportTab()
        self.export_tab = ExportTab()
        tabs.addTab(self.create_tab, "新建")
        tabs.addTab(self.import_tab, "导入")
        tabs.addTab(self.export_tab, "导出")
        self.setCentralWidget(tabs)
        self._build_menu()

    def _build_menu(self) -> None:
        m = self.menuBar().addMenu("配置")
        act_save = m.addAction("保存配置为 YAML")
        act_load = m.addAction("载入配置 YAML")
        act_about = m.addAction("关于")
        act_save.triggered.connect(self.save_cfg)
        act_load.triggered.connect(self.load_cfg)
        act_about.triggered.connect(self.about)

    def about(self) -> None:
        QMessageBox.information(
            self, "关于",
            f"{APP_NAME}  v{APP_VERSION}\n\n台账 xlsx 与 SQLite 双向同步工具。"
            "\n新建 / 导入 / 导出，三合一。",
        )

    def _collect(self) -> Dict[str, Any]:
        return {
            "create": {
                "xlsx": self.create_tab.ed_xlsx.text().strip(),
                "db": self.create_tab.ed_db.text().strip(),
                "header_row": self.create_tab.sp_header.value(),
                "auto_date": self.create_tab.cb_date.isChecked(),
            },
            "import": {
                "xlsx": self.import_tab.ed_xlsx.text().strip(),
                "db": self.import_tab.ed_db.text().strip(),
                "header_row": self.import_tab.sp_header.value(),
                "auto_date": self.import_tab.cb_date.isChecked(),
            },
            "export": {
                "db": self.export_tab.ed_db.text().strip(),
                "xlsx": self.export_tab.ed_xlsx.text().strip(),
                "with_sys": self.export_tab.cb_sys.isChecked(),
            },
        }

    def save_cfg(self) -> None:
        if yaml is None:
            QMessageBox.warning(self, "提示", "未安装 PyYAML，无法保存")
            return
        p, _ = QFileDialog.getSaveFileName(self, "保存配置", CONFIG_PATH, "YAML (*.yaml *.yml)")
        if not p:
            return
        with open(p, "w", encoding="utf-8") as f:
            yaml.safe_dump(self._collect(), f, allow_unicode=True, sort_keys=False)
        self.statusBar().showMessage(f"已保存 {p}", 4000)

    def load_cfg(self) -> None:
        if yaml is None:
            QMessageBox.warning(self, "提示", "未安装 PyYAML，无法载入")
            return
        p, _ = QFileDialog.getOpenFileName(self, "载入配置", CONFIG_PATH, "YAML (*.yaml *.yml)")
        if not p:
            return
        with open(p, encoding="utf-8") as f:
            cfg = yaml.safe_load(f) or {}
        c = cfg.get("create", {})
        self.create_tab.ed_xlsx.setText(c.get("xlsx", ""))
        self.create_tab.ed_db.setText(c.get("db", ""))
        self.create_tab.sp_header.setValue(int(c.get("header_row", 1)))
        self.create_tab.cb_date.setChecked(bool(c.get("auto_date", True)))
        i = cfg.get("import", {})
        self.import_tab.ed_xlsx.setText(i.get("xlsx", ""))
        self.import_tab.ed_db.setText(i.get("db", ""))
        self.import_tab.sp_header.setValue(int(i.get("header_row", 1)))
        self.import_tab.cb_date.setChecked(bool(c.get("auto_date", True)))
        e = cfg.get("export", {})
        self.export_tab.ed_db.setText(e.get("db", ""))
        self.export_tab.ed_xlsx.setText(e.get("xlsx", ""))
        self.export_tab.cb_sys.setChecked(bool(e.get("with_sys", False)))
        self.statusBar().showMessage(f"已载入 {p}", 4000)


def main() -> int:  # pragma: no cover
    app = QApplication(sys.argv)
    w = MainWindow()
    w.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
