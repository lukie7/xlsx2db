# -*- coding: utf-8 -*-
"""
xlsx2sqlite_gui —— 台账 xlsx 与 SQLite 双向同步工具 (PySide6)

功能模块
  1) 新建：选一个 xlsx -> 以文件名命名 .db -> 每个 sheet 建一张表
            -> 每页第一行作字段，其后全部为数据 -> 一次建成
  2) 导入：指定 xlsx 与 .db -> 比对 sheet<->table 与字段
            -> 有新 sheet 询问是否建表 / 有 sheet 新字段询问是否加列
            -> 两者任一选“否”即中止；全部“是”或无新增则继续
            -> 逐页按整行指纹做增量导入（已存在自动跳过）

配置可保存为 YAML，下次一键载入。

依赖：pip install PySide6 openpyxl PyYAML
运行：python xlsx2sqlite_gui.py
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

from openpyxl import load_workbook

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

APP_TITLE = "台账同步 · xlsx → SQLite"
CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.yaml")

DATE_HINTS = ("日期", "时间", "date", "time", "dt", "日")
NULLS = {"", "none", "null", "nan", "nat", "n/a", "na", "-", "—", "/", "无"}


# ----------------------------------------------------------------------------
# 工具函数
# ----------------------------------------------------------------------------
def safe_ident(name: str, fallback: str = "col") -> str:
    """把 sheet / 表头文本变成合法的 sqlite 标识符。"""
    s = str(name or "").strip()
    s = re.sub(r"[^\w\u4e00-\u9fa5]+", "_", s).strip("_")
    if not s:
        s = fallback
    if s[0].isdigit():
        s = "_" + s
    return s.lower()


def uniq(seq: List[str]) -> List[str]:
    seen, out = set(), []
    for x in seq:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out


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
    """读取一个 sheet：header_row 为 0 基表头行号，其后全部为数据。"""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if header_row >= len(rows):
        return [], []
    header_raw = rows[header_row]
    cols: List[str] = []
    for i, h in enumerate(header_raw):
        base = safe_ident(h, fallback=f"col{i + 1}")
        cols.append(base if base != "col" else f"col{i + 1}")
    cols = uniq(cols)
    data = [list(r) for r in rows[header_row + 1:]]
    # 丢弃全空行
    data = [r for r in data if any(clean_val(x) is not None for x in r)]
    return cols, data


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

    def create_table(self, table: str, cols: List[str], date_cols: List[str]) -> None:
        defs = ['"__rowid" INTEGER PRIMARY KEY AUTOINCREMENT',
                '"__digest" TEXT', '"__src" TEXT']
        for c in cols:
            decl = "TEXT" if c in date_cols else ""
            defs.append(f'"{c}" {decl}'.strip())
        self.conn.execute(f'DROP TABLE IF EXISTS "{table}"')
        self.conn.execute(f'CREATE TABLE "{table}" (' + ", ".join(defs) + ")")
        for c in ("__digest", "__src"):
            self.conn.execute(f'CREATE INDEX IF NOT EXISTS "idx_{table}_{c.strip("_")}" '
                              f'ON "{table}"("{c}")')
        self.conn.commit()

    def add_column(self, table: str, col: str, is_date: bool) -> None:
        decl = "TEXT" if is_date else ""
        self.conn.execute(f'ALTER TABLE "{table}" ADD COLUMN "{col}" {decl}'.strip())
        self.conn.commit()

    def digests(self, table: str) -> set:
        cur = self.conn.execute(f'SELECT "__digest" FROM "{table}"')
        return {r[0] for r in cur.fetchall()}

    def insert(self, table: str, cols: List[str], date_cols: List[str],
               rows: List[List[Any]], src: Optional[str]) -> int:
        if not rows:
            return 0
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
    for sh in sheets:
        cols, data = read_sheet(xlsx, sh, header_row)
        table = safe_ident(sh, fallback="sheet")
        dcols = [c for c in cols if auto_date and any(h in c.lower() for h in DATE_HINTS)]
        if table not in existing:
            plan_new_tables.append(table)
            plan_new_cols[table] = cols
            plan_date_cols[table] = dcols
        else:
            have = db.columns(table)
            newc = [c for c in cols if c not in have and not c.startswith("__")]
            if newc:
                plan_new_cols[table] = newc
                plan_date_cols[table] = [c for c in newc if c in dcols]
            else:
                plan_new_cols[table] = []
                plan_date_cols[table] = []
    return {
        "sheets": sheets,
        "existing_tables": existing,
        "new_tables": plan_new_tables,
        "new_cols": plan_new_cols,
        "date_cols": plan_date_cols,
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
        total = max(len(sheets), 1)
        for i, sh in enumerate(sheets, 1):
            table = safe_ident(sh, fallback="sheet")
            cols, data = read_sheet(xlsx, sh, header_row)
            if not cols:
                emit(f"跳过空页：{sh}")
                continue
            dcols = [c for c in cols if auto_date and any(h in c.lower() for h in DATE_HINTS)]
            db.create_table(table, cols, dcols)
            n = db.insert(table, cols, dcols, data, os.path.basename(xlsx))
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
        total_ins = 0
        for sh in plan["sheets"]:
            table = safe_ident(sh, fallback="sheet")
            cols, data = read_sheet(xlsx, sh, header_row)
            if not cols:
                continue
            dcols = [c for c in cols if auto_date and any(h in c.lower() for h in DATE_HINTS)]
            if table not in existing:
                db.create_table(table, cols, dcols)
                existing.add(table)
                emit(f"新建表 {table}")
            else:
                have = db.columns(table)
                for c in cols:
                    if c not in have and not c.startswith("__"):
                        db.add_column(table, c, c in dcols)
                        emit(f"表 {table} 新增字段 {c}")
            # 只插增量：以库里已有指纹过滤
            known = db.digests(table)
            fresh = [r for r in data if row_digest(list(r)) not in known]
            n = db.insert(table, cols, dcols, fresh, os.path.basename(xlsx))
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
        tabs.addTab(self.create_tab, "新建")
        tabs.addTab(self.import_tab, "导入")
        self.setCentralWidget(tabs)
        self._build_menu()

    def _build_menu(self) -> None:
        m = self.menuBar().addMenu("配置")
        act_save = m.addAction("保存配置为 YAML")
        act_load = m.addAction("载入配置 YAML")
        act_save.triggered.connect(self.save_cfg)
        act_load.triggered.connect(self.load_cfg)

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
        self.import_tab.cb_date.setChecked(bool(i.get("auto_date", True)))
        self.statusBar().showMessage(f"已载入 {p}", 4000)


def main() -> int:  # pragma: no cover
    app = QApplication(sys.argv)
    w = MainWindow()
    w.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
