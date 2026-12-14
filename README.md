# xlsx2db

> 台账 xlsx ⇄ SQLite 双向同步工具（PySide6 桌面端） · v1.0.0

把 Excel 台账搬进 SQLite、再原样导回 Excel，中文表头不丢、手机号前导零不丢、`order`/`group` 这类保留字不炸。纯 Python + PySide6，双击即用，不用装数据库。

## 功能

- **新建**：选一个 xlsx → 以文件名命名 `.db` → 每个 sheet 建一张表 → 第一行作字段，其后为数据，一次建成
- **导入**：指定 xlsx 与 `.db` → 比对 sheet↔table 与字段 → 新 sheet 询问建表、新字段询问加列 → 逐页按整行指纹增量导入（已存在自动跳过）
- **导出**：指定 `.db` 与输出 xlsx → 每张表导出为一个 sheet → 系统字段（`__rowid`/`__digest`/`__src`）默认不导出，中文表头自动还原
- **列类型智能判定**：导入前整列全量扫描
  - 全为 `0/1`、`是/否`、`true/false`（含空值）→ 布尔，落库 `INTEGER 0/1`
  - 出现字母或中文 → `TEXT`
  - 出现 `0` 开头的数字串（不论位数）→ `TEXT`，保前导零
  - 全为纯数字且任一 ≥ 11 位 → `TEXT`（手机号 / 身份证 / 保单号）
  - 全为纯数字且都 < 11 位 → `INTEGER`
  - 其余（小数 / 负号 / 金额 / 超大数）→ 数值推断，含溢出保护
  - `FORCE_TYPES` 可按列名强制覆盖判定结果
- **数据清洗增强（v1.0.0）**
  - 中文表头保留为合法列名，SQL 保留字自动补下划线、重名追加 `_2/_3`
  - 表名 / 列名统一双引号兜底转义，防关键字冲突
  - `__xlsx2db_meta` 映射表记录「原表头 → 合法列名 → 类型」，导出时还原中文表头
  - 空行 / 空列跳过开关（整列皆空不建字段）
  - sheet 名合法化，预览与落库表名一致
- **交互**：三个模块路径框与整个面板支持拖拽文件自动填路径；差异预览区自动换行；导入页带文本进度条 `[****-------]`

## 安装

```bash
pip install PySide6 openpyxl PyYAML
```

## 运行

```bash
python xlsx2db_gui1.0.0.py
```

如需命令行 / 无头环境，可按 `GUI` 相关入口自行裁剪；桌面端双击脚本即可启动。

## 配置

支持把当前设置保存为 YAML，下次一键载入。v1.0.0 起配置文件新增 `clean:` 段与 `version` 字段，旧配置载入时自动补默认值：

```yaml
version: "1.0.0"
clean:
  skip_empty_rows: true
  skip_empty_cols: true
  quote_ident: true
  sanitize_sheetname: true
  restore_header_on_export: true
```

## 目录

| 文件 | 说明 |
|---|---|
| `xlsx2db_gui1.0.0.py` | 主程序（GUI + 导入导出 + 类型判定 + 清洗增强） |
| `LICENSE` | MIT 许可证 |

## 关于 AI 使用

本项目部分代码由 AI 辅助生成，**已人工审查与端到端测试**（新建 → 二次增量导入 → 导出全链路验证）。使用、分发与二次开发由作者负责，详见下方许可证。

## 许可证

[MIT](./LICENSE) © 2026 lukie7

## 上传 GitHub 前

`.gitignore` 建议排除，避免把真实业务数据与密钥一起提交：

```
config.yaml
*.db
*.sqlite
*.sqlite3
*.xlsx
.env
__pycache__/
```
