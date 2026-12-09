# xlsx2db
xlsx文件新建生成导入db数据库
# 使用说明

一个 PySide6 图形界面工具：把多 sheet 的 xlsx 台账同步到 SQLite。

## 安装（只需一次）

    pip install PySide6 openpyxl PyYAML

## 启动

## 模块一：新建
- 选一个 xlsx 文件，文件名做库名（台账.xlsx → 台账.db）
- 每个 sheet 自动建一张表，表头行默认第 1 行（可改）
- 日期列自动识别并统一成 YYYY-MM-DD

## 模块二：导入
- 指定 xlsx 和已有 db
- 自动识别 sheet↔表、字段↔列 对应关系
- 发现新 sheet / 新字段会弹窗询问是否新建
- 任一选「否」即中止；全「是」或无新增才做增量导入（按整行指纹去重）

## 命令行（可配合 Windows 任务计划程序定时）


## 说明
- 表内 __rowid / __digest / __src 为内部字段（主键/去重指纹/来源），勿删
