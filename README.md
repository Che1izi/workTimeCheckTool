# Excel 工数检查工具

读取 Excel 的第二个工作表，定位 `入力者` 所在的标题行，按人员和日期合计 `工数`，并在控制台输出工作日合计不足 8 小时的记录。周六和周日不做不足检查。

同一个人的后续行允许省略姓名，程序会沿用上一个非空的 `入力者`。工具只检查 Excel 中已有的日期，不会把完全没有记录的工作日报告为不足。

## 安装

```powershell
python -m pip install -r requirements.txt
```

## 使用

直接传入 Excel 路径：

```powershell
python work_time_checker.py "C:\path\工数.xlsx"
```

也可以不传路径，程序会提示输入：

```powershell
python work_time_checker.py
```

输出示例：

```text
以下人员在对应日期的工数不足 8 小时：
入力者  日付        合计工数
张智淇  2026/05/08  7.5 小时
```

## 配置

默认读取程序同目录的 `config.json`：

```json
{
  "sheet_index": 2,
  "columns": {
    "name": "入力者",
    "date": "日付",
    "hours": "工数"
  },
  "required_hours": 8
}
```

可通过 `--config` 使用其他配置文件：

```powershell
python work_time_checker.py "C:\path\工数.xlsx" --config "C:\path\config.json"
```
