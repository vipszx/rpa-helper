# rpa-helper

Python helper library for RPA, Excel, image and automation tasks.

## 安装

```bash
pip install .
```

如需使用 Windows 桌面上传功能（`upload_directory`），额外安装可选依赖：

```bash
pip install ".[desktop]"
```

## 功能

### Excel 操作

`ExcelSheet` 以表头名称作为列名，把工作表当作“表”来读写，支持多 sheet 切换。

```python
from rpa_helper import ExcelSheet

sheet = ExcelSheet("data.xlsx")          # 文件不存在时自动创建

# 写入数据
sheet.append({"name": "张三", "age": 25})
sheet.append({"name": "李四", "age": 30})

# 读取（按列名访问）
for row in sheet.rows():
    print(row["name"], row.get("age"))
    print(row.to_dict())

sheet.save()
sheet.close()
```

主要方法：

| 方法 | 说明 |
| --- | --- |
| `switch_sheet` / `add_sheet` / `rename_sheet` / `delete_sheet` | sheet 管理 |
| `get_columns` / `add_column` / `ensure_columns` / `require_columns` | 列管理 |

`ensure_columns` 与 `require_columns` 同时支持可变参数和容器传参：

```python
sheet.ensure_columns("name", "age")      # 可变参数
sheet.ensure_columns(["name", "age"])    # 直接传 list / tuple / set
sheet.require_columns(["name", "age"])   # 返回缺失的列名列表
```
| `append(data)` | 按列名追加一行 |
| `rows()` / `iter_rows()` | 遍历数据行 |
| `get_value` / `set_value` | 读写单元格 |
| `clear_sheet` / `save` / `close` | 清理与持久化 |

### 工具函数

```python
from rpa_helper import is_writable, cookie_list_to_str

is_writable("data.xlsx")            # 文件是否可写
cookie_list_to_str([{"name": "a", "value": "1"}])   # => "a=1"
```

### 桌面上传（Windows，可选）

```python
from rpa_helper import upload_directory

upload_directory(r"C:\path\to\folder")
```

该功能依赖 `pywinauto` 与 `pyperclip`，通过模拟 Windows 文件选择对话框完成整目录上传。
模块为惰性导入，未安装可选依赖时只有在**显式访问** `upload_directory` 才会报错，不影响其他功能。
它不在 `__all__` 中，因此 `from rpa_helper import *` 不会加载它，需按上面的方式显式导入。
