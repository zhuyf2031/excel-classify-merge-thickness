# Excel 分类合并 + 厚度计算工具 v1.0

根据内容列数值所属固定区间，自动合并目标列单元格（填入平均值），并基于深度列计算每组厚度。

## 功能

1. 分类合并 — 根据"内容列"数值区间，合并"目标列"中连续同区间行，填入平均值
2. 厚度计算 — 根据合并结果和"深度列"，计算每组地层的厚度

## 四个固定区间

| 区间 | 范围 |
|------|------|
| A | < 0.01 |
| B | 0.01 ~ 0.029 |
| C | 0.03 ~ 0.049 |
| D | >= 0.05 |

## 使用方法

### 方式一：exe 直接运行（无需安装 Python）

将 excel_tool.exe 拷贝到目标电脑，双击运行，按提示操作。

### 方式二：Python 脚本

```
python excel_tool.py
```

交互式或命令行模式：

```
python excel_tool.py "数据.xlsx" E F C G "Sheet1" 5-1008
```

## 依赖

- Python 3.8+
- pip install openpyxl

## 打包为 exe

```
pip install pyinstaller
pyinstaller --onefile --clean --name excel_tool excel_tool.py
```
