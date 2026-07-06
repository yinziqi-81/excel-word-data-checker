# Excel-Word 数据核查工具

用于对比 Word 表格（备案专业数据源）和 Excel 表格（核查结果），找出所有不一致的地方。

**支持数据量**：5万+条记录

## 功能

✅ 直接读取 Word 表格和 Excel 表格
✅ 支持数据顺序不同的情况
✅ 根据 6 个关键字段进行精准匹配：
   - 年份
   - 学校名称
   - 专业名称
   - 专业代码
   - 学位授予门类
   - 修业年限

✅ 列出所有不一致的地方
✅ 生成详细的彩色对比报告

## 快速开始

### 1. 安装 Python（如果还没有）

下载地址：https://www.python.org/downloads/

**重要**：安装时一定要勾选 "Add Python to PATH"

### 2. 下载这个项目

1. 点击右上角绿色的 "Code" 按钮
2. 选择 "Download ZIP"
3. 解压到你喜欢的位置

### 3. 安装依赖库

1. 打开 Command Prompt（Windows）或 Terminal（Mac）
2. 进入项目文件夹：
   ```
   cd 你的下载路径/excel-word-data-checker
   ```
3. 运行：
   ```
   pip install -r requirements.txt
   ```

### 4. 准备你的数据文件

1. 将 Word 表格保存为 `.docx` 文件（比如 `word_data.docx`）
2. 将 Excel 表格保存为 `.xlsx` 文件（比如 `excel_result.xlsx`）
3. 放在项目文件夹里

### 5. 运行脚本

```bash
python compare_tables.py
```

然后按照提示输入你的文件名：
- Word 文件：`word_data.docx`
- Excel 文件：`excel_result.xlsx`
- 输出报告：`comparison_report.xlsx`

### 6. 查看结果

生成的 `comparison_report.xlsx` 会显示所有不一致的地方，用颜色标记：
- 🔴 **红色** = 数据不一致
- 🟡 **黄色** = Excel 中有但 Word 中没有
- 🟢 **绿色** = Word 中有但 Excel 中没有

## 文件说明

- `compare_tables.py` - 主程序，直接运行这个文件
- `requirements.txt` - Python 依赖库列表
- `README.md` - 使用说明（这个文件）

## 遇到问题？

### 问题 1："找不到 python 命令"
→ 检查 Python 是否正确安装，重新安装时勾选 "Add Python to PATH"

### 问题 2："找不到你的文件"
→ 确保 Word 和 Excel 文件在项目文件夹里

### 问题 3："ModuleNotFoundError"
→ 运行 `pip install -r requirements.txt` 来安装库

### 问题 4："找不到关键字段"
→ 检查你的表格是否有这 6 个列：
   - 年份
   - 学校名称
   - 专业名称
   - 专业代码
   - 学位授予门类
   - 修业年限

## 重要提醒

⚠️ **Word 文件必须是 `.docx` 格式**（不支持 `.doc`）
⚠️ **Excel 必须是 `.xlsx` 或 `.xls` 格式**
⚠️ **表格第一行必须是列标题**
⚠️ **关键字段必须在两个文件中都存在**
⚠️ **支持 5 万+ 条记录**

## 工作原理

1. 读取 Word 表格（备案专业数据源）
2. 读取 Excel 表格（你的核查结果）
3. 用 6 个关键字段组合来唯一标识每一行
4. 逐字段对比，找出不一致的地方
5. 生成详细报告，用颜色标记不同类型的差异

## 许可证

MIT License - 可自由使用和修改
