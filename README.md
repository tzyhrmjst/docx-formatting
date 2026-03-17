# docx-formatting

公文格式调整工具 - 将 DOCX 文档调整为标准公文格式

## 功能

- 页面设置（页边距、页眉页脚）
- 段落行距（固定值）
- 段落首行缩进
- 字体设置（中文 + 数字/英文 分开设置）
- 字符间距
- 页码（可选）
- 自动识别层级标题（一级/二级）
- 自动拆分“整篇挤在一段里”的 DOCX 内容

## 安装

```bash
pip install python-docx
```

## 使用方法

### 单文件处理

```bash
python scripts/format_docx.py --input input.docx --output output.docx
```

### 批量处理

```bash
python scripts/format_docx.py --batch /path/to/folder
```

### 使用模板

```bash
python scripts/format_docx.py --input input.docx --output output.docx --template template.docx
```

### 添加页码

```bash
python scripts/format_docx.py --input input.docx --output output.docx --page-numbers
```

## 格式规范

### 页面设置
- 页边距：上 3.5cm，下 3.3cm，左 2.7cm，右 2.7cm
- 版式：页眉 1.5cm，页脚 2.5cm

### 段落行距（固定值）
- 标题：36 磅
- 正文：29.5 磅

### 段落缩进
- 正文首行缩进：2 字符（约 1cm）

### 字体与层级
- **主标题**：2 号 方正小标宋简体
- **正文-中文**：3 号 方正仿宋简体
- **正文-数字/英文**：3 号 Times New Roman
- **第一层标题**：3 号 方正黑体简体
- **第二层标题**：3 号 方正楷体简体

### 字符间距
- **加宽 0.5 磅**（默认适用于中文；数字不需要）

### 页码（如果超过2页）
- 位置：页脚外侧（右侧）
- 格式：— 1 —（前后各一个破折号加空格）
- 字号：11 磅
- 字体：Times New Roman

## 依赖

- python-docx
- 方正字体（可选，系统未安装时会使用默认字体）

## 许可

MIT
