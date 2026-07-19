# 文档命名规则参考

本文档定义文档智能重命名的规则。

## 默认命名格式

格式：`{category}_{title}_{index}.{ext}`

示例：`报告_关于2026年经济工作的总结_01.docx`

### 各部分说明

1. **category（类别）** - 文档类别
   - 发言、讲话、报告、总结、研讨、文章、政务、经济、科技、环境等
   - 根据分类规则自动确定

2. **title（标题）** - 文档标题或描述
   - 从文件名或内容中提取
   - 例如："关于2026年经济工作的情况汇报"
   - 最多保留30个字符

3. **index（序号）** - 序号，用于区分同名文件
   - 格式：01, 02, 03...
   - 位数：2位（可配置）

4. **ext（扩展名）** - 保留原文件扩展名（建议统一为.docx）

## 用户指定格式

根据用户需求，命名规则为：
- **类别**：发言、讲话、报告、总结、研讨、文章等
- **标题**：关于XX内容（具体描述）

示例：
- `发言_关于智慧城市建设的研讨发言_01.docx`
- `报告_关于2026年第一季度经济运行情况的分析_01.docx`
- `总结_关于全年政务工作的回顾_01.docx`

## 自定义命名规则

可以在配置文件中自定义命名规则。

### 规则格式

```python
NAMING_RULE = {
    "format": "{category}_{title}_{index}",
    "date_format": "%Y-%m-%d",
    "separator": "_",
    "index_digits": 2,
}
```

### 可用变量

- `{category}` - 类别（发言、报告、总结等）
- `{title}` - 标题（关于XX内容）
- `{date}` - 日期（可选）
- `{index}` - 序号
- `{original}` - 原始文件名（不含扩展名）
- `{ext}` - 扩展名（不含点号）

### 自定义示例

**示例1：带日期**
```python
NAMING_RULE = {
    "format": "{date}_{category}_{title}",
}
```
结果：`2026-05-11_报告_关于经济工作的分析.docx`

**示例2：中文分隔符**
```python
NAMING_RULE = {
    "format": "{category}：{title}",
}
```
结果：`报告：关于2026年经济工作的分析_01.docx`

## 标题提取规则

1. 从文件名中提取有意义的部分
2. 移除日期、特殊字符等
3. 如果标题过长，截断到30个字符
4. 如果无法提取标题，使用"未命名文档"

## 序号规则

- 当目标文件夹中已存在同名文件时，自动添加序号
- 序号位数默认为2位（01, 02, ...）
- 可以配置为1位（1, 2, ...）或3位（001, 002, ...）

## 使用示例

### 预览模式（不实际重命名）

```bash
python scripts/rename_docs.py --folder D:\精选材料 --dry-run
```

### 执行重命名

```bash
python scripts/rename_docs.py --folder D:\精选材料
```

### 一键整理（转换+分类+重命名）

```bash
python scripts/organize_all.py --source D:\Users\Administrator\Desktop\微信收藏夹临时文档 --dest D:\精选材料 --mode wechat
```

## 注意事项

1. **备份**：重命名前建议备份文件
2. **预览**：使用 `--dry-run` 参数预览效果
3. **特殊字符**：自动移除或替换文件名中的特殊字符（如 `/`、`\`、`:`、`*`、`?`、`"`、`<`、`>`、`|`）
4. **长度限制**：文件名长度不超过255个字符
5. **格式统一**：建议将.doc文件统一转换为.docx格式

## .doc转.docx

本skill支持将旧版.doc格式转换为.docx格式：

### 方法1：使用Microsoft Word（需要安装Word）

```python
import win32com.client

word = win32com.client.Dispatch("Word.Application")
doc = word.Documents.Open(r"D:\test\input.doc")
doc.SaveAs(r"D:\test\output.docx", FileFormat=16)  # 16 = wdFormatXMLDocument
doc.Close()
word.Quit()
```

### 方法2：使用LibreOffice（跨平台）

```bash
libreoffice --headless --convert-to docx input.doc
```

### 方法3：使用markitdown（转换为文本，再生成docx）

```python
from markitdown import MarkItDown
from docx import Document

md = MarkItDown()
result = md.convert("input.doc")
text = result.text_content

doc = Document()
doc.add_paragraph(text)
doc.save("output.docx")
```

## 扩展建议

- 可以添加更多变量（如：文件大小、作者、创建日期等）
- 可以配置标题的最大长度
- 可以添加正则表达式规则来提取特定格式的标题
