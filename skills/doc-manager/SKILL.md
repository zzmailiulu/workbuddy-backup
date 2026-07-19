---
name: doc-manager
description: "文档管理和分类助手。支持文档格式转换（docx/pdf/txt/md互转）、自动分类、智能重命名。当用户需要：(1) 将文档从源文件夹分类移动到目标文件夹 (2) 批量转换文档格式 (3) 按主题/日期/类型整理文档 (4) 智能重命名文档以便查找 (5) 定期整理和归档文档时，使用此skill。触发词：整理文档、分类文档、转换格式、文档管理、归档、重命名文档、微信收藏夹、精选材料。"
---

# Doc-Manager - 文档管理与分类助手

这个skill帮助你对文档进行格式转换、自动分类和智能重命名，让文档管理更高效。

## 功能概述

1. **文档格式转换** - 支持 .doc → .docx、PDF/DOCX/DOC → Markdown/TXT
2. **自动分类** - 按主题、内容综合分类（发言、讲话、报告、总结、研讨、文章等）
3. **智能重命名** - 标准化命名：`类别_标题_序号.扩展名`
4. **批量处理** - 支持批量操作，提高效率

## 使用场景

- **场景1**：将微信收藏夹的文档分类存入精选材料文件夹
- **场景2**：定期整理精选材料文件夹，重命名并重新分类
- **场景3**：批量将.doc文档转换为.docx格式
- **场景4**：按主题/内容对文档进行智能分类

## 工作流程

### 场景1：从微信收藏夹分类文档到精选材料文件夹

```
用户："帮我把 D:\Users\Administrator\Desktop\微信收藏夹临时文档 里的文档分类存入 D:\精选材料"
```

执行步骤：
1. 扫描源文件夹中的所有文档
2. 分析每个文档的内容或文件名，确定分类（发言、讲话、报告、总结、研讨、文章等）
3. 转换格式（.doc → .docx）
4. 按分类移动到目标文件夹
5. 重命名文档（使用标准化命名规则：`类别_标题_序号.docx`）
6. 生成处理报告

### 场景2：定期整理精选材料文件夹

```
用户："帮我整理 D:\精选材料 文件夹，重命名并重新分类"
```

执行步骤：
1. 扫描目标文件夹中的所有文档
2. 分析文档内容和当前分类
3. 提出更科学的分类和命名建议
4. 执行重命名和移动操作
5. 生成整理报告

## 分类规则

### 按文档性质分类（第一级）

- **发言** - 发言稿、讲话稿、致辞、演讲
- **报告** - 工作报告、情况汇报、调查报告、分析报告
- **总结** - 工作总结、年终总结、季度总结、回顾
- **研讨** - 研讨会材料、座谈会发言、交流会材料
- **文章** - 文章、论文、评论、新闻稿
- **政务** - 政府文件、政策、通知、公告
- **其他** - 未分类文档

### 按主题内容分类（第二级，可选）

- **政务** - 政府、政策、法规
- **经济** - 经济、财政、税收、金融
- **科技** - 科技、创新、数字化
- **环境** - 环保、生态、绿色

## 命名规则

格式：`类别_标题_序号.扩展名`

示例：
- `报告_关于2026年经济工作的总结_01.docx`
- `发言_关于智慧城市建设的研讨发言_01.docx`
- `总结_全年政务工作回顾_01.docx`

### 命名规则说明

1. **类别** - 文档性质（发言、报告、总结、研讨、文章等）
2. **标题** - 文档核心内容描述（如"关于2026年经济工作的总结"）
3. **序号** - 防止重名（01, 02, 03...）
4. **扩展名** - 统一为.docx

## 脚本使用

### 1. 格式转换（.doc → .docx）

```bash
python scripts/convert_format.py --input <输入文件或文件夹> --output <输出文件夹> --to docx
```

### 2. 文档分类

```bash
python scripts/classify_docs.py --source <源文件夹> --dest <目标文件夹> --method keyword
```

### 3. 智能重命名

```bash
python scripts/rename_docs.py --folder <文件夹> --dry-run  # 预览
python scripts/rename_docs.py --folder <文件夹>  # 执行
```

### 4. 一键整理（转换+分类+重命名）

```bash
# 从微信收藏夹整理到精选材料
python scripts/organize_all.py --source D:\Users\Administrator\Desktop\微信收藏夹临时文档 --dest D:\精选材料 --mode wechat

# 定期整理精选材料文件夹
python scripts/organize_all.py --dest D:\精选材料 --mode organize
```

## 配置说明

配置文件：`config.json`

```json
{
  "source_folder": "D:\\Users\\Administrator\\Desktop\\微信收藏夹临时文档",
  "dest_folder": "D:\\精选材料",
  "classification_method": "keyword",
  "naming_rule": {
    "format": "{category}_{title}_{index}",
    "separator": "_",
    "index_digits": 2
  },
  "convert_doc_to_docx": true,
  "backup_enabled": true
}
```

## 自定义规则

- **分类规则**：编辑 `references/classification_rules.md`
- **命名规则**：编辑 `references/naming_rules.md`
- **配置**：编辑 `config.json`

## 注意事项

1. **备份**：操作前会自动创建备份（可在配置中禁用）
2. **预览**：重命名前会显示预览，确认后才执行
3. **格式统一**：建议将.doc文件统一转换为.docx格式
4. **批量处理**：支持递归处理子文件夹
5. **处理报告**：处理完成后生成详细报告

## 依赖安装

```bash
pip install markitdown
pip install python-docx  # 处理docx
pip install pywin32  # .doc转.docx（需要Word）
# 或者安装LibreOffice（跨平台）
```
