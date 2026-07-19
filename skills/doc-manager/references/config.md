# 配置文件参考

本文档说明doc-manager skill的配置选项。

## 配置文件位置

配置文件可以放在以下位置（按优先级排序）：

1. 命令行参数指定：`--config /path/to/config.json`
2. Skill目录：`C:\Users\Administrator\.workbuddy\skills\doc-manager\config.json`
3. 用户目录：`C:\Users\Administrator\.config\doc-manager\config.json`

## 配置文件格式

```json
{
  "source_folder": "D:\\Users\\Administrator\\Desktop\\微信收藏夹临时文档",
  "dest_folder": "D:\\精选材料",
  "classification_method": "keyword",
  "naming_rule": {
    "format": "{date}_{category}_{description}_{index}",
    "date_format": "%Y-%m-%d",
    "separator": "_",
    "index_digits": 2
  },
  "supported_extensions": [".pdf", ".docx", ".doc", ".txt", ".md"],
  "backup_enabled": true,
  "backup_folder": "D:\\精选材料\\_backup",
  "preview_before_action": true
}
```

## 配置项说明

### 基本路径

- **source_folder**: 源文件夹路径（例如：微信收藏夹）
- **dest_folder**: 目标文件夹路径（例如：精选材料文件夹）

### 分类设置

- **classification_method**: 分类方法
  - `"keyword"`: 按关键词分类
  - `"date"`: 按日期分类
  - `"type"`: 按文件类型分类

### 命名规则

- **naming_rule.format**: 命名格式字符串
  - 可用变量：`{date}`, `{category}`, `{description}`, `{index}`, `{original}`
  - 示例：`"{date}_{category}_{description}_{index}"`

- **naming_rule.date_format**: 日期格式
  - `"%Y-%m-%d"`: 2026-05-11
  - `"%Y%m%d"`: 20260511
  - `"%Y年%m月%d日"`: 2026年05月11日

- **naming_rule.separator**: 分隔符
  - `"_"`: 下划线
  - `"-"`: 横线
  - `" "`: 空格

- **naming_rule.index_digits**: 序号位数
  - `1`: 1, 2, 3...
  - `2`: 01, 02, 03...
  - `3`: 001, 002, 003...

### 文件设置

- **supported_extensions**: 支持处理的文件扩展名列表
  - 默认：`[".pdf", ".docx", ".doc", ".txt", ".md"]`

### 安全设置

- **backup_enabled**: 是否启用备份
  - `true`: 在操作前创建备份
  - `false`: 不备份（危险）

- **backup_folder**: 备份文件夹路径

- **preview_before_action**: 操作前是否预览
  - `true`: 显示将要执行的操作，等待确认
  - `false`: 直接执行（危险）

## 使用示例

### 示例1：基本配置

```json
{
  "source_folder": "D:\\微信收藏夹",
  "dest_folder": "D:\\精选材料",
  "classification_method": "keyword"
}
```

### 示例2：自定义命名格式

```json
{
  "naming_rule": {
    "format": "{date}【{category}】{description}",
    "date_format": "%Y-%m-%d",
    "separator": "【】"
  }
}
```

结果文件名：`2026-05-11【政务】工作报告_01.docx`

### 示例3：按日期分类

```json
{
  "classification_method": "date",
  "naming_rule": {
    "format": "{date}_{description}_{index}"
  }
}
```

文件将被分类到：`D:\精选材料\2026-05\`

## 加载配置文件

在脚本中使用配置文件：

```bash
python scripts/organize_all.py --source ... --dest ... --config config.json
```

或在Python代码中：

```python
import json

with open('config.json', 'r', encoding='utf-8') as f:
    config = json.load(f)

source_folder = config.get('source_folder')
dest_folder = config.get('dest_folder')
```
