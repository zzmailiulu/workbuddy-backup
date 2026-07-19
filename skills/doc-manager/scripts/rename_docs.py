"""
智能重命名脚本
根据规则对文档进行标准化重命名
"""

import re
import os
from pathlib import Path
from datetime import datetime

# 默认命名规则
DEFAULT_NAMING_RULE = {
    "format": "{date}_{category}_{description}_{index}",
    "date_format": "%Y-%m-%d",
    "separator": "_",
    "index_digits": 2,
}


def extract_date(file_path):
    """
    从文件或文件名中提取日期
    
    Args:
        file_path: 文件路径
    
    Returns:
        str: 日期字符串，如果无法提取则返回文件修改日期
    """
    file_name = Path(file_path).stem
    
    # 尝试从文件名中提取日期
    date_patterns = [
        r'(\d{4})[年\-_](\d{1,2})[月\-_](\d{1,2})',  # 2026年05月11日 或 2026-05-11
        r'(\d{4})(\d{2})(\d{2})',  # 20260511
    ]
    
    for pattern in date_patterns:
        match = re.search(pattern, file_name)
        if match:
            year, month, day = match.groups()
            try:
                date = datetime(int(year), int(month), int(day))
                return date.strftime("%Y-%m-%d")
            except:
                pass
    
    # 如果文件名中没有日期，使用文件修改日期
    mtime = Path(file_path).stat().st_mtime
    date = datetime.fromtimestamp(mtime)
    return date.strftime("%Y-%m-%d")


def extract_category(file_path, rules=None):
    """
    从文件名或内容中提取分类
    
    Args:
        file_path: 文件路径
        rules: 分类规则
    
    Returns:
        str: 分类名称
    """
    if rules is None:
        rules = {
            "政务": ["政府", "政策", "报告"],
            "经济": ["经济", "财政", "税收"],
            "科技": ["科技", "技术", "创新"],
        }
    
    # 从文件名中查找关键词
    file_name = Path(file_path).stem
    
    for category, keywords in rules.items():
        for keyword in keywords:
            if keyword in file_name:
                return category
    
    return "未分类"


def extract_description(file_path):
    """
    从文件名中提取描述部分
    
    Args:
        file_path: 文件路径
    
    Returns:
        str: 描述
    """
    file_name = Path(file_path).stem
    
    # 移除日期
    desc = re.sub(r'\d{4}[年\-_]\d{1,2}[月\-_]\d{1,2}', '', file_name)
    desc = re.sub(r'\d{8}', '', desc)
    
    # 移除特殊字符
    desc = re.sub(r'[_\-]+', '_', desc)
    desc = desc.strip('_')
    
    # 如果描述为空，使用文件名
    if not desc:
        desc = file_name[:20]  # 取前20个字符
    
    return desc


def generate_new_name(file_path, rule=None, index=1):
    """
    生成新的文件名
    
    Args:
        file_path: 文件路径
        rule: 命名规则
        index: 序号
    
    Returns:
        str: 新的文件名（含扩展名）
    """
    if rule is None:
        rule = DEFAULT_NAMING_RULE
    
    # 提取各部分
    date = extract_date(file_path)
    category = extract_category(file_path)
    description = extract_description(file_path)
    index_str = str(index).zfill(rule["index_digits"])
    
    # 应用格式
    new_name = rule["format"].format(
        date=date,
        category=category,
        description=description,
        index=index_str
    )
    
    # 添加原扩展名
    ext = Path(file_path).suffix
    new_name += ext
    
    return new_name


def rename_document(file_path, rule=None, dry_run=False):
    """
    重命名单个文档
    
    Args:
        file_path: 文件路径
        rule: 命名规则
        dry_run: 是否仅预览（不实际重命名）
    
    Returns:
        str: 新文件路径，如果失败则返回None
    """
    file_path = Path(file_path)
    
    if not file_path.exists():
        print(f"✗ 文件不存在：{file_path}")
        return None
    
    new_name = generate_new_name(str(file_path), rule)
    new_path = file_path.parent / new_name
    
    # 如果新文件名已存在，添加序号
    counter = 1
    while new_path.exists() and new_path != file_path:
        stem = Path(new_name).stem
        ext = Path(new_name).suffix
        new_path = file_path.parent / f"{stem}_{counter}{ext}"
        counter += 1
    
    # 如果新旧文件名相同，跳过
    if new_path == file_path:
        print(f"- 跳过（无需重命名）：{file_path.name}")
        return str(file_path)
    
    if dry_run:
        print(f"预览：{file_path.name} -> {new_path.name}")
        return str(new_path)
    else:
        try:
            file_path.rename(new_path)
            print(f"✓ 重命名：{file_path.name} -> {new_path.name}")
            return str(new_path)
        except Exception as e:
            print(f"✗ 重命名失败：{file_path.name} - {str(e)}")
            return None


def batch_rename(folder, rule=None, dry_run=False):
    """
    批量重命名文件夹中的文档
    
    Args:
        folder: 文件夹路径
        rule: 命名规则
        dry_run: 是否仅预览
    
    Returns:
        tuple: (成功数量, 失败数量)
    """
    folder = Path(folder)
    
    if not folder.exists():
        print(f"错误：文件夹不存在 - {folder}")
        return 0, 0
    
    success = 0
    failed = 0
    
    # 支持的文件扩展名
    supported_ext = [".pdf", ".docx", ".doc", ".txt", ".md"]
    
    files = [f for f in folder.rglob("*") if f.is_file() and f.suffix.lower() in supported_ext]
    
    print(f"\n{'预览模式' if dry_run else '重命名模式'}：{folder}")
    print(f"找到 {len(files)} 个文档\n")
    
    for index, file_path in enumerate(files, 1):
        result = rename_document(str(file_path), rule, dry_run)
        
        if result:
            success += 1
        else:
            failed += 1
    
    return success, failed


if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser(description="智能重命名工具")
    parser.add_argument("--folder", "-f", required=True, help="目标文件夹")
    parser.add_argument("--dry-run", "-d", action="store_true", help="仅预览，不实际重命名")
    parser.add_argument("--rule", "-r", help="命名规则文件（可选）")
    
    args = parser.parse_args()
    
    success, failed = batch_rename(args.folder, None, args.dry_run)
    
    print(f"\n{'预览' if args.dry_run else '重命名'}完成：成功 {success} 个，失败 {failed} 个")
    
    if args.dry_run:
        print("\n提示：使用 --dry-run 参数仅预览，去掉该参数执行实际重命名")
