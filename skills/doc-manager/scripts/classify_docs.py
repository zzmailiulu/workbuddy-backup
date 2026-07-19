"""
文档自动分类脚本
根据文件名、内容或日期自动分类文档
"""

import os
import re
from pathlib import Path
import shutil

# 默认分类规则
DEFAULT_RULES = {
    "政务": ["政府", "政策", "报告", "通知", "公告", "意见", "办法", "规定"],
    "经济": ["经济", "财政", "税收", "金融", "产业", "企业", "市场", "统计"],
    "科技": ["科技", "技术", "创新", "研发", "人工智能", "数字化", "信息"],
    "环境": ["环境", "环保", "生态", "绿色", "污染", "减排", "可持续"],
    "教育": ["教育", "学校", "培训", "学习", "教学", "课程"],
    "医疗": ["医疗", "卫生", "健康", "医院", "医生", "药品"],
}


def load_classification_rules(rules_file=None):
    """
    加载分类规则
    
    Args:
        rules_file: 规则文件路径（可选）
    
    Returns:
        dict: 分类规则字典
    """
    if rules_file and Path(rules_file).exists():
        # TODO: 从文件加载规则
        pass
    
    return DEFAULT_RULES


def classify_by_keywords(text, rules):
    """
    根据关键词分类
    
    Args:
        text: 文本内容
        rules: 分类规则
    
    Returns:
        str: 分类名称，如果没有匹配则返回"其他"
    """
    text_lower = text.lower()
    
    for category, keywords in rules.items():
        for keyword in keywords:
            if keyword.lower() in text_lower:
                return category
    
    return "其他"


def classify_by_date(file_path):
    """
    根据日期分类（使用文件修改日期）
    
    Args:
        file_path: 文件路径
    
    Returns:
        str: 格式为 "YYYY-MM" 的日期文件夹名
    """
    import datetime
    
    mtime = Path(file_path).stat().st_mtime
    date = datetime.datetime.fromtimestamp(mtime)
    return date.strftime("%Y-%m")


def classify_by_type(file_path):
    """
    根据文件类型分类
    
    Args:
        file_path: 文件路径
    
    Returns:
        str: 文件类型分类
    """
    ext = Path(file_path).suffix.lower()
    
    type_map = {
        ".docx": "Word文档",
        ".doc": "Word文档",
        ".pdf": "PDF文档",
        ".txt": "文本文档",
        ".md": "Markdown文档",
        ".jpg": "图片",
        ".png": "图片",
        ".xlsx": "Excel文档",
        ".pptx": "PPT文档",
    }
    
    return type_map.get(ext, "其他类型")


def classify_document(file_path, rules, method="keyword"):
    """
    分类单个文档
    
    Args:
        file_path: 文件路径
        rules: 分类规则
        method: 分类方法 ("keyword", "date", "type")
    
    Returns:
        str: 分类结果
    """
    if method == "date":
        return classify_by_date(file_path)
    elif method == "type":
        return classify_by_type(file_path)
    else:  # keyword
        # 尝试读取文件内容
        try:
            with open(file_path, "r", encoding="utf-8") as f:
                text = f.read(10000)  # 只读前10000字符
        except:
            # 如果无法读取，使用文件名
            text = Path(file_path).name
        
        return classify_by_keywords(text, rules)


def move_to_category(file_path, dest_folder, category, rename=True, naming_rule=None):
    """
    将文件移动到分类文件夹
    
    Args:
        file_path: 源文件路径
        dest_folder: 目标文件夹
        category: 分类名称
        rename: 是否重命名
        naming_rule: 命名规则（可选）
    
    Returns:
        str: 新文件路径
    """
    dest_path = Path(dest_folder) / category
    dest_path.mkdir(parents=True, exist_ok=True)
    
    source = Path(file_path)
    
    if rename and naming_rule:
        # TODO: 应用命名规则
        new_name = source.name
    else:
        new_name = source.name
    
    target = dest_path / new_name
    
    # 如果目标已存在，添加序号
    counter = 1
    while target.exists():
        target = dest_path / f"{source.stem}_{counter}{source.suffix}"
        counter += 1
    
    shutil.move(str(source), str(target))
    print(f"✓ 已移动：{source.name} -> {category}/{new_name}")
    
    return str(target)


def batch_classify(source_folder, dest_folder, method="keyword", copy=False):
    """
    批量分类文件夹中的文档
    
    Args:
        source_folder: 源文件夹
        dest_folder: 目标文件夹
        method: 分类方法
        copy: 是否复制而非移动
    
    Returns:
        tuple: (成功数量, 失败数量)
    """
    source_folder = Path(source_folder)
    dest_folder = Path(dest_folder)
    
    if not source_folder.exists():
        print(f"错误：源文件夹不存在 - {source_folder}")
        return 0, 0
    
    # 创建目标目录
    dest_folder.mkdir(parents=True, exist_ok=True)
    
    # 加载分类规则
    rules = load_classification_rules()
    
    success = 0
    failed = 0
    
    # 支持的文件扩展名
    supported_ext = [".pdf", ".docx", ".doc", ".txt", ".md", ".html", ".htm"]
    
    for file_path in source_folder.rglob("*"):
        if file_path.is_file() and file_path.suffix.lower() in supported_ext:
            try:
                # 分类
                category = classify_document(str(file_path), rules, method)
                
                # 移动或复制
                if copy:
                    import shutil
                    dest_path = Path(dest_folder) / category / file_path.name
                    dest_path.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(str(file_path), str(dest_path))
                else:
                    move_to_category(str(file_path), str(dest_folder), category)
                
                success += 1
            
            except Exception as e:
                print(f"✗ 处理失败：{file_path.name} - {str(e)}")
                failed += 1
    
    return success, failed


if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser(description="文档自动分类工具")
    parser.add_argument("--source", "-s", required=True, help="源文件夹")
    parser.add_argument("--dest", "-d", required=True, help="目标文件夹")
    parser.add_argument("--method", "-m", default="keyword", 
                        choices=["keyword", "date", "type"], 
                        help="分类方法")
    parser.add_argument("--copy", "-c", action="store_true", help="复制而非移动")
    
    args = parser.parse_args()
    
    success, failed = batch_classify(args.source, args.dest, args.method, args.copy)
    print(f"\n分类完成：成功 {success} 个，失败 {failed} 个")
    print(f"目标文件夹：{args.dest}")
