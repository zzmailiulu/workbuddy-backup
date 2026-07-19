"""
文档格式转换脚本
支持：PDF/DOCX/DOC -> Markdown/TXT 的转换
"""

import os
import sys
from pathlib import Path

def convert_to_markdown(input_path, output_path=None, output_format="txt"):
    """
    将文档转换为Markdown或TXT格式
    
    Args:
        input_path: 输入文件路径
        output_path: 输出文件路径（可选，默认与输入同目录）
        output_format: 输出格式 ("txt" 或 "md")
    
    Returns:
        str: 输出文件路径
    """
    try:
        from markitdown import MarkItDown
    except ImportError:
        print("错误：未安装 markitdown 库")
        print("请运行：pip install markitdown")
        sys.exit(1)
    
    input_path = Path(input_path)
    
    if not input_path.exists():
        print(f"错误：文件不存在 - {input_path}")
        return None
    
    # 确定输出路径
    if output_path is None:
        output_path = input_path.parent / f"{input_path.stem}.{output_format}"
    else:
        output_path = Path(output_path)
    
    # 创建输出目录
    output_path.parent.mkdir(parents=True, exist_ok=True)
    
    # 转换
    try:
        md = MarkItDown()
        result = md.convert(str(input_path))
        markdown_text = result.text_content
        
        # 保存
        with open(output_path, "w", encoding="utf-8") as f:
            f.write(markdown_text)
        
        print(f"✓ 转换成功：{input_path.name} -> {output_path.name}")
        return str(output_path)
    
    except Exception as e:
        print(f"✗ 转换失败：{input_path.name} - {str(e)}")
        return None


def batch_convert(input_folder, output_folder, output_format="txt"):
    """
    批量转换文件夹中的文档
    
    Args:
        input_folder: 输入文件夹
        output_folder: 输出文件夹
        output_format: 输出格式 ("txt" 或 "md")
    
    Returns:
        tuple: (成功数量, 失败数量)
    """
    input_folder = Path(input_folder)
    output_folder = Path(output_folder)
    
    if not input_folder.exists():
        print(f"错误：输入文件夹不存在 - {input_folder}")
        return 0, 0
    
    # 创建输出目录
    output_folder.mkdir(parents=True, exist_ok=True)
    
    # 支持的文件扩展名
    supported_ext = [".pdf", ".docx", ".doc", ".html", ".htm"]
    
    success = 0
    failed = 0
    
    for file_path in input_folder.rglob("*"):
        if file_path.is_file() and file_path.suffix.lower() in supported_ext:
            # 保持相对路径结构
            rel_path = file_path.relative_to(input_folder)
            output_path = output_folder / rel_path.parent / f"{file_path.stem}.{output_format}"
            
            result = convert_to_markdown(str(file_path), str(output_path), output_format)
            
            if result:
                success += 1
            else:
                failed += 1
    
    return success, failed


if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser(description="文档格式转换工具")
    parser.add_argument("--input", "-i", required=True, help="输入文件或文件夹")
    parser.add_argument("--output", "-o", help="输出文件或文件夹")
    parser.add_argument("--format", "-f", default="txt", choices=["txt", "md"], help="输出格式")
    
    args = parser.parse_args()
    
    input_path = Path(args.input)
    
    if input_path.is_file():
        # 单文件转换
        result = convert_to_markdown(str(input_path), args.output, args.format)
        if result:
            print(f"\n转换完成：{result}")
        else:
            sys.exit(1)
    
    elif input_path.is_dir():
        # 批量转换
        output_folder = args.output if args.output else str(input_path) + "_converted"
        success, failed = batch_convert(str(input_path), output_folder, args.format)
        print(f"\n批量转换完成：成功 {success} 个，失败 {failed} 个")
        print(f"输出文件夹：{output_folder}")
    
    else:
        print(f"错误：无效的输入路径 - {input_path}")
        sys.exit(1)
