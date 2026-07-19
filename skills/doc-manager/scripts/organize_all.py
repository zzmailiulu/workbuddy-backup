"""
一键整理脚本 - 整合转换、分类、重命名功能
支持 .doc -> .docx 转换
"""

import os
import sys
from pathlib import Path

# 导入其他脚本的函数
sys.path.insert(0, str(Path(__file__).parent))

from convert_format import batch_convert
from classify_docs import batch_classify
from rename_docs import batch_rename


def doc_to_docx(doc_path):
    """
    将 .doc 文件转换为 .docx 格式
    
    Args:
        doc_path: .doc 文件路径
    
    Returns:
        str: 转换后的 .docx 文件路径，失败返回 None
    """
    doc_path = Path(doc_path)
    
    try:
        import win32com.client
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        
        # 打开 .doc 文件
        doc = word.Documents.Open(str(doc_path.absolute()))
        
        # 保存为 .docx
        docx_path = doc_path.with_suffix('.docx')
        doc.SaveAs(str(docx_path.absolute()), FileFormat=16)  # 16 = wdFormatXMLDocument
        
        # 关闭并退出
        doc.Close()
        word.Quit()
        
        print(f"✓ 转换：{doc_path.name} -> {docx_path.name}")
        return str(docx_path)
    
    except ImportError:
        print("✗ pywin32 未安装，无法转换 .doc 文件")
        print("  请安装：pip install pywin32")
        print("  或安装 LibreOffice 并使用命令行转换")
        return None
    
    except Exception as e:
        print(f"✗ 转换失败：{doc_path.name} - {str(e)}")
        return None


def batch_doc_to_docx(folder):
    """
    批量将文件夹中的 .doc 文件转换为 .docx
    
    Args:
        folder: 文件夹路径
    
    Returns:
        tuple: (成功数量, 失败数量)
    """
    folder = Path(folder)
    
    if not folder.exists():
        print(f"错误：文件夹不存在 - {folder}")
        return 0, 0
    
    success = 0
    failed = 0
    
    for doc_path in folder.rglob("*.doc"):
        # 跳过已经是 .docx 的文件
        docx_path = doc_path.with_suffix('.docx')
        if docx_path.exists():
            print(f"- 跳过（已存在）：{docx_path.name}")
            continue
        
        result = doc_to_docx(str(doc_path))
        if result:
            success += 1
        else:
            failed += 1
    
    return success, failed


def organize_documents(source_folder, dest_folder, 
                       convert_doc=True, 
                       convert_format=True,
                       classify=True, 
                       rename=True,
                       classification_method="keyword"):
    """
    一键整理文档：.doc转.docx -> 格式转换 -> 分类 -> 重命名
    
    Args:
        source_folder: 源文件夹
        dest_folder: 目标文件夹
        convert_doc: 是否将 .doc 转换为 .docx
        convert_format: 是否转换格式（转txt）
        classify: 是否分类
        rename: 是否重命名
        classification_method: 分类方法
    
    Returns:
        dict: 统计信息
    """
    stats = {
        "doc_to_docx_success": 0,
        "doc_to_docx_failed": 0,
        "convert_success": 0,
        "convert_failed": 0,
        "classify_success": 0,
        "classify_failed": 0,
        "rename_success": 0,
        "rename_failed": 0,
    }
    
    current_folder = source_folder
    
    print("=" * 60)
    print("文档整理工具")
    print("=" * 60)
    
    # 步骤0：.doc 转 .docx
    if convert_doc:
        print("\n[步骤 0/4] .doc 转 .docx...")
        print("-" * 60)
        
        success, failed = batch_doc_to_docx(source_folder)
        stats["doc_to_docx_success"] = success
        stats["doc_to_docx_failed"] = failed
        
        print(f"转换完成：成功 {success} 个，失败 {failed} 个")
    
    # 步骤1：格式转换（可选）
    if convert_format:
        print("\n[步骤 1/4] 格式转换...")
        print("-" * 60)
        
        # 先创建临时转换文件夹
        temp_folder = str(Path(dest_folder) / "_temp_converted")
        success, failed = batch_convert(source_folder, temp_folder, "txt")
        
        stats["convert_success"] = success
        stats["convert_failed"] = failed
        
        # 更新当前处理文件夹
        current_folder = temp_folder
        
        print(f"转换完成：成功 {success} 个，失败 {failed} 个")
    
    # 步骤2：文档分类
    if classify:
        print("\n[步骤 2/4] 文档分类...")
        print("-" * 60)
        
        success, failed = batch_classify(
            source_folder, 
            dest_folder,
            method=classification_method,
            copy=False  # 移动而非复制
        )
        
        stats["classify_success"] = success
        stats["classify_failed"] = failed
        
        print(f"分类完成：成功 {success} 个，失败 {failed} 个")
    
    # 步骤3：智能重命名
    if rename:
        print("\n[步骤 3/4] 智能重命名...")
        print("-" * 60)
        
        # 对目标文件夹中的所有文档进行重命名
        success, failed = batch_rename(dest_folder, rule=None, dry_run=False)
        
        stats["rename_success"] = success
        stats["rename_failed"] = failed
        
        print(f"重命名完成：成功 {success} 个，失败 {failed} 个")
    
    # 打印统计信息
    print("\n" + "=" * 60)
    print("整理完成！统计信息：")
    print("=" * 60)
    
    if convert_doc:
        print(f".doc转.docx：成功 {stats['doc_to_docx_success']} 个，失败 {stats['doc_to_docx_failed']} 个")
    
    if convert_format:
        print(f"格式转换：成功 {stats['convert_success']} 个，失败 {stats['convert_failed']} 个")
    
    if classify:
        print(f"文档分类：成功 {stats['classify_success']} 个，失败 {stats['classify_failed']} 个")
    
    if rename:
        print(f"智能重命名：成功 {stats['rename_success']} 个，失败 {stats['rename_failed']} 个")
    
    print(f"\n目标文件夹：{dest_folder}")
    print("=" * 60)
    
    return stats


def organize_from_wechat(wechat_folder, dest_folder):
    """
    从微信收藏夹整理文档（专用函数）
    
    Args:
        wechat_folder: 微信收藏夹路径
        dest_folder: 目标文件夹
    
    Returns:
        dict: 统计信息
    """
    print("\n" + "*" * 60)
    print("微信收藏夹文档整理")
    print("*" * 60)
    print(f"源文件夹：{wechat_folder}")
    print(f"目标文件夹：{dest_folder}")
    print("*" * 60)
    
    # 执行整理（.doc转.docx + 分类 + 重命名）
    stats = organize_documents(
        wechat_folder, 
        dest_folder,
        convert_doc=True,   # .doc -> .docx
        convert_format=False,  # 不转txt
        classify=True,
        rename=True,
        classification_method="keyword"
    )
    
    return stats


def periodic_organize(target_folder):
    """
    定期整理（重命名和重新分类）
    
    Args:
        target_folder: 目标文件夹
    
    Returns:
        dict: 统计信息
    """
    print("\n" + "*" * 60)
    print("定期整理文档")
    print("*" * 60)
    print(f"目标文件夹：{target_folder}")
    print("*" * 60)
    
    stats = {
        "rename_success": 0,
        "rename_failed": 0,
    }
    
    # 重命名
    print("\n[步骤 1/2] 智能重命名...")
    success, failed = batch_rename(target_folder, rule=None, dry_run=False)
    stats["rename_success"] = success
    stats["rename_failed"] = failed
    
    print(f"\n整理完成：重命名 {success} 个文档")
    
    return stats


if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser(description="一键整理文档工具")
    parser.add_argument("--source", "-s", help="源文件夹（微信收藏夹等）")
    parser.add_argument("--dest", "-d", help="目标文件夹（精选材料文件夹）")
    parser.add_argument("--mode", "-m", 
                        choices=["full", "wechat", "organize", "doc2docx"],
                        default="full",
                        help="模式：full=完整整理, wechat=从微信收藏夹整理, organize=定期整理, doc2docx=仅转换doc")
    parser.add_argument("--no-convert-doc", action="store_true", help="跳过.doc转换")
    parser.add_argument("--no-convert", action="store_true", help="跳过格式转换")
    parser.add_argument("--no-classify", action="store_true", help="跳过分类")
    parser.add_argument("--no-rename", action="store_true", help="跳过重命名")
    
    args = parser.parse_args()
    
    # 根据模式执行
    if args.mode == "wechat":
        if not args.source or not args.dest:
            print("错误：wechat 模式需要指定 --source 和 --dest")
            sys.exit(1)
        
        organize_from_wechat(args.source, args.dest)
    
    elif args.mode == "organize":
        if not args.dest:
            print("错误：organize 模式需要指定 --dest")
            sys.exit(1)
        
        periodic_organize(args.dest)
    
    elif args.mode == "doc2docx":
        if not args.source:
            print("错误：doc2docx 模式需要指定 --source")
            sys.exit(1)
        
        print("\n" + "*" * 60)
        print(".doc 转 .docx")
        print("*" * 60)
        
        success, failed = batch_doc_to_docx(args.source)
        print(f"\n转换完成：成功 {success} 个，失败 {failed} 个")
    
    else:  # full
        if not args.source or not args.dest:
            print("错误：full 模式需要指定 --source 和 --dest")
            sys.exit(1)
        
        organize_documents(
            args.source,
            args.dest,
            convert_doc=not args.no_convert_doc,
            convert_format=not args.no_convert,
            classify=not args.no_classify,
            rename=not args.no_rename
        )
