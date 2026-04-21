#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF转Word工具命令行界面
"""

import argparse
import sys
from pathlib import Path

from pdf2word_converter import PDFToWordConverter


def parse_arguments():
    """解析命令行参数"""
    parser = argparse.ArgumentParser(
        description='PDF转Word工具 - 将PDF文件转换为Word文档',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例:
  # 转换单个PDF文件
  python cli.py input.pdf
  
  # 转换单个PDF文件并指定输出路径
  python cli.py input.pdf -o output.docx
  
  # 批量转换目录中的所有PDF文件
  python cli.py -d /path/to/pdfs
  
  # 批量转换并指定输出目录
  python cli.py -d /path/to/pdfs -o /path/to/output
  
  # 转换指定页码范围（从第2页到第5页）
  python cli.py input.pdf -s 1 -e 5
        '''
    )
    
    # 输入参数组
    input_group = parser.add_mutually_exclusive_group(required=True)
    input_group.add_argument(
        'pdf_file', 
        nargs='?',
        help='PDF文件路径'
    )
    input_group.add_argument(
        '-d', '--directory',
        help='包含PDF文件的目录路径（批量转换）'
    )
    
    # 输出参数
    parser.add_argument(
        '-o', '--output',
        help='输出文件路径（单个文件）或输出目录（批量转换）'
    )
    
    # 页码参数
    parser.add_argument(
        '-s', '--start',
        type=int,
        default=0,
        help='起始页码（从0开始，默认从第一页开始）'
    )
    parser.add_argument(
        '-e', '--end',
        type=int,
        default=None,
        help='结束页码（不包含，默认到最后一页）'
    )
    
    # 其他选项
    parser.add_argument(
        '--no-multi-process',
        action='store_true',
        help='不使用多进程转换（默认使用多进程）'
    )
    parser.add_argument(
        '--cpu-count',
        type=int,
        default=None,
        help='指定使用的CPU核心数（默认使用所有核心）'
    )
    
    return parser.parse_args()


def main():
    """主函数"""
    args = parse_arguments()
    converter = PDFToWordConverter()
    
    # 准备转换参数
    convert_kwargs = {
        'multi_processing': not args.no_multi_process,
    }
    
    if args.cpu_count is not None:
        convert_kwargs['cpu_count'] = args.cpu_count
    
    try:
        if args.directory:
            # 批量转换
            success_count = converter.batch_convert(
                pdf_dir=args.directory,
                docx_dir=args.output,
                start_page=args.start,
                end_page=args.end,
                **convert_kwargs
            )
            sys.exit(0 if success_count > 0 else 1)
        else:
            # 单个文件转换
            success = converter.convert(
                pdf_path=args.pdf_file,
                docx_path=args.output,
                start_page=args.start,
                end_page=args.end,
                **convert_kwargs
            )
            sys.exit(0 if success else 1)
    except Exception as e:
        print(f"错误: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
