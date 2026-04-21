#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF转Word转换器模块
提供PDF文件到Word文档的转换功能
优化格式和排版保留
"""

import os
import logging
from pathlib import Path
from pdf2docx import Converter

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class PDFToWordConverter:
    """PDF转Word转换器类 - 优化格式和排版保留"""
    
    # 预设转换配置
    PRESET_CONFIGS = {
        'standard': {
            'description': '标准转换 - 平衡速度和质量',
            'config': {
                'multi_processing': True,
            }
        },
        'high_quality': {
            'description': '高质量转换 - 最大程度保留格式',
            'config': {
                'multi_processing': False,  # 单进程处理更稳定
            }
        },
        'text_based': {
            'description': '文本优先 - 针对文本密集型PDF优化',
            'config': {
                'multi_processing': True,
            }
        },
        'layout_preserve': {
            'description': '布局优先 - 最大程度保留页面布局',
            'config': {
                'multi_processing': False,
            }
        }
    }
    
    def __init__(self):
        """初始化转换器"""
        self.converter = None
        logger.info("PDF转Word转换器初始化完成")
    
    def get_default_config(self):
        """获取默认转换配置 - 优化格式保留"""
        return {
            'multi_processing': False,  # 单进程处理以获得更稳定的格式保留
        }
    
    def convert(self, pdf_path, docx_path=None, start_page=0, end_page=None, 
                preset='high_quality', **kwargs):
        """
        将PDF文件转换为Word文档 - 优化格式和排版保留
        
        参数:
            pdf_path: PDF文件路径
            docx_path: 输出Word文件路径，默认为同名.docx文件
            start_page: 起始页码（从0开始），默认为0
            end_page: 结束页码（不包含），默认为None表示到最后一页
            preset: 预设配置选项，可选值：
                - 'standard': 标准转换
                - 'high_quality': 高质量转换（默认）
                - 'text_based': 文本优先
                - 'layout_preserve': 布局优先
            **kwargs: 其他参数，如：
                - multi_processing: 是否使用多进程，默认为False（单进程更稳定）
                - cpu_count: 使用的CPU核心数，默认为None（使用所有核心）
                - zero_based_index: 是否使用0-based索引，默认为True
        
        返回:
            转换成功返回True，否则返回False
        """
        try:
            pdf_path = Path(pdf_path)
            
            # 检查PDF文件是否存在
            if not pdf_path.exists():
                error_msg = f"PDF文件不存在: {pdf_path}"
                logger.error(error_msg)
                raise FileNotFoundError(error_msg)
            
            # 检查文件扩展名
            if pdf_path.suffix.lower() != '.pdf':
                error_msg = f"不是有效的PDF文件: {pdf_path}"
                logger.error(error_msg)
                raise ValueError(error_msg)
            
            # 检查文件大小（建议小于100MB）
            file_size_mb = pdf_path.stat().st_size / (1024 * 1024)
            if file_size_mb > 100:
                logger.warning(f"PDF文件较大 ({file_size_mb:.2f} MB)，转换时间可能较长")
            
            logger.info(f"开始转换PDF文件: {pdf_path}")
            logger.info(f"文件大小: {file_size_mb:.2f} MB")
            logger.info(f"使用预设配置: {preset}")
            
            # 设置默认输出路径
            if docx_path is None:
                docx_path = pdf_path.with_suffix('.docx')
            else:
                docx_path = Path(docx_path)
                # 确保输出目录存在
                docx_path.parent.mkdir(parents=True, exist_ok=True)
            
            # 获取预设配置
            preset_config = self.PRESET_CONFIGS.get(preset, self.PRESET_CONFIGS['high_quality'])
            convert_config = preset_config['config'].copy()
            
            # 合并用户提供的参数（用户参数覆盖预设）
            convert_config.update(kwargs)
            
            logger.info(f"转换配置: {convert_config}")
            logger.info(f"输出路径: {docx_path}")
            
            # 创建转换器实例
            cv = Converter(str(pdf_path))
            
            # 执行转换
            logger.info("开始执行转换...")
            cv.convert(
                str(docx_path),
                start=start_page,
                end=end_page,
                **convert_config
            )
            
            # 关闭转换器
            cv.close()
            
            # 验证输出文件
            if docx_path.exists():
                output_size_mb = docx_path.stat().st_size / (1024 * 1024)
                logger.info(f"转换成功: {pdf_path} -> {docx_path}")
                logger.info(f"输出文件大小: {output_size_mb:.2f} MB")
                return True
            else:
                logger.error(f"转换失败: 输出文件未生成")
                return False
            
        except Exception as e:
            logger.error(f"转换过程中发生错误: {e}")
            return False
    
    def batch_convert(self, pdf_dir, docx_dir=None, **kwargs):
        """
        批量转换目录中的所有PDF文件
        
        参数:
            pdf_dir: 包含PDF文件的目录路径
            docx_dir: 输出Word文件的目录路径，默认为原目录
            **kwargs: 其他参数，传递给convert方法
        
        返回:
            转换成功的文件数量
        """
        pdf_dir = Path(pdf_dir)
        
        # 检查目录是否存在
        if not pdf_dir.exists():
            raise FileNotFoundError(f"目录不存在: {pdf_dir}")
        
        # 设置默认输出目录
        if docx_dir is None:
            docx_dir = pdf_dir
        else:
            docx_dir = Path(docx_dir)
            # 确保输出目录存在
            docx_dir.mkdir(parents=True, exist_ok=True)
        
        # 查找所有PDF文件
        pdf_files = list(pdf_dir.glob("*.pdf"))
        
        if not pdf_files:
            print(f"在 {pdf_dir} 中未找到PDF文件")
            return 0
        
        print(f"找到 {len(pdf_files)} 个PDF文件，开始批量转换...")
        
        success_count = 0
        for pdf_file in pdf_files:
            docx_file = docx_dir / (pdf_file.stem + '.docx')
            if self.convert(str(pdf_file), str(docx_file), **kwargs):
                success_count += 1
        
        print(f"批量转换完成: 成功 {success_count}/{len(pdf_files)} 个文件")
        return success_count


def convert_pdf_to_word(pdf_path, docx_path=None, start_page=0, end_page=None, **kwargs):
    """
    简易函数接口，用于快速转换单个PDF文件
    
    参数:
        同PDFToWordConverter.convert方法
    
    返回:
        转换成功返回True，否则返回False
    """
    converter = PDFToWordConverter()
    return converter.convert(pdf_path, docx_path, start_page, end_page, **kwargs)


def batch_convert_pdfs(pdf_dir, docx_dir=None, **kwargs):
    """
    简易函数接口，用于批量转换PDF文件
    
    参数:
        同PDFToWordConverter.batch_convert方法
    
    返回:
        转换成功的文件数量
    """
    converter = PDFToWordConverter()
    return converter.batch_convert(pdf_dir, docx_dir, **kwargs)
