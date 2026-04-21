#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF转Word转换器模块
提供PDF文件到Word文档的转换功能
深度优化格式和排版保留
"""

import os
import logging
from pathlib import Path
from pdf2docx import Converter

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class PDFToWordConverter:
    """PDF转Word转换器类 - 深度优化格式和排版保留"""
    
    # 高级转换参数说明
    ADVANCED_PARAMS_DOC = {
        'min_section_height': '最小章节高度（默认20.0），用于检测页面区域',
        'connected_border_tolerance': '边框连接容差（默认0.5），用于表格边框检测',
        'line_overlap_threshold': '线条重叠阈值（默认0.9），用于合并重叠线条',
        'line_break_width_ratio': '换行宽度比例（默认0.5），用于检测自然换行',
        'line_break_free_space_ratio': '换行空闲空间比例（默认0.1），控制换行处空闲空间',
        'line_separate_threshold': '线条分离阈值（默认5），用于检测垂直线条分离',
        'new_paragraph_free_space_ratio': '新段落空闲空间比例（默认0.85），用于检测新段落',
        'float_image_ignorable_gap': '浮动图像可忽略间隙（默认5），控制图像周围间隙',
        'page_margin_factor_top': '页面顶部边距因子（默认0.5），控制顶部边距检测',
        'page_margin_factor_bottom': '页面底部边距因子（默认0.5），控制底部边距检测',
        'multi_processing': '是否使用多进程（默认False），单进程更稳定但速度较慢',
    }
    
    # 预设转换配置 - 深度优化版本
    PRESET_CONFIGS = {
        'standard': {
            'name': '标准转换',
            'description': '平衡速度和质量，适合简单文档',
            'recommended_for': '简单的文本为主的PDF，快速转换',
            'config': {
                'multi_processing': True,
                'min_section_height': 20.0,
                'connected_border_tolerance': 0.5,
                'line_overlap_threshold': 0.9,
                'line_break_width_ratio': 0.5,
                'line_break_free_space_ratio': 0.1,
                'line_separate_threshold': 5,
                'new_paragraph_free_space_ratio': 0.85,
                'float_image_ignorable_gap': 5,
                'page_margin_factor_top': 0.5,
                'page_margin_factor_bottom': 0.5,
            }
        },
        
        'high_quality': {
            'name': '高质量转换（推荐）',
            'description': '最大程度保留格式和排版，适合大多数文档',
            'recommended_for': '大多数PDF文档，特别是包含格式的文档',
            'config': {
                'multi_processing': False,  # 单进程处理更稳定
                'min_section_height': 15.0,  # 更精细的区域检测
                'connected_border_tolerance': 0.3,  # 更严格的边框检测
                'line_overlap_threshold': 0.85,  # 更保守的线条合并
                'line_break_width_ratio': 0.45,  # 更严格的换行检测
                'line_break_free_space_ratio': 0.05,  # 更少的空闲空间
                'line_separate_threshold': 3,  # 更精细的线条分离
                'new_paragraph_free_space_ratio': 0.9,  # 更严格的段落检测
                'float_image_ignorable_gap': 3,  # 更精细的图像间隙
                'page_margin_factor_top': 0.4,  # 更严格的边距检测
                'page_margin_factor_bottom': 0.4,  # 更严格的边距检测
            }
        },
        
        'text_based': {
            'name': '文本优先',
            'description': '优化文本提取，适合文本密集型文档',
            'recommended_for': '书籍、论文、报告等以文字为主的文档',
            'config': {
                'multi_processing': True,
                'min_section_height': 10.0,  # 更精细的文本区域
                'connected_border_tolerance': 0.6,  # 更宽松的边框检测
                'line_overlap_threshold': 0.95,  # 更激进的线条合并
                'line_break_width_ratio': 0.6,  # 更宽松的换行检测
                'line_break_free_space_ratio': 0.15,  # 更多的空闲空间
                'line_separate_threshold': 8,  # 更宽松的线条分离
                'new_paragraph_free_space_ratio': 0.8,  # 更宽松的段落检测
                'float_image_ignorable_gap': 8,  # 更宽松的图像间隙
                'page_margin_factor_top': 0.6,  # 更宽松的边距检测
                'page_margin_factor_bottom': 0.6,  # 更宽松的边距检测
            }
        },
        
        'layout_preserve': {
            'name': '布局优先',
            'description': '专注保留页面布局，适合复杂排版的文档',
            'recommended_for': '包含复杂表格、多列布局、图表的文档',
            'config': {
                'multi_processing': False,
                'min_section_height': 8.0,  # 最精细的区域检测
                'connected_border_tolerance': 0.2,  # 最严格的边框检测
                'line_overlap_threshold': 0.8,  # 最保守的线条合并
                'line_break_width_ratio': 0.4,  # 最严格的换行检测
                'line_break_free_space_ratio': 0.02,  # 最少的空闲空间
                'line_separate_threshold': 2,  # 最精细的线条分离
                'new_paragraph_free_space_ratio': 0.95,  # 最严格的段落检测
                'float_image_ignorable_gap': 2,  # 最精细的图像间隙
                'page_margin_factor_top': 0.3,  # 最严格的边距检测
                'page_margin_factor_bottom': 0.3,  # 最严格的边距检测
            }
        },
        
        'table_focus': {
            'name': '表格优先',
            'description': '专门优化表格转换，适合包含大量表格的文档',
            'recommended_for': '财务报表、数据分析报告、包含大量表格的文档',
            'config': {
                'multi_processing': False,
                'min_section_height': 12.0,
                'connected_border_tolerance': 0.15,  # 极其严格的边框检测
                'line_overlap_threshold': 0.75,  # 非常保守的线条合并
                'line_break_width_ratio': 0.35,
                'line_break_free_space_ratio': 0.01,
                'line_separate_threshold': 1,  # 最精细的线条分离
                'new_paragraph_free_space_ratio': 0.92,
                'float_image_ignorable_gap': 1,
                'page_margin_factor_top': 0.35,
                'page_margin_factor_bottom': 0.35,
            }
        },
        
        'image_focus': {
            'name': '图像优先',
            'description': '优化图像和图表转换，适合包含大量图片的文档',
            'recommended_for': '演示文稿、技术手册、包含大量图片的文档',
            'config': {
                'multi_processing': False,
                'min_section_height': 18.0,
                'connected_border_tolerance': 0.4,
                'line_overlap_threshold': 0.88,
                'line_break_width_ratio': 0.55,
                'line_break_free_space_ratio': 0.08,
                'line_separate_threshold': 4,
                'new_paragraph_free_space_ratio': 0.88,
                'float_image_ignorable_gap': 1,  # 最精细的图像间隙
                'page_margin_factor_top': 0.45,
                'page_margin_factor_bottom': 0.45,
            }
        }
    }
    
    def __init__(self):
        """初始化转换器"""
        self.converter = None
        logger.info("PDF转Word转换器初始化完成（深度优化版）")
    
    def get_preset_list(self):
        """获取所有预设配置的列表"""
        preset_list = []
        for key, config in self.PRESET_CONFIGS.items():
            preset_list.append({
                'key': key,
                'name': config['name'],
                'description': config['description'],
                'recommended_for': config['recommended_for']
            })
        return preset_list
    
    def get_default_config(self):
        """获取默认转换配置 - 深度优化格式保留"""
        return self.PRESET_CONFIGS['high_quality']['config'].copy()
    
    def convert(self, pdf_path, docx_path=None, start_page=0, end_page=None, 
                preset='high_quality', **kwargs):
        """
        将PDF文件转换为Word文档 - 深度优化格式和排版保留
        
        参数:
            pdf_path: PDF文件路径
            docx_path: 输出Word文件路径，默认为同名.docx文件
            start_page: 起始页码（从0开始），默认为0
            end_page: 结束页码（不包含），默认为None表示到最后一页
            preset: 预设配置选项，可选值：
                - 'standard': 标准转换
                - 'high_quality': 高质量转换（默认，推荐）
                - 'text_based': 文本优先
                - 'layout_preserve': 布局优先
                - 'table_focus': 表格优先
                - 'image_focus': 图像优先
            **kwargs: 其他高级参数，如：
                - min_section_height: 最小章节高度
                - connected_border_tolerance: 边框连接容差
                - line_overlap_threshold: 线条重叠阈值
                - line_break_width_ratio: 换行宽度比例
                - line_break_free_space_ratio: 换行空闲空间比例
                - line_separate_threshold: 线条分离阈值
                - new_paragraph_free_space_ratio: 新段落空闲空间比例
                - float_image_ignorable_gap: 浮动图像可忽略间隙
                - page_margin_factor_top: 页面顶部边距因子
                - page_margin_factor_bottom: 页面底部边距因子
                - multi_processing: 是否使用多进程
        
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
            
            logger.info("=" * 60)
            logger.info("开始转换PDF文件（深度优化模式）")
            logger.info("=" * 60)
            logger.info(f"PDF文件路径: {pdf_path}")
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
            
            logger.info(f"预设描述: {preset_config['description']}")
            logger.info(f"推荐场景: {preset_config['recommended_for']}")
            logger.info(f"输出路径: {docx_path}")
            logger.info("=" * 60)
            logger.info("转换参数详情:")
            for key, value in convert_config.items():
                description = self.ADVANCED_PARAMS_DOC.get(key, '未知参数')
                logger.info(f"  - {key}: {value} ({description})")
            logger.info("=" * 60)
            
            # 创建转换器实例
            logger.info("创建转换器实例...")
            cv = Converter(str(pdf_path))
            
            # 显示PDF信息
            try:
                page_count = len(cv.fitz_doc)
                logger.info(f"PDF页数: {page_count} 页")
            except Exception as e:
                logger.warning(f"无法获取PDF页数: {e}")
            
            # 执行转换
            logger.info("开始执行转换...（这可能需要一些时间，请耐心等待）")
            start_time = cv._time if hasattr(cv, '_time') else __import__('time').time()
            
            cv.convert(
                str(docx_path),
                start=start_page,
                end=end_page,
                **convert_config
            )
            
            # 计算转换时间
            import time
            conversion_time = time.time() - start_time
            logger.info(f"转换耗时: {conversion_time:.2f} 秒")
            
            # 关闭转换器
            cv.close()
            
            # 验证输出文件
            if docx_path.exists():
                output_size_mb = docx_path.stat().st_size / (1024 * 1024)
                logger.info("=" * 60)
                logger.info("转换成功！")
                logger.info(f"输出文件: {docx_path}")
                logger.info(f"输出文件大小: {output_size_mb:.2f} MB")
                logger.info("=" * 60)
                
                # 提供转换质量建议
                self._provide_quality_feedback(preset, convert_config)
                
                return True
            else:
                logger.error(f"转换失败: 输出文件未生成")
                return False
            
        except Exception as e:
            logger.error(f"转换过程中发生错误: {e}")
            logger.error("错误详情:", exc_info=True)
            return False
    
    def _provide_quality_feedback(self, preset, convert_config):
        """提供转换质量反馈和建议"""
        logger.info("\n转换质量建议:")
        
        if preset == 'high_quality':
            logger.info("✅ 使用了高质量预设，这是推荐选项")
            logger.info("💡 如果转换效果不理想，可以尝试：")
            logger.info("   - 对于复杂布局的文档，使用「布局优先」预设")
            logger.info("   - 对于包含大量表格的文档，使用「表格优先」预设")
            logger.info("   - 对于文本密集型文档，使用「文本优先」预设")
        
        elif preset == 'layout_preserve':
            logger.info("✅ 使用了布局优先预设，适合复杂排版文档")
            logger.info("💡 检查要点：")
            logger.info("   - 多列布局是否正确转换")
            logger.info("   - 浮动元素位置是否正确")
            logger.info("   - 对齐方式是否保留")
        
        elif preset == 'table_focus':
            logger.info("✅ 使用了表格优先预设，适合包含大量表格的文档")
            logger.info("💡 检查要点：")
            logger.info("   - 表格边框是否正确显示")
            logger.info("   - 单元格内容是否正确对齐")
            logger.info("   - 合并单元格是否正确处理")
        
        elif preset == 'image_focus':
            logger.info("✅ 使用了图像优先预设，适合包含大量图片的文档")
            logger.info("💡 检查要点：")
            logger.info("   - 图片是否完整保留")
            logger.info("   - 图片位置是否正确")
            logger.info("   - 图片质量是否满意")
        
        # 通用建议
        logger.info("\n📌 通用优化建议:")
        logger.info("   1. 确保系统安装了PDF使用的字体，否则字体可能被替换")
        logger.info("   2. 如果是扫描件PDF，需要先进行OCR识别")
        logger.info("   3. 复杂PDF可能需要在Word中进行微调")
        logger.info("   4. 如果一种预设效果不好，尝试其他预设")
    
    def batch_convert(self, pdf_dir, docx_dir=None, preset='high_quality', **kwargs):
        """
        批量转换目录中的所有PDF文件
        
        参数:
            pdf_dir: 包含PDF文件的目录路径
            docx_dir: 输出Word文件的目录路径，默认为原目录
            preset: 预设配置选项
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
        print(f"使用预设配置: {self.PRESET_CONFIGS[preset]['name']}")
        
        success_count = 0
        for i, pdf_file in enumerate(pdf_files, 1):
            print(f"\n[{i}/{len(pdf_files)}] 正在转换: {pdf_file.name}")
            docx_file = docx_dir / (pdf_file.stem + '.docx')
            if self.convert(str(pdf_file), str(docx_file), preset=preset, **kwargs):
                success_count += 1
        
        print(f"\n{'=' * 60}")
        print(f"批量转换完成: 成功 {success_count}/{len(pdf_files)} 个文件")
        print(f"{'=' * 60}")
        return success_count


def convert_pdf_to_word(pdf_path, docx_path=None, start_page=0, end_page=None, 
                        preset='high_quality', **kwargs):
    """
    简易函数接口，用于快速转换单个PDF文件
    
    参数:
        同PDFToWordConverter.convert方法
    
    返回:
        转换成功返回True，否则返回False
    """
    converter = PDFToWordConverter()
    return converter.convert(pdf_path, docx_path, start_page, end_page, preset=preset, **kwargs)


def batch_convert_pdfs(pdf_dir, docx_dir=None, preset='high_quality', **kwargs):
    """
    简易函数接口，用于批量转换PDF文件
    
    参数:
        同PDFToWordConverter.batch_convert方法
    
    返回:
        转换成功的文件数量
    """
    converter = PDFToWordConverter()
    return converter.batch_convert(pdf_dir, docx_dir, preset=preset, **kwargs)


def get_preset_list():
    """获取所有预设配置的列表"""
    converter = PDFToWordConverter()
    return converter.get_preset_list()


# 测试代码
if __name__ == "__main__":
    print("=" * 60)
    print("PDF转Word转换器 - 深度优化版")
    print("=" * 60)
    
    # 显示可用预设
    print("\n可用转换预设:")
    presets = get_preset_list()
    for preset in presets:
        print(f"\n🔹 {preset['name']} (key: {preset['key']})")
        print(f"   描述: {preset['description']}")
        print(f"   推荐场景: {preset['recommended_for']}")
    
    print("\n💡 使用提示:")
    print("   - 对于大多数文档，推荐使用「高质量转换」预设")
    print("   - 如果转换效果不理想，根据文档类型尝试其他预设")
    print("   - 可以通过传递额外的高级参数进行更精细的控制")
    print("\n" + "=" * 60)
