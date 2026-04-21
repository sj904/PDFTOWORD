#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF转Word工具Web应用
提供前端页面和REST API接口
优化格式和排版保留
"""

import os
import uuid
import tempfile
import logging
from pathlib import Path
from flask import Flask, render_template, request, jsonify, send_file, url_for
from werkzeug.utils import secure_filename
from pdf2word_converter import PDFToWordConverter

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 最大100MB
app.config['UPLOAD_FOLDER'] = tempfile.gettempdir()
app.config['ALLOWED_EXTENSIONS'] = {'pdf'}

converter = PDFToWordConverter()


def allowed_file(filename):
    """检查文件扩展名是否允许"""
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']


@app.route('/')
def index():
    """首页路由"""
    return render_template('index.html')


@app.route('/api/configs', methods=['GET'])
def get_configs():
    """获取可用的转换配置列表"""
    configs = []
    for key, value in converter.PRESET_CONFIGS.items():
        configs.append({
            'key': key,
            'description': value['description']
        })
    
    return jsonify({
        'success': True,
        'configs': configs,
        'default_config': 'high_quality'
    })


@app.route('/api/convert', methods=['POST'])
def convert_api():
    """PDF转Word API接口 - 优化格式和排版保留"""
    # 检查是否有文件上传
    if 'pdf_file' not in request.files:
        logger.warning("转换请求失败：没有上传文件")
        return jsonify({
            'success': False,
            'message': '没有上传文件'
        }), 400
    
    file = request.files['pdf_file']
    
    # 检查文件名是否为空
    if file.filename == '':
        logger.warning("转换请求失败：没有选择文件")
        return jsonify({
            'success': False,
            'message': '没有选择文件'
        }), 400
    
    # 检查文件类型
    if not allowed_file(file.filename):
        logger.warning(f"转换请求失败：不支持的文件类型 - {file.filename}")
        return jsonify({
            'success': False,
            'message': '只允许上传PDF文件'
        }), 400
    
    # 获取转换参数
    start_page = int(request.form.get('start_page', 0))
    end_page = request.form.get('end_page')
    if end_page:
        end_page = int(end_page)
    
    # 获取转换预设配置
    preset = request.form.get('preset', 'high_quality')
    logger.info(f"收到转换请求，文件: {file.filename}, 预设配置: {preset}")
    
    try:
        # 生成唯一的文件名
        unique_id = str(uuid.uuid4())
        secure_name = secure_filename(file.filename)
        base_name = os.path.splitext(secure_name)[0]
        
        # 保存上传的PDF文件
        pdf_filename = f"{unique_id}_{secure_name}"
        pdf_path = os.path.join(app.config['UPLOAD_FOLDER'], pdf_filename)
        file.save(pdf_path)
        
        # 检查文件大小
        file_size_mb = os.path.getsize(pdf_path) / (1024 * 1024)
        logger.info(f"文件大小: {file_size_mb:.2f} MB")
        
        if file_size_mb > 100:
            logger.warning(f"文件过大: {file_size_mb:.2f} MB")
            try:
                os.remove(pdf_path)
            except:
                pass
            return jsonify({
                'success': False,
                'message': f'文件过大 ({file_size_mb:.2f} MB)，最大允许100MB'
            }), 400
        
        # 设置输出Word文件路径
        docx_filename = f"{unique_id}_{base_name}.docx"
        docx_path = os.path.join(app.config['UPLOAD_FOLDER'], docx_filename)
        
        # 执行转换 - 使用优化的配置
        logger.info(f"开始转换，使用预设: {preset}")
        success = converter.convert(
            pdf_path=pdf_path,
            docx_path=docx_path,
            start_page=start_page,
            end_page=end_page,
            preset=preset
        )
        
        if success:
            # 清理PDF文件
            try:
                os.remove(pdf_path)
            except:
                pass
            
            # 获取输出文件大小
            output_size_mb = os.path.getsize(docx_path) / (1024 * 1024)
            logger.info(f"转换成功，输出文件大小: {output_size_mb:.2f} MB")
            
            return jsonify({
                'success': True,
                'message': f'转换成功！输出文件大小: {output_size_mb:.2f} MB',
                'download_url': url_for('download_file', filename=docx_filename, _external=True),
                'original_name': f"{base_name}.docx",
                'input_size': f"{file_size_mb:.2f} MB",
                'output_size': f"{output_size_mb:.2f} MB"
            })
        else:
            # 清理临时文件
            try:
                os.remove(pdf_path)
                if os.path.exists(docx_path):
                    os.remove(docx_path)
            except:
                pass
            
            logger.error("转换失败")
            return jsonify({
                'success': False,
                'message': '转换失败，请检查PDF文件是否有效或尝试使用其他预设配置'
            }), 500
            
    except Exception as e:
        logger.error(f"转换过程中发生错误: {e}")
        return jsonify({
            'success': False,
            'message': f'转换过程中发生错误: {str(e)}'
        }), 500


@app.route('/api/batch-convert', methods=['POST'])
def batch_convert_api():
    """批量转换API接口（预留）"""
    return jsonify({
        'success': False,
        'message': '批量转换功能暂不支持通过Web界面使用，请使用命令行工具'
    }), 501


@app.route('/download/<filename>')
def download_file(filename):
    """下载转换后的文件"""
    try:
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        
        # 检查文件是否存在
        if not os.path.exists(file_path):
            return jsonify({
                'success': False,
                'message': '文件不存在或已过期'
            }), 404
        
        # 获取原始文件名（从唯一ID中提取）
        parts = filename.split('_', 1)
        if len(parts) > 1:
            original_name = parts[1]
        else:
            original_name = filename
        
        # 发送文件
        return send_file(
            file_path,
            as_attachment=True,
            download_name=original_name
        )
    except Exception as e:
        return jsonify({
            'success': False,
            'message': f'下载失败: {str(e)}'
        }), 500


@app.errorhandler(413)
def request_entity_too_large(error):
    """处理文件过大错误"""
    return jsonify({
        'success': False,
        'message': '上传的文件过大，最大允许100MB'
    }), 413


def create_app():
    """创建Flask应用工厂函数"""
    # 确保模板目录存在
    template_dir = Path(__file__).parent / 'templates'
    template_dir.mkdir(exist_ok=True)
    
    return app


if __name__ == '__main__':
    # 确保模板目录存在
    template_dir = Path(__file__).parent / 'templates'
    template_dir.mkdir(exist_ok=True)
    
    print("=" * 50)
    print("PDF转Word工具Web版")
    print("=" * 50)
    print(f"服务器地址: http://localhost:5000")
    print(f"API地址: http://localhost:5000/api/convert")
    print("=" * 50)
    print("提示: 按 Ctrl+C 停止服务器")
    print("=" * 50)
    
    # 启动服务器
    app.run(debug=True, host='0.0.0.0', port=5000)
