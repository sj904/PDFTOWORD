#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF转Word工具启动脚本
自动启动Flask服务器并打开浏览器
"""

import os
import sys
import threading
import webbrowser
import time
from pathlib import Path

# 确保在正确的目录运行
os.chdir(Path(__file__).parent)


def open_browser():
    """等待服务器启动后打开浏览器"""
    # 等待2秒让服务器启动
    time.sleep(2)
    
    # 打开浏览器
    url = 'http://localhost:5000'
    print(f"\n正在打开浏览器: {url}")
    print("如果浏览器没有自动打开，请手动访问上面的地址")
    print("=" * 50)
    
    try:
        webbrowser.open(url)
    except Exception as e:
        print(f"打开浏览器失败: {e}")


def main():
    """主函数"""
    print("=" * 50)
    print("           PDF转Word工具 Web版")
    print("=" * 50)
    print()
    
    # 检查依赖
    try:
        import flask
        import pdf2docx
        from werkzeug.utils import secure_filename
    except ImportError as e:
        print(f"缺少依赖: {e}")
        print("\n正在安装依赖...")
        try:
            import subprocess
            subprocess.check_call([sys.executable, '-m', 'pip', 'install', '-r', 'requirements.txt'])
            print("\n依赖安装成功！")
        except Exception as ex:
            print(f"\n依赖安装失败: {ex}")
            print("请手动运行: pip install -r requirements.txt")
            sys.exit(1)
    
    # 导入Flask应用
    try:
        from app import app
    except ImportError as e:
        print(f"导入应用失败: {e}")
        sys.exit(1)
    
    # 确保模板目录存在
    template_dir = Path(__file__).parent / 'templates'
    template_dir.mkdir(exist_ok=True)
    
    # 启动浏览器线程
    browser_thread = threading.Thread(target=open_browser, daemon=True)
    browser_thread.start()
    
    # 打印服务器信息
    print("服务器正在启动...")
    print(f"服务器地址: http://localhost:5000")
    print(f"API地址: http://localhost:5000/api/convert")
    print()
    print("提示: 按 Ctrl+C 停止服务器")
    print("=" * 50)
    print()
    
    # 启动Flask服务器
    try:
        app.run(debug=False, host='0.0.0.0', port=5000)
    except KeyboardInterrupt:
        print("\n\n服务器已停止")
        print("=" * 50)
    except Exception as e:
        print(f"\n服务器启动失败: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
