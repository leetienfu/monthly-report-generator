import os
import io
import zipfile
import tempfile
from datetime import datetime
from flask import Flask, request, send_file, jsonify
from werkzeug.utils import secure_filename

# 导入现有的PPT生成逻辑
from generate_report import Presentation, Inches, Pt, RGBColor

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 500 * 1024 * 1024  # 500MB

def process_report(template_file, images_zip, year, month, template_type):
    """处理报告生成的核心逻辑"""
    with tempfile.TemporaryDirectory() as temp_dir:
        # 1. 保存模板
        template_path = os.path.join(temp_dir, 'template.pptx')
        template_file.save(template_path)
        
        # 2. 解压图片
        images_dir = os.path.join(temp_dir, 'images')
        os.makedirs(images_dir, exist_ok=True)
        
        with zipfile.ZipFile(images_zip, 'r') as zf:
            zf.extractall(images_dir)
        
        # 3. 复制现有逻辑并修改为不使用GUI
        # 这里我们需要重构 generate_report.py 的核心逻辑为函数形式
        # 下面是简化版的核心逻辑
        
        prs = Presentation(template_path)
        
        # ... (这里需要把 generate_report.py 的核心逻辑移过来)
        # 为了演示，我们先做一个简单版本，稍后完善
        
        output_path = os.path.join(temp_dir, 'output.pptx')
        prs.save(output_path)
        
        return output_path

@app.route('/')
def index():
    return send_file('index.html')

@app.route('/generate', methods=['POST'])
def generate():
    try:
        template_file = request.files.get('template')
        images_file = request.files.get('images')
        year = request.form.get('year')
        month = request.form.get('month')
        template_type = request.form.get('template_type')
        
        if not all([template_file, images_file, year, month, template_type]):
            return jsonify({'error': '缺少必要参数'}), 400
        
        output_path = process_report(template_file, images_file, year, month, template_type)
        
        return send_file(
            output_path,
            as_attachment=True,
            download_name=f'亚太事业部工作质量问题{year}年{month}月报告.pptx'
        )
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
