from flask import Flask, request, render_template, redirect, url_for, session, jsonify, send_from_directory
import os
import time
import shutil
from werkzeug.utils import secure_filename
import subprocess
import sys
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

app = Flask(__name__)

# 配置secret_key
app.secret_key = 'your_secret_key_here'
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['COSMIC_OUTPUT'] = 'fuc/cosmic/outputfile'  # cosmic输出目录
app.config['NESMA_OUTPUT'] = 'fuc/nesma/outputfile'  # nesma输出目录

# 确保目录存在
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['COSMIC_OUTPUT'], exist_ok=True)
os.makedirs(app.config['NESMA_OUTPUT'], exist_ok=True)


# 首页和上传路由保持不变...
@app.route('/')
def index():
    return render_template('upload.html')


@app.route('/upload', methods=['POST'])
def upload_file():
    # 保持原有上传逻辑不变...
    uploaded_files = []
    if '模板文件' in request.files:
        template_file = request.files['模板文件']
        if template_file.filename != '':
            template_filename = secure_filename(template_file.filename)
            template_path = os.path.join(app.config['UPLOAD_FOLDER'], template_filename)
            template_file.save(template_path)
            session['template_filename'] = template_filename
            uploaded_files.append({'type': '模板文件', 'name': template_filename})
        else:
            session.pop('template_filename', None)

    if '功能点文件' not in request.files:
        return "缺少必要的功能点文件", 400
    function_file = request.files['功能点文件']
    if function_file.filename == '':
        return "请选择功能点文件", 400
    if not function_file:
        return "功能点文件无效", 400
    function_filename = secure_filename(function_file.filename)
    function_path = os.path.join(app.config['UPLOAD_FOLDER'], function_filename)
    function_file.save(function_path)
    session['function_filename'] = function_filename
    uploaded_files.append({'type': '功能点文件', 'name': function_filename})

    return render_template('upload_success.html', files=uploaded_files)


@app.route('/func')
def func():
    return render_template('func.html')


# 执行脚本路由（修改：添加文件检查逻辑）
@app.route('/execute', methods=['POST'])
def execute_scripts():
    selected_option = request.form.get('selectedOption')
    template_filename = session.get('template_filename')
    function_filename = session.get('function_filename')

    # 构建文件路径（保持原有逻辑）
    template_path = None
    if template_filename:
        template_path = os.path.join(app.config['UPLOAD_FOLDER'], template_filename)
        if not os.path.exists(template_path):
            template_path = None

    function_path = None
    if function_filename:
        function_path = os.path.join(app.config['UPLOAD_FOLDER'], function_filename)
        if not os.path.exists(function_path):
            return jsonify({'status': 'error', 'message': '功能点文件不存在'}), 400
    else:
        return jsonify({'status': 'error', 'message': '未找到功能点文件'}), 400

    # 文件处理和脚本执行函数（保持原有逻辑）
    def process_files(option):
        target_dir = f"fuc/{option}/sourcefile"
        os.makedirs(target_dir, exist_ok=True)
        template_target = os.path.join(target_dir, "template.xlsx")
        if template_path:
            shutil.copy2(template_path, template_target)
        else:
            bak_source = os.path.join(target_dir, "template.xlsxBAK")
            if not os.path.exists(bak_source):
                return False, f"{option}缺少默认模板"
            shutil.copy2(bak_source, template_target)
        function_target = os.path.join(target_dir, "function.xlsx")
        shutil.copy2(function_path, function_target)
        return True, "文件处理完成"

    def run_scripts(option, script1, script2):
        script1_cmd = ['python', script1]
        if template_path:
            script1_cmd.append(template_path)
        result = subprocess.run(script1_cmd, capture_output=True, text=True)
        if result.returncode != 0:
            return False, f"脚本1错误: {result.stderr}"
        time.sleep(5)
        result = subprocess.run(['python', script2], capture_output=True, text=True)
        if result.returncode != 0:
            return False, f"脚本2错误: {result.stderr}"
        return True, "脚本执行成功"

    try:
        # 执行脚本并检查输出文件
        output_file = None
        if selected_option == 'cosmic':
            success, msg = process_files('cosmic')
            if not success:
                return jsonify({'status': 'error', 'message': msg}), 400
            success, msg = run_scripts('cosmic',
                                       'fuc/cosmic/code/1-gen_new_function.py',
                                       'fuc/cosmic/code/2-gen_final_cosmic.py')
            if not success:
                return jsonify({'status': 'error', 'message': msg}), 500
            # 检查cosmic输出文件
            output_file = os.path.join(app.config['COSMIC_OUTPUT'], 'final_cosmic.xlsx')

        elif selected_option == 'nesma':
            success, msg = process_files('nesma')
            if not success:
                return jsonify({'status': 'error', 'message': msg}), 400
            success, msg = run_scripts('nesma',
                                       'fuc/nesma/code/1-gen_new_function.py',
                                       'fuc/nesma/code/2-gen_template_result.py')
            if not success:
                return jsonify({'status': 'error', 'message': msg}), 500
            # 检查nesma输出文件
            output_file = os.path.join(app.config['NESMA_OUTPUT'], 'final_nesma_py.xlsx')

        else:
            return jsonify({'status': 'error', 'message': '无效选项'}), 400

        time.sleep(3)
        # 验证输出文件是否存在
        if not output_file or not os.path.exists(output_file):
            return jsonify({
                'status': 'error',
                'message': f'生成失败，未找到输出文件: {os.path.basename(output_file)}'
            }), 500

        # 返回成功状态和文件名（供下载使用）
        return render_template(
            'download.html',  # 模板文件名
            filename=os.path.basename(output_file),
            option=selected_option
        )

    except Exception as e:
        return jsonify({'status': 'error', 'message': f'执行出错: {str(e)}'}), 500


# 添加文件下载路由
@app.route('/download/<option>/<filename>')
def download_file(option, filename):
    # 根据选项确定输出目录（限制只能下载指定目录的文件，防止路径遍历）
    if option == 'cosmic':
        output_dir = app.config['COSMIC_OUTPUT']
        allowed_file = 'final_cosmic.xlsx'
    elif option == 'nesma':
        output_dir = app.config['NESMA_OUTPUT']
        allowed_file = 'final_nesma_py.xlsx'
    else:
        return "无效的文件类型", 400

    # 验证请求的文件名是否合法（防止下载其他文件）
    if filename != allowed_file:
        return "不允许下载的文件", 403

    # 发送文件给前端
    try:
        return send_from_directory(
            output_dir,
            filename,
            as_attachment=True  # 强制下载而非预览
        )
    except Exception as e:
        return f"下载失败: {str(e)}", 500


if __name__ == '__main__':
    app.run(host='10.21.178.215', port=5000)
