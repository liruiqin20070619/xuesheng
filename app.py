import os
from flask import Flask, render_template, request
from openpyxl import Workbook, load_workbook
from datetime import datetime

app = Flask(__name__)

# Excel 文件路径
EXCEL_FILE = 'survey_results.xlsx'

def init_excel():
    """初始化 Excel 文件，如果不存在则创建并添加表头"""
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "学生调查结果"
        # 定义表头
        headers = ["提交时间", "学生姓名", "学号", "专业名称", "学习满意度", "改进建议"]
        ws.append(headers)
        wb.save(EXCEL_FILE)

def save_to_excel(data):
    """将数据保存到 Excel 文件中"""
    try:
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        # 添加一行新数据
        ws.append(data)
        wb.save(EXCEL_FILE)
    except PermissionError:
        print(f"错误：无法保存文件 {EXCEL_FILE}。请确保文件没有被 Excel 或其他程序打开。")
        raise Exception(f"无法保存文件 {EXCEL_FILE}，因为它正被另一个程序使用。请关闭 Excel 后重试。")
    except Exception as e:
        print(f"保存 Excel 时出错: {str(e)}")
        raise e

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/submit', methods=['POST'])
def submit():
    # 获取表单数据
    name = request.form.get('name')
    student_id = request.form.get('student_id')
    major = request.form.get('major')
    satisfaction = request.form.get('satisfaction')
    feedback = request.form.get('feedback', '')
    
    # 获取当前时间
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    # 构造数据行
    data_row = [timestamp, name, student_id, major, satisfaction, feedback]
    
    # 保存到 Excel
    try:
        save_to_excel(data_row)
        return render_template('index.html', message="提交成功！感谢您的反馈。")
    except Exception as e:
        return render_template('index.html', message=f"错误: {str(e)}", error=True)

if __name__ == '__main__':
    # 初始化 Excel 文件
    init_excel()
    # 启动应用
    print("服务器正在启动，访问地址: http://127.0.0.1:5000")
    app.run(debug=False, port=5000)
