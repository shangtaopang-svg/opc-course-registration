from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
import os
import psycopg2
from psycopg2.extras import RealDictCursor
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
import tempfile

app = Flask(__name__)
CORS(app)

# 数据库连接
def get_db_connection():
    DATABASE_URL = os.environ.get('DATABASE_URL')
    if DATABASE_URL:
        # 生产环境：使用PostgreSQL
        conn = psycopg2.connect(DATABASE_URL)
    else:
        # 本地环境：使用SQLite
        import sqlite3
        conn = sqlite3.connect('registrations.db')
        conn.row_factory = sqlite3.Row
    return conn

# 数据库初始化
def init_db():
    conn = get_db_connection()
    c = conn.cursor()
    
    DATABASE_URL = os.environ.get('DATABASE_URL')
    
    if DATABASE_URL:
        # PostgreSQL
        c.execute('''CREATE TABLE IF NOT EXISTS registrations
                     (id SERIAL PRIMARY KEY,
                      name TEXT NOT NULL,
                      phone TEXT NOT NULL,
                      email TEXT,
                      wechat TEXT NOT NULL,
                      occupation TEXT,
                      experience TEXT,
                      expectation TEXT,
                      registration_time TEXT,
                      created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)''')
    else:
        # SQLite
        c.execute('''CREATE TABLE IF NOT EXISTS registrations
                     (id INTEGER PRIMARY KEY AUTOINCREMENT,
                      name TEXT NOT NULL,
                      phone TEXT NOT NULL,
                      email TEXT,
                      wechat TEXT NOT NULL,
                      occupation TEXT,
                      experience TEXT,
                      expectation TEXT,
                      registration_time TEXT,
                      created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)''')
    
    conn.commit()
    conn.close()

# 保存报名信息到数据库
def save_registration(data):
    conn = get_db_connection()
    c = conn.cursor()
    c.execute('''INSERT INTO registrations 
                 (name, phone, email, wechat, occupation, experience, expectation, registration_time)
                 VALUES (%s, %s, %s, %s, %s, %s, %s, %s)''',
              (data['name'], data['phone'], data['email'], 
               data['wechat'], data['occupation'], data['experience'],
               data['expectation'], data['registrationTime']))
    conn.commit()
    conn.close()

# 生成Excel表格
def generate_excel():
    conn = get_db_connection()
    c = conn.cursor()
    c.execute('SELECT * FROM registrations ORDER BY created_at DESC')
    
    DATABASE_URL = os.environ.get('DATABASE_URL')
    if DATABASE_URL:
        rows = c.fetchall()
        # 转换RealDictRow为元组
        rows = [tuple(row.values()) for row in rows]
    else:
        rows = c.fetchall()
    
    conn.close()
    
    # 列名（中文）
    headers = ['序号', '姓名', '手机号码', '邮箱', '微信号', '职业/身份', 'AI使用经验', '期望收获', '报名时间', '创建时间']
    
    # 创建Excel工作簿
    wb = Workbook()
    ws = wb.active
    ws.title = "报名信息"
    
    # 设置表头样式
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="667EEA", end_color="667EEA", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # 写入表头
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # 写入数据
    for row_idx, row_data in enumerate(rows, 2):
        for col_idx, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = Alignment(horizontal="left", vertical="center")
    
    # 调整列宽
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 25
    ws.column_dimensions['E'].width = 15
    ws.column_dimensions['F'].width = 20
    ws.column_dimensions['G'].width = 20
    ws.column_dimensions['H'].width = 30
    ws.column_dimensions['I'].width = 20
    ws.column_dimensions['J'].width = 20
    
    # 保存到临时文件
    temp_dir = tempfile.gettempdir()
    excel_path = os.path.join(temp_dir, '报名信息表.xlsx')
    wb.save(excel_path)
    return excel_path

@app.route('/api/register', methods=['POST'])
def register():
    try:
        data = request.json
        
        # 验证必填字段
        required_fields = ['name', 'phone', 'wechat', 'occupation']
        for field in required_fields:
            if not data.get(field):
                return jsonify({'success': False, 'message': f'{field}为必填项'}), 400
        
        # 保存到数据库
        save_registration(data)
        
        return jsonify({'success': True, 'message': '报名成功！'})
    
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/export', methods=['GET'])
def export_excel():
    try:
        excel_path = generate_excel()
        return send_file(excel_path, 
                        as_attachment=True,
                        download_name=f'报名信息表_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/registrations', methods=['GET'])
def get_registrations():
    try:
        conn = get_db_connection()
        c = conn.cursor()
        c.execute('SELECT * FROM registrations ORDER BY created_at DESC')
        
        DATABASE_URL = os.environ.get('DATABASE_URL')
        if DATABASE_URL:
            rows = c.fetchall()
            result = [dict(row) for row in rows]
        else:
            rows = c.fetchall()
            columns = ['id', 'name', 'phone', 'email', 'wechat', 
                       'occupation', 'experience', 'expectation', 
                       'registration_time', 'created_at']
            result = []
            for row in rows:
                result.append(dict(zip(columns, row)))
        
        conn.close()
        
        return jsonify({'success': True, 'data': result})
    
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/')
def index():
    return send_file('index.html')

if __name__ == '__main__':
    import sys
    import io
    
    # 设置标准输出编码
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    
    # 初始化数据库
    init_db()
    
    # 获取端口（云部署时使用环境变量）
    port = int(os.environ.get('PORT', 5000))
    
    # 启动服务器
    app.run(debug=False, host='0.0.0.0', port=port)
