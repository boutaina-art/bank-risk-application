import os
import jwt
import time
import datetime
import pandas as pd

from functools import wraps
from flask import send_file
from flask import (
    Flask, render_template, request, redirect,
    url_for, flash, session, jsonify, send_file
)
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from analyse import create_excel_file_with_new_titles
from rapport import generate_report
from werkzeug.utils import secure_filename
from flask import render_template_string
app = Flask(__name__)
app.config['SECRET_KEY'] = 'your-secret-key'
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///admin_dashboard.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['UPLOAD_FOLDER'] = 'static'  # أو المسار المناسب الذي تريد حفظ الملفات فيه
db = SQLAlchemy(app)

# نموذج المستخدم
class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    fullname = db.Column(db.String(150), nullable=False)
    email = db.Column(db.String(150), unique=True, nullable=False)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password = db.Column(db.String(256), nullable=False)
    role = db.Column(db.String(50), nullable=False)  # "مدير", "موظف", "مدير فرع"

# إنشاء الجداول وحساب الأدمن
def create_tables():
    db.create_all()
    if not User.query.filter_by(role='مدير').first():
        initial_admin = User(
            fullname='مدير البنك',
            email='admin@bank.com',
            username='admin',
            password=generate_password_hash('S#cUr3@Adm1n2025!'),
            role='مدير'
        )
        db.session.add(initial_admin)
        db.session.commit()
        print("تم إنشاء حساب الأدمن الافتراضي")

# ديكور JWT
def jwt_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        token = request.headers.get('Authorization')
        if token and token.startswith('Bearer '):
            token = token.split(" ")[1]
        else:
            return jsonify({'message': 'Missing or invalid token'}), 401

        try:
            data = jwt.decode(token, app.config['SECRET_KEY'], algorithms=['HS256'])
        except jwt.ExpiredSignatureError:
            return jsonify({'message': 'Token expired'}), 401
        except jwt.InvalidTokenError:
            return jsonify({'message': 'Invalid token'}), 401

        return f(user_data=data, *args, **kwargs)
    return decorated_function

# إنشاء JWT
def create_jwt_token(user):
    payload = {
        'user_id': user.id,
        'username': user.username,
        'role': user.role,
        'exp': datetime.datetime.utcnow() + datetime.timedelta(hours=2)
    }
    token = jwt.encode(payload, app.config['SECRET_KEY'], algorithm='HS256')
    return token

@app.route('/')
def index():
    return render_template('index.html')

df_classement = pd.read_excel("Classeur1.xlsx", sheet_name="20241231.ASBA.ENGAGEMENTS")
df_classement['SECTEUR'] = df_classement['SECTEUR'].str.strip()
secteurs = sorted(df_classement['SECTEUR'].dropna().unique())

classement_template = '''
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
    <meta charset="UTF-8">
    <title>عرض حسب القطاع</title>
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <link href="https://fonts.googleapis.com/css2?family=Cairo&display=swap" rel="stylesheet">
    <style>
        body {
            margin: 0;
            font-family: 'Cairo', sans-serif;
            background: linear-gradient(135deg, #0C1833, #15294f);
            display: flex;
            justify-content: center;
            align-items: flex-start;
            min-height: 100vh;
            padding: 40px 20px;
            direction: rtl;
        }
        .admin-container {
            background-color: #fff;
            padding: 40px;
            border-radius: 20px;
            width: 100%;
            max-width: 1300px;
            box-shadow: 0 8px 20px rgba(0, 0, 0, 0.3);
        }
        .admin-box h1 {
            color: #0C1833;
            font-size: 32px;
            margin-bottom: 30px;
            text-align: center;
        }
        .btn {
            display: inline-block;
            padding: 12px 22px;
            margin: 8px 5px;
            background-color: #F15A29;
            color: white;
            text-decoration: none;
            border-radius: 12px;
            font-size: 16px;
            font-weight: bold;
            transition: background 0.3s, transform 0.2s;
            box-shadow: 0 4px 10px rgba(0, 0, 0, 0.2);
        }
        .btn:hover {
            background-color: #d84e22;
            transform: scale(1.03);
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin-top: 30px;
            font-size: 14px;
        }
        th, td {
            border: 1px solid #ddd;
            padding: 12px 10px;
            text-align: center;
        }
        th {
            background-color: #F15A29;
            color: white;
        }
        tr:nth-child(even) {
            background-color: #f9f9f9;
        }
        h2 {
            color: #0C1833;
            text-align: center;
            margin-top: 40px;
        }
        @media (max-width: 768px) {
            .btn {
                font-size: 14px;
                padding: 10px 16px;
            }
            th, td {
                font-size: 12px;
            }
        }
    </style>
</head>
<body>
    <div class="admin-container">
        <div class="admin-box">
            <h1>اختر قطاعاً لعرض المعلومات</h1>
            <div style="text-align:center;">
                {% for secteur in secteurs %}
                    <a href="/classement?secteur={{ secteur }}" class="btn">{{ secteur }}</a>
                {% endfor %}
            </div>
            {% if selected %}
                <h2>القطاع المختار: {{ selected }}</h2>
                <div style="overflow-x:auto;">
                    <table>
                        <thead>
                            <tr>
                                {% for col in data.columns %}
                                    <th>{{ col }}</th>
                                {% endfor %}
                            </tr>
                        </thead>
                        <tbody>
                            {% for _, row in data.iterrows() %}
                                <tr>
                                    {% for item in row %}
                                        <td>{{ item }}</td>
                                    {% endfor %}
                                </tr>
                            {% endfor %}
                        </tbody>
                    </table>
                </div>
            {% endif %}
        </div>
    </div>
</body>
</html>
'''

@app.route('/classement')
def classement():
    selected_secteur = request.args.get('secteur')

    if selected_secteur and selected_secteur != "all":
        filtered_data = df_classement[df_classement['SECTEUR'] == selected_secteur]
    else:
        filtered_data = df_classement.copy()

    table_data = filtered_data.values.tolist()
    columns = filtered_data.columns.tolist()

    return render_template_string(
        classement_template,
        secteurs=secteurs,
        selected=selected_secteur,
        data=filtered_data,
        columns=columns
    )



# تسجيل دخول المدير
@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        email = request.form.get('email')
        password = request.form.get('password')
        user = User.query.filter_by(email=email).first()
        if user and check_password_hash(user.password, password) and user.role == 'مدير':
            session['user'] = user.username
            session['role'] = user.role
            flash('تم تسجيل الدخول كمدير بنجاح!', 'success')
            return redirect(url_for('dashboard'))
        else:
            flash('بيانات الدخول غير صحيحة أو ليس لديك صلاحية المدير!', 'error')
    return render_template('login.html')

# تسجيل دخول مستخدم عادي
@app.route('/login_user', methods=['GET', 'POST'])
def login_user():
    if request.method == 'GET':
        return render_template('login_user.html')
    
    data = request.get_json()
    username = data.get('username')
    password = data.get('password')
    user = User.query.filter_by(username=username).first()
    if user and check_password_hash(user.password, password) and user.role != 'مدير':
        token = create_jwt_token(user)
        return jsonify({'message': 'تم تسجيل الدخول كمستخدم', 'token': token}), 200
    else:
        return jsonify({'message': 'بيانات الدخول غير صحيحة!'}), 401

# لوحة تحكم المدير
@app.route('/dashboard', methods=['GET', 'POST'])
def dashboard():
    if 'user' not in session or session.get('role') != 'مدير':
        flash('ليس لديك صلاحية الدخول لهذه الصفحة', 'error')
        return redirect(url_for('login'))

    if request.method == 'POST':
        fullname = request.form.get('fullname')
        email = request.form.get('email')
        username = request.form.get('username')
        password = request.form.get('password')
        role = request.form.get('role')

        existing_user = User.query.filter(
            (User.email == email) | (User.username == username)
        ).first()

        if existing_user:
            flash('البريد الإلكتروني أو اسم المستخدم مستخدم مسبقًا!', 'error')
        else:
            new_user = User(
                fullname=fullname,
                email=email,
                username=username,
                password=generate_password_hash(password),
                role=role
            )
            db.session.add(new_user)
            db.session.commit()
            flash('تم إنشاء الحساب بنجاح!', 'success')

    users = User.query.all()
    return render_template('dashboard.html', users=users)

# واجهة المستخدم
@app.route('/dashboard_user')
def dashboard_user_loader():
    return render_template('dashboard_user_loader.html')

@app.route('/logout')
def logout():
    session.clear()  # أو استخدام أي طريقة لإزالة المستخدم من الجلسة
    return redirect(url_for('login'))  # أو أي صفحة رئيسية

@app.route('/api/dashboard_user')
@jwt_required
def protected_dashboard_user(user_data):
    return render_template('dashboard_user.html', user=user_data)

@app.route('/excel')
def excel():
    return render_template('excel.html')


@app.route('/generate_excel', methods=['POST'])
def generate_excel():
    try:
        if not os.path.exists('static'):
            os.mkdir('static')

        filename = 'static/resulttt.xlsx'

        create_excel_file_with_new_titles(filename)
        time.sleep(0.5)

        # ✅ احفظ مسار التقرير في الجلسة (أو يمكنك تجاهله إذا ثابت)
        session['report_generated'] = True

        # ✅ اذهب إلى صفحة التقرير
        return redirect(url_for('rapport'))

    except Exception as e:
        return f"حدث خطأ أثناء توليد الملف: {e}"

    
@app.route('/rapport')
def rapport():
    return render_template('rapport.html') 

@app.route('/rapportt', methods=['POST'])
def rapportt():
    # حذف شرط الجلسة بالكامل
    # if 'user' not in session:
    #     return redirect(url_for('login'))
    
    file_generated = request.files.get('generated_excel')
    file_dataset = request.files.get('past_dataset')
    scenario = request.form.get('scenario')

    if not file_generated or not file_dataset or not scenario:
        return render_template('rapport.html', report_html="<p style='color:red'>يرجى تحميل الملفين واختيار سيناريو.</p>", selected_scenario=None)

    filename_generated = secure_filename(file_generated.filename)
    path_generated = os.path.join(app.config['UPLOAD_FOLDER'], filename_generated)
    file_generated.save(path_generated)

    filename_dataset = secure_filename(file_dataset.filename)
    path_dataset = os.path.join(app.config['UPLOAD_FOLDER'], filename_dataset)
    file_dataset.save(path_dataset)

    try:
        report_html = generate_report(scenario, path_dataset, path_generated)
    except Exception as e:
        report_html = f"<p style='color:red'>خطأ أثناء إنشاء التقرير: {e}</p>"

    # حذف الملفات المؤقتة
    try:
        os.remove(path_generated)
        os.remove(path_dataset)
    except Exception:
        pass

    return render_template('rapport.html', report_html=report_html, selected_scenario=scenario)
    
@app.route('/dashboardd')
def dashboardd():
    # مؤقتًا لتعطيل شرط الجلسة
    # if 'user' not in session:
    #     return redirect(url_for('login'))
    return render_template('dashboard_risk_management.html')



# تشغيل السيرفر
if __name__ == '__main__':
    with app.app_context():
        create_tables()
    app.run(debug=True)
