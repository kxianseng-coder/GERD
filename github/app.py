# -*- coding: utf-8 -*-
"""
减重代谢手术围术期GERD评估系统
Flask + SQLite + 登录鉴权 + 自动评分

部署方式:
  1. python app.py  (开发模式)
  2. waitress + nginx  (生产模式)
  3. Docker 部署
"""
import os
import sys
import functools
from datetime import datetime, timedelta
from io import BytesIO

from flask import (Flask, render_template, request, redirect,
                   url_for, flash, send_file, jsonify, session, g)
from flask_sqlalchemy import SQLAlchemy
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from werkzeug.security import check_password_hash, generate_password_hash

sys.stdout.reconfigure(encoding='utf-8') if hasattr(sys.stdout, 'reconfigure') else None

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'gerd-bariatric-2024-secure-key-change-in-production')
app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get('DATABASE_URL',
    f'sqlite:///{os.path.join(BASE_DIR, "gerd_data.db")}')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(hours=8)

db = SQLAlchemy(app)

# ===========================
# 管理员账号
# ===========================
ADMIN_USER = os.environ.get('ADMIN_USER', 'SXBQEYY')
ADMIN_PASS = os.environ.get('ADMIN_PASS', 'JZDXWK')
ADMIN_HASH = generate_password_hash(ADMIN_PASS)


# ===========================
# 数据库模型
# ===========================
class SurveyRecord(db.Model):
    __tablename__ = 'survey_records'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    name = db.Column(db.String(50), nullable=False)
    hospital_id = db.Column(db.String(50), default='')
    phone = db.Column(db.String(20), default='')
    gender = db.Column(db.String(4), default='')
    birth_date = db.Column(db.String(20), default='')
    height = db.Column(db.Float, default=0.0)
    weight = db.Column(db.Float, default=0.0)
    bmi = db.Column(db.Float, default=0.0)
    assessment_point = db.Column(db.String(30), default='')
    surgery_type = db.Column(db.String(50), default='')
    gerd_history = db.Column(db.String(30), default='')
    gastroscopy_done = db.Column(db.String(10), default='')
    gastroscopy_result = db.Column(db.String(30), default='')
    hiatal_hernia = db.Column(db.String(20), default='')
    ppi_history = db.Column(db.String(30), default='')
    current_ppi = db.Column(db.String(20), default='')
    rdq_hb_freq = db.Column(db.Integer, default=0)
    rdq_hb_sev = db.Column(db.Integer, default=0)
    rdq_rg_freq = db.Column(db.Integer, default=0)
    rdq_rg_sev = db.Column(db.Integer, default=0)
    rdq_ep_freq = db.Column(db.Integer, default=0)
    rdq_ep_sev = db.Column(db.Integer, default=0)
    rdq_hb_sleep = db.Column(db.Integer, default=0)
    rdq_rg_sleep = db.Column(db.Integer, default=0)
    rdq_otc = db.Column(db.Integer, default=0)
    gq_heartburn = db.Column(db.Integer, default=0)
    gq_regurg = db.Column(db.Integer, default=0)
    gq_epigastric = db.Column(db.Integer, default=0)
    gq_nausea = db.Column(db.Integer, default=0)
    gq_sleep = db.Column(db.Integer, default=0)
    gq_medication = db.Column(db.Integer, default=0)
    rdq_total = db.Column(db.Integer, default=0)
    gerdq_total = db.Column(db.Integer, default=0)
    gerdq_conclusion = db.Column(db.String(50), default='')
    rdq_conclusion = db.Column(db.String(30), default='')
    postop_reflux = db.Column(db.String(30), default='')
    postop_gastroscopy = db.Column(db.String(10), default='')
    postop_gastroscopy_result = db.Column(db.String(30), default='')
    current_medication = db.Column(db.String(30), default='')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    ip_address = db.Column(db.String(45), default='')

    @property
    def bmi_value(self):
        if self.height and self.weight and self.height > 0:
            return round(self.weight / ((self.height / 100) ** 2), 1)
        return 0.0

    @property
    def rdq_symptom_total(self):
        return (self.rdq_hb_freq + self.rdq_hb_sev +
                self.rdq_rg_freq + self.rdq_rg_sev +
                self.rdq_ep_freq + self.rdq_ep_sev)

    @property
    def rdq_extended_total(self):
        return self.rdq_symptom_total + self.rdq_hb_sleep + self.rdq_rg_sleep + self.rdq_otc

    @property
    def gerdq_calculated(self):
        positive = self.gq_heartburn + self.gq_regurg + self.gq_sleep + self.gq_medication
        negative = (3 - self.gq_epigastric) + (3 - self.gq_nausea)
        return positive + negative

    @property
    def gerdq_level(self):
        s = self.gerdq_total or self.gerdq_calculated
        if s <= 7: return 'GERD可能性低'
        elif s <= 10: return 'GERD可能性中等,建议进一步检查'
        return 'GERD可能性高,强烈建议胃镜检查及规范治疗'

    @property
    def rdq_level(self):
        s = self.rdq_total or self.rdq_extended_total
        if self.rdq_symptom_total >= 12:
            return 'RDQ筛查阳性,需临床进一步评估'
        return 'RDQ筛查阴性'


# ===========================
# 登录鉴权装饰器
# ===========================
def login_required(f):
    @functools.wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('admin_logged_in'):
            return redirect(url_for('login_page', next=request.path))
        return f(*args, **kwargs)
    return decorated


# ===========================
# 辅助函数
# ===========================
def safe_int(val, default=0):
    try: return int(val)
    except: return default

def safe_float(val, default=0.0):
    try: return float(val)
    except: return default


# ===========================
# 路由 - 公开页面
# ===========================
@app.route('/')
def index():
    total = SurveyRecord.query.count()
    return render_template('index.html', total=total)


@app.route('/questionnaire')
def questionnaire():
    return render_template('questionnaire.html')


@app.route('/submit', methods=['POST'])
def submit():
    try:
        r = SurveyRecord()
        r.name = request.form.get('name', '').strip()
        r.hospital_id = request.form.get('hospital_id', '').strip()
        r.phone = request.form.get('phone', '').strip()
        r.gender = request.form.get('gender', '')
        r.birth_date = request.form.get('birth_date', '')
        r.height = safe_float(request.form.get('height'))
        r.weight = safe_float(request.form.get('weight'))
        r.bmi = r.bmi_value
        r.assessment_point = request.form.get('assessment_point', '')
        r.surgery_type = request.form.get('surgery_type', '')
        r.gerd_history = request.form.get('gerd_history', '')
        r.gastroscopy_done = request.form.get('gastroscopy_done', '')
        r.gastroscopy_result = request.form.get('gastroscopy_result', '')
        r.hiatal_hernia = request.form.get('hiatal_hernia', '')
        r.ppi_history = request.form.get('ppi_history', '')
        r.current_ppi = request.form.get('current_ppi', '')
        r.rdq_hb_freq = safe_int(request.form.get('rdq_hb_freq'))
        r.rdq_hb_sev = safe_int(request.form.get('rdq_hb_sev'))
        r.rdq_rg_freq = safe_int(request.form.get('rdq_rg_freq'))
        r.rdq_rg_sev = safe_int(request.form.get('rdq_rg_sev'))
        r.rdq_ep_freq = safe_int(request.form.get('rdq_ep_freq'))
        r.rdq_ep_sev = safe_int(request.form.get('rdq_ep_sev'))
        r.rdq_hb_sleep = safe_int(request.form.get('rdq_hb_sleep'))
        r.rdq_rg_sleep = safe_int(request.form.get('rdq_rg_sleep'))
        r.rdq_otc = safe_int(request.form.get('rdq_otc'))
        r.gq_heartburn = safe_int(request.form.get('gq_heartburn'))
        r.gq_regurg = safe_int(request.form.get('gq_regurg'))
        r.gq_epigastric = safe_int(request.form.get('gq_epigastric'))
        r.gq_nausea = safe_int(request.form.get('gq_nausea'))
        r.gq_sleep = safe_int(request.form.get('gq_sleep'))
        r.gq_medication = safe_int(request.form.get('gq_medication'))
        r.rdq_total = r.rdq_extended_total
        r.gerdq_total = r.gerdq_calculated
        r.gerdq_conclusion = r.gerdq_level
        r.rdq_conclusion = r.rdq_level
        r.postop_reflux = request.form.get('postop_reflux', '')
        r.postop_gastroscopy = request.form.get('postop_gastroscopy', '')
        r.postop_gastroscopy_result = request.form.get('postop_gastroscopy_result', '')
        r.current_medication = request.form.get('current_medication', '')
        r.ip_address = request.remote_addr or ''
        r.created_at = datetime.utcnow()
        db.session.add(r)
        db.session.commit()
        return redirect(url_for('result_page', record_id=r.id))
    except Exception as e:
        db.session.rollback()
        flash(f'提交失败: {str(e)}', 'error')
        return redirect(url_for('questionnaire'))


@app.route('/result/<int:record_id>')
def result_page(record_id):
    record = db.session.get(SurveyRecord, record_id)
    if not record:
        flash('记录不存在', 'error')
        return redirect(url_for('questionnaire'))
    return render_template('result.html', r=record)


# ===========================
# 登录
# ===========================
@app.route('/login', methods=['GET', 'POST'])
def login_page():
    if request.method == 'POST':
        username = request.form.get('username', '')
        password = request.form.get('password', '')
        if username == ADMIN_USER and password == ADMIN_PASS:
            session['admin_logged_in'] = True
            session.permanent = True
            next_url = request.args.get('next', url_for('admin'))
            return redirect(next_url)
        flash('用户名或密码错误', 'error')
    return render_template('login.html')


@app.route('/logout')
def logout():
    session.pop('admin_logged_in', None)
    return redirect(url_for('index'))


# ===========================
# 路由 - 管理员页面 (需登录)
# ===========================
@app.route('/admin')
@login_required
def admin():
    from sqlalchemy import func
    page = request.args.get('page', 1, type=int)
    search = request.args.get('search', '').strip()
    per_page = 20

    query = SurveyRecord.query.order_by(SurveyRecord.created_at.desc())
    if search:
        query = query.filter(
            (SurveyRecord.name.contains(search)) |
            (SurveyRecord.hospital_id.contains(search)) |
            (SurveyRecord.phone.contains(search))
        )
    pagination = query.paginate(page=page, per_page=per_page, error_out=False)
    records = pagination.items

    # 统计
    total = SurveyRecord.query.count()
    gq_low = SurveyRecord.query.filter(SurveyRecord.gerdq_total <= 7).count()
    gq_mid = SurveyRecord.query.filter(SurveyRecord.gerdq_total.between(8, 10)).count()
    gq_high = SurveyRecord.query.filter(SurveyRecord.gerdq_total >= 11).count()
    rdq_pos = SurveyRecord.query.filter(SurveyRecord.rdq_total >= 12).count()
    rdq_neg = total - rdq_pos
    avg_rdq = db.session.query(func.avg(SurveyRecord.rdq_total)).scalar() or 0
    avg_gerdq = db.session.query(func.avg(SurveyRecord.gerdq_total)).scalar() or 0

    points = db.session.query(
        SurveyRecord.assessment_point,
        func.count(SurveyRecord.id),
        func.avg(SurveyRecord.gerdq_total),
        func.avg(SurveyRecord.rdq_total)
    ).filter(SurveyRecord.assessment_point != '').group_by(SurveyRecord.assessment_point).all()

    surgeries = db.session.query(
        SurveyRecord.surgery_type,
        func.count(SurveyRecord.id),
        func.avg(SurveyRecord.gerdq_total),
        func.avg(SurveyRecord.rdq_total)
    ).filter(SurveyRecord.surgery_type != '').group_by(SurveyRecord.surgery_type).all()

    refluxes = db.session.query(
        SurveyRecord.postop_reflux,
        func.count(SurveyRecord.id)
    ).filter(SurveyRecord.postop_reflux != '').group_by(SurveyRecord.postop_reflux).all()

    stats = {
        'total': total, 'gq_low': gq_low, 'gq_mid': gq_mid, 'gq_high': gq_high,
        'rdq_pos': rdq_pos, 'rdq_neg': rdq_neg,
        'avg_rdq': round(avg_rdq, 1), 'avg_gerdq': round(avg_gerdq, 1),
        'points': [{'name': p[0], 'count': p[1], 'gq': round(p[2] or 0, 1), 'rdq': round(p[3] or 0, 1)} for p in points],
        'surgeries': [{'name': s[0], 'count': s[1], 'gq': round(s[2] or 0, 1), 'rdq': round(s[3] or 0, 1)} for s in surgeries],
        'refluxes': [{'name': r[0], 'count': r[1]} for r in refluxes],
    }

    return render_template('admin.html',
                           records=records, pagination=pagination,
                           search=search, stats=stats)


@app.route('/admin/export')
@login_required
def admin_export():
    records = SurveyRecord.query.order_by(SurveyRecord.created_at.desc()).all()
    wb = Workbook()
    ws = wb.active
    ws.title = 'GERD数据'
    headers = [
        'ID', '姓名', '住院号', '手机', '性别', '出生日期',
        '身高cm', '体重kg', 'BMI', '评估时间点', '手术方式',
        'GERD诊断史', '胃镜', '胃镜结果', '裂孔疝', '抑酸药史', 'PPI现状',
        'RDQ烧心频率', 'RDQ烧心程度', 'RDQ反流频率', 'RDQ反流程度',
        'RDQ上腹痛频率', 'RDQ上腹痛程度', '烧心睡眠', '反流睡眠', 'OTC用药',
        'GQ烧心', 'GQ反流', 'GQ上腹痛', 'GQ恶心', 'GQ睡眠', 'GQ用药',
        'RDQ总分', 'GerdQ总分', 'GerdQ结论', 'RDQ结论',
        '术后反流', '术后胃镜', '术后胃镜结果', '用药方案', '提交时间', 'IP'
    ]
    ws.append(headers)
    header_font = Font(bold=True, color='FFFFFF', size=11)
    header_fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                         top=Side(style='thin'), bottom=Side(style='thin'))
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=i); c.font = header_font; c.fill = header_fill
        c.alignment = Alignment(horizontal='center'); c.border = thin_border
    for idx, r in enumerate(records, 1):
        row = [idx, r.name, r.hospital_id, r.phone, r.gender, r.birth_date,
               r.height, r.weight, r.bmi, r.assessment_point, r.surgery_type,
               r.gerd_history, r.gastroscopy_done, r.gastroscopy_result,
               r.hiatal_hernia, r.ppi_history, r.current_ppi,
               r.rdq_hb_freq, r.rdq_hb_sev, r.rdq_rg_freq, r.rdq_rg_sev,
               r.rdq_ep_freq, r.rdq_ep_sev, r.rdq_hb_sleep, r.rdq_rg_sleep, r.rdq_otc,
               r.gq_heartburn, r.gq_regurg, r.gq_epigastric, r.gq_nausea,
               r.gq_sleep, r.gq_medication,
               r.rdq_total, r.gerdq_total, r.gerdq_conclusion, r.rdq_conclusion,
               r.postop_reflux, r.postop_gastroscopy, r.postop_gastroscopy_result,
               r.current_medication,
               r.created_at.strftime('%Y-%m-%d %H:%M') if r.created_at else '',
               r.ip_address]
        ws.append(row)
        for cell in ws[idx + 1]: cell.border = thin_border
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    for i, w in enumerate([5,10,12,14,6,12,8,8,7,14,28,16,6,18,14,18,14,
                           14,14,14,14,14,14,14,14,12,12,12,12,12,12,
                           8,8,32,26,26,12,20,16,18,12], 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    output = BytesIO(); wb.save(output); output.seek(0)
    return send_file(output, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True,
                     download_name=f'GERD_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx')


@app.route('/admin/delete/<int:record_id>', methods=['POST'])
@login_required
def admin_delete(record_id):
    record = db.session.get(SurveyRecord, record_id)
    if record:
        db.session.delete(record); db.session.commit()
        return jsonify({'status': 'ok'})
    return jsonify({'status': 'error', 'msg': '记录不存在'}), 404


# ===========================
# 创建表 + 启动
# ===========================
with app.app_context():
    db.create_all()

if __name__ == '__main__':
    print('\n' + '=' * 50)
    print('  GERD评估系统')
    print('  http://127.0.0.1:5000')
    print('  管理后台: /admin  (需登录)')
    print('=' * 50 + '\n')
    app.run(debug=False, host='0.0.0.0', port=5000)
