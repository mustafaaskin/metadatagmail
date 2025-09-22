from flask import Flask, render_template, request, redirect, url_for, flash, jsonify
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime, date, time as dtime
import csv
import io
import os

# NEW: xlsx desteği için
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel as ox_from_excel

app = Flask(__name__)
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'your-secret-key-here')
app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get('DATABASE_URL', 'sqlite:///data_catalog.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50 MB

db = SQLAlchemy(app)

class DataFile(db.Model):
    __tablename__ = 'data_file'
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(200), nullable=False)
    file_type = db.Column(db.String(50), nullable=False)
    subject = db.Column(db.String(100), nullable=False)
    project = db.Column(db.String(150), nullable=True)
    source = db.Column(db.String(100), nullable=False)
    drive_path = db.Column(db.String(500), nullable=False)
    drive_link = db.Column(db.String(500), nullable=True)
    description = db.Column(db.Text, nullable=True)
    tags = db.Column(db.String(500), nullable=True)
    upload_date = db.Column(db.DateTime, default=datetime.utcnow)
    last_modified = db.Column(db.DateTime, default=datetime.utcnow)
    file_size = db.Column(db.String(20), nullable=True)
    status = db.Column(db.String(20), default='active')

class Tag(db.Model):
    __tablename__ = 'tag'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), unique=True, nullable=False)
    created_date = db.Column(db.DateTime, default=datetime.utcnow)

def save_tags(tag_string: str) -> None:
    if not tag_string:
        return
    tags = [t.strip() for t in tag_string.split(',') if t.strip()]
    for tag_name in tags:
        if not Tag.query.filter_by(name=tag_name).first():
            db.session.add(Tag(name=tag_name))
    try:
        db.session.commit()
    except Exception:
        db.session.rollback()

def parse_dt(value):
    """CSV metni, ISO metni, Excel datetime objesi veya Excel seri sayısı olabilir."""
    if not value and value != 0:
        return None
    try:
        # Excel datetime objesi
        if isinstance(value, datetime):
            return value
        if isinstance(value, date):
            return datetime.combine(value, dtime())
        # Excel seri numarası
        if isinstance(value, (int, float)):
            try:
                return ox_from_excel(value)
            except Exception:
                pass
        # Metin ise ISO vb.
        v = str(value).strip()
        if not v:
            return None
        if v.endswith('Z'):
            v = v.replace('Z', '+00:00')
        return datetime.fromisoformat(v)
    except Exception:
        return None

def path_to_subject_project(path: str):
    if not isinstance(path, str):
        return '', ''
    segs = [s for s in path.split('/') if s]
    if not segs:
        return '', ''
    subject = segs[0]
    project = segs[-1] if len(segs) > 1 else ''
    if project == subject:
        project = ''
    return subject, project

@app.route('/')
def index():
    total_files = DataFile.query.filter_by(status='active').count()
    recent_files = (DataFile.query.filter_by(status='active')
                    .order_by(DataFile.upload_date.desc()).limit(10).all())
    file_types = db.session.query(DataFile.file_type, db.func.count(DataFile.id))\
        .filter_by(status='active').group_by(DataFile.file_type).all()
    subjects = db.session.query(DataFile.subject, db.func.count(DataFile.id))\
        .filter_by(status='active').group_by(DataFile.subject).limit(10).all()
    return render_template('dashboard.html',
                           total_files=total_files,
                           recent_files=recent_files,
                           file_types=file_types,
                           subjects=subjects)

@app.route('/add_data', methods=['GET', 'POST'])
def add_data():
    if request.method == 'POST':
        new_file = DataFile(
            filename=request.form['filename'],
            file_type=request.form['file_type'],
            subject=request.form['subject'],
            project=request.form.get('project') or None,
            source=request.form['source'],
            drive_path=request.form['drive_path'],
            drive_link=request.form.get('drive_link') or None,
            description=request.form.get('description') or None,
            tags=request.form.get('tags') or None,
            file_size=request.form.get('file_size') or None
        )
        try:
            db.session.add(new_file)
            db.session.commit()
            if new_file.tags:
                save_tags(new_file.tags)
            flash('Veri başarıyla eklendi!', 'success')
            return redirect(url_for('view_data'))
        except Exception as e:
            db.session.rollback()
            flash(f'Hata oluştu: {e}', 'error')
    return render_template('add_data.html')

@app.route('/data')
def view_data():
    page = request.args.get('page', 1, type=int)
    search = request.args.get('search', '')
    subject_filter = request.args.get('subject', '')
    file_type_filter = request.args.get('file_type', '')
    project_filter = request.args.get('project', '')

    query = DataFile.query.filter_by(status='active')

    if search:
        query = query.filter(
            db.or_(
                DataFile.filename.ilike(f"%{search}%"),
                DataFile.description.ilike(f"%{search}%"),
                DataFile.tags.ilike(f"%{search}%"),
                DataFile.subject.ilike(f"%{search}%"),
            )
        )
    if subject_filter:
        query = query.filter(DataFile.subject == subject_filter)
    if file_type_filter:
        query = query.filter(DataFile.file_type == file_type_filter)
    if project_filter:
        query = query.filter(DataFile.project == project_filter)

    files = query.order_by(DataFile.upload_date.desc()).paginate(page=page, per_page=20, error_out=False)

    subjects = db.session.query(DataFile.subject).filter_by(status='active').distinct().all()
    file_types = db.session.query(DataFile.file_type).filter_by(status='active').distinct().all()
    projects = db.session.query(DataFile.project).filter_by(status='active').filter(DataFile.project.isnot(None)).distinct().all()

    return render_template('data_list.html',
                           files=files,
                           subjects=[s[0] for s in subjects],
                           file_types=[f[0] for f in file_types],
                           projects=[p[0] for p in projects if p[0]],
                           current_search=search,
                           current_subject=subject_filter,
                           current_file_type=file_type_filter,
                           current_project=project_filter)

@app.route('/data/<int:id>')
def data_detail(id):
    data_file = DataFile.query.get_or_404(id)
    return render_template('data_detail.html', file=data_file)

@app.route('/data/<int:id>/edit', methods=['GET', 'POST'])
def edit_data(id):
    data_file = DataFile.query.get_or_404(id)
    if request.method == 'POST':
        data_file.filename = request.form['filename']
        data_file.file_type = request.form['file_type']
        data_file.subject = request.form['subject']
        data_file.project = request.form.get('project') or None
        data_file.source = request.form['source']
        data_file.drive_path = request.form['drive_path']
        data_file.drive_link = request.form.get('drive_link') or None
        data_file.description = request.form.get('description') or None
        data_file.tags = request.form.get('tags') or None
        data_file.file_size = request.form.get('file_size') or None
        data_file.last_modified = datetime.utcnow()
        try:
            db.session.commit()
            if data_file.tags:
                save_tags(data_file.tags)
            flash('Veri başarıyla güncellendi!', 'success')
            return redirect(url_for('data_detail', id=id))
        except Exception as e:
            db.session.rollback()
            flash(f'Hata oluştu: {e}', 'error')
    return render_template('edit_data.html', file=data_file)

@app.route('/data/<int:id>/delete', methods=['POST'])
def delete_data(id):
    data_file = DataFile.query.get_or_404(id)
    data_file.status = 'deleted'
    try:
        db.session.commit()
        flash('Veri başarıyla silindi!', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Hata oluştu: {e}', 'error')
    return redirect(url_for('view_data'))

def _normalize_header(h):
    return (str(h or '').strip()
            .replace('\u00a0', ' ')  # non-breaking space ihtimali
            .lower())

def _row_value(row_map, key, default=''):
    return (row_map.get(key) or '').strip() if isinstance(row_map.get(key), str) else row_map.get(key, default)

def _insert_row(row_map):
    """CSV/XLSX'ten gelen tek satırı veritabanına ekler."""
    filename = (_row_value(row_map, 'filename') or '').strip()
    if not filename:
        return False

    file_type = (_row_value(row_map, 'file_type') or 'folder').strip()
    subject = (_row_value(row_map, 'subject') or '').strip()
    drive_path = (_row_value(row_map, 'drive_path') or '').strip()

    if not subject:
        s, _p = path_to_subject_project(drive_path)
        subject = s or 'GENEL'

    project = (_row_value(row_map, 'project') or None) or None
    source = (_row_value(row_map, 'source') or 'Google Drive').strip()
    drive_link = (_row_value(row_map, 'drive_link') or None) or None
    description = (_row_value(row_map, 'description') or None) or None
    tags = (_row_value(row_map, 'tags') or None) or None
    file_size = (_row_value(row_map, 'file_size') or None) or None
    status = (_row_value(row_map, 'status') or 'active').strip()

    upload_date = parse_dt(_row_value(row_map, 'upload_date'))
    last_modified = parse_dt(_row_value(row_map, 'last_modified'))

    df = DataFile(
        filename=filename,
        file_type=file_type,
        subject=subject,
        project=project,
        source=source,
        drive_path=drive_path,
        drive_link=drive_link,
        description=description,
        tags=tags,
        file_size=file_size,
        status=status,
        upload_date=upload_date or datetime.utcnow(),
        last_modified=last_modified or datetime.utcnow(),
    )
    db.session.add(df)
    return True

@app.route('/bulk_import', methods=['GET', 'POST'])
def bulk_import():
    if request.method == 'GET':
        return render_template('bulk_import.html')

    file = request.files.get('file')
    if not file:
        flash('Dosya seçilmedi.', 'error')
        return redirect(url_for('bulk_import'))

    fname = (file.filename or '').lower()
    if not (fname.endswith('.csv') or fname.endswith('.xlsx')):
        flash('Lütfen .csv veya .xlsx uzantılı dosya yükleyin.', 'error')
        return redirect(url_for('bulk_import'))

    inserted = 0

    try:
        if fname.endswith('.csv'):
            # CSV OKUMA
            content = file.stream.read()
            try:
                text = content.decode('utf-8')
            except UnicodeDecodeError:
                text = content.decode('cp1254')
            reader = csv.DictReader(io.StringIO(text))
            if not reader.fieldnames:
                flash("CSV başlıkları okunamadı.", 'error')
                return redirect(url_for('bulk_import'))

            for row in reader:
                # başlıkları normalize et
                norm = { _normalize_header(k): v for k, v in row.items() }
                if _insert_row(norm):
                    inserted += 1

        else:
            # XLSX OKUMA
            wb = load_workbook(file, data_only=True, read_only=True)
            ws = wb.active
            headers = []
            for cell in ws[1]:
                headers.append(_normalize_header(cell.value))
            if not headers:
                flash("Excel başlık satırı bulunamadı.", 'error')
                return redirect(url_for('bulk_import'))

            # 'id' gibi kullanılmayan sütunlar olabilir; sorun değil
            for r in ws.iter_rows(min_row=2, values_only=True):
                row_map = {headers[i]: r[i] for i in range(min(len(headers), len(r)))}
                if _insert_row(row_map):
                    inserted += 1

        db.session.commit()
        if inserted:
            flash(f'{inserted} kayıt başarıyla içe aktarıldı.', 'success')
        else:
            flash('Uygun satır bulunamadı.', 'warning')

    except Exception as e:
        db.session.rollback()
        flash(f'İçe aktarma hatası: {e}', 'error')

    return redirect(url_for('view_data'))

@app.route('/api/search_suggestions')
def search_suggestions():
    q = (request.args.get('q') or '').strip()
    if len(q) < 2:
        return jsonify([])
    suggestions = []
    files = (DataFile.query
             .filter(DataFile.status == 'active', DataFile.filename.ilike(f"%{q}%"))
             .limit(5).all())
    for f in files:
        suggestions.append({'value': f.filename, 'type': 'filename', 'label': f"📄 {f.filename}"})
    subjects = (db.session.query(DataFile.subject)
                .filter(DataFile.status == 'active', DataFile.subject.ilike(f"%{q}%"))
                .distinct().limit(3).all())
    for s in subjects:
        suggestions.append({'value': s[0], 'type': 'subject', 'label': f"📁 {s[0]}"})
    return jsonify(suggestions[:10])

@app.route('/stats')
def stats():
    total_files = DataFile.query.filter_by(status='active').count()
    file_type_stats = db.session.query(DataFile.file_type, db.func.count(DataFile.id))\
        .filter_by(status='active').group_by(DataFile.file_type).all()
    subject_stats = db.session.query(DataFile.subject, db.func.count(DataFile.id))\
        .filter_by(status='active').group_by(DataFile.subject).all()
    source_stats = db.session.query(DataFile.source, db.func.count(DataFile.id))\
        .filter_by(status='active').group_by(DataFile.source).all()
    monthly_stats = db.session.query(
        db.func.strftime('%Y-%m', DataFile.upload_date).label('month'),
        db.func.count(DataFile.id).label('count')
    ).filter_by(status='active').group_by('month').order_by('month').all()
    return render_template('stats.html',
                           total_files=total_files,
                           file_type_stats=file_type_stats,
                           subject_stats=subject_stats,
                           source_stats=source_stats,
                           monthly_stats=monthly_stats)

@app.route('/healthz')
def healthz():
    return {'status': 'ok'}

if __name__ == '__main__':
    with app.app_context():
        db.create_all()
    app.run(debug=True)
