import os
import re
import uuid
import json
from datetime import datetime

from flask import (
    Flask, render_template, request, jsonify,
    send_file, redirect, url_for, flash, session
)
from werkzeug.utils import secure_filename
import openpyxl

from database import init_db, get_db
from pdf_generator import generate_order_pdf, OUTPUT_DIR as PDF_OUTPUT_DIR
from ocr_helper import ocr_recognize

app = Flask(__name__)
app.secret_key = 'shipping-system-secret-key-2024'
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'bmp', 'xlsx', 'xls'}

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
init_db()


@app.context_processor
def inject_now():
    return {'now': datetime.now}


@app.context_processor
def utility_processor():
    return {
        'len': len,
        'str': str,
        'int': int,
        'float': float,
        'list': list,
        'dict': dict,
    }


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def json_response(success=True, message='', data=None, **kwargs):
    resp = {'success': success, 'message': message}
    if data is not None:
        resp['data'] = data
    resp.update(kwargs)
    return jsonify(resp)


@app.template_filter('date_fmt')
def date_fmt(value, format='%Y-%m-%d'):
    if not value:
        return ''
    try:
        if isinstance(value, str):
            return value[:10]
        return value.strftime(format)
    except Exception:
        return str(value)


@app.template_filter('money')
def money_fmt(value):
    try:
        return f'¥{float(value):.2f}'
    except Exception:
        return value


# ─── 仪表盘首页 ────────────────────────────────────────────
@app.route('/')
def index():
    db = get_db()
    product_count = db.execute('SELECT COUNT(*) FROM products').fetchone()[0]
    company_count = db.execute('SELECT COUNT(*) FROM companies').fetchone()[0]
    order_count = db.execute('SELECT COUNT(*) FROM orders').fetchone()[0]
    recent_orders = db.execute('''
        SELECT o.*, s.name AS supplier_name, c.name AS customer_name
        FROM orders o
        LEFT JOIN companies s ON o.supplier_id = s.id
        LEFT JOIN companies c ON o.customer_id = c.id
        ORDER BY o.created_at DESC LIMIT 5
    ''').fetchall()
    db.close()
    return render_template('index.html',
                           product_count=product_count,
                           company_count=company_count,
                           order_count=order_count,
                           recent_orders=recent_orders)


# ═══════════════════════════════════════════════════════════
# 产品管理模块
# ═══════════════════════════════════════════════════════════
@app.route('/products')
def products():
    db = get_db()
    keyword = request.args.get('keyword', '').strip()
    if keyword:
        products_list = db.execute('''
            SELECT * FROM products
            WHERE code LIKE ? OR name LIKE ? OR remark LIKE ?
            ORDER BY id DESC
        ''', (f'%{keyword}%', f'%{keyword}%', f'%{keyword}%')).fetchall()
    else:
        products_list = db.execute('SELECT * FROM products ORDER BY id DESC').fetchall()
    db.close()
    return render_template('products.html', products=products_list, keyword=keyword)


@app.route('/products/add', methods=['POST'])
def product_add():
    code = request.form.get('code', '').strip()
    name = request.form.get('name', '').strip()
    spec = request.form.get('spec', '').strip()
    unit = request.form.get('unit', '').strip() or '个'
    try:
        price = float(request.form.get('price', 0))
    except ValueError:
        return json_response(False, '单价格式错误')
    remark = request.form.get('remark', '').strip()

    if not code or not name:
        return json_response(False, '产品编码和产品名称为必填项')

    db = get_db()
    try:
        db.execute('INSERT INTO products (code, name, spec, unit, price, remark) VALUES (?,?,?,?,?,?)',
                   (code, name, spec, unit, price, remark))
        db.commit()
        db.close()
        return json_response(True, '产品添加成功')
    except Exception as e:
        db.close()
        if 'UNIQUE' in str(e):
            return json_response(False, f'产品编码 "{code}" 已存在，请勿重复添加')
        return json_response(False, f'添加失败: {str(e)}')


@app.route('/products/edit/<int:pid>', methods=['POST'])
def product_edit(pid):
    code = request.form.get('code', '').strip()
    name = request.form.get('name', '').strip()
    spec = request.form.get('spec', '').strip()
    unit = request.form.get('unit', '').strip() or '个'
    try:
        price = float(request.form.get('price', 0))
    except ValueError:
        return json_response(False, '单价格式错误')
    remark = request.form.get('remark', '').strip()

    if not code or not name:
        return json_response(False, '产品编码和产品名称为必填项')

    db = get_db()
    try:
        db.execute('''UPDATE products SET code=?, name=?, spec=?, unit=?, price=?, remark=?
                       WHERE id=?''', (code, name, spec, unit, price, remark, pid))
        db.commit()
        db.close()
        return json_response(True, '产品更新成功')
    except Exception as e:
        db.close()
        if 'UNIQUE' in str(e):
            return json_response(False, f'产品编码 "{code}" 已被其他产品使用')
        return json_response(False, f'更新失败: {str(e)}')


@app.route('/products/delete/<int:pid>', methods=['POST'])
def product_delete(pid):
    db = get_db()
    db.execute('DELETE FROM products WHERE id=?', (pid,))
    db.commit()
    db.close()
    return json_response(True, '产品已删除')


@app.route('/products/import', methods=['POST'])
def product_import():
    if 'file' not in request.files:
        return json_response(False, '请选择要上传的Excel文件')
    file = request.files['file']
    if file.filename == '':
        return json_response(False, '请选择要上传的Excel文件')
    if not allowed_file(file.filename):
        return json_response(False, '仅支持 .xlsx / .xls 格式的Excel文件')

    filename = secure_filename(f'import_{uuid.uuid4().hex}_{file.filename}')
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(filepath)

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb.active
    except Exception as e:
        os.remove(filepath)
        return json_response(False, f'Excel文件解析失败: {str(e)}')

    required_headers = ['产品编码', '产品名称', '规格', '单位', '单价', '库存备注']
    header_row = [cell.value for cell in ws[1]]
    header_map = {}
    for h in required_headers:
        if h in header_row:
            header_map[h] = header_row.index(h)
        else:
            os.remove(filepath)
            return json_response(False, f'Excel缺少必需列: "{h}"，表头必须包含: {", ".join(required_headers)}')

    db = get_db()
    success_count = 0
    error_count = 0
    errors = []

    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        if all(cell is None for cell in row):
            continue
        try:
            code = str(row[header_map['产品编码']]).strip() if row[header_map['产品编码']] is not None else ''
            name = str(row[header_map['产品名称']]).strip() if row[header_map['产品名称']] is not None else ''
            spec = str(row[header_map['规格']]).strip() if row[header_map['规格']] is not None else ''
            unit_val = str(row[header_map['单位']]).strip() if row[header_map['单位']] is not None else '个'
            price_val = row[header_map['单价']]
            remark = str(row[header_map['库存备注']]).strip() if row[header_map['库存备注']] is not None else ''

            if not code or not name:
                error_count += 1
                errors.append(f'第{row_idx}行: 产品编码和产品名称不能为空')
                continue

            try:
                price_val = float(price_val) if price_val is not None else 0
            except (ValueError, TypeError):
                price_val = 0

            if not unit_val:
                unit_val = '个'

            try:
                db.execute('INSERT INTO products (code, name, spec, unit, price, remark) VALUES (?,?,?,?,?,?)',
                           (code, name, spec, unit_val, price_val, remark))
                success_count += 1
            except Exception as e:
                if 'UNIQUE' in str(e):
                    db.execute('''UPDATE products SET name=?, spec=?, unit=?, price=?, remark=?
                                   WHERE code=?''', (name, spec, unit_val, price_val, remark, code))
                    success_count += 1
                else:
                    error_count += 1
                    errors.append(f'第{row_idx}行: {str(e)}')

        except Exception as e:
            error_count += 1
            errors.append(f'第{row_idx}行: {str(e)}')

    db.commit()
    db.close()
    os.remove(filepath)

    msg = f'导入完成：成功 {success_count} 条'
    if error_count:
        msg += f'，失败 {error_count} 条'
    return json_response(True, msg, errors=errors[:10])


# ═══════════════════════════════════════════════════════════
# 企业管理模块
# ═══════════════════════════════════════════════════════════
@app.route('/companies')
def companies():
    db = get_db()
    type_filter = request.args.get('type', '')
    keyword = request.args.get('keyword', '').strip()

    query = 'SELECT * FROM companies WHERE 1=1'
    params = []
    if type_filter in ('supplier', 'customer'):
        query += ' AND type=?'
        params.append(type_filter)
    if keyword:
        query += ' AND (name LIKE ? OR contact LIKE ? OR phone LIKE ?)'
        params.extend([f'%{keyword}%'] * 3)
    query += ' ORDER BY id DESC'

    companies_list = db.execute(query, params).fetchall()
    db.close()
    return render_template('companies.html', companies=companies_list, type_filter=type_filter, keyword=keyword)


@app.route('/companies/add', methods=['POST'])
def company_add():
    ctype = request.form.get('type', 'supplier')
    if ctype not in ('supplier', 'customer'):
        return json_response(False, '企业类型无效')
    name = request.form.get('name', '').strip()
    if not name:
        return json_response(False, '企业全称为必填项')
    address = request.form.get('address', '').strip()
    contact = request.form.get('contact', '').strip()
    phone = request.form.get('phone', '').strip()
    tax_id = request.form.get('tax_id', '').strip()
    bank_account = request.form.get('bank_account', '').strip()

    db = get_db()
    try:
        db.execute('''INSERT INTO companies (type, name, address, contact, phone, tax_id, bank_account)
                       VALUES (?,?,?,?,?,?,?)''',
                   (ctype, name, address, contact, phone, tax_id, bank_account))
        db.commit()
        db.close()
        return json_response(True, '企业信息添加成功')
    except Exception as e:
        db.close()
        return json_response(False, f'添加失败: {str(e)}')


@app.route('/companies/edit/<int:cid>', methods=['POST'])
def company_edit(cid):
    ctype = request.form.get('type', 'supplier')
    if ctype not in ('supplier', 'customer'):
        return json_response(False, '企业类型无效')
    name = request.form.get('name', '').strip()
    if not name:
        return json_response(False, '企业全称为必填项')
    address = request.form.get('address', '').strip()
    contact = request.form.get('contact', '').strip()
    phone = request.form.get('phone', '').strip()
    tax_id = request.form.get('tax_id', '').strip()
    bank_account = request.form.get('bank_account', '').strip()

    db = get_db()
    try:
        db.execute('''UPDATE companies SET type=?, name=?, address=?, contact=?, phone=?, tax_id=?, bank_account=?
                       WHERE id=?''',
                   (ctype, name, address, contact, phone, tax_id, bank_account, cid))
        db.commit()
        db.close()
        return json_response(True, '企业信息更新成功')
    except Exception as e:
        db.close()
        return json_response(False, f'更新失败: {str(e)}')


@app.route('/companies/delete/<int:cid>', methods=['POST'])
def company_delete(cid):
    db = get_db()
    in_use = db.execute('SELECT COUNT(*) FROM orders WHERE supplier_id=? OR customer_id=?', (cid, cid)).fetchone()[0]
    if in_use:
        db.close()
        return json_response(False, f'该企业已被 {in_use} 张发货单引用，无法删除。请先删除相关发货单。')
    db.execute('DELETE FROM companies WHERE id=?', (cid,))
    db.commit()
    db.close()
    return json_response(True, '企业信息已删除')


@app.route('/companies/list_json')
def companies_list_json():
    db = get_db()
    ctype = request.args.get('type', '')
    if ctype in ('supplier', 'customer'):
        rows = db.execute('SELECT id, name, address, contact, phone, tax_id, bank_account FROM companies WHERE type=? ORDER BY name',
                          (ctype,)).fetchall()
    else:
        rows = db.execute('SELECT id, name, address, contact, phone, tax_id, bank_account, type FROM companies ORDER BY name').fetchall()
    db.close()
    return jsonify([dict(r) for r in rows])


@app.route('/companies/detail/<int:cid>')
def company_detail(cid):
    db = get_db()
    row = db.execute('SELECT * FROM companies WHERE id=?', (cid,)).fetchone()
    db.close()
    if row:
        return jsonify(dict(row))
    return json_response(False, '企业不存在')


# ═══════════════════════════════════════════════════════════
# 下拉菜单自动补全接口
# ═══════════════════════════════════════════════════════════
@app.route('/api/products/distinct')
def api_products_distinct():
    """返回产品表各字段的唯一值，用于前端下拉菜单自动补全"""
    db = get_db()
    result = {}
    for field in ['code', 'name', 'spec', 'unit', 'remark']:
        rows = db.execute(f'SELECT DISTINCT {field} FROM products WHERE {field} IS NOT NULL AND {field} != \'\' ORDER BY {field}').fetchall()
        result[field] = [r[0] for r in rows]
    db.close()
    return jsonify(result)


@app.route('/api/log_error')
def api_log_error():
    msg = request.args.get('msg', '')
    line = request.args.get('line', '')
    print(f'[JS ERROR] Line {line}: {msg}')
    return json_response(True, 'logged')


@app.route('/api/companies/distinct')
def api_companies_distinct():
    """返回企业表各字段的唯一值，用于前端下拉菜单自动补全"""
    db = get_db()
    result = {}
    for field in ['name', 'address', 'contact', 'phone', 'tax_id', 'bank_account']:
        rows = db.execute(f'SELECT DISTINCT {field} FROM companies WHERE {field} IS NOT NULL AND {field} != \'\' ORDER BY {field}').fetchall()
        result[field] = [r[0] for r in rows]
    db.close()
    return jsonify(result)


@app.route('/api/orders/distinct')
def api_orders_distinct():
    """返回发货单表各字段的唯一值，用于前端下拉菜单自动补全"""
    db = get_db()
    result = {}
    for field in ['creator', 'tracking_no', 'remark']:
        rows = db.execute(f'SELECT DISTINCT {field} FROM orders WHERE {field} IS NOT NULL AND {field} != \'\' ORDER BY {field}').fetchall()
        result[field] = [r[0] for r in rows]
    db.close()
    return jsonify(result)


# ═══════════════════════════════════════════════════════════
# OCR识别接口
# ═══════════════════════════════════════════════════════════
@app.route('/companies/ocr', methods=['POST'])
def company_ocr():
    if 'file' not in request.files:
        return json_response(False, '请选择要识别的图片文件')
    file = request.files['file']
    if file.filename == '':
        return json_response(False, '请选择要识别的图片文件')
    if not allowed_file(file.filename):
        return json_response(False, '仅支持图片格式: png/jpg/jpeg/gif/bmp')

    ext = file.filename.rsplit('.', 1)[1].lower()
    filename = secure_filename(f'ocr_{uuid.uuid4().hex}.{ext}')
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(filepath)

    result = ocr_recognize(filepath)

    if os.path.exists(filepath):
        os.remove(filepath)

    return jsonify(result)


# ═══════════════════════════════════════════════════════════
# 发货单管理模块
# ═══════════════════════════════════════════════════════════
@app.route('/orders/new')
def order_new():
    db = get_db()
    suppliers = db.execute('SELECT id, name FROM companies WHERE type="supplier" ORDER BY name').fetchall()
    customers = db.execute('SELECT id, name FROM companies WHERE type="customer" ORDER BY name').fetchall()
    products_list = db.execute('SELECT * FROM products ORDER BY name').fetchall()
    db.close()
    return render_template('order_new.html', suppliers=suppliers, customers=customers, products=products_list)


def generate_order_no():
    date_part = datetime.now().strftime('%Y%m%d')
    db = get_db()
    last = db.execute('SELECT order_no FROM orders WHERE order_no LIKE ? ORDER BY id DESC LIMIT 1',
                      (f'FH{date_part}%',)).fetchone()
    db.close()
    if last and last['order_no']:
        seq = int(last['order_no'][-4:]) + 1
    else:
        seq = 1
    return f'FH{date_part}{seq:04d}'


@app.route('/orders/create', methods=['POST'])
def order_create():
    supplier_id = request.form.get('supplier_id', '').strip()
    customer_id = request.form.get('customer_id', '').strip()
    order_date = request.form.get('order_date', '').strip()
    remark = request.form.get('remark', '').strip()
    tracking_no = request.form.get('tracking_no', '').strip()
    creator = request.form.get('creator', '管理员').strip()
    items_json = request.form.get('items', '[]').strip()

    if not supplier_id or not customer_id:
        return json_response(False, '请选择发货方和收货方')
    if not order_date:
        return json_response(False, '请选择开单日期')

    try:
        items = json.loads(items_json)
    except json.JSONDecodeError:
        return json_response(False, '货品数据格式错误')

    if not items or len(items) == 0:
        return json_response(False, '请至少选择一种产品并填写发货数量')

    db = get_db()
    supplier = db.execute('SELECT * FROM companies WHERE id=? AND type="supplier"', (supplier_id,)).fetchone()
    customer = db.execute('SELECT * FROM companies WHERE id=? AND type="customer"', (customer_id,)).fetchone()
    if not supplier:
        db.close()
        return json_response(False, '发货方(供应商)不存在')
    if not customer:
        db.close()
        return json_response(False, '收货方(客户)不存在')

    order_no = generate_order_no()

    try:
        db.execute('''INSERT INTO orders (order_no, supplier_id, customer_id, remark, tracking_no, creator, order_date)
                       VALUES (?,?,?,?,?,?,?)''',
                   (order_no, supplier_id, customer_id, remark, tracking_no, creator, order_date))
        order_id = db.execute('SELECT id FROM orders WHERE order_no=?', (order_no,)).fetchone()['id']

        for item in items:
            pid = item.get('product_id')
            qty = float(item.get('quantity', 0))
            if qty <= 0 or not pid:
                continue
            product = db.execute('SELECT * FROM products WHERE id=?', (pid,)).fetchone()
            if not product:
                continue
            db.execute('''INSERT INTO order_items (order_id, product_id, product_code, product_name, product_spec, product_unit, quantity, unit_price)
                           VALUES (?,?,?,?,?,?,?,?)''',
                       (order_id, pid,
                        product['code'], product['name'],
                        product['spec'], product['unit'],
                        qty, product['price']))

        db.commit()
        db.close()
        return json_response(True, '发货单创建成功', order_no=order_no, order_id=order_id)
    except Exception as e:
        db.rollback()
        db.close()
        return json_response(False, f'创建失败: {str(e)}')


@app.route('/orders')
def orders():
    db = get_db()
    keyword = request.args.get('keyword', '').strip()
    date_from = request.args.get('date_from', '').strip()
    date_to = request.args.get('date_to', '').strip()

    query = '''
        SELECT o.*, s.name AS supplier_name, c.name AS customer_name,
               (SELECT SUM(quantity) FROM order_items WHERE order_id = o.id) AS total_qty,
               (SELECT SUM(quantity * unit_price) FROM order_items WHERE order_id = o.id) AS total_amount
        FROM orders o
        LEFT JOIN companies s ON o.supplier_id = s.id
        LEFT JOIN companies c ON o.customer_id = c.id
        WHERE 1=1
    '''
    params = []
    if keyword:
        query += ' AND (o.order_no LIKE ? OR s.name LIKE ? OR c.name LIKE ? OR o.tracking_no LIKE ?)'
        params.extend([f'%{keyword}%'] * 4)
    if date_from:
        query += ' AND o.order_date >= ?'
        params.append(date_from)
    if date_to:
        query += ' AND o.order_date <= ?'
        params.append(date_to)

    query += ' ORDER BY o.created_at DESC'
    orders_list = db.execute(query, params).fetchall()
    db.close()
    return render_template('order_history.html', orders=orders_list, keyword=keyword,
                           date_from=date_from, date_to=date_to)


@app.route('/orders/<int:oid>')
def order_detail(oid):
    db = get_db()
    order = db.execute('''
        SELECT o.*, s.name AS supplier_name, c.name AS customer_name,
               s.address AS supplier_address, s.contact AS supplier_contact,
               s.phone AS supplier_phone, s.tax_id AS supplier_tax_id,
               c.address AS customer_address, c.contact AS customer_contact,
               c.phone AS customer_phone, c.tax_id AS customer_tax_id
        FROM orders o
        LEFT JOIN companies s ON o.supplier_id = s.id
        LEFT JOIN companies c ON o.customer_id = c.id
        WHERE o.id=?
    ''', (oid,)).fetchone()
    if not order:
        db.close()
        return '发货单不存在', 404
    items = db.execute('''
        SELECT oi.*, p.code AS product_code, p.name AS product_name,
               p.spec AS product_spec, p.unit AS product_unit
        FROM order_items oi
        LEFT JOIN products p ON oi.product_id = p.id
        WHERE oi.order_id=?
        ORDER BY oi.id
    ''', (oid,)).fetchall()
    db.close()
    return render_template('order_preview.html', order=order, items=items)


@app.route('/orders/<int:oid>/pdf')
def order_pdf(oid):
    db = get_db()
    order = db.execute('''
        SELECT o.*, s.name AS supplier_name, s.address AS supplier_address,
               s.contact AS supplier_contact, s.phone AS supplier_phone,
               s.tax_id AS supplier_tax_id, s.bank_account AS supplier_bank,
               c.name AS customer_name, c.address AS customer_address,
               c.contact AS customer_contact, c.phone AS customer_phone,
               c.tax_id AS customer_tax_id, c.bank_account AS customer_bank
        FROM orders o
        LEFT JOIN companies s ON o.supplier_id = s.id
        LEFT JOIN companies c ON o.customer_id = c.id
        WHERE o.id=?
    ''', (oid,)).fetchone()
    if not order:
        db.close()
        return json_response(False, '发货单不存在')

    items = db.execute('''
        SELECT * FROM order_items WHERE order_id=? ORDER BY id
    ''', (oid,)).fetchall()
    db.close()

    order_data = {
        'order_no': order['order_no'],
        'order_date': order['order_date'],
        'creator': order['creator'],
        'remark': order['remark'],
        'tracking_no': order['tracking_no'],
    }
    items_data = [dict(it) for it in items]
    supplier_data = {
        'name': order['supplier_name'],
        'address': order['supplier_address'],
        'contact': order['supplier_contact'],
        'phone': order['supplier_phone'],
        'tax_id': order['supplier_tax_id'],
        'bank_account': order['supplier_bank'],
    }
    customer_data = {
        'name': order['customer_name'],
        'address': order['customer_address'],
        'contact': order['customer_contact'],
        'phone': order['customer_phone'],
        'tax_id': order['customer_tax_id'],
        'bank_account': order['customer_bank'],
    }

    pdf_path = generate_order_pdf(order_data, items_data, supplier_data, customer_data)
    return send_file(pdf_path, as_attachment=True, download_name=f'{order["order_no"]}.pdf',
                     mimetype='application/pdf')


@app.route('/orders/<int:oid>/edit')
def order_edit(oid):
    db = get_db()
    order = db.execute('SELECT * FROM orders WHERE id=?', (oid,)).fetchone()
    if not order:
        db.close()
        return '发货单不存在', 404
    items = db.execute('SELECT * FROM order_items WHERE order_id=? ORDER BY id', (oid,)).fetchall()
    suppliers = db.execute('SELECT id, name FROM companies WHERE type="supplier" ORDER BY name').fetchall()
    customers = db.execute('SELECT id, name FROM companies WHERE type="customer" ORDER BY name').fetchall()
    products_list = db.execute('SELECT * FROM products ORDER BY name').fetchall()
    db.close()
    return render_template('order_new.html', order=order, items=items,
                           suppliers=suppliers, customers=customers, products=products_list)


@app.route('/orders/<int:oid>/update', methods=['POST'])
def order_update(oid):
    supplier_id = request.form.get('supplier_id', '').strip()
    customer_id = request.form.get('customer_id', '').strip()
    order_date = request.form.get('order_date', '').strip()
    remark = request.form.get('remark', '').strip()
    tracking_no = request.form.get('tracking_no', '').strip()
    creator = request.form.get('creator', '管理员').strip()
    items_json = request.form.get('items', '[]').strip()

    if not supplier_id or not customer_id:
        return json_response(False, '请选择发货方和收货方')
    if not order_date:
        return json_response(False, '请选择开单日期')
    try:
        items = json.loads(items_json)
    except json.JSONDecodeError:
        return json_response(False, '货品数据格式错误')
    if not items or len(items) == 0:
        return json_response(False, '请至少选择一种产品并填写发货数量')

    db = get_db()
    try:
        db.execute('''UPDATE orders SET supplier_id=?, customer_id=?, order_date=?,
                       remark=?, tracking_no=?, creator=? WHERE id=?''',
                   (supplier_id, customer_id, order_date, remark, tracking_no, creator, oid))
        db.execute('DELETE FROM order_items WHERE order_id=?', (oid,))
        for item in items:
            pid = item.get('product_id')
            qty = float(item.get('quantity', 0))
            if qty <= 0 or not pid:
                continue
            product = db.execute('SELECT * FROM products WHERE id=?', (pid,)).fetchone()
            if not product:
                continue
            db.execute('''INSERT INTO order_items (order_id, product_id, product_code, product_name, product_spec, product_unit, quantity, unit_price)
                           VALUES (?,?,?,?,?,?,?,?)''',
                       (oid, pid, product['code'], product['name'], product['spec'], product['unit'], qty, product['price']))
        db.commit()
        db.close()
        return json_response(True, '发货单更新成功', order_id=oid)
    except Exception as e:
        db.rollback()
        db.close()
        return json_response(False, f'更新失败: {str(e)}')


@app.route('/orders/<int:oid>/delete', methods=['POST'])
def order_delete(oid):
    db = get_db()
    db.execute('DELETE FROM orders WHERE id=?', (oid,))
    db.commit()
    db.close()
    return json_response(True, '发货单已删除')


@app.route('/orders/<int:oid>/print')
def order_print(oid):
    return redirect(url_for('order_detail', oid=oid))


# ═══════════════════════════════════════════════════════════
# 下载Excel导入模板
# ═══════════════════════════════════════════════════════════
@app.route('/products/template')
def product_template():
    import io
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '产品导入模板'
    headers = ['产品编码', '产品名称', '规格', '单位', '单价', '库存备注']
    ws.append(headers)
    sample_data = ['P001', '示例产品A', '500ml/瓶', '瓶', 12.50, '常规库存']
    ws.append(sample_data)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = openpyxl.styles.Font(bold=True, color='FFFFFF')
        cell.fill = openpyxl.styles.PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        cell.alignment = openpyxl.styles.Alignment(horizontal='center')
    for col_idx in range(1, len(headers) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 18
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name='产品导入模板.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5001))
    debug = os.environ.get('FLASK_ENV') == 'development'
    print('=' * 60)
    print('  企业发货管理系统 v1.0')
    print(f'  启动成功！端口: {port}')
    print('=' * 60)
    app.run(host='0.0.0.0', port=port, debug=debug)
