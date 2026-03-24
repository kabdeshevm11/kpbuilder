from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
import json
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
import io
import re

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['DATA_FILE'] = 'data/products.json'

os.makedirs('uploads', exist_ok=True)
os.makedirs('data', exist_ok=True)

ORDER_COUNTER_FILE = 'data/order_counter.txt'

def get_next_order_number():
    if os.path.exists(ORDER_COUNTER_FILE):
        with open(ORDER_COUNTER_FILE, 'r') as f:
            num = int(f.read().strip())
    else:
        num = 81
    num += 1
    with open(ORDER_COUNTER_FILE, 'w') as f:
        f.write(str(num))
    return num

def load_products():
    if os.path.exists(app.config['DATA_FILE']):
        with open(app.config['DATA_FILE'], 'r', encoding='utf-8') as f:
            return json.load(f)
    return []

def save_products(products):
    with open(app.config['DATA_FILE'], 'w', encoding='utf-8') as f:
        json.dump(products, f, ensure_ascii=False, indent=2)

def num_to_words_kz(n):
    """Convert number to Russian words for Kazakhstani tenge"""
    ones = ['', 'один', 'два', 'три', 'четыре', 'пять', 'шесть', 'семь', 'восемь', 'девять',
            'десять', 'одиннадцать', 'двенадцать', 'тринадцать', 'четырнадцать', 'пятнадцать',
            'шестнадцать', 'семнадцать', 'восемнадцать', 'девятнадцать']
    tens = ['', '', 'двадцать', 'тридцать', 'сорок', 'пятьдесят', 'шестьдесят', 'семьдесят', 'восемьдесят', 'девяносто']
    hundreds = ['', 'сто', 'двести', 'триста', 'четыреста', 'пятьсот', 'шестьсот', 'семьсот', 'восемьсот', 'девятьсот']
    thousands_f = ['', 'одна', 'две', 'три', 'четыре', 'пять', 'шесть', 'семь', 'восемь', 'девять',
                   'десять', 'одиннадцать', 'двенадцать', 'тринадцать', 'четырнадцать', 'пятнадцать',
                   'шестнадцать', 'семнадцать', 'восемнадцать', 'девятнадцать']

    def three_digits(n, feminine=False):
        if n == 0:
            return ''
        result = []
        h = n // 100
        r = n % 100
        if h:
            result.append(hundreds[h])
        if r < 20:
            if r > 0:
                result.append((thousands_f if feminine else ones)[r])
        else:
            t = r // 10
            o = r % 10
            result.append(tens[t])
            if o:
                result.append((thousands_f if feminine else ones)[o])
        return ' '.join(result)

    if n == 0:
        return 'ноль тенге 00 тиын'

    tenge = int(n)
    tiyn = round((n - tenge) * 100)

    parts = []
    millions = tenge // 1000000
    thousands = (tenge % 1000000) // 1000
    remainder = tenge % 1000

    if millions:
        m_str = three_digits(millions)
        if millions % 100 in range(11, 20):
            parts.append(f'{m_str} миллионов')
        elif millions % 10 == 1:
            parts.append(f'{m_str} миллион')
        elif millions % 10 in [2, 3, 4]:
            parts.append(f'{m_str} миллиона')
        else:
            parts.append(f'{m_str} миллионов')

    if thousands:
        t_str = three_digits(thousands, feminine=True)
        if thousands % 100 in range(11, 20):
            parts.append(f'{t_str} тысяч')
        elif thousands % 10 == 1:
            parts.append(f'{t_str} тысяча')
        elif thousands % 10 in [2, 3, 4]:
            parts.append(f'{t_str} тысячи')
        else:
            parts.append(f'{t_str} тысяч')

    if remainder:
        parts.append(three_digits(remainder))

    tenge_word = ' '.join(parts).strip()

    if tenge % 100 in range(11, 20):
        tenge_word += ' тенге'
    elif tenge % 10 == 1:
        tenge_word += ' тенге'
    elif tenge % 10 in [2, 3, 4]:
        tenge_word += ' тенге'
    else:
        tenge_word += ' тенге'

    tenge_word = tenge_word[0].upper() + tenge_word[1:]
    return f'{tenge_word} {tiyn:02d} тиын'

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/products', methods=['GET'])
def get_products():
    products = load_products()
    query = request.args.get('q', '').lower()
    if query:
        products = [p for p in products if query in p.get('name', '').lower() or
                    query in str(p.get('article', '')) or
                    query in p.get('category', '').lower()]
    return jsonify(products)

@app.route('/api/upload', methods=['POST'])
def upload_excel():
    if 'file' not in request.files:
        return jsonify({'error': 'Файл не выбран'}), 400
    file = request.files['file']
    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'error': 'Только Excel файлы (.xlsx, .xls)'}), 400

    filepath = os.path.join(app.config['UPLOAD_FOLDER'], file.filename)
    file.save(filepath)

    try:
        df = pd.read_excel(filepath, header=None)
        products = []
        
        # Try to detect header row
        header_row = 0
        for i, row in df.iterrows():
            row_vals = [str(v).lower().strip() for v in row.values]
            if any(k in ' '.join(row_vals) for k in ['наименование', 'название', 'товар', 'артикул', 'цена']):
                header_row = i
                break
        
        df = pd.read_excel(filepath, header=header_row)
        df.columns = [str(c).strip().lower() for c in df.columns]
        
        # Map common column names
        col_map = {}
        for col in df.columns:
            if any(k in col for k in ['наименование', 'название', 'товар', 'name']):
                col_map['name'] = col
            elif any(k in col for k in ['артикул', 'арт', 'код', 'article', 'id', '№']):
                col_map['article'] = col
            elif any(k in col for k in ['цена', 'стоимость', 'price']):
                col_map['price'] = col
            elif any(k in col for k in ['категори', 'группа', 'category', 'тип']):
                col_map['category'] = col
            elif any(k in col for k in ['остат', 'кол-во', 'количество', 'stock', 'qty']):
                col_map['stock'] = col

        if 'name' not in col_map:
            # Use first text column
            for col in df.columns:
                if df[col].dtype == object:
                    col_map['name'] = col
                    break

        for idx, row in df.iterrows():
            name = str(row.get(col_map.get('name', df.columns[0]), '')).strip()
            if not name or name == 'nan':
                continue
            
            price_raw = row.get(col_map.get('price', ''), 0)
            try:
                price = float(str(price_raw).replace(' ', '').replace(',', '.'))
            except:
                price = 0

            product = {
                'id': idx,
                'name': name,
                'article': str(row.get(col_map.get('article', ''), '')).strip().replace('nan', ''),
                'price': price,
                'category': str(row.get(col_map.get('category', ''), '')).strip().replace('nan', ''),
                'stock': str(row.get(col_map.get('stock', ''), '')).strip().replace('nan', ''),
            }
            products.append(product)

        save_products(products)
        return jsonify({'success': True, 'count': len(products)})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/generate-order', methods=['POST'])
def generate_order():
    data = request.json
    items = data.get('items', [])
    customer = data.get('customer', '')
    commission = data.get('commission', 0)
    order_num = get_next_order_number()
    today = datetime.now().strftime('%d.%m.%Y')

    wb = Workbook()
    ws = wb.active
    ws.title = "Заказ"

    # Column widths
    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['B'].width = 52
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 14

    # Colors
    GOLD = "C9A84C"
    GOLD_LIGHT = "F5E6C3"
    WHITE = "FFFFFF"
    DARK = "1A1A1A"
    GRAY_LINE = "E8E0D0"

    thin = Side(style='thin', color=GRAY_LINE)
    gold_side = Side(style='thin', color=GOLD)
    gold_border_full = Border(left=gold_side, right=gold_side, top=gold_side, bottom=gold_side)
    thin_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    row = 1

    # Header block
    ws.merge_cells(f'A{row}:E{row}')
    ws[f'A{row}'] = 'Vanilla Collection'
    ws[f'A{row}'].font = Font(name='Georgia', size=16, bold=True, color=GOLD)
    ws[f'A{row}'].alignment = Alignment(horizontal='left', vertical='center')
    ws[f'A{row}'].fill = PatternFill('solid', fgColor=DARK)
    ws.row_dimensions[row].height = 30
    for col in ['B','C','D','E']:
        ws[f'{col}{row}'].fill = PatternFill('solid', fgColor=DARK)
    row += 1

    ws.merge_cells(f'A{row}:E{row}')
    ws[f'A{row}'] = 'Рынок Ожет Ряд-5 Бутик-3, тел. +7789878404'
    ws[f'A{row}'].font = Font(name='Georgia', size=9, color='C8C8C8')
    ws[f'A{row}'].alignment = Alignment(horizontal='left', vertical='center')
    ws[f'A{row}'].fill = PatternFill('solid', fgColor=DARK)
    for col in ['B','C','D','E']:
        ws[f'{col}{row}'].fill = PatternFill('solid', fgColor=DARK)
    ws.row_dimensions[row].height = 18
    row += 1

    # Spacer
    row += 1

    # Order title
    ws.merge_cells(f'A{row}:E{row}')
    ws[f'A{row}'] = f'ЗАКАЗ № {order_num:05d} от {today}'
    ws[f'A{row}'].font = Font(name='Georgia', size=15, bold=True, color=DARK)
    ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row].height = 32
    row += 1

    # Gold divider
    ws.merge_cells(f'A{row}:E{row}')
    ws[f'A{row}'].fill = PatternFill('solid', fgColor=GOLD)
    ws.row_dimensions[row].height = 2
    row += 1

    row += 1

    # Customer
    ws.merge_cells(f'A{row}:E{row}')
    ws[f'A{row}'] = f'Заказчик:  {customer}'
    ws[f'A{row}'].font = Font(name='Georgia', size=11, color=DARK)
    ws[f'A{row}'].alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[row].height = 22
    row += 1

    row += 1

    # Table header
    headers = ['№', 'Наименование товара', 'Кол-во', 'Цена', 'Сумма']
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=ci)
        cell.value = h
        cell.font = Font(name='Georgia', size=10, bold=True, color=WHITE)
        cell.fill = PatternFill('solid', fgColor=DARK)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = Border(left=gold_side, right=gold_side, top=gold_side, bottom=gold_side)
    ws.row_dimensions[row].height = 22
    row += 1

    subtotal = 0
    item_start_row = row

    for i, item in enumerate(items):
        qty = item['qty']
        price = item['price']
        total = qty * price
        subtotal += total

        fill_color = WHITE if i % 2 == 0 else 'FAF6EE'

        ws.cell(row=row, column=1).value = i + 1
        ws.cell(row=row, column=2).value = item['name']
        ws.cell(row=row, column=3).value = qty
        ws.cell(row=row, column=4).value = price
        ws.cell(row=row, column=5).value = total

        for ci in range(1, 6):
            cell = ws.cell(row=row, column=ci)
            cell.fill = PatternFill('solid', fgColor=fill_color)
            cell.font = Font(name='Georgia', size=10, color=DARK)
            cell.border = thin_border
            if ci in [3, 4, 5]:
                cell.alignment = Alignment(horizontal='right', vertical='center')
                if ci in [4, 5]:
                    cell.number_format = '#,##0.00'
            elif ci == 1:
                cell.alignment = Alignment(horizontal='center', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        ws.row_dimensions[row].height = 18
        row += 1

    # Commission row
    if commission > 0:
        i = len(items)
        fill_color = WHITE if i % 2 == 0 else 'FAF6EE'
        subtotal += commission
        ws.cell(row=row, column=1).value = i + 1
        ws.cell(row=row, column=2).value = 'Комиссия'
        ws.cell(row=row, column=3).value = 1
        ws.cell(row=row, column=4).value = commission
        ws.cell(row=row, column=5).value = commission
        for ci in range(1, 6):
            cell = ws.cell(row=row, column=ci)
            cell.fill = PatternFill('solid', fgColor=fill_color)
            cell.font = Font(name='Georgia', size=10, color=DARK)
            cell.border = thin_border
            if ci in [3, 4, 5]:
                cell.alignment = Alignment(horizontal='right', vertical='center')
                if ci in [4, 5]:
                    cell.number_format = '#,##0.00'
            elif ci == 1:
                cell.alignment = Alignment(horizontal='center', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[row].height = 18
        row += 1

    # Totals row
    ws.cell(row=row, column=1).value = ''
    ws.merge_cells(f'A{row}:C{row}')
    ws.cell(row=row, column=4).value = 'Итого:'
    ws.cell(row=row, column=5).value = subtotal
    for ci in range(1, 6):
        cell = ws.cell(row=row, column=ci)
        cell.fill = PatternFill('solid', fgColor=GOLD_LIGHT)
        cell.font = Font(name='Georgia', size=11, bold=True, color=DARK)
        cell.border = Border(left=gold_side, right=gold_side, top=gold_side, bottom=gold_side)
        if ci == 4:
            cell.alignment = Alignment(horizontal='right', vertical='center')
        elif ci == 5:
            cell.alignment = Alignment(horizontal='right', vertical='center')
            cell.number_format = '#,##0.00'
    ws.row_dimensions[row].height = 22
    row += 2

    # Total in words
    total_words = num_to_words_kz(subtotal)
    ws.merge_cells(f'A{row}:E{row}')
    ws[f'A{row}'] = f'Итого к оплате: {total_words}'
    ws[f'A{row}'].font = Font(name='Georgia', size=10, bold=True, color=DARK, italic=True)
    ws[f'A{row}'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = 20
    row += 2

    # Footer divider
    ws.merge_cells(f'A{row}:E{row}')
    ws[f'A{row}'].fill = PatternFill('solid', fgColor=GOLD)
    ws.row_dimensions[row].height = 1
    row += 1

    ws.merge_cells(f'A{row}:E{row}')
    ws[f'A{row}'] = 'Vanilla Collection — Рынок Ожет Ряд-5 Бутик-3, тел. +7789878404'
    ws[f'A{row}'].font = Font(name='Georgia', size=8, color='999999', italic=True)
    ws[f'A{row}'].alignment = Alignment(horizontal='center')
    ws.row_dimensions[row].height = 16

    # Print setup
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    filename = f'Заказ_{order_num:05d}_{today.replace(".", "_")}.xlsx'
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=filename
    )

if __name__ == '__main__':
    app.run(debug=True, port=5000)
