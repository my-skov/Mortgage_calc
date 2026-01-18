from flask import Flask, render_template, request, send_file, session, redirect, url_for
import io
import openpyxl
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta

app = Flask(__name__)
app.secret_key = 'mortgage_secret_key'

MONTHS_RU = [
    '', 'Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
    'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь'
]

def format_money(value):
    return '{:,.0f} ₽'.format(round(value)).replace(',', ' ')

def calculate_schedule(amount, down_payment, years, rate, early_payment, early_type, is_installment, start_date=None):
    principal = amount - down_payment
    months = years * 12
    schedule = []
    total_payment = 0
    total_interest = 0
    current_principal = principal
    monthly_rate = 0 if is_installment else rate / 100 / 12
    # Округляем платёж до 2 знаков после запятой (как в банках)
    if monthly_rate == 0:
        monthly_payment = round(current_principal / months, 2)
    else:
        monthly_payment = round(current_principal * (monthly_rate * (1 + monthly_rate) ** months) / ((1 + monthly_rate) ** months - 1), 2)
    first_monthly_payment = monthly_payment
    month = 1
    if not start_date:
        today = datetime.today()
    else:
        today = start_date
    year_months = []
    while current_principal > 0.01 and month <= months:
        interest = 0 if is_installment else round(current_principal * monthly_rate, 2)
        principal_payment = round(monthly_payment - interest, 2)
        if current_principal < monthly_payment:
            principal_payment = round(current_principal, 2)
            monthly_payment = round(principal_payment + interest, 2)
        # Досрочный платёж
        extra = 0
        if early_payment and early_type != 'none':
            extra = round(early_payment, 2)
        current_principal = round(current_principal - (principal_payment + extra), 2)
        total_payment += monthly_payment + extra
        total_interest += interest
        pay_date = today + timedelta(days=30*(month-1))
        year = pay_date.year
        m = pay_date.month
        year_months.append((year, m))
        schedule.append({
            'year': year,
            'month': m,
            'month_name': MONTHS_RU[m],
            'payment': monthly_payment,
            'interest': interest,
            'principal': principal_payment,
            'extra': extra,
            'balance': max(current_principal, 0)
        })
        # Пересчёт платежа или срока
        if early_payment and early_type == 'reduce_payment' and current_principal > 0.01 and not is_installment and monthly_rate > 0:
            left_months = months - month
            if left_months > 0:
                monthly_payment = round(current_principal * (monthly_rate * (1 + monthly_rate) ** left_months) / ((1 + monthly_rate) ** left_months - 1), 2)
        if early_payment and early_type == 'reduce_term' and current_principal > 0.01 and not is_installment and monthly_rate > 0:
            # срок уменьшится сам, платёж не меняется
            pass
        month += 1
        if current_principal < 0.01:
            break
    overpayment = total_payment - principal
    return schedule, total_payment, overpayment, first_monthly_payment

def render_schedule_table(schedule):
    if not schedule:
        return ''
    table = '<table class="pay-schedule">'
    table += '<tr><th>Дата</th><th>Платёж</th><th>Проценты</th><th>Основной долг</th><th>Остаток</th></tr>'
    last_year = None
    for row in schedule:
        if row['year'] != last_year:
            table += f'<tr class="year-row"><td colspan="5"><b>{row["year"]}</b></td></tr>'
            last_year = row['year']
        table += f'<tr>'
        table += f'<td>{row["month_name"]}</td>'
        table += f'<td>{format_money(row["payment"])}</td>'
        table += f'<td>{format_money(row["interest"])}</td>'
        table += f'<td>{format_money(row["principal"])}</td>'
        table += f'<td>{format_money(row["balance"])}</td>'
        table += '</tr>'
    table += '</table>'
    return table

@app.route('/', methods=['GET', 'POST'])
def index():
    result = None
    # Значения по умолчанию
    price = ''
    down_payment = ''
    amount = ''
    years = ''
    rate = ''
    installment = False
    early_payment = '0'
    early_type = 'none'
    if request.method == 'POST':
        price = request.form.get('price', '').replace(' ', '')
        down_payment = request.form.get('down_payment', '').replace(' ', '')
        years = request.form.get('years', '')
        rate = request.form.get('rate', '')
        installment = True if request.form.get('installment') else False
        early_payment = request.form.get('early_payment', '0').replace(' ', '')
        early_type = request.form.get('early_type', 'none')
        try:
            price_f = float(price)
        except:
            price_f = 0
        try:
            down_payment_f = float(down_payment)
        except:
            down_payment_f = 0
        try:
            years_f = int(years)
        except:
            years_f = 1
        try:
            rate_f = float(rate)
        except:
            rate_f = 0
        try:
            early_payment_f = float(early_payment)
        except:
            early_payment_f = 0
        amount_f = max(price_f - down_payment_f, 0)
        # Форматируем для отображения с пробелами
        price = '{:,.0f}'.format(price_f).replace(',', ' ')
        down_payment = '{:,.0f}'.format(down_payment_f).replace(',', ' ')
        amount = '{:,.0f}'.format(amount_f).replace(',', ' ')
        early_payment = '{:,.0f}'.format(early_payment_f).replace(',', ' ')
        schedule, total_payment, overpayment, first_monthly_payment = calculate_schedule(
            price_f, down_payment_f, years_f, rate_f, early_payment_f, early_type, installment
        )
        # Сохраняем в сессии для экспорта
        session['schedule'] = schedule
        session['amount'] = amount_f
        session['down_payment'] = down_payment_f
        session['years'] = years_f
        session['rate'] = rate_f
        session['is_installment'] = installment
        session['early_payment'] = early_payment_f
        session['early_type'] = early_type
        session['total_payment'] = total_payment
        session['overpayment'] = overpayment
        # Формируем HTML-таблицу
        table = f'<p><b>Ежемесячный платёж:</b> {format_money(first_monthly_payment)}</p>'
        table += render_schedule_table(schedule)
        table += f'<p><b>Сумма переплаты:</b> {format_money(overpayment)}<br><b>Общая сумма выплат:</b> {format_money(total_payment)}</p>'
        result = table
    return render_template('index.html', result=result, price=price, down_payment=down_payment, amount=amount, years=years, rate=rate, installment=installment, early_payment=early_payment, early_type=early_type)

@app.route('/download', methods=['POST'])
def download():
    price = request.form.get('price', '').replace(' ', '')
    down_payment = request.form.get('down_payment', '').replace(' ', '')
    years = request.form.get('years', '')
    rate = request.form.get('rate', '')
    installment = request.form.get('installment', '0') == '1'
    early_payment = request.form.get('early_payment', '0').replace(' ', '')
    early_type = request.form.get('early_type', 'none')
    try:
        price_f = float(price)
    except:
        price_f = 0
    try:
        down_payment_f = float(down_payment)
    except:
        down_payment_f = 0
    try:
        years_f = int(years)
    except:
        years_f = 1
    try:
        rate_f = float(rate)
    except:
        rate_f = 0
    try:
        early_payment_f = float(early_payment)
    except:
        early_payment_f = 0
    schedule, total_payment, overpayment, _ = calculate_schedule(
        price_f, down_payment_f, years_f, rate_f, early_payment_f, early_type, installment
    )
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'График платежей'
    headers = ['Год', 'Месяц', 'Платёж', 'Проценты', 'Основной долг', 'Остаток']
    ws.append(headers)
    for row in schedule:
        ws.append([
            row['year'], row['month_name'],
            round(row['payment'], 2), round(row['interest'], 2), round(row['principal'], 2), round(row['balance'], 2)
        ])
    for col in range(1, len(headers)+1):
        ws.column_dimensions[get_column_letter(col)].width = 14
    # Итоги
    ws.append([])
    ws.append(['Сумма переплаты', overpayment])
    ws.append(['Общая сумма выплат', total_payment])
    file_stream = io.BytesIO()
    wb.save(file_stream)
    file_stream.seek(0)
    return send_file(file_stream, as_attachment=True, download_name='mortgage_schedule.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    app.run(debug=True) 