from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify
import openpyxl
from openpyxl import Workbook, load_workbook
import os
import random
import string
from datetime import datetime, timedelta

app = Flask(__name__)
app.secret_key = 'irctc_secret_key_2024'

EXCEL_FILE = 'database.xlsx'

def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()

        # Users sheet
        ws_users = wb.active
        ws_users.title = 'Users'
        ws_users.append(['UserID', 'Name', 'Email', 'Password', 'Phone', 'DOB', 'Gender', 'Created'])
        ws_users.append(['U001', 'Admin User', 'admin@irctc.com', 'admin123', '9999999999', '1990-01-01', 'Male', str(datetime.now())])

        # Trains sheet
        ws_trains = wb.create_sheet('Trains')
        ws_trains.append(['TrainNo', 'TrainName', 'From', 'To', 'Departure', 'Arrival', 'Duration', 'SL_Fare', 'AC3_Fare', 'AC2_Fare', 'SL_Seats', 'AC3_Seats', 'AC2_Seats', 'RunsOn'])
        trains = [
            ['12301', 'Rajdhani Express', 'New Delhi', 'Howrah', '16:55', '10:00+1', '17h 5m', 450, 1200, 1800, 100, 60, 40, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
            ['12302', 'Rajdhani Express', 'Howrah', 'New Delhi', '14:05', '09:55+1', '19h 50m', 450, 1200, 1800, 100, 60, 40, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
            ['12259', 'Duronto Express', 'New Delhi', 'Mumbai CST', '23:00', '15:45+1', '16h 45m', 550, 1400, 2100, 120, 80, 50, 'Mon,Wed,Fri,Sun'],
            ['12951', 'Mumbai Rajdhani', 'Mumbai Central', 'New Delhi', '17:00', '08:35+1', '15h 35m', 500, 1300, 1950, 110, 70, 45, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
            ['12001', 'Shatabdi Express', 'New Delhi', 'Bhopal', '06:00', '13:55', '7h 55m', 0, 800, 1200, 0, 100, 60, 'Mon,Tue,Wed,Thu,Fri,Sat'],
            ['12002', 'Shatabdi Express', 'Bhopal', 'New Delhi', '14:30', '22:25', '7h 55m', 0, 800, 1200, 0, 100, 60, 'Mon,Tue,Wed,Thu,Fri,Sat'],
            ['12627', 'Karnataka Express', 'New Delhi', 'Bangalore', '22:30', '06:30+2', '32h 0m', 600, 1600, 2400, 150, 90, 55, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
            ['12628', 'Karnataka Express', 'Bangalore', 'New Delhi', '20:00', '04:00+2', '32h 0m', 600, 1600, 2400, 150, 90, 55, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
            ['12723', 'AP Express', 'Hyderabad', 'New Delhi', '06:25', '06:40+1', '24h 15m', 520, 1350, 2000, 130, 75, 48, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
            ['12724', 'AP Express', 'New Delhi', 'Hyderabad', '22:30', '22:45+1', '24h 15m', 520, 1350, 2000, 130, 75, 48, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
            ['12621', 'Tamil Nadu Express', 'Chennai Central', 'New Delhi', '22:00', '07:10+2', '33h 10m', 580, 1550, 2300, 140, 85, 52, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
            ['12622', 'Tamil Nadu Express', 'New Delhi', 'Chennai Central', '22:30', '07:50+2', '33h 20m', 580, 1550, 2300, 140, 85, 52, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
            ['12909', 'Garib Rath', 'Mumbai Central', 'Patna', '22:10', '04:30+2', '30h 20m', 350, 950, 0, 200, 120, 0, 'Tue,Thu,Sat'],
            ['12910', 'Garib Rath', 'Patna', 'Mumbai Central', '21:30', '03:55+2', '30h 25m', 350, 950, 0, 200, 120, 0, 'Mon,Wed,Fri'],
            ['12031', 'Amritsar Shatabdi', 'New Delhi', 'Amritsar', '07:20', '13:15', '5h 55m', 0, 700, 1050, 0, 120, 70, 'Mon,Tue,Wed,Thu,Fri,Sat,Sun'],
        ]
        for t in trains:
            ws_trains.append(t)

        # Bookings sheet
        ws_bookings = wb.create_sheet('Bookings')
        ws_bookings.append(['PNR', 'UserID', 'TrainNo', 'TrainName', 'From', 'To', 'Date', 'Class', 'Passengers', 'Fare', 'Status', 'BookedOn'])

        # Passengers sheet
        ws_pass = wb.create_sheet('Passengers')
        ws_pass.append(['PNR', 'Name', 'Age', 'Gender', 'SeatNo'])

        wb.save(EXCEL_FILE)
    return load_workbook(EXCEL_FILE)

def get_all_stations():
    wb = init_excel()
    ws = wb['Trains']
    stations = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:
            stations.add(row[2])
            stations.add(row[3])
    return sorted(list(stations))

def search_trains(from_city, to_city, date_str):
    wb = init_excel()
    ws = wb['Trains']
    results = []
    try:
        travel_date = datetime.strptime(date_str, '%Y-%m-%d')
        day_name = travel_date.strftime('%a')
    except:
        return results

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[2].lower() == from_city.lower() and row[3].lower() == to_city.lower():
            runs_on = row[13] if row[13] else ''
            if day_name in runs_on:
                results.append({
                    'train_no': row[0],
                    'train_name': row[1],
                    'from': row[2],
                    'to': row[3],
                    'departure': row[4],
                    'arrival': row[5],
                    'duration': row[6],
                    'sl_fare': row[7],
                    'ac3_fare': row[8],
                    'ac2_fare': row[9],
                    'sl_seats': row[10],
                    'ac3_seats': row[11],
                    'ac2_seats': row[12],
                    'runs_on': row[13]
                })
    return results

def generate_pnr():
    return ''.join(random.choices(string.digits, k=10))

def get_user(email):
    wb = init_excel()
    ws = wb['Users']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[2] == email:
            return {'id': row[0], 'name': row[1], 'email': row[2], 'password': row[3], 'phone': row[4], 'dob': row[5], 'gender': row[6]}
    return None

def register_user(name, email, password, phone, dob, gender):
    wb = init_excel()
    ws = wb['Users']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[2] == email:
            return False, 'Email already registered'
    uid = 'U' + ''.join(random.choices(string.digits, k=6))
    ws.append([uid, name, email, password, phone, dob, gender, str(datetime.now())])
    wb.save(EXCEL_FILE)
    return True, uid

def get_train_by_no(train_no):
    wb = init_excel()
    ws = wb['Trains']
    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[0]) == str(train_no):
            return {
                'train_no': row[0], 'train_name': row[1], 'from': row[2], 'to': row[3],
                'departure': row[4], 'arrival': row[5], 'duration': row[6],
                'sl_fare': row[7], 'ac3_fare': row[8], 'ac2_fare': row[9],
                'sl_seats': row[10], 'ac3_seats': row[11], 'ac2_seats': row[12]
            }
    return None

def save_booking(pnr, user_id, train_no, train_name, from_city, to_city, date, cls, passengers, fare):
    wb = init_excel()
    ws_b = wb['Bookings']
    ws_p = wb['Passengers']
    ws_b.append([pnr, user_id, train_no, train_name, from_city, to_city, date, cls, len(passengers), fare, 'Confirmed', str(datetime.now())])
    seat_num = random.randint(1, 72)
    for i, p in enumerate(passengers):
        ws_p.append([pnr, p['name'], p['age'], p['gender'], f"{cls[0]}{seat_num+i}"])
    wb.save(EXCEL_FILE)

def get_user_bookings(user_id):
    wb = init_excel()
    ws_b = wb['Bookings']
    ws_p = wb['Passengers']
    bookings = []
    for row in ws_b.iter_rows(min_row=2, values_only=True):
        if row[1] == user_id:
            pnr = row[0]
            passengers = []
            for prow in ws_p.iter_rows(min_row=2, values_only=True):
                if prow[0] == pnr:
                    passengers.append({'name': prow[1], 'age': prow[2], 'gender': prow[3], 'seat': prow[4]})
            bookings.append({
                'pnr': row[0], 'train_no': row[2], 'train_name': row[3],
                'from': row[4], 'to': row[5], 'date': row[6], 'class': row[7],
                'passengers_count': row[8], 'fare': row[9], 'status': row[10],
                'booked_on': row[11], 'passengers': passengers
            })
    return list(reversed(bookings))

def get_booking_by_pnr(pnr):
    wb = init_excel()
    ws_b = wb['Bookings']
    ws_p = wb['Passengers']
    for row in ws_b.iter_rows(min_row=2, values_only=True):
        if str(row[0]) == str(pnr):
            passengers = []
            for prow in ws_p.iter_rows(min_row=2, values_only=True):
                if str(prow[0]) == str(pnr):
                    passengers.append({'name': prow[1], 'age': prow[2], 'gender': prow[3], 'seat': prow[4]})
            return {
                'pnr': row[0], 'train_no': row[2], 'train_name': row[3],
                'from': row[4], 'to': row[5], 'date': row[6], 'class': row[7],
                'passengers_count': row[8], 'fare': row[9], 'status': row[10],
                'booked_on': row[11], 'passengers': passengers
            }
    return None

def cancel_booking(pnr):
    wb = init_excel()
    ws_b = wb['Bookings']
    for row in ws_b.iter_rows(min_row=2):
        if str(row[0].value) == str(pnr):
            row[10].value = 'Cancelled'
            wb.save(EXCEL_FILE)
            return True
    return False

# ─── ROUTES ────────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    stations = get_all_stations()
    today = datetime.now().strftime('%Y-%m-%d')
    return render_template('index.html', stations=stations, user=session.get('user'), today=today)

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        email = request.form.get('email')
        password = request.form.get('password')
        user = get_user(email)
        if user and user['password'] == password:
            session['user'] = user
            flash('Login successful! Welcome back, ' + user['name'], 'success')
            return redirect(url_for('index'))
        flash('Invalid email or password', 'error')
    return render_template('login.html')

@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        name = request.form.get('name')
        email = request.form.get('email')
        password = request.form.get('password')
        phone = request.form.get('phone')
        dob = request.form.get('dob')
        gender = request.form.get('gender')
        ok, msg = register_user(name, email, password, phone, dob, gender)
        if ok:
            flash('Registration successful! Please login.', 'success')
            return redirect(url_for('login'))
        flash(msg, 'error')
    return render_template('register.html')

@app.route('/logout')
def logout():
    session.clear()
    flash('Logged out successfully', 'success')
    return redirect(url_for('index'))

@app.route('/search', methods=['GET', 'POST'])
def search():
    if request.method == 'POST':
        from_city = request.form.get('from_city')
        to_city = request.form.get('to_city')
        date = request.form.get('journey_date')
        cls = request.form.get('class', 'ALL')
        quota = request.form.get('quota', 'GENERAL')
        trains = search_trains(from_city, to_city, date)
        stations = get_all_stations()
        return render_template('search_results.html', trains=trains, from_city=from_city,
                               to_city=to_city, date=date, cls=cls, quota=quota,
                               stations=stations, user=session.get('user'))
    return redirect(url_for('index'))

@app.route('/book/<train_no>', methods=['GET', 'POST'])
def book(train_no):
    if not session.get('user'):
        flash('Please login to book tickets', 'error')
        return redirect(url_for('login'))
    train = get_train_by_no(train_no)
    if not train:
        flash('Train not found', 'error')
        return redirect(url_for('index'))
    date = request.args.get('date', '')
    cls = request.args.get('class', 'SL')
    return render_template('booking.html', train=train, date=date, cls=cls, user=session.get('user'))

@app.route('/confirm_booking', methods=['POST'])
def confirm_booking():
    if not session.get('user'):
        return redirect(url_for('login'))
    train_no = request.form.get('train_no')
    date = request.form.get('date')
    cls = request.form.get('class')
    train = get_train_by_no(train_no)

    names = request.form.getlist('p_name[]')
    ages = request.form.getlist('p_age[]')
    genders = request.form.getlist('p_gender[]')

    passengers = [{'name': names[i], 'age': ages[i], 'gender': genders[i]} for i in range(len(names))]

    fare_map = {'SL': train['sl_fare'], 'AC3': train['ac3_fare'], 'AC2': train['ac2_fare']}
    base_fare = fare_map.get(cls, 0)
    total_fare = base_fare * len(passengers)

    pnr = generate_pnr()
    save_booking(pnr, session['user']['id'], train_no, train['train_name'],
                 train['from'], train['to'], date, cls, passengers, total_fare)

    return render_template('ticket.html', pnr=pnr, train=train, date=date, cls=cls,
                           passengers=passengers, fare=total_fare, user=session.get('user'))

@app.route('/my_bookings')
def my_bookings():
    if not session.get('user'):
        return redirect(url_for('login'))
    bookings = get_user_bookings(session['user']['id'])
    return render_template('my_bookings.html', bookings=bookings, user=session.get('user'))

@app.route('/pnr_status', methods=['GET', 'POST'])
def pnr_status():
    booking = None
    if request.method == 'POST':
        pnr = request.form.get('pnr')
        booking = get_booking_by_pnr(pnr)
        if not booking:
            flash('PNR not found', 'error')
    return render_template('pnr_status.html', booking=booking, user=session.get('user'))

@app.route('/cancel/<pnr>')
def cancel(pnr):
    if not session.get('user'):
        return redirect(url_for('login'))
    cancel_booking(pnr)
    flash(f'Booking {pnr} cancelled successfully. Refund will be processed.', 'success')
    return redirect(url_for('my_bookings'))

@app.route('/profile')
def profile():
    if not session.get('user'):
        return redirect(url_for('login'))
    bookings = get_user_bookings(session['user']['id'])
    return render_template('profile.html', user=session.get('user'), bookings=bookings)

@app.route('/api/stations')
def api_stations():
    return jsonify(get_all_stations())

if __name__ == '__main__':
    init_excel()
    app.run(debug=True, port=5000)
