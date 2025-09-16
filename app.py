from flask import Flask, render_template, request, redirect, url_for, session, send_file, Response, jsonify
import sqlite3, json, os, io, requests
from datetime import datetime
import xlsxwriter

app = Flask(__name__)
app.secret_key = 'secret_key'

DB = "cow_data.db"
USERS_FILE = "users.json"
PI_STREAM_BASE = os.getenv("PI_STREAM_BASE", "http://192.168.1.166:5001")

# ---------------- Telegram Config ----------------
TELEGRAM_TOKEN = "8319289537:AAHFg85Qv1dtVNh9M1F8d6uaoqwS_sF2yIg"
TELEGRAM_CHAT_ID = "6316752016"
TEMP_THRESHOLD = 41.0  # เกณฑ์อุณหภูมิ (°C)

def send_telegram_alert(temp, image_path=None):
    """ส่งข้อความแจ้งเตือน + แนบรูป (ถ้ามี) ไป Telegram"""
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
    msg = f"แจ้งเตือน! พบอุณหภูมิสูงเกินเกณฑ์\n{temp:.2f} °C"

    try:
        r1 = requests.post(url, data={"chat_id": TELEGRAM_CHAT_ID, "text": msg})
        print(" sendMessage:", r1.status_code, r1.text)

        if image_path and os.path.exists(image_path):
            url_photo = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendPhoto"
            with open(image_path, "rb") as f:
                r2 = requests.post(url_photo, data={"chat_id": TELEGRAM_CHAT_ID}, files={"photo": f})
                print("sendPhoto:", r2.status_code, r2.text)

        print("ส่งแจ้งเตือน Telegram แล้ว")
    except Exception as e:
        print("ส่งแจ้งเตือนไม่สำเร็จ:", e)

# -------------------- DB helpers -------------------------
def get_db():
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    return conn

def get_data(date=None, temp_min=None, start_time=None, end_time=None):
    conn = get_db()
    q = "SELECT * FROM cow_data WHERE temperature >= ?"
    params = [TEMP_THRESHOLD]  # ดึงเฉพาะที่ ≥ 41
    if date:
        q += " AND DATE(timestamp)=?"
        params.append(date)
    if temp_min:
        q += " AND temperature>=?"
        params.append(temp_min)
    if start_time:
        q += " AND time(timestamp)>=?"
        params.append(start_time)
    if end_time:
        q += " AND time(timestamp)<=?"
        params.append(end_time)
    q += " ORDER BY id DESC"
    rows = conn.execute(q, params).fetchall()
    conn.close()
    return rows

def load_users():
    if os.path.exists(USERS_FILE):
        with open(USERS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def save_users(users):
    with open(USERS_FILE, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=4)

# -------------------- Routes: auth ------------------------
@app.route('/')
def home():
    return redirect(url_for('login'))

@app.route('/login', methods=['GET','POST'])
def login():
    if request.method == 'POST':
        u = request.form['username'].strip()
        p = request.form['password']
        users = load_users()
        if u in users and users[u]['password'] == p:
            session['user'] = u
            session['role'] = users[u]['role']
            return redirect(url_for('dashboard'))
        return "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง"
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/register', methods=['POST'])
def register():
    username = request.form.get('new_username', '').strip()
    password = request.form.get('new_password', '').strip()
    if not username or not password:
        return "กรุณากรอกชื่อผู้ใช้และรหัสผ่านให้ครบถ้วน", 400
    users = load_users()
    if username in users:
        return "ชื่อผู้ใช้นี้ถูกใช้งานแล้ว", 400
    users[username] = {"password": password, "role": "user"}
    save_users(users)
    return redirect(url_for('login'))

# -------------------- Dashboard ---------------------------
@app.route('/dashboard')
def dashboard():
    if 'user' not in session:
        return redirect(url_for('login'))

    date = request.args.get('date')
    start_hour = request.args.get('start_hour')
    start_min = request.args.get('start_min')
    end_hour = request.args.get('end_hour')
    end_min = request.args.get('end_min')

    # รวมเวลา
    start_time = f"{start_hour}:{start_min}" if start_hour and start_min else None
    end_time   = f"{end_hour}:{end_min}" if end_hour and end_min else None

    # ดึงข้อมูล (อาจจะว่าง)
    data = get_data(date=date, start_time=start_time, end_time=end_time)

    return render_template(
        'dashboard.html',
        data=data,
        active_page='dashboard',
        role=session.get('role'),
        username=session.get('user'),
        date_val=date,
        start_hour_val=start_hour,
        start_min_val=start_min,
        end_hour_val=end_hour,
        end_min_val=end_min
    )


# -------------------- Download Excel ----------------------
@app.route('/download_xlsx')
def download_xlsx():
    if 'user' not in session:
        return redirect(url_for('login'))

    rows = get_data()
    if not rows:
        return "ไม่พบข้อมูล", 404

    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {'in_memory': True})
    ws = wb.add_worksheet("cow_data")

    headers = ["เวลา", "อุณหภูมิ (°C)", "รูปภาพ"]
    for c, h in enumerate(headers):
        ws.write(0, c, h)

    ws.set_column(0, 0, 22)
    ws.set_column(1, 1, 13)
    ws.set_column(2, 2, 20)

    r_excel = 1
    for r in rows:
        ws.write(r_excel, 0, r['timestamp'])
        try:
            ws.write_number(r_excel, 1, float(r['temperature']))
        except:
            ws.write(r_excel, 1, r['temperature'])

        img_path = r['image_path']
        if img_path and os.path.exists(img_path):
            ws.set_row(r_excel, 80)
            ws.insert_image(r_excel, 2, img_path, {'x_scale': 0.4, 'y_scale': 0.4})

        r_excel += 1

    wb.close()
    out.seek(0)
    return send_file(out, as_attachment=True, download_name="cow_data.xlsx")

# -------------------- Users -------------------------------
@app.route('/users')
def users_page():
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    return render_template('users.html', users=load_users(), active_page='users')

@app.route('/add_user', methods=['GET','POST'])
def add_user():
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    if request.method == 'POST':
        u = request.form['username'].strip()
        p = request.form['password']
        r = request.form['role']
        users = load_users()
        if u in users:
            return "ผู้ใช้นี้มีอยู่แล้ว"
        users[u] = {'password': p, 'role': r}
        save_users(users)
        return redirect(url_for('users_page'))
    return render_template('add_user.html', active_page='users')

@app.route('/edit_user/<username>', methods=['GET','POST'])
def edit_user(username):
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    users = load_users()
    if username not in users:
        return "ไม่พบผู้ใช้"
    if request.method == 'POST':
        users[username]['password'] = request.form['password']
        users[username]['role'] = request.form['role']
        save_users(users)
        return redirect(url_for('users_page'))
    return render_template('edit_user.html', username=username, user=users[username], active_page='users')

@app.route('/delete_user/<username>')
def delete_user(username):
    if 'user' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    if username == session.get('user'):
        return "ลบตัวเองไม่ได้"
    users = load_users()
    if username in users:
        del users[username]
        save_users(users)
    return redirect(url_for('users_page'))

# -------------------- Upload API --------------------------
@app.route('/upload', methods=['POST'])
def upload():
    image = request.files.get('image')
    temperature = request.form.get('temperature')
    if not image or not temperature:
        return "Missing image or temperature", 400

    try:
        temp_val = float(temperature.strip())
    except:
        return "Invalid temperature", 400

    if temp_val < TEMP_THRESHOLD:
        print(f"ℹTemp {temp_val} °C < {TEMP_THRESHOLD}, not saved")
        return "ต่ำกว่าเกณฑ์ ไม่บันทึก", 200

    fname = f"thermal_{datetime.now().strftime('%Y%m%d_%H%M%S')}.jpg"
    save_path = os.path.join('static', 'images', fname)
    os.makedirs(os.path.dirname(save_path), exist_ok=True)
    image.save(save_path)

    conn = get_db()
    conn.execute(
        "INSERT INTO cow_data (temperature, timestamp, image_path) VALUES (?, datetime('now','localtime'), ?)",
        (temp_val, save_path)
    )
    conn.commit()
    conn.close()

    send_telegram_alert(temp_val, save_path)
    print(f"Saved + Alert: {temp_val} °C")
    return "บันทึกสำเร็จ", 200

# -------------------- Delete Image ------------------------
@app.route('/delete_image/<int:image_id>', methods=['POST'])
def delete_image(image_id):
    if 'user' not in session:
        return jsonify({'ok': False, 'error': 'unauthorized'}), 401

    conn = get_db()
    row = conn.execute("SELECT image_path FROM cow_data WHERE id=?", (image_id,)).fetchone()
    if not row:
        conn.close()
        return jsonify({'ok': False, 'error': 'not_found'}), 404

    img_path = row['image_path']
    try:
        if img_path and os.path.exists(img_path):
            os.remove(img_path)
    except Exception:
        pass

    conn.execute("DELETE FROM cow_data WHERE id=?", (image_id,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# -------------------- Realtime ----------------------------
@app.route('/realtime')
def realtime_camera():
    if 'user' not in session:
        return redirect(url_for('login'))
    return render_template('realtime.html', active_page='realtime', pi_stream_base=PI_STREAM_BASE)

# -------------------- Run App -----------------------------
if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
