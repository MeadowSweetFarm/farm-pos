import streamlit as st
import sqlite3
import pandas as pd
from datetime import datetime, date, timedelta
import random
import string
import io
import barcode
from barcode.writer import ImageWriter
from PIL import Image
from reportlab.lib.pagesizes import letter, A4
from reportlab.pdfgen import canvas
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
import stripe
import os
import smtplib
from email.mime.text import MIMEText

# Database: use Supabase (PostgreSQL) when DATABASE_URL is set, otherwise SQLite
DATABASE_URL = os.environ.get("DATABASE_URL", "")
USE_POSTGRES = bool(DATABASE_URL)

if USE_POSTGRES:
    import psycopg2
    from psycopg2.extras import RealDictCursor
    DB_MODE = "Supabase (PostgreSQL)"
else:
    # Fallback SQLite
    try:
        if not os.path.isdir("/data"):
            os.makedirs("/data", exist_ok=True)
    except Exception:
        pass
    if os.path.isdir("/data") and os.access("/data", os.W_OK):
        DB_PATH = "/data/market_pos.db"
        DB_MODE = "persistent (/data)"
    else:
        DB_PATH = "market_pos.db"
        DB_MODE = "temporary (will reset on deploy)"

class PGCursor:
    def __init__(self, cursor):
        self._cursor = cursor
        self.lastrowid = None
    def execute(self, sql, params=None):
        if params is not None:
            sql = sql.replace("?", "%s")
        # Capture last insert id for Postgres
        if "INSERT INTO" in sql.upper() and "RETURNING" not in sql.upper():
            sql = sql.rstrip().rstrip(";") + " RETURNING id"
        result = self._cursor.execute(sql, params)
        if "RETURNING" in sql.upper():
            row = self._cursor.fetchone()
            if row:
                self.lastrowid = row[0]
        return result
    def __getattr__(self, name):
        return getattr(self._cursor, name)

class PGConn:
    """Thin wrapper so existing ? placeholders work with psycopg2."""
    def __init__(self, conn):
        self._conn = conn
    def cursor(self):
        return PGCursor(self._conn.cursor())
    def execute(self, sql, params=None):
        if params is not None:
            sql = sql.replace("?", "%s")
        return self._conn.cursor().execute(sql, params)
    def commit(self):
        return self._conn.commit()
    def close(self):
        return self._conn.close()
    def __getattr__(self, name):
        return getattr(self._conn, name)

def get_conn():
    if USE_POSTGRES:
        return PGConn(psycopg2.connect(DATABASE_URL))
    conn = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA busy_timeout=30000")
    return conn


def split_and_transfer(sale_id, cart, location_id, total_amount, payment_intent_id=None):
    """After a successful charge, transfer location fee and producer shares."""
    import stripe
    stripe.api_key = get_setting("stripe_secret_key") or os.environ.get("STRIPE_SECRET_KEY")
    if not stripe.api_key:
        return False, "No Stripe key"
    try:
        loc = read_sql("SELECT stripe_account_id, location_fee_percent FROM locations WHERE id=?", get_conn(), params=(location_id,))
        if loc.empty or not loc.iloc[0].get("stripe_account_id"):
            return False, "Location has no Stripe account"
        loc_acct = loc.iloc[0]["stripe_account_id"]
        loc_fee_pct = float(loc.iloc[0].get("location_fee_percent") or 0) / 100.0

        # Group by producer
        from collections import defaultdict
        by_producer = defaultdict(float)
        for item in cart:
            by_producer[item["vendor_id"]] += item["price"] * item["qty"]

        transfers = []
        for vendor_id, amount in by_producer.items():
            v = read_sql("SELECT stripe_account_id, name FROM vendors WHERE id=?", get_conn(), params=(vendor_id,))
            if v.empty or not v.iloc[0].get("stripe_account_id"):
                continue
            producer_share = amount * (1 - loc_fee_pct)
            loc_share = amount * loc_fee_pct
            # Transfer producer share
            t1 = stripe.Transfer.create(
                amount=int(producer_share * 100),
                currency="usd",
                destination=v.iloc[0]["stripe_account_id"],
                transfer_group=f"sale_{sale_id}",
                metadata={"sale_id": str(sale_id), "vendor_id": str(vendor_id)}
            )
            transfers.append(t1.id)
            # Transfer location fee
            if loc_share > 0:
                t2 = stripe.Transfer.create(
                    amount=int(loc_share * 100),
                    currency="usd",
                    destination=loc_acct,
                    transfer_group=f"sale_{sale_id}",
                    metadata={"sale_id": str(sale_id), "type": "location_fee"}
                )
                transfers.append(t2.id)
        return True, transfers
    except Exception as e:
        return False, str(e)


def init_db():
    conn = get_conn()
    c = conn.cursor()
    if USE_POSTGRES:
        # PostgreSQL schema
        c.execute('''CREATE TABLE IF NOT EXISTS locations (
            id SERIAL PRIMARY KEY,
            name TEXT UNIQUE NOT NULL,
            address TEXT,
            phone TEXT,
            email TEXT,
            admin_name TEXT,
            admin_address TEXT,
            admin_phone TEXT,
            admin_email TEXT,
            admin_pin TEXT DEFAULT '1234',
            website TEXT,
            schedule TEXT,
            location_fee_percent REAL DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS vendors (
            id SERIAL PRIMARY KEY,
            name TEXT UNIQUE NOT NULL,
            company_name TEXT,
            address TEXT,
            phone TEXT,
            contact_name TEXT,
            fee_percent REAL DEFAULT 10.0,
            contact TEXT,
            pin TEXT DEFAULT '1234',
            stripe_account_id TEXT,
            website TEXT,
            schedule TEXT,
            location_fee_percent REAL DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS location_vendors (
            id SERIAL PRIMARY KEY,
            location_id INTEGER,
            vendor_id INTEGER,
            fee_percent REAL DEFAULT 10.0,
            pin TEXT DEFAULT '1234',
            UNIQUE(location_id, vendor_id)
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS products (
            id SERIAL PRIMARY KEY,
            vendor_id INTEGER,
            name TEXT NOT NULL,
            price REAL NOT NULL,
            barcode TEXT UNIQUE NOT NULL,
            inventory INTEGER DEFAULT 0,
            category TEXT,
            unit_type TEXT DEFAULT 'each',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS location_inventory (
            id SERIAL PRIMARY KEY,
            location_id INTEGER,
            product_id INTEGER,
            inventory INTEGER DEFAULT 0,
            UNIQUE(location_id, product_id)
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS inventory_log (
            id SERIAL PRIMARY KEY,
            product_id INTEGER,
            location_id INTEGER,
            change_qty INTEGER,
            reason TEXT,
            notes TEXT,
            timestamp TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS sales (
            id SERIAL PRIMARY KEY,
            location_id INTEGER,
            sale_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            total_amount REAL,
            payment_method TEXT
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS sale_items (
            id SERIAL PRIMARY KEY,
            sale_id INTEGER,
            product_id INTEGER,
            vendor_id INTEGER,
            quantity INTEGER,
            unit_price REAL,
            line_total REAL
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS predelivery_orders (
            id SERIAL PRIMARY KEY,
            order_number TEXT UNIQUE,
            vendor_id INTEGER,
            location_id INTEGER,
            customer_email TEXT,
            customer_name TEXT,
            requested_pickup_date DATE,
            confirmed_pickup_date DATE,
            status TEXT DEFAULT 'Requested',
            location_fee_percent REAL DEFAULT 0,
            total REAL DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            producer_reviewed_at TIMESTAMP,
            customer_approved_at TIMESTAMP,
            expires_at TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS predelivery_items (
            id SERIAL PRIMARY KEY,
            order_id INTEGER,
            product_id INTEGER,
            quantity INTEGER,
            unit_price REAL,
            reserved INTEGER DEFAULT 0
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS categories (
            id SERIAL PRIMARY KEY,
            name TEXT UNIQUE NOT NULL
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS customers (
            id SERIAL PRIMARY KEY,
            name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            phone TEXT,
            address TEXT,
            password_hash TEXT NOT NULL,
            login_token TEXT UNIQUE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS location_entries (
            id SERIAL PRIMARY KEY,
            customer_id INTEGER,
            location_id INTEGER,
            arrived_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            method TEXT DEFAULT 'QR'
        )''')
    else:
        # Original SQLite schema
        c.execute('''CREATE TABLE IF NOT EXISTS locations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL,
            address TEXT,
            phone TEXT,
            email TEXT,
            admin_name TEXT,
            admin_address TEXT,
            admin_phone TEXT,
            admin_email TEXT,
            admin_pin TEXT DEFAULT '1234',
            website TEXT,
            schedule TEXT,
            location_fee_percent REAL DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS vendors (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL,
            company_name TEXT,
            address TEXT,
            phone TEXT,
            contact_name TEXT,
            fee_percent REAL DEFAULT 10.0,
            contact TEXT,
            pin TEXT DEFAULT '1234',
            stripe_account_id TEXT,
            website TEXT,
            schedule TEXT,
            location_fee_percent REAL DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS location_vendors (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            location_id INTEGER,
            vendor_id INTEGER,
            fee_percent REAL DEFAULT 10.0,
            pin TEXT DEFAULT '1234',
            UNIQUE(location_id, vendor_id)
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            vendor_id INTEGER,
            name TEXT NOT NULL,
            price REAL NOT NULL,
            barcode TEXT UNIQUE NOT NULL,
            inventory INTEGER DEFAULT 0,
            category TEXT,
            unit_type TEXT DEFAULT 'each',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS location_inventory (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            location_id INTEGER,
            product_id INTEGER,
            inventory INTEGER DEFAULT 0,
            UNIQUE(location_id, product_id)
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS inventory_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER,
            location_id INTEGER,
            change_qty INTEGER,
            reason TEXT,
            notes TEXT,
            timestamp TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS sales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            location_id INTEGER,
            sale_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            total_amount REAL,
            payment_method TEXT
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS sale_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sale_id INTEGER,
            product_id INTEGER,
            vendor_id INTEGER,
            quantity INTEGER,
            unit_price REAL,
            line_total REAL
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS customers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            phone TEXT,
            address TEXT,
            password_hash TEXT NOT NULL,
            login_token TEXT UNIQUE,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS location_entries (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            customer_id INTEGER,
            location_id INTEGER,
            arrived_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            method TEXT DEFAULT 'QR'
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_type TEXT,
            user_id INTEGER,
            action TEXT,
            details TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )''')
    conn.commit()
    conn.close()

def is_open_now(schedule_json):
    if not schedule_json:
        return None
    try:
        import json
        from datetime import datetime
        import pytz
        sched = json.loads(schedule_json)
        # Use Central Time for Montana locations
        central = pytz.timezone("America/Denver")
        now = datetime.now(central)
        day = now.strftime("%A")
        if day not in sched or not sched[day].get("open"):
            return False
        open_t = datetime.strptime(sched[day]["open"], "%H:%M").time()
        close_t = datetime.strptime(sched[day]["close"], "%H:%M").time()
        return open_t <= now.time() <= close_t
    except:
        return None

def phone_link(phone):
    if not phone:
        return ""
    clean = ''.join(c for c in str(phone) if c.isdigit() or c == '+')
    return f'<a href="tel:{clean}">{phone}</a>'

def get_smtp_config():
    """Load SMTP/API settings from environment only."""
    return {
        "server": os.environ.get("SMTP_SERVER", "smtp.resend.com"),
        "port": int(os.environ.get("SMTP_PORT", 587)),
        "user": os.environ.get("SMTP_USER", "resend"),
        "password": os.environ.get("SMTP_PASS") or os.environ.get("RESEND_API_KEY"),
        "from_email": os.environ.get("FROM_EMAIL", "info@farmfreshmt.com"),
        "debug": f"SMTP_PASS len: {len(os.environ.get('SMTP_PASS',''))} | RESEND len: {len(os.environ.get('RESEND_API_KEY',''))} | keys: {[k for k in os.environ if 'RESEND' in k or 'SMTP' in k]}"
    }

def send_sms(to_phone, body):
    """Send SMS via Twilio."""
    sid = os.environ.get("TWILIO_ACCOUNT_SID")
    token = os.environ.get("TWILIO_AUTH_TOKEN")
    from_num = os.environ.get("TWILIO_FROM_NUMBER")
    if not all([sid, token, from_num, to_phone]):
        return False, "Twilio not configured"
    try:
        import requests
        r = requests.post(
            f"https://api.twilio.com/2010-04-01/Accounts/{sid}/Messages.json",
            auth=(sid, token),
            data={"From": from_num, "To": to_phone, "Body": body},
            timeout=10
        )
        if r.status_code in (200, 201):
            return True, "SMS sent"
        return False, f"Twilio error: {r.status_code} {r.text}"
    except Exception as e:
        return False, str(e)

def send_email(to_email, subject, body):
    """Send email via Resend HTTP API."""
    cfg = get_smtp_config()
    api_key = cfg.get("password")
    from_email = cfg.get("from_email") or "info@farmfreshmt.com"
    if not api_key:
        return False, "API key missing"
    try:
        import requests
        r = requests.post(
            "https://api.resend.com/emails",
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json"
            },
            json={
                "from": from_email,
                "to": [to_email],
                "subject": subject,
                "text": body
            },
            timeout=15
        )
        if r.status_code in (200, 201):
            return True, "Email sent"
        return False, f"Resend API error: {r.status_code} {r.text}"
    except Exception as e:
        return False, str(e)

def hash_password(pw):
    """Hash password. Uses bcrypt if available, otherwise SHA-256 with salt."""
    try:
        import bcrypt
        return bcrypt.hashpw(pw.encode(), bcrypt.gensalt()).decode()
    except ImportError:
        import hashlib
        salt = "farmfreshmt"
        return hashlib.sha256((salt + pw).encode()).hexdigest()

def check_password(pw, hashed):
    try:
        import bcrypt
        return bcrypt.checkpw(pw.encode(), hashed.encode())
    except:
        import hashlib
        salt = "farmfreshmt"
        return hashlib.sha256((salt + pw).encode()).hexdigest() == hashed

def create_customer(name, email, password, phone="", address=""):
    token = ''.join(random.choices(string.ascii_letters + string.digits, k=32))
    conn = get_conn()
    c = conn.cursor()
    c.execute("""INSERT INTO customers (name, email, phone, address, password_hash, login_token)
                 VALUES (?,?,?,?,?,?)""",
              (name, email, phone, address, hash_password(password), token))
    conn.commit()
    conn.close()
    return token

def read_sql(sql, conn=None, params=None):
    """pandas read_sql that works with both SQLite and PostgreSQL."""
    if conn is None:
        conn = get_conn()
    if USE_POSTGRES and params is not None:
        sql = sql.replace("?", "%s")
    return pd.read_sql(sql, conn, params=params)

def log_audit(user_type, user_id, action, details=""):
    try:
        conn = get_conn()
        conn.execute("INSERT INTO audit_log (user_type, user_id, action, details) VALUES (?,?,?,?)",
                     (user_type, user_id, action, details))
        conn.commit()
        conn.close()
    except:
        pass

def log_inventory_change(product_id, change_qty, reason, notes="", conn=None):
    close_after = False
    if conn is None:
        conn = get_conn()
        close_after = True
    conn.execute("INSERT INTO inventory_log (product_id, change_qty, reason, notes) VALUES (?, ?, ?, ?)",
                 (product_id, change_qty, reason, notes))
    if close_after:
        conn.commit()
        conn.close()

def get_setting(key, default=""):
    conn = get_conn()
    row = read_sql("SELECT value FROM settings WHERE key=?", conn, params=(key,))
    conn.close()
    return row.iloc[0,0] if not row.empty else default

def set_setting(key, value):
    conn = get_conn()
    if USE_POSTGRES:
        conn.execute("""INSERT INTO settings (key, value) VALUES (%s, %s)
                        ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value""", (key, value))
    else:
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?,?)", (key, value))
    conn.commit()
    conn.close()

# Ensure columns / tables exist for upgrades
try:
    conn = get_conn()
    for stmt in [
        "ALTER TABLE sales ADD COLUMN location_id INTEGER",
        "ALTER TABLE inventory_log ADD COLUMN location_id INTEGER",
        "ALTER TABLE locations ADD COLUMN website TEXT",
        "ALTER TABLE vendors ADD COLUMN website TEXT",
        "ALTER TABLE locations ADD COLUMN schedule TEXT",
        "ALTER TABLE locations ADD COLUMN logo_url TEXT",
        "ALTER TABLE sales ADD COLUMN customer_id INTEGER",
        "ALTER TABLE locations ADD COLUMN stripe_account_id TEXT",
        "ALTER TABLE customers ADD COLUMN suspended INTEGER DEFAULT 0",
        "ALTER TABLE customers ADD COLUMN birthday DATE",
        "ALTER TABLE products ADD COLUMN image_url TEXT",
        "ALTER TABLE products ADD COLUMN unit_type TEXT DEFAULT 'each'",
        "ALTER TABLE locations ADD COLUMN predelivery_fee_percent REAL DEFAULT 0",
    ]:
        try:
            conn.execute(stmt)
        except:
            pass
    conn.commit()
    conn.close()
except:
    pass

init_db()

st.set_page_config(page_title="Farm Fresh Montana", layout="wide", initial_sidebar_state="expanded")

# Inject Open Graph tags into the document head for link previews
st.components.v1.html("""
<script>
try {
  const head = window.parent.document.head;
  if (!head.querySelector('meta[property="og:title"]')) {
    const tags = [
      ['property', 'og:title', 'Farm Fresh Montana'],
      ['property', 'og:description', 'Local Farms. Real Food. Strong Communities. Fresh farm and ranch products direct to you.'],
      ['property', 'og:url', 'https://www.farmfreshmt.com'],
      ['property', 'og:type', 'website'],
      ['name', 'description', 'Local Farms. Real Food. Strong Communities.']
    ];
    tags.forEach(([attr, name, content]) => {
      const meta = document.createElement('meta');
      meta.setAttribute(attr, name);
      meta.setAttribute('content', content);
      head.appendChild(meta);
    });
    window.parent.document.title = 'Farm Fresh Montana';
  }
} catch(e) {}
</script>
""", height=0)

# Minimal CSS so content is always visible + mobile friendly
st.markdown("""
<style>
    .stApp { background-color: #FFFFFF !important; color: #1a1a1a !important; }
    .stApp p, .stApp span, .stApp label, .stApp h1, .stApp h2, .stApp h3 { color: #1a1a1a !important; }
    .stTextInput > div > div > input,
    .stTextArea > div > div > textarea,
    .stNumberInput > div > div > input,
    .stSelectbox > div > div { background-color: #FFFFFF !important; color: #1a1a1a !important; }
    [data-testid="stSidebar"] { background-color: #1B4D3E; }
    [data-testid="stSidebar"] * { color: #FFFFFF !important; }
    .stButton > button { color: #FFFFFF !important; }
    .hdr { margin-top: 1.5rem !important; }
    @media (max-width: 768px) {
        .stApp { padding: 0.5rem; }
        h1, h2, h3 { font-size: 1.3rem !important; }
        .stButton > button { width: 100%; }
    }
</style>
""", unsafe_allow_html=True)

# Header only on public pages (not when logged in)
if st.session_state.get("role") is None:
    try:
        col_logo, col_title = st.columns([1, 3])
        with col_logo:
            st.image("logo_circular.jpg", width=80)
        with col_title:
            st.markdown("<h3 style='color:#1B4D3E; margin:0;'>Farm Fresh Montana</h3>", unsafe_allow_html=True)
            st.markdown("<p style='color:#5C4A3A; margin:0; font-size:0.9rem;'>Local Farms. Real Food. Strong Communities.</p>", unsafe_allow_html=True)
    except:
        st.title("Farm Fresh Montana")
    st.markdown("---")

# Initialize session state early
if "role" not in st.session_state:
    st.session_state.role = None
    st.session_state.vendor_id = None
    st.session_state.producer_name = None
    st.session_state.location_id = None
    st.session_state.location_name = None

def logout():
    st.session_state.role = None
    st.session_state.vendor_id = None
    st.session_state.producer_name = None
    st.session_state.location_id = None
    st.session_state.location_name = None
    st.session_state.customer_id = None
    st.session_state.customer_name = None
    st.rerun()

# Handle password reset link
query_params = st.query_params
if query_params.get("page") == "policies":
    st.header("Privacy Policy")
    st.write("**Farm Fresh Montana**")
    st.write("We collect your name, email, phone, and order details to process orders and send confirmations. We do not sell or share your SMS opt-in data or personal information with third parties for marketing purposes. You may opt out of SMS by replying STOP.")
    st.markdown("---")
    st.header("Terms & Conditions")
    st.write("**Farm Fresh Montana**")
    st.write("By using this service you agree to these terms. Predelivery orders are paid before pickup. Location orders are paid at checkout. All sales are final unless stated by the producer.")
    st.write("**SMS Terms:** By providing your phone number you consent to receive order messages. Message and data rates may apply. Reply STOP to opt out. Reply HELP for help.")
    st.stop()
if "reset" in query_params and st.session_state.role is None:
    reset_token = query_params["reset"]
    row = read_sql("SELECT id, email FROM customers WHERE login_token=?", get_conn(), params=(reset_token,))
    if not row.empty:
        st.header("Reset Password")
        new_pw = st.text_input("New Password", type="password")
        confirm_pw = st.text_input("Confirm Password", type="password")
        if st.button("Set New Password"):
            if new_pw and new_pw == confirm_pw and len(new_pw) >= 7:
                conn = get_conn()
                conn.execute("UPDATE customers SET password_hash=?, login_token=NULL WHERE id=?", (hash_password(new_pw), int(row.iloc[0].id)))
                conn.commit()
                conn.close()
                st.success("Password updated. You can now log in.")
                st.query_params.clear()
            else:
                st.error("Passwords must match and be at least 7 characters.")
        st.stop()
    else:
        st.error("Invalid or expired reset link.")
        st.stop()

# Handle Stripe payment success
if "paid" in query_params:
    order_num = query_params["paid"]
    conn = get_conn()
    conn.execute("UPDATE predelivery_orders SET status='Ready for Delivery', customer_approved_at=CURRENT_TIMESTAMP WHERE order_number=?", (order_num,))
    conn.commit()
    conn.close()
    st.success(f"Payment received for {order_num}. Order is ready for scheduled pickup.")
    st.query_params.clear()
    st.stop()

# Handle predelivery approval link
if "approve" in query_params and st.session_state.role is None:
    order_num = query_params["approve"]
    order = read_sql("SELECT * FROM predelivery_orders WHERE order_number=?", get_conn(), params=(order_num,))
    if not order.empty:
        o = order.iloc[0]
        st.header(f"Confirm Order {order_num}")
        st.write(f"Customer: {o.customer_name}")
        st.write(f"Pickup: {o.requested_pickup_date}")
        items = read_sql("""SELECT p.name, pi.quantity, pi.unit_price 
                            FROM predelivery_items pi JOIN products p ON pi.product_id=p.id
                            WHERE pi.order_id=?""", get_conn(), params=(int(o.id),))
        if not items.empty:
            st.dataframe(items[["name", "quantity", "unit_price"]])
            total = (items["quantity"] * items["unit_price"]).sum()
            st.metric("Total", f"${total:.2f}")
        if st.button("Confirm and Pay", type="primary"):
            try:
                import stripe
                stripe.api_key = os.environ.get("STRIPE_SECRET_KEY")
                if stripe.api_key:
                    session = stripe.checkout.Session.create(
                        line_items=[{
                            "price_data": {
                                "currency": "usd",
                                "product_data": {"name": f"Order {order_num}"},
                                "unit_amount": int(total * 100),
                            },
                            "quantity": 1,
                        }],
                        mode="payment",
                        success_url=f"https://www.farmfreshmt.com/?paid={order_num}",
                        cancel_url=f"https://www.farmfreshmt.com/?approve={order_num}",
                    )
                    st.success("Click the link below to pay:")
                    st.markdown(f'**[Pay with Stripe]({session.url})**')
                    st.stop()
                else:
                    st.warning("Stripe is not configured.")
            except Exception as e:
                st.error(f"Payment error: {e}")
                st.stop()
        st.stop()
    else:
        st.error("Order not found.")
        st.stop()

# Check for location detail view via query param
if "location_id" in query_params and st.session_state.role is None:
    try:
        loc_id = int(query_params["location_id"])
        loc = read_sql("SELECT * FROM locations WHERE id=?", get_conn(), params=(loc_id,))
        if not loc.empty:
            l = loc.iloc[0]
            st.header(l["name"])
            if l.get("website"):
                st.markdown(f"**Website:** [{l['website']}]({l['website']})")
            addr = l.get('address') or 'Not listed'
            maps_url = "https://maps.google.com/?q=" + addr.replace(' ', '+').replace(',', '%2C')
            st.markdown(f"**Address:** <a href=\"{maps_url}\" target=\"_blank\">{addr}</a>", unsafe_allow_html=True)
            st.markdown(f"**Phone:** {phone_link(l.get('phone')) or 'Not listed'}", unsafe_allow_html=True)
            st.markdown(f"**Email:** {l.get('email') or 'Not listed'}")
            if st.button("← Back to Home"):
                st.query_params.clear()
                st.rerun()
            st.stop()
    except:
        pass

# Customer predelivery order review (when logged in)
if st.session_state.get("customer_id") and st.session_state.get("role") is None and not st.session_state.get("predelivery_mode"):
    if st.button("← Back to Home"):
        st.session_state.customer_id = None
        st.rerun()
    if st.button("New Predelivery Order"):
        st.session_state.predelivery_mode = True
        st.rerun()
    st.header("My Predelivery Orders")
    with st.expander("Edit My Account"):
        new_name = st.text_input("Name", value=st.session_state.customer_name or "")
        new_phone = st.text_input("Phone")
        if st.button("Save Account"):
            conn = get_conn()
            conn.execute("UPDATE customers SET name=? WHERE id=?", (new_name, st.session_state.customer_id))
            conn.commit()
            conn.close()
            st.session_state.customer_name = new_name
            st.success("Account updated.")
    orders = read_sql("""SELECT * FROM predelivery_orders 
                         WHERE customer_email = (SELECT email FROM customers WHERE id=?)
                         ORDER BY created_at DESC""", 
                      get_conn(), params=(st.session_state.customer_id,))
    if orders.empty:
        st.info("No predelivery orders yet.")
    else:
        open_orders = orders[~orders.status.isin(["Ready for Delivery", "Picked Up", "Completed"])]
        history = orders[orders.status.isin(["Ready for Delivery", "Picked Up", "Completed"])]
        for _, orow in open_orders.iterrows():
            with st.expander(f"{orow.order_number} — {orow.status} — Pickup {orow.requested_pickup_date}", expanded=True):
                st.write(f"Status: {orow.status}")
                items = read_sql("""SELECT p.name, pi.quantity, pi.unit_price 
                                    FROM predelivery_items pi JOIN products p ON pi.product_id=p.id
                                    WHERE pi.order_id=?""", get_conn(), params=(int(orow.id),))
                if not items.empty:
                    st.dataframe(items, use_container_width=True)
        if not history.empty:
            with st.expander("Predelivery History"):
                for _, orow in history.iterrows():
                    st.write(f"{orow.order_number} — {orow.status} — Pickup {orow.requested_pickup_date}")
    st.markdown("---")
    st.header("Location Purchases")
    loc_sales = read_sql("""SELECT s.id, s.sale_date, l.name as location, s.total_amount, s.payment_method
                            FROM sales s JOIN locations l ON s.location_id = l.id
                            WHERE s.customer_id = ? ORDER BY s.sale_date DESC""",
                         get_conn(), params=(st.session_state.customer_id,))
    if loc_sales.empty:
        st.info("No location purchases yet.")
    else:
        for _, srow in loc_sales.iterrows():
            with st.expander(f"{srow.location} — {srow.sale_date} — ${srow.total_amount:.2f}"):
                items = read_sql("""SELECT p.name, si.quantity, si.unit_price, si.line_total
                                    FROM sale_items si JOIN products p ON si.product_id=p.id
                                    WHERE si.sale_id=?""", get_conn(), params=(int(srow.id),))
                if not items.empty:
                    st.dataframe(items, use_container_width=True)
                if st.button("Reprint Receipt", key=f"repr_{srow.id}"):
                    st.session_state.last_receipt = {
                        "sale_id": int(srow.id),
                        "total": float(srow.total_amount),
                        "payment_method": srow.payment_method,
                        "items": [{"name": it.name, "qty": int(it.quantity), "price": float(it.unit_price), "producer_name": ""} for _, it in items.iterrows()],
                        "location_name": srow.location,
                        "location_id": None
                    }
                    st.rerun()
    st.stop()
    st.session_state.role = None
    st.session_state.vendor_id = None
    st.session_state.producer_name = None
    st.session_state.location_id = None
    st.session_state.location_name = None
    st.rerun()

if st.session_state.role is None:
    if st.session_state.get("predelivery_mode"):
        st.header("Request Predelivery Order")
        st.write("Select a producer and location, choose products, and request a pickup date.")
        vendors = read_sql("SELECT id, name FROM vendors ORDER BY name", get_conn())
        if vendors.empty:
            st.info("No vendors available yet.")
        else:
            sel_v = st.selectbox("Producer", vendors["name"].tolist())
            vrow = vendors[vendors.name == sel_v].iloc[0]
            locs = read_sql("""
                SELECT l.id, l.name FROM locations l
                JOIN location_vendors lv ON lv.location_id = l.id
                WHERE lv.vendor_id = ?
            """, get_conn(), params=(int(vrow.id),))
            if locs.empty:
                st.info("This producer is not linked to any locations.")
            else:
                sel_l = st.selectbox("Location", locs["name"].tolist())
                lrow = locs[locs.name == sel_l].iloc[0]
                prods = read_sql("""
                    SELECT p.id, p.name, p.price, COALESCE(p.inventory, 0) as producer_stock
                    FROM products p
                    WHERE p.vendor_id = ?
                """, get_conn(), params=(int(vrow.id),))
                if prods.empty:
                    st.info("No products for this producer at the location.")
                else:
                    st.subheader("Products")
                    qtys = {}
                    for _, p in prods.iterrows():
                        avail = int(p.producer_stock)
                        qtys[p.id] = st.number_input(f"{p['name']} (${p.price:.2f}) — Producer Inventory: {avail}", 
                                                     min_value=0, max_value=avail, value=0, key=f"pre_{p.id}")
                    pickup = st.date_input("Requested Pickup Date", min_value=date.today())
                    # Auto-fill if customer is logged in
                    cust_name = ""
                    cust_email = ""
                    if st.session_state.get("customer_id"):
                        cust = read_sql("SELECT name, email FROM customers WHERE id=?", get_conn(), params=(st.session_state.customer_id,))
                        if not cust.empty:
                            cust_name = cust.iloc[0].name
                            cust_email = cust.iloc[0].email
                    cust_name = st.text_input("Your Name", value=cust_name)
                    cust_email = st.text_input("Your Email", value=cust_email)
                    if st.button("Submit Request", type="primary") and cust_email and any(qtys.values()):
                        import uuid
                        order_num = "PRE-" + uuid.uuid4().hex[:8].upper()
                        conn = get_conn()
                        c = conn.cursor()
                        c.execute("""INSERT INTO predelivery_orders 
                            (order_number, vendor_id, location_id, customer_email, customer_name, 
                             requested_pickup_date, status) VALUES (?,?,?,?,?,?,?)""",
                            (order_num, int(vrow.id), int(lrow.id), cust_email, cust_name, 
                             pickup.isoformat(), "Requested"))
                        oid = c.lastrowid
                        for pid, qty in qtys.items():
                            if qty > 0:
                                price = float(prods[prods.id == pid].iloc[0].price)
                                c.execute("""INSERT INTO predelivery_items (order_id, product_id, quantity, unit_price)
                                             VALUES (?,?,?,?)""", (int(oid), int(pid), int(qty), price))
                        conn.commit()
                        conn.close()
                        st.success(f"Request submitted! Order number: {order_num}")
                        st.info("The producer will review and email you a confirmation link. You have 24 hours to approve.")
                        if st.button("Done"):
                            st.session_state.predelivery_mode = False
                            st.rerun()
        if st.button("← Back"):
            st.session_state.predelivery_mode = False
            st.rerun()
        st.stop()

    # Professional landing page matching the design concept
    st.markdown("""
    <style>
        .hero-title { color: #1B4D3E; font-size: 2.6rem; font-weight: 700; line-height: 1.2; margin-bottom: 12px; }
        .hero-sub { color: #5C4A3A; font-size: 1.05rem; max-width: 520px; }
        .feature-icon { font-size: 1.4rem; margin-bottom: 4px; }
        .section-title { text-align: center; color: #1B4D3E; font-size: 1.8rem; margin: 20px 0 10px 0; }
    </style>
    """, unsafe_allow_html=True)
    
    # Hero section
    col_text, col_img = st.columns([1.1, 1])
    with col_text:
        st.markdown('<div class="hero-title">Buy Fresh Local<br>Farm & Ranch Products</div>', unsafe_allow_html=True)
        st.markdown('<p class="hero-sub">Welcome to Farm Fresh Montana. We connect you with small farms and ranches across Montana to bring you fresh, local, and sustainable products. Support our local vendors and strengthen our communities.</p>', unsafe_allow_html=True)
        st.markdown("""
        <div style="display:flex; gap:20px; margin-top:15px; flex-wrap:wrap;">
            <div style="text-align:center;"><div class="feature-icon">🌱</div><div style="font-size:0.85rem; color:#5C4A3A;">Support Local</div></div>
            <div style="text-align:center;"><div class="feature-icon">🌿</div><div style="font-size:0.85rem; color:#5C4A3A;">Sustainable</div></div>
            <div style="text-align:center;"><div class="feature-icon">❤️</div><div style="font-size:0.85rem; color:#5C4A3A;">Montana Grown</div></div>
            <div style="text-align:center;"><div class="feature-icon">🏠</div><div style="font-size:0.85rem; color:#5C4A3A;">Farm & Ranch Raised</div></div>
        </div>
        """, unsafe_allow_html=True)
    with col_img:
        try:
            st.image("hero_illustration.jpg", use_container_width=True)
        except:
            pass
    
    st.markdown("---")
    st.markdown('<div class="section-title">Customer Account</div>', unsafe_allow_html=True)
    st.markdown('<p style="text-align:center; margin-top:1rem;"><a href="https://superb-chebakia-5ce2cb.netlify.app/privacy.html">Privacy Policy</a> | <a href="https://superb-chebakia-5ce2cb.netlify.app/terms.html">Terms & Conditions</a></p>', unsafe_allow_html=True)
    tab_login, tab_signup = st.tabs(["Log In", "Create Account"])
    with tab_login:
        login_email = st.text_input("Email", key="cust_login_email")
        login_pw = st.text_input("Password", type="password", key="cust_login_pw")
        col1, col2 = st.columns(2)
        with col1:
            if st.button("Log In"):
                row = read_sql("SELECT * FROM customers WHERE email=?", get_conn(), params=(login_email,))
                if not row.empty and check_password(login_pw, row.iloc[0].password_hash):
                    if row.iloc[0].get("suspended"):
                        st.error("This account is suspended. Contact support.")
                    else:
                        st.session_state.customer_id = int(row.iloc[0].id)
                        st.session_state.customer_name = row.iloc[0].name
                        st.success(f"Welcome back, {row.iloc[0].name}")
                        st.rerun()
                else:
                    st.error("Invalid email or password")
        with col2:
            if st.button("Forgot Password"):
                if login_email:
                    row = read_sql("SELECT id, email FROM customers WHERE email=?", get_conn(), params=(login_email,))
                    if not row.empty:
                        reset_token = ''.join(random.choices(string.ascii_letters + string.digits, k=32))
                        conn = get_conn()
                        conn.execute("UPDATE customers SET login_token=? WHERE id=?", (reset_token, int(row.iloc[0].id)))
                        conn.commit()
                        conn.close()
                        reset_link = f"https://www.farmfreshmt.com/?reset={reset_token}"
                        send_email(login_email, "Reset your Farm Fresh Montana password", f"Click to reset your password: {reset_link}")
                        st.success("Reset link sent to your email.")
                    else:
                        st.error("Email not found.")
                else:
                    st.warning("Enter your email first.")
    with tab_signup:
        su_name = st.text_input("Name *")
        su_email = st.text_input("Email *")
        su_pw = st.text_input("Password * (min 7 characters, letters and numbers)", type="password")
        su_phone = st.text_input("Phone (optional)")
        su_addr = st.text_input("Address (optional)")
        sms_consent = st.checkbox("I agree to receive SMS order receipts and updates. Message and data rates may apply. Reply STOP to opt out.")
        st.caption("By creating an account you agree to the [Privacy Policy](https://superb-chebakia-5ce2cb.netlify.app/privacy.html) and [Terms & Conditions](https://superb-chebakia-5ce2cb.netlify.app/terms.html).")
        if st.button("Create Account"):
            if not sms_consent:
                st.warning("Please check the box to consent to SMS messages.")
            elif not su_name or not su_email or not su_pw:
                st.warning("Name, email, and password are required.")
            elif len(su_pw) < 7 or not any(c.isalpha() for c in su_pw) or not any(c.isdigit() for c in su_pw):
                st.warning("Password must be at least 7 characters with letters and numbers.")
            else:
                try:
                    token = create_customer(su_name, su_email, su_pw, su_phone, su_addr)
                    st.success("Account created. Check your email for a welcome message and QR code.")
                    # Generate QR code
                    try:
                        import qrcode
                        qr = qrcode.make(f"https://www.farmfreshmt.com/?login={token}")
                        buf = io.BytesIO()
                        qr.save(buf, format="PNG")
                        st.image(buf.getvalue(), caption="Your login QR code", width=150)
                    except:
                        pass
                except Exception as e:
                    st.error(f"Could not create account: {e}")
    
    cats = read_sql("SELECT name FROM categories ORDER BY name", get_conn())
    cat_options = ["All Categories"] + (cats["name"].tolist() if not cats.empty else [])
    col_cat, col_search = st.columns([1, 2])
    with col_cat:
        sel_cat = st.selectbox("Category", cat_options)
    with col_search:
        prod_search = st.text_input("Product name", placeholder="Search product name")
    
    if st.button("Search Products"):
        query = """
            SELECT DISTINCT p.name as product, v.name as producer,
                   l.name as location, l.id as location_id, l.address as address
            FROM products p
            JOIN vendors v ON p.vendor_id = v.id
            JOIN location_vendors lv ON lv.vendor_id = v.id
            JOIN locations l ON lv.location_id = l.id
            LEFT JOIN location_inventory li ON li.product_id = p.id AND li.location_id = l.id
            WHERE COALESCE(li.inventory, 0) > 0
        """
        params = []
        if sel_cat != "All Categories":
            query += " AND p.category = ?"
            params.append(sel_cat)
        if prod_search:
            query += " AND p.name ILIKE ?"
            params.append(f"%{prod_search}%")
        query += " ORDER BY p.name, l.name"
        
        results = read_sql(query, get_conn(), params=params if params else None)
        if results.empty:
            st.info("No products found matching your search.")
        else:
            for _, r in results.iterrows():
                loc_name = r.get("Location") or r.get("location") or ""
                loc_id = r.get("location_id") or r.get("Location_id") or 0
                producer = r.get("Producer") or r.get("producer") or ""
                product = r.get("Product") or r.get("product") or ""
                loc_link = f'<a href="?location_id={loc_id}">{loc_name}</a>'
                st.markdown(f"**{product}** — {producer}<br>{loc_link}", unsafe_allow_html=True)
    
    st.markdown("---")
    st.markdown('<div class="section-title">Find a Market Location</div>', unsafe_allow_html=True)
    
    search_term = st.text_input("Search by ZIP code or city", placeholder="Enter ZIP code or city name", label_visibility="collapsed")
    
    # Load locations
    locations_df = read_sql("SELECT id, name, address, phone, email, website, schedule FROM locations", get_conn())
    
    if search_term:
        search_lower = search_term.lower()
        filtered = locations_df[
            locations_df["name"].str.lower().str.contains(search_lower, na=False) |
            locations_df["address"].str.lower().str.contains(search_lower, na=False)
        ]
    else:
        filtered = locations_df
    
    st.markdown("### Nearby Market Locations")
    if filtered.empty:
        st.info("No market locations found. Try a different ZIP code or city, or check back later.")
    else:
        for _, loc in filtered.iterrows():
            website_link = f' · <a href="{loc["website"]}" target="_blank">Website</a>' if loc.get("website") else ""
            status = is_open_now(loc.get("schedule")) if "schedule" in loc.index else None
            status_html = ""
            if status is True:
                status_html = ' <span style="color:green; font-weight:bold;">● Open</span>'
            elif status is False:
                status_html = ' <span style="color:red; font-weight:bold;">● Closed</span>'
            phone_html = phone_link(loc.get('phone')) if 'phone_link' in dir() else (loc.get('phone') or '')
            sched_link = ""
            if loc.get("schedule"):
                sched_link = ' · <a href="#" onclick="document.getElementById(\'sched_' + str(loc['id']) + '\').style.display=\'block\';return false;" style="color:#1a73e8;">Schedule</a>'
            st.markdown(f'''
            <div style="margin-bottom: 12px; color:#333;">
            <strong>📍 <a href="?location_id={loc['id']}" style="color:#1a73e8;">{loc['name']}</a></strong>{status_html}{website_link}{sched_link}<br>
            <span style="color:#333;">{loc['address'] or 'Address not listed'} · {phone_html}</span>
            </div>
            ''', unsafe_allow_html=True)
            if loc.get("schedule"):
                import json
                sched = json.loads(loc["schedule"])
                lines = []
                for day in ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]:
                    s = sched.get(day, {})
                    if s.get("open"):
                        lines.append(f"{day}: {s['open']} – {s['close']}")
                    else:
                        lines.append(f"{day}: Closed")
                st.markdown(f'<div id="sched_{loc["id"]}" style="display:none; background:#f5f5f5; padding:10px; margin:6px 0; border-radius:6px;"><b>Schedule</b><br>' + "<br>".join(lines) + '</div>', unsafe_allow_html=True)
    
    st.markdown("---")
    st.markdown('<div class="section-title">Quick Access</div>', unsafe_allow_html=True)
    
    if st.button("Request Predelivery Order", use_container_width=True, type="primary"):
        st.session_state.predelivery_mode = True
        st.rerun()
    
    q1, q2, q3, q4 = st.columns(4)
    with q1:
        if st.button("System Manager\nStaff Access", use_container_width=True):
            st.session_state.role = "system_login"
            st.rerun()
    with q2:
        if st.button("Location Admin\nManage Your Market", use_container_width=True):
            st.session_state.role = "location_select"
            st.rerun()
    with q3:
        if st.button("Producer Login\nManage Your Products", use_container_width=True):
            st.session_state.role = "producer_select"
            st.rerun()
    with q4:
        if st.button("Customer Checkout\nView Cart & Checkout", use_container_width=True):
            st.session_state.role = "customer_select"
            st.rerun()
    
    st.markdown("<br><p style='text-align:center; color:#8A7A68; font-size:0.9rem;'>Supporting Montana Farms & Ranches · Local. Fresh. Trusted.</p>", unsafe_allow_html=True)
    st.markdown("<p style='text-align:center; color:#1B4D3E; font-size:0.85rem;'>On your phone: tap Share → Add to Home Screen to install the app.</p>", unsafe_allow_html=True)
    st.stop()

if st.session_state.role == "system_login":
    st.subheader("System Manager Login")
    pw = st.text_input("Password", type="password")
    if st.button("Login"):
        correct = get_setting("system_admin_password") or os.environ.get("SYSTEM_ADMIN_PASSWORD", "admin123")
        if pw == correct:
            st.session_state.role = "system_manager"
            st.rerun()
        else:
            st.error("Incorrect password")
    if st.button("Back"): logout()
    st.stop()

if st.session_state.role == "location_select":
    st.subheader("Select Location")
    locations = read_sql("SELECT id, name FROM locations", get_conn())
    if locations.empty:
        st.warning("No locations yet. System Manager must create one first.")
        if st.button("Back"): logout()
        st.stop()
    sel = st.selectbox("Choose Location", locations["name"].tolist())
    pin = st.text_input("Admin PIN", type="password")
    if st.button("Login"):
        lrow = locations[locations.name == sel].iloc[0]
        conn = get_conn()
        actual = read_sql("SELECT admin_pin FROM locations WHERE id=?", conn, params=(int(lrow.id),)).iloc[0,0]
        conn.close()
        if pin == (actual or "1234"):
            st.session_state.role = "location_admin"
            st.session_state.location_id = int(lrow.id)
            st.session_state.location_name = sel
            st.rerun()
        else:
            st.error("Incorrect PIN")
    if st.button("Back"): logout()
    st.stop()

if st.session_state.role == "customer_select":
    st.subheader("Select Location for Checkout")
    locations = read_sql("SELECT id, name FROM locations", get_conn())
    if locations.empty:
        st.warning("No locations yet.")
        if st.button("Back"): logout()
        st.stop()
    sel = st.selectbox("Location", locations["name"].tolist())
    if st.button("Start Checkout"):
        lrow = locations[locations.name == sel].iloc[0]
        st.session_state.role = "customer"
        st.session_state.location_id = int(lrow.id)
        st.session_state.location_name = sel
        st.rerun()
    if st.button("Back"): logout()
    st.stop()

if st.session_state.role == "producer_select":
    st.subheader("Select Your Producer")
    vendors = read_sql("SELECT id, name FROM vendors", get_conn())
    if vendors.empty:
        st.warning("No vendors yet.")
        if st.button("Back"): logout()
        st.stop()
    sel = st.selectbox("Choose Producer", vendors["name"].tolist())
    pin = st.text_input("PIN", type="password", value="")
    if st.button("Login"):
        vrow = vendors[vendors.name == sel].iloc[0]
        conn = get_conn()
        actual_pin = read_sql("SELECT pin FROM vendors WHERE id=?", conn, params=(int(vrow.id),)).iloc[0,0]
        conn.close()
        if pin == (actual_pin or "1234"):
            st.session_state.role = "producer"
            st.session_state.vendor_id = int(vrow.id)
            st.session_state.producer_name = sel
            st.rerun()
        else:
            st.error("Incorrect PIN")
    if st.button("Back"): logout()
    st.stop()

# Top navigation (same on desktop and mobile) — menu above logo
if st.session_state.role == "system_manager":
    pages = ["Dashboard", "All Locations", "Add Location", "All Producers", "Customers", "Entries", "Categories", "Reports", "Settings"]
elif st.session_state.role == "location_admin":
    pages = ["Location Dashboard", "Location Information", "Producers", "All Inventory", "Checkout / POS", "Pickup", "Reports", "Settlements & Payments"]
elif st.session_state.role == "producer":
    pages = ["My Inventory", "Add Production", "Add / Edit Products", "Deliver to Location", "Predelivery Orders", "My Sales Report", "Payouts"]
else:
    pages = ["Checkout"]

# Check for logout via query param
if st.query_params.get("logout"):
    st.query_params.clear()
    logout()

# Header with logout link inside the green bar
role_label = (st.session_state.role or "").replace("_"," ").title()
st.markdown(f"""
<style>
    .block-container {{ padding-top: 0 !important; }}
    .hdr {{
        background: #1B4D3E;
        color: white;
        padding: 10px 14px;
        margin: 1rem 0 0.5rem 0;
        padding: 14px 14px;
        color: #ffffff;
        font-weight: 700;
        display: flex;
        align-items: center;
        justify-content: space-between;
    }}
    .hdr a.logout {{
        background: #c0392b;
        color: white !important;
        padding: 6px 14px;
        border-radius: 6px;
        text-decoration: none;
        font-size: 0.85rem;
        font-weight: 600;
    }}
</style>
<div class="hdr">
    <div style="display:flex; align-items:center; gap:10px;">
        <svg width="32" height="32" viewBox="0 0 32 32" fill="none">
            <path d="M3 26 L12 8 L18 18 L24 10 L29 26 Z" stroke="white" stroke-width="1.5" fill="none"/>
            <circle cx="26" cy="6" r="2.5" stroke="white" stroke-width="1" fill="none"/>
        </svg>
        <div>
            <div style="font-size:1.05rem; font-weight:700; line-height:1.1;">Farm Fresh Montana</div>
            <div style="font-size:0.65rem; opacity:0.85;">{role_label}</div>
        </div>
    </div>
    <a class="logout" href="?logout=1">Logout</a>
</div>
""", unsafe_allow_html=True)

# Menu below header
page = st.selectbox("Menu", pages, index=pages.index(st.session_state.get("page", pages[0])) if st.session_state.get("page") in pages else 0, label_visibility="collapsed")
st.session_state.page = page

st.markdown(f"<div style='color:#1B4D3E; font-weight:600;'>Logged in as: {(st.session_state.role or '').upper().replace('_',' ')}" + 
           (f" — {st.session_state.location_name}" if st.session_state.get("location_name") else "") +
           (f" ({st.session_state.producer_name})" if st.session_state.role == "producer" else "") + "</div>", unsafe_allow_html=True)

# ==================== HELPER FUNCTIONS ====================
def generate_barcode():
    import uuid
    return "FFM" + uuid.uuid4().hex[:9].upper()

def create_barcode_image(code):
    try:
        bc = barcode.get('code128', code, writer=ImageWriter())
        buf = io.BytesIO()
        bc.write(buf)
        buf.seek(0)
        return buf
    except:
        return None

def generate_labels_pdf(products_df):
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=letter)
    width, height = letter
    y = height - 1*inch
    for _, row in products_df.iterrows():
        if y < 2*inch:
            c.showPage()
            y = height - 1*inch
        c.setFont("Helvetica-Bold", 12)
        c.drawString(1*inch, y, row["name"][:40])
        c.setFont("Helvetica", 10)
        c.drawString(1*inch, y-15, f"${row['price']:.2f}  |  {row.get('producer_name','')}")
        img_buf = create_barcode_image(row["barcode"])
        if img_buf:
            img = Image.open(img_buf)
            img_path = f"/tmp/bc_{row['barcode']}.png"
            img.save(img_path)
            c.drawImage(img_path, 1*inch, y-80, width=2.5*inch, height=0.6*inch)
        c.drawString(1*inch, y-95, row["barcode"])
        y -= 1.4*inch
    c.save()
    buffer.seek(0)
    return buffer

def generate_settlement_pdf(settlements, d1, d2, total_fees):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter)
    styles = getSampleStyleSheet()
    elements = []
    elements.append(Paragraph(f"Settlement Report: {d1} to {d2}", styles["Title"]))
    elements.append(Spacer(1, 12))
    data = [["Producer", "Gross Sales", "Fee %", "Fee", "Net to Producer", "Items Sold"]]
    for _, r in settlements.iterrows():
        data.append([r["Producer"], f"${r['Gross_Sales']:.2f}", f"{r['fee_percent']}%",
                     f"${r['Fee']:.2f}", f"${r['Net_to_Producer']:.2f}", str(int(r["Items_Sold"]))])
    data.append(["TOTAL FEES TO YOU", "", "", f"${total_fees:.2f}", "", ""])
    t = Table(data, colWidths=[1.8*inch, 1.2*inch, 0.8*inch, 1*inch, 1.3*inch, 1*inch])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.grey),
        ("TEXTCOLOR", (0,0), (-1,0), colors.whitesmoke),
        ("ALIGN", (1,0), (-1,-1), "RIGHT"),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("GRID", (0,0), (-1,-1), 0.5, colors.black),
        ("BACKGROUND", (0,-1), (-1,-1), colors.lightgrey),
    ]))
    elements.append(t)
    doc.build(elements)
    buffer.seek(0)
    return buffer

def to_excel(df, sheet_name="Data"):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        workbook = writer.book
        worksheet = writer.sheets[sheet_name]
        for col in worksheet.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 40)
            worksheet.column_dimensions[column].width = adjusted_width
        for cell in worksheet[1]:
            cell.font = Font(bold=True)
    output.seek(0)
    return output

# ==================== SYSTEM MANAGER PAGES ====================
if st.session_state.role == "system_manager":
    if page == "All Locations":
        st.header("Locations")
        locs = read_sql("SELECT id, name, address, phone, email FROM locations", get_conn())
        if locs.empty:
            st.info("No locations yet.")
        else:
            st.dataframe(locs[["name","address"]], use_container_width=True)
            st.markdown("---")
            st.subheader("Edit Location")
            sel = st.selectbox("Select Location", locs["name"].tolist(), label_visibility="collapsed")
            row = locs[locs.name==sel].iloc[0]
            full = read_sql("SELECT * FROM locations WHERE id=?", get_conn(), params=(int(row.id),)).iloc[0]
            with st.form("edit_location_form"):
                new_name = st.text_input("Location Name", value=full.name)
                new_address = st.text_area("Address", value=full.address or "")
                new_phone = st.text_input("Phone", value=full.phone or "")
                new_email = st.text_input("Email", value=full.email or "")
                new_website = st.text_input("Website", value=full.website or "" if "website" in full else "")
                new_stripe = st.text_input("Stripe Account ID", value=full.get("stripe_account_id") or "")
                if full.get("logo_url"):
                    st.caption("Current logo:")
                    st.image(full["logo_url"], width=150)
                logo_file = st.file_uploader("Location Logo", type=["jpg","jpeg","png"])
                if st.form_submit_button("Save", type="primary"):
                    logo_url = full.get("logo_url")
                    if logo_file:
                        import base64
                        from PIL import Image
                        import io
                        img = Image.open(io.BytesIO(logo_file.getvalue()))
                        img.thumbnail((300, 150))
                        buf = io.BytesIO()
                        img.save(buf, format="PNG")
                        logo_url = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
                    conn = get_conn()
                    # Only update name if it changed and is unique
                    if new_name != full.name:
                        existing = read_sql("SELECT id FROM locations WHERE name=? AND id!=?", conn, params=(new_name, int(row.id)))
                        if not existing.empty:
                            st.error("A location with that name already exists.")
                            conn.close()
                            st.stop()
                    conn.execute("UPDATE locations SET name=?, address=?, phone=?, email=?, website=?, logo_url=?, stripe_account_id=? WHERE id=?",
                                 (new_name, new_address, new_phone, new_email, new_website or None, logo_url, new_stripe or None, int(row.id)))
                    conn.commit()
                    conn.close()
                    st.success("Location updated.")
                    st.rerun()

    elif page == "Add Location":
        st.header("Add New Location")
        with st.form("add_loc", clear_on_submit=True):
            name = st.text_input("Location Name*")
            address = st.text_area("Address")
            phone = st.text_input("Phone")
            email = st.text_input("Email")
            website = st.text_input("Website (e.g. https://example.com)")
            st.markdown("**Location Administrator**")
            admin_name = st.text_input("Admin Name")
            admin_address = st.text_area("Admin Address")
            admin_phone = st.text_input("Admin Phone")
            admin_email = st.text_input("Admin Email")
            admin_pin = st.text_input("Admin PIN", value="1234")
            stripe_id = st.text_input("Stripe Account ID (for location fees)")
            logo_file = st.file_uploader("Location Logo (optional)", type=["jpg","jpeg","png"])
            if st.form_submit_button("Create Location") and name:
                logo_url = None
                if logo_file:
                    import base64
                    from PIL import Image
                    import io
                    img = Image.open(io.BytesIO(logo_file.getvalue()))
                    img.thumbnail((300, 150))
                    buf = io.BytesIO()
                    img.save(buf, format="PNG")
                    logo_url = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
                try:
                    conn = get_conn()
                    conn.execute("""INSERT INTO locations 
                        (name, address, phone, email, website, admin_name, admin_address, admin_phone, admin_email, admin_pin, logo_url, stripe_account_id)
                        VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                                 (name, address, phone, email, website or None, admin_name, admin_address, admin_phone, admin_email, admin_pin, logo_url, stripe_id or None))
                    conn.commit()
                    conn.close()
                    st.success(f"Location '{name}' created.")
                    st.rerun()
                except sqlite3.IntegrityError:
                    st.error("Location name already exists.")

    elif page == "All Producers":
        st.header("Producers")
        vendors = read_sql("""SELECT id, name, company_name, contact_name, phone, address, 
                                 fee_percent, pin, stripe_account_id FROM vendors""", get_conn())
        if vendors.empty:
            st.info("No producers yet.")
        else:
            st.dataframe(vendors[["name","company_name"]], use_container_width=True)
            st.markdown("---")
            st.subheader("Edit Producer")
            sel = st.selectbox("Select Producer", vendors["name"].tolist(), label_visibility="collapsed")
            row = vendors[vendors.name==sel].iloc[0]
            with st.form("edit_producer_form"):
                new_name = st.text_input("Producer / Business Name", value=row.name)
                new_company = st.text_input("Company Name", value=row.company_name or "")
                new_contact_name = st.text_input("Contact Person", value=row.contact_name or "")
                new_phone = st.text_input("Phone", value=row.phone or "")
                new_address = st.text_area("Address", value=row.address or "")
                new_fee = st.number_input("Fee %", value=float(row.fee_percent or 10))
                new_pin = st.text_input("PIN", value=row.pin or "1234")
                new_stripe = st.text_input("Stripe Account ID", value=row.stripe_account_id or "")
                if st.form_submit_button("Save", type="primary"):
                    conn = get_conn()
                    conn.execute("""UPDATE vendors SET name=?, company_name=?, contact_name=?, phone=?, 
                                    address=?, fee_percent=?, pin=?, stripe_account_id=? WHERE id=?""",
                                 (new_name, new_company, new_contact_name, new_phone, new_address, 
                                  new_fee, new_pin, new_stripe or None, int(row.id)))
                    conn.commit()
                    conn.close()
                    st.success("Producer updated.")
                    st.rerun()
            # Producer QR
            try:
                import qrcode
                qr = qrcode.make(f"https://www.farmfreshmt.com/?producer={int(row.id)}")
                buf = io.BytesIO()
                qr.save(buf, format="PNG")
                st.image(buf.getvalue(), caption="Producer QR", width=120)
                st.download_button("Download QR", buf.getvalue(), f"producer_{row.id}_qr.png")
            except:
                pass

    elif page == "Dashboard":
        st.header("System Dashboard")
        conn = get_conn()
        n_loc = read_sql("SELECT COUNT(*) FROM locations", conn).iloc[0,0]
        n_ven = read_sql("SELECT COUNT(*) FROM vendors", conn).iloc[0,0]
        n_prod = read_sql("SELECT COUNT(*) FROM products", conn).iloc[0,0]
        conn.close()
        c1, c2, c3 = st.columns(3)
        c1.metric("Locations", n_loc)
        c2.metric("Producers", n_ven)
        c3.metric("Products", n_prod)
        
        st.markdown("---")
        st.subheader("Quick Start")
        st.markdown("""
        1. **Add Location** — create a market location and set its admin PIN  
        2. **Categories** — add product categories (Flour, Produce, Meat, etc.)  
        3. **All Producers** — create vendors or link existing ones  
        4. Location Admins and Producers can then log in and manage inventory and sales
        """)
        if n_loc == 0:
            st.info("Start by adding your first location.")

    elif page == "Customers":
        st.header("Customers")
        customers = read_sql("SELECT id, name, email, phone, address, birthday, suspended FROM customers ORDER BY name", get_conn())
        if customers.empty:
            st.info("No customers yet.")
        else:
            st.dataframe(customers, use_container_width=True)
            st.markdown("---")
            st.subheader("Edit Customer")
            sel = st.selectbox("Select Customer", customers["name"].tolist())
            row = customers[customers.name == sel].iloc[0]
            with st.form("edit_customer"):
                new_name = st.text_input("Name", value=row.name)
                new_email = st.text_input("Email", value=row.email)
                new_phone = st.text_input("Phone", value=row.phone or "")
                new_address = st.text_area("Address", value=row.address or "")
                bday = st.date_input("Birthday", value=None if pd.isna(row.get("birthday")) else row.birthday)
                suspended = st.checkbox("Suspend Account", value=bool(row.get("suspended", False)))
                if st.form_submit_button("Save"):
                    conn = get_conn()
                    conn.execute("""UPDATE customers SET name=?, email=?, phone=?, address=?, birthday=?, suspended=? WHERE id=?""",
                                 (new_name, new_email, new_phone, new_address, bday.isoformat() if bday else None, 1 if suspended else 0, int(row.id)))
                    conn.commit()
                    conn.close()
                    st.success("Customer updated.")
                    st.rerun()
            st.download_button("Download Customers", customers.to_csv(index=False), "customers.csv")
            # Show QR code
            full = read_sql("SELECT login_token FROM customers WHERE id=?", get_conn(), params=(int(row.id),))
            if not full.empty and full.iloc[0].get("login_token"):
                try:
                    import qrcode
                    qr = qrcode.make(f"https://www.farmfreshmt.com/?login={full.iloc[0].login_token}")
                    buf = io.BytesIO()
                    qr.save(buf, format="PNG")
                    st.image(buf.getvalue(), caption="Customer Login QR", width=120)
                    st.download_button("Download QR", buf.getvalue(), f"customer_{row.id}_qr.png")
                except:
                    pass
            # Order history
            st.markdown("---")
            st.subheader("Order History")
            tab_pre, tab_loc = st.tabs(["Predelivery", "Location Orders"])
            with tab_pre:
                pre = read_sql("""SELECT order_number, status, requested_pickup_date, total 
                                  FROM predelivery_orders WHERE customer_email=? ORDER BY created_at DESC""",
                               get_conn(), params=(row.email,))
                if pre.empty:
                    st.info("No predelivery orders.")
                else:
                    st.dataframe(pre, use_container_width=True)
            with tab_loc:
                loc_orders = read_sql("""SELECT s.sale_date, l.name as location, s.total_amount, s.payment_method
                                         FROM sales s JOIN locations l ON s.location_id = l.id
                                         WHERE s.customer_email=? ORDER BY s.sale_date DESC""",
                                      get_conn(), params=(row.email,))
                if loc_orders.empty:
                    st.info("No location orders.")
                else:
                    st.dataframe(loc_orders, use_container_width=True)

    elif page == "Entries":
        st.header("Location Entries")
        st.caption("Entries logged when customers arrive (Brivo webhook or manual).")
        entries = read_sql("""
            SELECT e.arrived_at, c.name as customer, l.name as location, e.method
            FROM location_entries e
            LEFT JOIN customers c ON e.customer_id = c.id
            LEFT JOIN locations l ON e.location_id = l.id
            ORDER BY e.arrived_at DESC
        """, get_conn())
        if entries.empty:
            st.info("No entries yet. Entries will appear here when the Brivo webhook is connected.")
        else:
            st.dataframe(entries, use_container_width=True)
            st.download_button("Download Entries", entries.to_csv(index=False), "entries.csv")

    elif page == "Categories":
        st.header("Product Categories")
        st.write("Create categories that vendors can select when adding products.")
        
        with st.form("add_cat", clear_on_submit=True):
            new_cat = st.text_input("New Category Name")
            if st.form_submit_button("Add Category") and new_cat:
                try:
                    conn = get_conn()
                    conn.execute("INSERT INTO categories (name) VALUES (?)", (new_cat.strip(),))
                    conn.commit()
                    conn.close()
                    st.success(f"Category '{new_cat}' added.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not add category: {e}")
        
        cats = read_sql("SELECT id, name FROM categories ORDER BY name", get_conn())
        if cats.empty:
            st.info("No categories yet. Add one above.")
        else:
            st.dataframe(cats, use_container_width=True)
            sel = st.selectbox("Delete Category", cats["name"].tolist())
            if st.button("Delete Selected Category"):
                conn = get_conn()
                conn.execute("DELETE FROM categories WHERE name=?", (sel,))
                conn.commit()
                conn.close()
                st.success("Deleted")
                st.rerun()

    elif page == "Reports":
        st.header("System Reports")
        
        col1, col2, col3 = st.columns(3)
        with col1:
            d1 = st.date_input("From", date.today()-timedelta(days=30), key="sm_from")
        with col2:
            d2 = st.date_input("To", date.today(), key="sm_to")
        with col3:
            locs = read_sql("SELECT id, name FROM locations", get_conn())
            loc_options = ["All Locations"] + locs["name"].tolist() if not locs.empty else ["All Locations"]
            sel_loc = st.selectbox("Location", loc_options)
        
        params = [d1.isoformat(), d2.isoformat()]
        loc_filter = ""
        if sel_loc != "All Locations" and not locs.empty:
            loc_id_sel = int(locs[locs.name == sel_loc].iloc[0].id)
            loc_filter = "AND s.location_id = ?"
            params.append(loc_id_sel)
        
        sales = read_sql(f"""
            SELECT l.name as Location, v.name as Producer,
                   SUM(si.line_total) as Gross_Sales,
                   SUM(si.quantity) as Items_Sold,
                   COUNT(DISTINCT s.id) as Transactions
            FROM sale_items si
            JOIN sales s ON si.sale_id = s.id
            JOIN vendors v ON si.vendor_id = v.id
            JOIN locations l ON s.location_id = l.id
            WHERE date(s.sale_date) BETWEEN ? AND ? {loc_filter}
            GROUP BY l.id, v.id
            ORDER BY l.name, v.name
        """, get_conn(), params=params)
        
        st.caption(f"Period: {d1} to {d2}  |  Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
        
        if sales.empty:
            st.info("No sales in this period.")
        else:
            fees = read_sql("SELECT name, fee_percent FROM vendors", get_conn())
            sales = sales.merge(fees, left_on="Producer", right_on="name", how="left")
            sales["Fee"] = sales["Gross_Sales"] * (sales["fee_percent"].fillna(10)/100)
            sales["Net_to_Producer"] = sales["Gross_Sales"] - sales["Fee"]
            
            for loc in sales["Location"].unique():
                st.subheader(loc)
                loc_df = sales[sales.Location == loc][["Producer", "Gross_Sales", "Items_Sold", "Transactions", "fee_percent", "Fee", "Net_to_Producer"]]
                st.dataframe(loc_df, use_container_width=True)
                st.markdown(f"**{loc} Subtotal:** ${loc_df['Gross_Sales'].sum():.2f}  |  Fee: ${loc_df['Fee'].sum():.2f}  |  Net: ${loc_df['Net_to_Producer'].sum():.2f}")
                st.markdown("---")
            
            st.metric("Grand Total", f"${sales['Gross_Sales'].sum():.2f}")
            
            col1, col2 = st.columns(2)
            with col1:
                st.download_button("Excel", to_excel(sales[["Location","Producer","Gross_Sales","Items_Sold","Transactions","fee_percent","Fee","Net_to_Producer"]]),
                                   f"system_report_{d1}_{d2}.xlsx")
            with col2:
                st.download_button("CSV", sales.to_csv(index=False), f"system_report_{d1}_{d2}.csv")

    elif page == "Settings":
        st.header("System Settings")
        st.subheader("System Administrator")
        admin_name = st.text_input("Name", value=get_setting("admin_name", ""))
        admin_email = st.text_input("Email", value=get_setting("admin_email", ""))
        admin_phone = st.text_input("Phone", value=get_setting("admin_phone", ""))
        admin_address = st.text_area("Address", value=get_setting("admin_address", ""))
        new_pw = st.text_input("New Password (leave blank to keep current)", type="password")
        if st.button("Save Admin Info"):
            set_setting("admin_name", admin_name)
            set_setting("admin_email", admin_email)
            set_setting("admin_phone", admin_phone)
            set_setting("admin_address", admin_address)
            if new_pw:
                set_setting("system_admin_password", new_pw)
            st.success("Admin information saved.")
        st.markdown("---")
        st.subheader("Test SMS")
        test_phone = st.text_input("Phone number", placeholder="+1XXXXXXXXXX")
        if st.button("Send Test Receipt"):
            if test_phone:
                ok, msg = send_sms(test_phone, "Test receipt from Farm Fresh Montana. Total: $25.00. Thank you!")
                if ok:
                    st.success("Test SMS sent")
                else:
                    st.error(msg)
            else:
                st.warning("Enter a phone number")

# ==================== LOCATION ADMIN PAGES ====================
elif st.session_state.role == "location_admin":
    loc_id = st.session_state.location_id
    loc_name = st.session_state.location_name

    if page == "Location Dashboard":
        st.header(f"{loc_name} Dashboard")
        conn = get_conn()
        n_ven = read_sql("SELECT COUNT(*) FROM location_vendors WHERE location_id=?", conn, params=(loc_id,)).iloc[0,0]
        conn.close()
        st.metric("Producers at this location", n_ven)

    elif page == "Location Information":
        st.header(f"{loc_name} — Location Information")
        loc = read_sql("SELECT * FROM locations WHERE id=?", get_conn(), params=(loc_id,))
        if not loc.empty:
            l = loc.iloc[0]
            with st.form("edit_location"):
                name = st.text_input("Location Name", value=l["name"])
                address = st.text_area("Address", value=l["address"] or "")
                phone = st.text_input("Phone", value=l["phone"] or "")
                email = st.text_input("Email", value=l["email"] or "")
                website = st.text_input("Website", value=l["website"] or "")
                st.markdown("**Location Administrator**")
                admin_name = st.text_input("Admin Name", value=l["admin_name"] or "")
                admin_address = st.text_area("Admin Address", value=l["admin_address"] or "")
                admin_phone = st.text_input("Admin Phone", value=l["admin_phone"] or "")
                admin_email = st.text_input("Admin Email", value=l["admin_email"] or "")
                admin_pin = st.text_input("Admin PIN", value=l["admin_pin"] or "1234")
                
                if st.form_submit_button("Save Changes", type="primary"):
                    try:
                        conn = get_conn()
                        conn.execute("""UPDATE locations SET 
                            name=?, address=?, phone=?, email=?, website=?,
                            admin_name=?, admin_address=?, admin_phone=?, admin_email=?, admin_pin=?
                            WHERE id=?""",
                            (name, address, phone, email, website or None,
                             admin_name, admin_address, admin_phone, admin_email, admin_pin, loc_id))
                        conn.commit()
                        conn.close()
                        st.session_state.location_name = name
                        st.success("Location information updated.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error saving: {e}")
        
        # Schedule editor
        st.markdown("---")
        st.subheader("Hours of Operation")
        import json
        days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
        current_sched = {}
        if l.get("schedule"):
            try:
                current_sched = json.loads(l["schedule"])
            except:
                current_sched = {}
        
        with st.form("schedule_form"):
            sched = {}
            for day in days:
                col1, col2, col3 = st.columns([2, 1, 1])
                with col1:
                    closed = st.checkbox(f"{day} Closed", value=not current_sched.get(day, {}).get("open"), key=f"cl_{day}")
                with col2:
                    open_t = st.time_input("Open", value=None, key=f"op_{day}", disabled=closed)
                with col3:
                    close_t = st.time_input("Close", value=None, key=f"clt_{day}", disabled=closed)
                if not closed and open_t and close_t:
                    sched[day] = {"open": open_t.strftime("%H:%M"), "close": close_t.strftime("%H:%M")}
                else:
                    sched[day] = {"open": None, "close": None}
            if st.form_submit_button("Save Schedule"):
                conn = get_conn()
                conn.execute("UPDATE locations SET schedule=? WHERE id=?", (json.dumps(sched), loc_id))
                conn.commit()
                conn.close()
                st.success("Schedule saved.")
                st.rerun()
        
        # Show current status
        status = is_open_now(l.get("schedule"))
        if status is True:
            st.success("Currently Open")
        elif status is False:
            st.error("Currently Closed")
        else:
            st.info("No schedule set")

    elif page == "Producers":
        st.header(f"{loc_name} — Producers")
        tab1, tab2 = st.tabs(["Add Producer", "Current Producers"])
        with tab1:
            mode = st.radio("Add", ["New Producer", "Existing Producer from any location"])
            if mode == "New Producer":
                with st.form("new_v", clear_on_submit=True):
                    name = st.text_input("Producer / Business Name*")
                    company_name = st.text_input("Company Name")
                    contact_name = st.text_input("Contact Person")
                    phone = st.text_input("Phone")
                    website = st.text_input("Website")
                    address = st.text_area("Address")
                    fee = st.number_input("Marketing Fee %", 0.0, 50.0, 10.0)
                    pin = st.text_input("Producer PIN", value="1234")
                    if st.form_submit_button("Create & Add") and name:
                        conn = get_conn()
                        c = conn.cursor()
                        c.execute("""INSERT INTO vendors (name, company_name, contact_name, phone, address, fee_percent, pin, website)
                                     VALUES (?,?,?,?,?,?,?,?)""",
                                  (name, company_name, contact_name, phone, address, fee, pin, website or None))
                        vid = c.lastrowid
                        c.execute("INSERT INTO location_vendors (location_id, vendor_id, fee_percent, pin) VALUES (?,?,?,?)",
                                  (loc_id, vid, fee, pin))
                        conn.commit()
                        conn.close()
                        st.success("Producer created and added to this location.")
                        st.rerun()
            else:
                existing = read_sql("SELECT id, name FROM vendors", get_conn())
                if not existing.empty:
                    sel_v = st.selectbox("Select Producer", existing["name"].tolist())
                    fee = st.number_input("Fee % for this location", 0.0, 50.0, 10.0)
                    pin = st.text_input("PIN for this location", value="1234")
                    if st.button("Add to Location"):
                        vrow = existing[existing.name == sel_v].iloc[0]
                        try:
                            conn = get_conn()
                            conn.execute("INSERT INTO location_vendors (location_id, vendor_id, fee_percent, pin) VALUES (?,?,?,?)",
                                         (loc_id, int(vrow.id), fee, pin))
                            conn.commit()
                            conn.close()
                            st.success("Producer added to this location.")
                            st.rerun()
                        except:
                            st.error("Already at this location.")
        with tab2:
            curr = read_sql("""
                SELECT v.name, lv.fee_percent, lv.pin
                FROM location_vendors lv JOIN vendors v ON lv.vendor_id=v.id
                WHERE lv.location_id=?
            """, get_conn(), params=(loc_id,))
            st.dataframe(curr, use_container_width=True)

    elif page == "All Inventory":
        st.header(f"{loc_name} — Inventory")
        st.info("Adjust quantities for products at this location. Changes are saved per location.")
        
        prods = read_sql("""
            SELECT p.id as product_id, v.name as Producer, p.name as Product, p.price, p.barcode,
                   COALESCE(li.inventory, 0) as inventory
            FROM location_vendors lv
            JOIN vendors v ON lv.vendor_id=v.id
            JOIN products p ON p.vendor_id=v.id
            LEFT JOIN location_inventory li ON li.product_id=p.id AND li.location_id=?
            WHERE lv.location_id=?
            ORDER BY v.name, p.name
        """, get_conn(), params=(loc_id, loc_id))
        
        if prods.empty:
            st.info("No products yet. Add vendors and have them create products.")
        else:
            # Inventory list with thumbnail
            for _, row in prods.iterrows():
                cols = st.columns([0.5, 3, 1, 1])
                with cols[0]:
                    if row.get("image_url"):
                        st.image(row["image_url"], width=36)
                    else:
                        st.caption("—")
                with cols[1]:
                    st.write(f"**{row.get('product', row.get('Product', 'Item'))}** ({row.get('producer', row.get('Producer', ''))})")
                with cols[2]:
                    st.write(f"${row['price']:.2f}")
                with cols[3]:
                    st.write(int(row["inventory"]))
            
            st.subheader("Adjust Inventory")
            for _, row in prods.iterrows():
                col1, col2, col3 = st.columns([3, 1, 1])
                with col1:
                    st.write(f"**{row.get('product', row.get('Product', 'Item'))}** ({row.get('producer', row.get('Producer', ''))})")
                with col2:
                    new_qty = st.number_input("Qty", value=int(row["inventory"]), min_value=0, key=f"qty_{row['product_id']}")
                with col3:
                    if st.button("Save", key=f"save_{row['product_id']}"):
                        conn = get_conn()
                        conn.execute("""INSERT INTO location_inventory (location_id, product_id, inventory)
                                        VALUES (?, ?, ?)
                                        ON CONFLICT(location_id, product_id) DO UPDATE SET inventory=?""",
                                     (loc_id, int(row["product_id"]), new_qty, new_qty))
                        conn.commit()
                        conn.close()
                        st.success("Updated")
                        st.rerun()

    elif page == "Checkout / POS":
        # Show location logo if available
        loc_logo = read_sql("SELECT logo_url FROM locations WHERE id=?", get_conn(), params=(loc_id,))
        logo = loc_logo.iloc[0].get("logo_url") if not loc_logo.empty else None
        cols = st.columns([1, 3])
        with cols[0]:
            if logo:
                st.image(logo, width=120)
        with cols[1]:
            st.header(loc_name)
        tab_scan, tab_pickup = st.tabs(["Scan Items", "Pickup Order"])
        with tab_scan:
            st.header("Checkout")
        
        if "cart" not in st.session_state:
            st.session_state.cart = []
        
        barcode_input = st.text_input("Scan or type barcode", key="loc_barcode")
        if barcode_input:
            prod = read_sql("""
                SELECT p.id, p.name, p.price, p.vendor_id, p.image_url, v.name as producer_name,
                       COALESCE(li.inventory, 0) as inventory
                FROM products p
                JOIN vendors v ON p.vendor_id = v.id
                JOIN location_vendors lv ON lv.vendor_id = v.id AND lv.location_id = ?
                LEFT JOIN location_inventory li ON li.product_id = p.id AND li.location_id = ?
                WHERE p.barcode = ?
            """, get_conn(), params=(loc_id, loc_id, barcode_input.strip()))
            
            if not prod.empty:
                p = prod.iloc[0]
                if p.inventory > 0:
                    existing = next((i for i in st.session_state.cart if i["product_id"] == p.id), None)
                    if existing:
                        if existing["qty"] < p.inventory:
                            existing["qty"] += 1
                    else:
                        st.session_state.cart.append({
                            "product_id": int(p.id), "name": p.name, "price": float(p.price),
                            "qty": 1, "vendor_id": int(p.vendor_id), "producer_name": p.producer_name,
                            "image_url": p.image_url or ""
                        })
                    st.success(f"Added {p.name}")
                    st.rerun()
                else:
                    st.error(f"{p.name} is out of stock at this location")
            else:
                st.error("Product not found at this location")
        
        if st.session_state.cart:
            cart_df = pd.DataFrame(st.session_state.cart)
            cart_df["line_total"] = cart_df["price"] * cart_df["qty"]
            # Cart with thumbnails
            for item in st.session_state.cart:
                cols = st.columns([0.5, 3, 1, 1, 1])
                with cols[0]:
                    img = item.get("image_url") or ""
                    if str(img).startswith("data:"):
                        st.image(img, width=32)
                    else:
                        st.caption("—")
                with cols[1]:
                    st.write(f"**{item['name']}** ({item['producer_name']})")
                with cols[2]:
                    st.write(item["qty"])
                with cols[3]:
                    st.write(f"${item['price']:.2f}")
                with cols[4]:
                    st.write(f"${item['price']*item['qty']:.2f}")
            total = sum(i["price"]*i["qty"] for i in st.session_state.cart)
            st.metric("Total", f"${total:.2f}")
            
            payment_method = st.selectbox("Payment Method", ["Cash", "Card", "Other"])
            amount_tendered = 0.0
            if payment_method == "Cash":
                amount_tendered = st.number_input("Amount Tendered", min_value=0.0, value=float(total), step=0.25)
                change = max(0.0, amount_tendered - total)
                if amount_tendered >= total:
                    st.success(f"Change Due: ${change:.2f}")
                else:
                    st.warning(f"Still owed: ${total - amount_tendered:.2f}")
            
            can_complete = (payment_method != "Cash") or (amount_tendered >= total)
            col1, col2 = st.columns(2)
            with col1:
                if st.button("Complete Sale", type="primary", disabled=not can_complete):
                    conn = get_conn()
                    c = conn.cursor()
                    c.execute("INSERT INTO sales (location_id, total_amount, payment_method) VALUES (?,?,?)",
                              (loc_id, total, payment_method))
                    sale_id = c.lastrowid
                    for item in st.session_state.cart:
                        c.execute("""INSERT INTO sale_items (sale_id, product_id, vendor_id, quantity, unit_price, line_total)
                                     VALUES (?,?,?,?,?,?)""",
                                  (sale_id, item["product_id"], item["vendor_id"], item["qty"], item["price"], item["price"]*item["qty"]))
                        # Deduct from location inventory
                        c.execute("""UPDATE location_inventory SET inventory = inventory - ? 
                                     WHERE location_id=? AND product_id=?""",
                                  (item["qty"], loc_id, item["product_id"]))
                    conn.commit()
                    conn.close()
                    
                    # Build receipt data
                    st.session_state.last_receipt = {
                        "sale_id": sale_id,
                        "total": total,
                        "payment_method": payment_method,
                        "items": st.session_state.cart.copy(),
                        "location_name": loc_name,
                        "location_id": loc_id
                    }
                    st.session_state.cart = []
                    st.rerun()
            with col2:
                if st.button("Clear Cart"):
                    st.session_state.cart = []
                    st.rerun()
        else:
            st.info("Scan a barcode to begin.")
        
        # Show receipt if one was just completed
        if "last_receipt" in st.session_state and st.session_state.last_receipt:
            rec = st.session_state.last_receipt
            loc_info = read_sql("SELECT address, website FROM locations WHERE id=?", get_conn(), params=(rec["location_id"],))
            address = loc_info.iloc[0]["address"] if not loc_info.empty else ""
            website = loc_info.iloc[0]["website"] if not loc_info.empty else ""
            
            st.markdown("---")
            st.markdown("<h3 style='text-align:center;'>Pick Up Receipt</h3>", unsafe_allow_html=True)
            
            # Side-by-side header: small logo + name on left, larger location on right
            col_l, col_r = st.columns([1, 2])
            with col_l:
                try:
                    st.image("logo_circular.jpg", width=60)
                except:
                    pass
                st.markdown("<p style='font-size:0.85rem; margin-top:4px;'>Fresh Market Montana</p>", unsafe_allow_html=True)
            with col_r:
                st.markdown(f"<h3 style='margin:0;'>{rec['location_name']}</h3>", unsafe_allow_html=True)
                if address:
                    st.markdown(address)
                if website:
                    st.markdown(website)
            
            st.markdown("---")
            
            # Group items by producer
            items = rec["items"]
            vendors = {}
            for item in items:
                v = item["producer_name"]
                if v not in vendors:
                    vendors[v] = []
                vendors[v].append(item)
            
            grand_total = 0.0
            for producer, vitems in vendors.items():
                st.markdown(f"**{producer}**")
                vsub = 0.0
                for it in vitems:
                    line = it["price"] * it["qty"]
                    vsub += line
                    st.write(f"{it['name']}  ×{it['qty']}  @ ${it['price']:.2f}  =  ${line:.2f}")
                st.markdown(f"Producer Subtotal: **${vsub:.2f}**")
                st.markdown("")
                grand_total += vsub
            
            st.markdown("---")
            st.markdown(f"**Total: ${grand_total:.2f}**")
            st.markdown(f"Payment: {rec['payment_method']}")
            st.markdown("---")
            st.markdown(f"Thank you for stopping by {rec['location_name']}")
            
            # Email receipt if customer is registered
            if st.session_state.get("checkout_customer_id"):
                cust = read_sql("SELECT email, phone FROM customers WHERE id=?", get_conn(), params=(st.session_state.checkout_customer_id,))
                if not cust.empty:
                    email_body = f"Receipt for {rec['location_name']}\nTotal: ${grand_total:.2f}\nPayment: {rec['payment_method']}\n\nThank you for stopping by {rec['location_name']}"
                    ok, msg = send_email(cust.iloc[0].email, f"Receipt - {rec['location_name']}", email_body)
                    if ok:
                        st.success(f"Receipt emailed to {cust.iloc[0].email}")
                    if cust.iloc[0].get("phone"):
                        sms_ok, sms_msg = send_sms(cust.iloc[0].phone, f"Receipt {rec['location_name']}: ${grand_total:.2f}. Thank you!")
                        if sms_ok:
                            st.success("Receipt texted")
            
            if st.button("Print Receipt"):
                st.info("Use your browser print (Ctrl+P or Cmd+P) to print this page.")
            if st.button("Close Receipt"):
                st.session_state.last_receipt = None
                st.session_state.checkout_customer_id = None
                st.session_state.checkout_customer_name = None
                st.rerun()

    elif page == "Pickup":
        st.header(f"{loc_name} — Predelivery Pickup")
        order_num = st.text_input("Enter Order Number", placeholder="PRE-XXXXXX")
        if order_num:
            order = read_sql("""SELECT * FROM predelivery_orders 
                                WHERE order_number=? AND location_id=?""", get_conn(), params=(order_num.strip(), loc_id))
            if order.empty:
                st.error("Order not found at this location.")
            else:
                o = order.iloc[0]
                st.write(f"Customer: {o.customer_name}")
                st.write(f"Status: {o.status}")
                st.write(f"Pickup Date: {o.confirmed_pickup_date or o.requested_pickup_date}")
                items = read_sql("""SELECT p.name, pi.quantity, pi.unit_price 
                                    FROM predelivery_items pi JOIN products p ON pi.product_id=p.id
                                    WHERE pi.order_id=?""", get_conn(), params=(int(o.id),))
                if not items.empty:
                    st.dataframe(items, use_container_width=True)
                if o.status == "Ready for Delivery":
                    if st.button("Mark as Picked Up", type="primary"):
                        conn = get_conn()
                        conn.execute("UPDATE predelivery_orders SET status='Picked Up' WHERE id=?", (int(o.id),))
                        conn.commit()
                        conn.close()
                        st.success(f"Order {order_num} marked as picked up.")
                        st.rerun()
                elif o.status == "Picked Up":
                    st.info("This order has already been picked up.")
                else:
                    st.warning("Order is not ready for pickup yet.")
        with tab_pickup:
            st.subheader("Pickup Predelivery Order")
            order_num = st.text_input("Enter Order Number", placeholder="PRE-XXXXXX", key="loc_pickup")
            if order_num:
                order = read_sql("SELECT * FROM predelivery_orders WHERE order_number=?", get_conn(), params=(order_num.strip(),))
                if order.empty:
                    st.error("Order not found.")
                else:
                    o = order.iloc[0]
                    st.write(f"Customer: {o.customer_name}")
                    st.write(f"Status: {o.status}")
                    items = read_sql("""SELECT p.name, pi.quantity FROM predelivery_items pi 
                                        JOIN products p ON pi.product_id=p.id WHERE pi.order_id=?""", 
                                     get_conn(), params=(int(o.id),))
                    if not items.empty:
                        st.dataframe(items, use_container_width=True)
                    if o.status == "Ready for Delivery":
                        if st.button("Mark as Picked Up", type="primary", key="loc_pick_btn"):
                            conn = get_conn()
                            conn.execute("UPDATE predelivery_orders SET status='Picked Up' WHERE id=?", (int(o.id),))
                            conn.commit()
                            conn.close()
                            st.success("Order marked as picked up.")
                            st.rerun()
                    elif o.status == "Picked Up":
                        st.info("Already picked up.")
                    else:
                        st.warning("Order is not ready for pickup.")

    elif page == "Settlements & Payments":
        st.header(f"{loc_name} — Settlements")
        st.info("Settlements are calculated for this location only.")

    elif page == "Reports":
        st.header(f"{loc_name} — Reports")
        st.caption(f"Location: {loc_name}  |  Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
        
        d1 = st.date_input("From", date.today()-timedelta(days=30), key="rep_from")
        d2 = st.date_input("To", date.today(), key="rep_to")
        
        sales = read_sql("""
            SELECT s.sale_date as DateTime, l.name as Location,
                   p.name as Product, v.name as Producer, si.quantity as Qty,
                   si.unit_price as Price, si.line_total as Total, s.payment_method as Payment
            FROM sale_items si
            JOIN sales s ON si.sale_id = s.id
            JOIN products p ON si.product_id = p.id
            JOIN vendors v ON si.vendor_id = v.id
            JOIN locations l ON s.location_id = l.id
            WHERE s.location_id = ? AND date(s.sale_date) BETWEEN ? AND ?
            ORDER BY s.sale_date DESC
        """, get_conn(), params=(loc_id, d1.isoformat(), d2.isoformat()))
        
        if sales.empty:
            st.info("No sales in this period.")
        else:
            st.dataframe(sales, use_container_width=True)
            st.metric("Total Sales", f"${sales['Total'].sum():.2f}")
            col1, col2 = st.columns(2)
            with col1:
                st.download_button("Excel", to_excel(sales), f"sales_{loc_name}_{d1}_{d2}.xlsx")
            with col2:
                st.download_button("CSV", sales.to_csv(index=False), f"sales_{loc_name}_{d1}_{d2}.csv")

# ==================== OLD BLOCK (disabled so producer pages work) ====================
elif False:  # was: st.session_state.role in ("producer", "customer")
    if page == "Dashboard":
        st.header("Admin Dashboard")
        conn = get_conn()
        vendors_count = read_sql("SELECT COUNT(*) as c FROM vendors", conn).iloc[0,0]
        products_count = read_sql("SELECT COUNT(*) as c FROM products", conn).iloc[0,0]
        total_inv = read_sql("SELECT SUM(inventory) as s FROM products", conn).iloc[0,0] or 0
        today_sales = read_sql("SELECT COALESCE(SUM(total_amount),0) as s FROM sales WHERE date(sale_date)=date('now')", conn).iloc[0,0]
        conn.close()
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Producers", vendors_count)
        c2.metric("Products", products_count)
        c3.metric("Total Units", int(total_inv))
        c4.metric("Today's Sales", f"${today_sales:.2f}")
        
        low = read_sql("""
            SELECT v.name as Producer, p.name as Product, p.inventory, p.barcode
            FROM products p JOIN vendors v ON p.vendor_id=v.id WHERE p.inventory < 5 ORDER BY p.inventory
        """, get_conn())
        if not low.empty:
            st.subheader("Low Stock (< 5)")
            st.dataframe(low, use_container_width=True)

    elif page == "Producers":
        st.header("Producer Management")
        with st.expander("➕ Add New Producer", expanded=True):
            with st.form("add_producer"):
                name = st.text_input("Producer / Business Name*")
                company_name = st.text_input("Company Name (if different)")
                contact_name = st.text_input("Contact Person Name")
                phone = st.text_input("Phone Number")
                address = st.text_area("Address")
                fee = st.number_input("Marketing Fee %", 0.0, 50.0, 10.0, 0.5)
                pin = st.text_input("PIN", value="1234")
                stripe_id = st.text_input("Stripe Connected Account ID (optional)")
                if st.form_submit_button("Add Producer") and name:
                    try:
                        conn = get_conn()
                        conn.execute("""INSERT INTO vendors 
                            (name, company_name, contact_name, phone, address, fee_percent, pin, stripe_account_id) 
                            VALUES (?,?,?,?,?,?,?,?)""",
                                     (name, company_name, contact_name, phone, address, fee, pin, stripe_id or None))
                        conn.commit()
                        conn.close()
                        st.success(f"Producer '{name}' added.")
                        st.rerun()
                    except sqlite3.IntegrityError:
                        st.error("Name exists.")
        
        vendors = read_sql("""SELECT id, name, company_name, contact_name, phone, address, 
                                 fee_percent, pin, stripe_account_id FROM vendors""", get_conn())
        if not vendors.empty:
            st.dataframe(vendors[["name","company_name","contact_name","phone","fee_percent"]], use_container_width=True)
            sel = st.selectbox("Edit Producer", vendors["name"].tolist())
            row = vendors[vendors.name==sel].iloc[0]
            new_name = st.text_input("Producer / Business Name", value=row.name, key="en")
            new_company = st.text_input("Company Name", value=row.company_name or "", key="eco")
            new_contact_name = st.text_input("Contact Person", value=row.contact_name or "", key="ecn")
            new_phone = st.text_input("Phone", value=row.phone or "", key="eph")
            new_address = st.text_area("Address", value=row.address or "", key="ead")
            new_fee = st.number_input("Fee %", value=float(row.fee_percent), key="ef")
            new_pin = st.text_input("PIN", value=row.pin or "1234", key="ep")
            new_stripe = st.text_input("Stripe Account ID", value=row.stripe_account_id or "", key="es")
            if st.button("Save"):
                conn = get_conn()
                conn.execute("""UPDATE vendors SET name=?, company_name=?, contact_name=?, phone=?, 
                                address=?, fee_percent=?, pin=?, stripe_account_id=? WHERE id=?""",
                             (new_name, new_company, new_contact_name, new_phone, new_address, 
                              new_fee, new_pin, new_stripe or None, int(row.id)))
                conn.commit()
                conn.close()
                st.success("Saved")
                st.rerun()

    elif page == "All Inventory":
        st.header("All Inventory")
        prods = read_sql("""
            SELECT p.id, v.name as Producer, p.name as Product, p.price, p.inventory, p.barcode, p.category
            FROM products p JOIN vendors v ON p.vendor_id=v.id ORDER BY v.name, p.name
        """, get_conn())
        if not prods.empty:
            st.dataframe(prods, use_container_width=True)
            col1, col2, col3 = st.columns(3)
            with col1:
                st.download_button("Excel", to_excel(prods), "inventory.xlsx")
            with col2:
                st.download_button("CSV", prods.to_csv(index=False), "inventory.csv")
            with col3:
                if st.button("Generate Barcode Labels PDF"):
                    pdf = generate_labels_pdf(prods.rename(columns={"Product":"name","Producer":"producer_name"}))
                    st.download_button("Download Labels PDF", pdf, "barcode_labels.pdf")

    elif page == "Checkout / POS":
        st.header("Checkout")
        tab_checkout, tab_pickup = st.tabs(["Scan Items", "Pickup Order"])
        with tab_checkout:
            try:
                st.image("farm_fresh_montana_logo.jpg", width=400)
            except:
                pass
            if "cart" not in st.session_state:
                st.session_state.cart = []
            barcode_input = st.text_input("Scan or type barcode")
            if barcode_input:
                prod = read_sql("""
                    SELECT p.id, p.name, p.price, p.inventory, p.vendor_id, v.name as producer_name
                    FROM products p JOIN vendors v ON p.vendor_id=v.id WHERE p.barcode=?
                """, get_conn(), params=(barcode_input,))
                if not prod.empty and prod.iloc[0].inventory > 0:
                    p = prod.iloc[0]
                    existing = next((i for i in st.session_state.cart if i["product_id"]==p.id), None)
                    if existing:
                        if existing["qty"] < p.inventory:
                            existing["qty"] += 1
                    else:
                        st.session_state.cart.append({
                            "product_id": int(p.id), "name": p.name, "price": float(p.price),
                            "qty": 1, "vendor_id": int(p.vendor_id), "producer_name": p.producer_name
                        })
                    st.success(f"Added {p.name}")
                    st.rerun()
                else:
                    st.error("Not found or out of stock")
            if st.session_state.cart:
                cart_df = pd.DataFrame(st.session_state.cart)
                cart_df["line_total"] = cart_df["price"] * cart_df["qty"]
                st.dataframe(cart_df[["producer_name","name","qty","price","line_total"]], use_container_width=True)
                total = cart_df["line_total"].sum()
                st.metric("Total", f"${total:.2f}")
                if st.button("✅ Process Sale", type="primary"):
                    conn = get_conn()
                    c = conn.cursor()
                    c.execute("INSERT INTO sales (total_amount, payment_method) VALUES (?,?)", (total, "Cash/Card"))
                    sale_id = c.lastrowid
                    for item in st.session_state.cart:
                        c.execute("""INSERT INTO sale_items (sale_id, product_id, vendor_id, quantity, unit_price, line_total)
                                     VALUES (?,?,?,?,?,?)""", (sale_id, item["product_id"], item["vendor_id"],
                                     item["qty"], item["price"], item["price"]*item["qty"]))
                        c.execute("UPDATE products SET inventory = inventory - ? WHERE id=?", (item["qty"], item["product_id"]))
                        log_inventory_change(item["product_id"], -item["qty"], "Sale", f"Sale #{sale_id}")
                    conn.commit()
                    conn.close()
                    st.success(f"Sale #{sale_id} for ${total:.2f}")
                    st.session_state.cart = []
                    st.rerun()
                if st.button("Clear Cart"):
                    st.session_state.cart = []
                    st.rerun()
        with tab_pickup:
            st.subheader("Pickup Predelivery Order")
            order_num = st.text_input("Enter Order Number", placeholder="PRE-XXXXXX", key="cust_pickup")
            if order_num:
                order = read_sql("SELECT * FROM predelivery_orders WHERE order_number=?", get_conn(), params=(order_num.strip(),))
                if order.empty:
                    st.error("Order not found.")
                else:
                    o = order.iloc[0]
                    st.write(f"Customer: {o.customer_name}")
                    st.write(f"Status: {o.status}")
                    items = read_sql("""SELECT p.name, pi.quantity FROM predelivery_items pi 
                                        JOIN products p ON pi.product_id=p.id WHERE pi.order_id=?""", 
                                     get_conn(), params=(int(o.id),))
                    if not items.empty:
                        st.dataframe(items, use_container_width=True)
                    if o.status == "Ready for Delivery":
                        if st.button("Mark as Picked Up", type="primary"):
                            conn = get_conn()
                            conn.execute("UPDATE predelivery_orders SET status='Picked Up' WHERE id=?", (int(o.id),))
                            conn.commit()
                            conn.close()
                            st.success("Order marked as picked up.")
                            st.rerun()
                    elif o.status == "Picked Up":
                        st.info("Already picked up.")
                    else:
                        st.warning("Order is not ready for pickup.")

    elif page == "Settlements & Payments":
        st.header("Settlements & Stripe Payouts")
        d1 = st.date_input("From", date.today()-timedelta(days=7))
        d2 = st.date_input("To", date.today())
        settlements = read_sql("""
            SELECT v.name as Producer, v.fee_percent, v.stripe_account_id,
                   SUM(si.line_total) as Gross_Sales, SUM(si.quantity) as Items_Sold
            FROM sale_items si JOIN sales s ON si.sale_id=s.id JOIN vendors v ON si.vendor_id=v.id
            WHERE date(s.sale_date) BETWEEN ? AND ? GROUP BY v.id
        """, get_conn(), params=(d1.isoformat(), d2.isoformat()))
        if not settlements.empty:
            settlements["Fee"] = settlements["Gross_Sales"] * (settlements["fee_percent"]/100)
            settlements["Net_to_Producer"] = settlements["Gross_Sales"] - settlements["Fee"]
            st.dataframe(settlements[["Producer","Gross_Sales","fee_percent","Fee","Net_to_Producer","Items_Sold","stripe_account_id"]].style.format({
                "Gross_Sales":"${:.2f}","Fee":"${:.2f}","Net_to_Producer":"${:.2f}"
            }), use_container_width=True)
            total_fees = settlements["Fee"].sum()
            st.metric("Total Fees to You", f"${total_fees:.2f}")
            
            col1, col2, col3 = st.columns(3)
            with col1:
                st.download_button("Excel", to_excel(settlements), f"settlement_{d1}_{d2}.xlsx")
            with col2:
                st.download_button("CSV", settlements.to_csv(index=False), f"settlement_{d1}_{d2}.csv")
            with col3:
                pdf = generate_settlement_pdf(settlements, d1, d2, total_fees)
                st.download_button("PDF Report", pdf, f"settlement_{d1}_{d2}.pdf")
            
            st.subheader("Stripe Connect Payouts")
            stripe_key = get_setting("stripe_secret_key")
            if not stripe_key:
                st.warning("Add your Stripe secret key in Settings first.")
            else:
                stripe.api_key = stripe_key
                if st.button("Prepare Stripe Transfers (Test Mode)"):
                    st.info("In production this would create Transfers to each producer's connected account.")
                    for _, r in settlements.iterrows():
                        if r["stripe_account_id"] and r["Net_to_Producer"] > 0:
                            st.write(f"Would transfer ${r['Net_to_Producer']:.2f} to {r['Producer']} ({r['stripe_account_id']})")
                        else:
                            st.write(f"{r['Producer']}: No Stripe account or zero net")

    elif page == "Reports":
        st.header("Reports")
        tab1, tab2, tab3 = st.tabs(["Sales by Producer", "Product Performance", "Inventory History"])
        with tab1:
            d1 = st.date_input("From", date.today()-timedelta(days=30), key="r1")
            d2 = st.date_input("To", date.today(), key="r2")
            df = read_sql("""
                SELECT v.name as Producer, SUM(si.line_total) as Sales, SUM(si.quantity) as Units
                FROM sale_items si JOIN sales s ON si.sale_id=s.id JOIN vendors v ON si.vendor_id=v.id
                WHERE date(s.sale_date) BETWEEN ? AND ? GROUP BY v.id ORDER BY Sales DESC
            """, get_conn(), params=(d1.isoformat(), d2.isoformat()))
            if not df.empty:
                st.dataframe(df, use_container_width=True)
                st.bar_chart(df.set_index("Producer")["Sales"])
                st.download_button("Excel", to_excel(df), "sales_by_producer.xlsx")
        with tab2:
            df = read_sql("""
                SELECT v.name as Producer, p.name as Product, SUM(si.quantity) as Units_Sold,
                       SUM(si.line_total) as Revenue, p.inventory as Current_Stock
                FROM sale_items si JOIN products p ON si.product_id=p.id JOIN vendors v ON p.vendor_id=v.id
                GROUP BY p.id ORDER BY Revenue DESC
            """, get_conn())
            st.dataframe(df, use_container_width=True)
            st.download_button("Excel", to_excel(df), "product_performance.xlsx")
        with tab3:
            df = read_sql("""
                SELECT p.name as Product, v.name as Producer, il.change_qty, il.reason, il.notes, il.timestamp
                FROM inventory_log il JOIN products p ON il.product_id=p.id JOIN vendors v ON p.vendor_id=v.id
                ORDER BY il.timestamp DESC LIMIT 200
            """, get_conn())
            st.dataframe(df, use_container_width=True)
            st.download_button("Excel", to_excel(df), "inventory_history.xlsx")

    elif page == "Settings":
        st.header("Settings")
        st.subheader("Stripe Connect")
        st.write("""
        **Setup steps:**
        1. Create a Stripe account and enable Connect.
        2. Get your Secret Key (use test key for development).
        3. Producers create Stripe Express/Standard accounts and you store their account IDs.
        4. Use Transfers or Destination Charges to send net amounts.
        """)
        current_key = get_setting("stripe_secret_key")
        new_key = st.text_input("Stripe Secret Key", value=current_key, type="password")
        if st.button("Save Stripe Key"):
            set_setting("stripe_secret_key", new_key)
            st.success("Saved")

# ==================== VENDOR PAGES ====================
elif st.session_state.role == "producer":
    vid = st.session_state.vendor_id
    vname = st.session_state.producer_name
    
    if page == "My Inventory":
        st.header(f"{vname} — Inventory")
        # Low stock alerts
        low = read_sql("""SELECT p.name, COALESCE(li.inventory,0) as qty, l.name as location
                          FROM products p
                          JOIN location_inventory li ON li.product_id = p.id
                          JOIN locations l ON li.location_id = l.id
                          WHERE p.vendor_id = ? AND li.inventory < 5
                          ORDER BY li.inventory""", get_conn(), params=(vid,))
        if not low.empty:
            st.warning("Low Stock")
            st.dataframe(low, use_container_width=True)
        prods = read_sql("""
            SELECT p.id, p.name, p.price, p.inventory as on_hand, p.barcode, p.image_url,
                   COALESCE(SUM(li.inventory), 0) as location_total,
                   COALESCE((SELECT SUM(pi.quantity) FROM predelivery_items pi 
                             JOIN predelivery_orders po ON pi.order_id = po.id 
                             WHERE pi.product_id = p.id AND po.status IN ('Requested','Producer Reviewed','Confirmed')), 0) as predelivery_qty
            FROM products p
            LEFT JOIN location_inventory li ON li.product_id = p.id
            WHERE p.vendor_id = ?
            GROUP BY p.id, p.name, p.price, p.inventory, p.barcode, p.image_url
        """, get_conn(), params=(vid,))
        if not prods.empty:
            for _, row in prods.iterrows():
                cols = st.columns([1.2, 1, 1, 1])
                with cols[0]:
                    img = row.get("image_url") or ""
                    if str(img).startswith("data:"):
                        st.image(img, width=32)
                    st.write(f"**{row['name']}**")
                with cols[1]:
                    st.metric("On Hand", int(row["on_hand"]))
                with cols[2]:
                    if st.button(f"Loc {int(row['location_total'])}", key=f"loc_{row['id']}"):
                        st.session_state[f"showloc_{row['id']}"] = not st.session_state.get(f"showloc_{row['id']}", False)
                with cols[3]:
                    st.metric("Pre-del", int(row["predelivery_qty"]))
                if st.session_state.get(f"showloc_{row['id']}"):
                    locs = read_sql("""
                        SELECT l.name, COALESCE(li.inventory, 0) as qty
                        FROM locations l
                        LEFT JOIN location_inventory li ON li.location_id = l.id AND li.product_id = ?
                        ORDER BY l.name
                    """, get_conn(), params=(int(row["id"]),))
                    if not locs.empty:
                        st.dataframe(locs, use_container_width=True)
                    else:
                        st.caption("No location inventory yet.")
            st.markdown("---")
            col1, col2 = st.columns(2)
            with col1:
                st.download_button("Excel", to_excel(prods.drop(columns=["image_url"], errors="ignore")), f"{vname}_inventory.xlsx")
            with col2:
                st.download_button("CSV", prods.drop(columns=["image_url"], errors="ignore").to_csv(index=False), f"{vname}_inventory.csv")
        else:
            st.info("No products yet.")

    elif page == "Add / Edit Products":
        st.header(f"{vname} — Add / Edit Products")
        
        st.subheader("Add New Product")
        st.caption("Products are created here. Inventory quantities are set at each location. Categories are managed by the System Manager.")
        with st.form("add_product", clear_on_submit=True):
            name = st.text_input("Product Name")
            price = st.number_input("Price", min_value=0.01, value=5.0, step=0.25)
            unit_type = st.selectbox("Unit", ["each", "pound"], index=0, help="Sell by each item or by the pound")
            initial_inv = st.number_input("Initial Producer Inventory", min_value=0, value=0, step=1, help="This is your stock. You must have inventory here before you can deliver to a location.")
            cats = read_sql("SELECT name FROM categories ORDER BY name", get_conn())
            cat_options = [""] + cats["name"].tolist() if not cats.empty else [""]
            category = st.selectbox("Category", cat_options)
            barcode_input = st.text_input("Barcode (leave blank to auto-generate)")
            image_file = st.file_uploader("Product Image (optional)", type=["jpg", "jpeg", "png"])
            
            if st.form_submit_button("Add Product", type="primary"):
                if name:
                    bc = barcode_input.strip() if barcode_input else generate_barcode()
                    image_url = None
                    if image_file:
                        # Store image URL placeholder — upload to Supabase Storage in production
                        image_url = f"product_{bc}_{image_file.name}"
                    try:
                        conn = get_conn()
                        c = conn.cursor()
                        c.execute("INSERT INTO products (vendor_id, name, price, barcode, inventory, category, image_url, unit_type) VALUES (?,?,?,?,?,?,?,?)",
                                  (vid, name, price, bc, initial_inv, category or None, image_url, unit_type))
                        conn.commit()
                        conn.close()
                        st.success(f"Added {name} — Barcode: {bc}")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error adding product: {e}")
                else:
                    st.warning("Please enter a product name.")
        
        st.markdown("---")
        st.subheader("Import Products from Excel")
        st.caption("Upload an Excel file with columns: Name, Price, Category (optional), Barcode (optional). Inventory is set later at each location. Missing barcodes will be auto-generated.")
        
        uploaded = st.file_uploader("Choose Excel file", type=["xlsx", "xls"], key="product_import")
        if uploaded and st.button("Import Products"):
            try:
                df = pd.read_excel(uploaded)
                # Normalize column names
                df.columns = [c.strip().lower() for c in df.columns]
                
                required = ["name", "price"]
                if not all(c in df.columns for c in required):
                    st.error("Excel must contain at least 'Name' and 'Price' columns.")
                else:
                    added = 0
                    conn = get_conn()
                    c = conn.cursor()
                    for _, row in df.iterrows():
                        name = str(row.get("name", "")).strip()
                        if not name:
                            continue
                        price = float(row.get("price", 0))
                        category = str(row.get("category", "")).strip() or None
                        barcode = str(row.get("barcode", "")).strip()
                        if not barcode or barcode.lower() == "nan":
                            barcode = generate_barcode()
                        
                        try:
                            c.execute("""INSERT INTO products (vendor_id, name, price, barcode, inventory, category)
                                         VALUES (?,?,?,?,?,?)""",
                                      (vid, name, price, barcode, 0, category))
                            pid = c.lastrowid
                            if qty:
                                log_inventory_change(pid, qty, "Excel import")
                            added += 1
                        except sqlite3.IntegrityError:
                            # Barcode collision — generate a new one and retry once
                            barcode = generate_barcode()
                            c.execute("""INSERT INTO products (vendor_id, name, price, barcode, inventory, category)
                                         VALUES (?,?,?,?,?,?)""",
                                      (vid, name, price, barcode, qty, category))
                            added += 1
                    conn.commit()
                    conn.close()
                    st.success(f"Imported {added} product(s).")
                    st.rerun()
            except Exception as e:
                st.error(f"Import failed: {e}")
        
        st.markdown("---")
        st.subheader("Existing Products")
        
        prods = read_sql("SELECT id, name, price, inventory, barcode, category, image_url, COALESCE(unit_type, 'each') as unit_type FROM products WHERE vendor_id=?",
                            get_conn(), params=(vid,))
        
        if prods.empty:
            st.info("No products yet.")
        else:
            st.markdown("### Existing Products")
            if st.button("Print All Barcode Labels", type="primary"):
                pdf = generate_labels_pdf(prods.rename(columns={"name":"name"}))
                st.download_button("Download Labels PDF", pdf, "barcode_labels.pdf")
            for _, row in prods.iterrows():
                with st.container(border=True):
                    cols = st.columns([0.6, 2.5, 0.8, 0.7])
                    with cols[0]:
                        img = row.get("image_url") or ""
                        if str(img).startswith("data:"):
                            st.image(img, width=40)
                        else:
                            st.caption("—")
                    with cols[1]:
                        st.markdown(f"**{row['name']}**")
                        st.caption(row.get("category") or "")
                    with cols[2]:
                        unit = row.get("unit_type") or "each"
                        st.write(f"${row['price']:.2f} / {unit}")
                    with cols[3]:
                        st.write(int(row["inventory"]))
                    with st.expander("Edit"):
                        new_price = st.number_input("Price", value=float(row['price']), min_value=0.01, key=f"p_{row['id']}")
                        unit_options = ["each", "pound"]
                        current_unit = row.get("unit_type") or "each"
                        new_unit = st.selectbox("Unit", unit_options, index=unit_options.index(current_unit) if current_unit in unit_options else 0, key=f"u_{row['id']}")
                        cats = read_sql("SELECT name FROM categories ORDER BY name", get_conn())
                        cat_options = [""] + cats["name"].tolist() if not cats.empty else [""]
                        current = row['category'] if row['category'] in cat_options else ""
                        new_cat = st.selectbox("Category", cat_options, index=cat_options.index(current) if current else 0, key=f"c_{row['id']}")
                        adj = st.number_input("Adjust Inventory", value=0, step=1, key=f"a_{row['id']}")
                        new_image = st.file_uploader("Photo", type=["jpg","jpeg","png"], key=f"img_{row['id']}")
                        c1, c2, c3 = st.columns(3)
                        with c1:
                            if st.button("Save", key=f"s_{row['id']}", type="primary"):
                                image_url = row.get('image_url')
                                if new_image:
                                    import base64
                                    from PIL import Image
                                    import io
                                    img = Image.open(io.BytesIO(new_image.getvalue()))
                                    img.thumbnail((200, 200))
                                    buf = io.BytesIO()
                                    img.save(buf, format="JPEG", quality=80)
                                    b64 = base64.b64encode(buf.getvalue()).decode()
                                    image_url = f"data:image/jpeg;base64,{b64}"
                                conn = get_conn()
                                conn.execute("UPDATE products SET price=?, category=?, inventory=inventory+?, image_url=?, unit_type=? WHERE id=?",
                                             (new_price, new_cat, adj, image_url, new_unit, int(row['id'])))
                                conn.commit()
                                conn.close()
                                if adj:
                                    log_inventory_change(int(row['id']), adj, "Adjustment", "")
                                st.success("Saved")
                                st.rerun()
                        with c2:
                            if st.button("Delete", key=f"d_{row['id']}"):
                                conn = get_conn()
                                conn.execute("DELETE FROM products WHERE id=?", (int(row['id']),))
                                conn.commit()
                                conn.close()
                                st.success("Deleted")
                                st.rerun()
                        with c3:
                            single = prods[prods.id == row['id']]
                            pdf = generate_labels_pdf(single.rename(columns={"name":"name"}))
                            st.download_button("Barcode", pdf, f"barcode_{row['barcode']}.pdf", key=f"bc_{row['id']}")

        st.markdown("---")
        st.subheader("Bulk Price Change")
        prods_bp = read_sql("SELECT id, name, price FROM products WHERE vendor_id=?", get_conn(), params=(vid,))
        if not prods_bp.empty:
            for _, bp in prods_bp.iterrows():
                cols = st.columns([2, 1, 1])
                with cols[0]:
                    st.write(bp.name)
                with cols[1]:
                    new_p = st.number_input("New Price", value=float(bp.price), min_value=0.01, key=f"bp_{bp.id}", label_visibility="collapsed")
                with cols[2]:
                    if st.button("Update", key=f"bpu_{bp.id}"):
                        conn = get_conn()
                        conn.execute("UPDATE products SET price=? WHERE id=?", (float(new_p), int(bp.id)))
                        conn.commit()
                        conn.close()
                        log_audit("producer", vid, "Price Change", f"{bp.name} to ${new_p}")
                        st.success("Updated")
                        st.rerun()

    elif page == "Add Production":
        st.header(f"{vname} — Add Production")
        st.write("Enter quantities produced and save to add to your on-hand inventory.")
        prods = read_sql("SELECT id, name, inventory, image_url, category FROM products WHERE vendor_id=? ORDER BY category, name",
                         get_conn(), params=(vid,))
        if prods.empty:
            st.info("No products yet. Add products first.")
        else:
            produced = {}
            current_cat = None
            for _, row in prods.iterrows():
                cat = row.get("category") or "Uncategorized"
                if cat != current_cat:
                    st.markdown(f"### {cat}")
                    current_cat = cat
                cols = st.columns([0.5, 2.5, 0.8, 1])
                with cols[0]:
                    img = row.get("image_url") or ""
                    if str(img).startswith("data:"):
                        st.image(img, width=36)
                    else:
                        st.caption("—")
                with cols[1]:
                    st.write(f"**{row['name']}**")
                with cols[2]:
                    st.write(f"On hand: {int(row['inventory'])}")
                with cols[3]:
                    produced[row['id']] = st.number_input("Qty", min_value=0, value=0, step=1, key=f"prod_{row['id']}", label_visibility="collapsed")
            if st.button("Save to Inventory", type="primary"):
                conn = get_conn()
                c = conn.cursor()
                updated = 0
                for pid, qty in produced.items():
                    if qty > 0:
                        c.execute("UPDATE products SET inventory = inventory + ? WHERE id=?", (qty, pid))
                        updated += 1
                conn.commit()
                conn.close()
                st.success(f"Added production for {updated} product(s).")
                st.rerun()

    elif page == "Deliver to Location":
        st.header(f"{vname} — Deliver to Location")
        st.write("Select a location, enter delivery quantities, and save to add stock.")
        
        # Locations this producer is linked to
        locs = read_sql("""
            SELECT l.id, l.name 
            FROM locations l
            JOIN location_vendors lv ON lv.location_id = l.id
            WHERE lv.vendor_id = ?
        """, get_conn(), params=(vid,))
        
        if locs.empty:
            st.info("You are not linked to any locations yet. Ask a Location Admin to add you.")
        else:
            sel_loc = st.selectbox("Select Location", locs["name"].tolist())
            loc_row = locs[locs.name == sel_loc].iloc[0]
            selected_loc_id = int(loc_row.id)
            
            prods = read_sql("""
                SELECT p.id, p.name, p.price, p.barcode, p.inventory as producer_qty,
                       COALESCE(li.inventory, 0) as current_qty
                FROM products p
                LEFT JOIN location_inventory li ON li.product_id = p.id AND li.location_id = ?
                WHERE p.vendor_id = ?
                ORDER BY p.name
            """, get_conn(), params=(selected_loc_id, vid))
            
            if prods.empty:
                st.info("You have no products yet. Add products first.")
            else:
                st.subheader(f"Delivery to {sel_loc}")
                st.caption("You can only deliver up to the quantity in your producer inventory. Delivery reduces your producer stock and adds it to the location.")
                deliveries = {}
                for _, row in prods.iterrows():
                    cols = st.columns([2.5, 1, 1, 1])
                    with cols[0]:
                        st.write(f"**{row['name']}**")
                    with cols[1]:
                        st.write(f"Producer: {int(row['producer_qty'] or 0)}")
                    with cols[2]:
                        st.write(f"At loc: {int(row['current_qty'])}")
                    with cols[3]:
                        max_del = int(row['producer_qty'] or 0)
                        deliveries[row['id']] = st.number_input(
                            "Deliver", min_value=0, max_value=max_del, value=0, step=1, key=f"del_{row['id']}", label_visibility="collapsed"
                        )
                
                if st.button("Save Delivery", type="primary"):
                    conn = get_conn()
                    c = conn.cursor()
                    updated = 0
                    errors = []
                    for pid, qty in deliveries.items():
                        if qty > 0:
                            # Check producer inventory
                            vqty = read_sql("SELECT inventory FROM products WHERE id=?", conn, params=(pid,)).iloc[0,0] or 0
                            if qty > vqty:
                                errors.append(f"Not enough producer stock for product ID {pid}")
                                continue
                            # Reduce producer inventory
                            c.execute("UPDATE products SET inventory = inventory - ? WHERE id=?", (qty, pid))
                            # Add to location
                            c.execute("""INSERT INTO location_inventory (location_id, product_id, inventory)
                                         VALUES (?, ?, ?)
                                         ON CONFLICT(location_id, product_id) DO UPDATE 
                                         SET inventory = location_inventory.inventory + EXCLUDED.inventory""",
                                      (selected_loc_id, pid, qty))
                            log_inventory_change(pid, -qty, "Delivery to location", f"Location: {sel_loc}", conn)
                            updated += 1
                    conn.commit()
                    conn.close()
                    if errors:
                        for e in errors:
                            st.error(e)
                    if updated:
                        st.success(f"Delivery saved — {updated} product(s) moved to {sel_loc}.")
                        st.rerun()
                    elif not errors:
                        st.warning("Enter a quantity greater than 0 for at least one product.")

    elif page == "Predelivery Orders":
        st.header(f"{vname} — Predelivery Orders")
        orders = read_sql("""
            SELECT po.id, po.order_number, po.customer_name, po.customer_email, 
                   po.requested_pickup_date, po.confirmed_pickup_date, po.status, po.total,
                   l.name as location_name
            FROM predelivery_orders po
            LEFT JOIN locations l ON po.location_id = l.id
            WHERE po.vendor_id = ? 
            ORDER BY po.status, l.name, po.requested_pickup_date
        """, get_conn(), params=(vid,))
        if orders.empty:
            st.info("No predelivery requests yet.")
        else:
            # Group by status
            for status in orders["status"].unique():
                st.subheader(status)
                status_orders = orders[orders.status == status]
                for loc in status_orders["location_name"].unique():
                    st.caption(f"Location: {loc or 'Unassigned'}")
                    loc_orders = status_orders[status_orders.location_name == loc]
                    st.dataframe(loc_orders[["order_number", "customer_name", "requested_pickup_date", "confirmed_pickup_date", "total"]], use_container_width=True)
            st.markdown("---")
            sel = st.selectbox("Review Order", orders["order_number"].tolist())
            orow = orders[orders.order_number == sel].iloc[0]
            items = read_sql("""
                SELECT pi.id, p.name, pi.quantity, pi.unit_price
                FROM predelivery_items pi JOIN products p ON pi.product_id = p.id
                WHERE pi.order_id = ?
            """, get_conn(), params=(int(orow.id),))
            st.subheader(f"Order {sel}")
            st.write(f"Customer: {orow.customer_name} ({orow.customer_email})")
            st.write(f"Requested pickup: {orow.requested_pickup_date}")
            st.write(f"Status: {orow.status}")
            if not items.empty:
                st.dataframe(items, use_container_width=True)
            # Only allow resend if status is Pending Payment and not yet sent
            if orow.status == "Pending Payment":
                if st.button("Resend Approval Email"):
                    approval_link = f"https://www.farmfreshmt.com/?approve={orow.order_number}"
                    pickup = orow.confirmed_pickup_date or orow.requested_pickup_date
                    item_lines = [f"{it['name']}: {int(it.quantity)}" for _, it in items.iterrows()] if not items.empty else []
                    body = f"""Your predelivery order {orow.order_number} has been reviewed.

Confirmed pickup date: {pickup}

Items:
{chr(10).join(item_lines)}

Please approve and pay: {approval_link}
"""
                    ok, msg = send_email(orow.customer_email, f"Approve Predelivery Order {orow.order_number}", body)
                    if ok:
                        st.success(f"Approval email sent to {orow.customer_email}")
                    else:
                        st.error(f"Email failed: {msg}")
            elif orow.status == "Requested":
                pickup_val = orow.requested_pickup_date
                if isinstance(pickup_val, str):
                    pickup_val = date.fromisoformat(pickup_val)
                new_date = st.date_input("Confirmed Pickup Date", value=pickup_val)
                if st.button("Confirm & Notify"):
                    conn = get_conn()
                    conn.execute("""UPDATE predelivery_orders SET status='Pending Payment', 
                                    confirmed_pickup_date=? WHERE id=?""",
                                 (new_date.isoformat(), int(orow.id)))
                    conn.commit()
                    conn.close()
                    st.success("Order set to Pending Payment. Approval email sent.")
                    approval_link = f"https://www.farmfreshmt.com/?approve={orow.order_number}"
                    body = f"""Your predelivery order {orow.order_number} has been reviewed.

Confirmed pickup date: {new_date.isoformat()}

Please approve and pay: {approval_link}
"""
                    send_email(orow.customer_email, f"Approve Predelivery Order {orow.order_number}", body)
                    st.rerun()
            else:
                if orow.status == "Ready for Delivery":
                    st.success("Payment received. Order is ready for scheduled pickup.")
                else:
                    st.info("Approval email already sent. Status will change to Ready for Delivery when customer pays.")
            if st.button("Delete Order", type="secondary"):
                conn = get_conn()
                conn.execute("DELETE FROM predelivery_items WHERE order_id=?", (int(orow.id),))
                conn.execute("DELETE FROM predelivery_orders WHERE id=?", (int(orow.id),))
                conn.commit()
                conn.close()
                st.success("Order deleted.")
                st.rerun()

    elif page == "Payouts":
        st.header(f"{vname} — Payouts")
        d1 = st.date_input("From", date.today()-timedelta(days=30), key="pay_from")
        d2 = st.date_input("To", date.today(), key="pay_to")
        sales = read_sql("""
            SELECT s.sale_date, l.name as location, SUM(si.line_total) as gross
            FROM sale_items si
            JOIN sales s ON si.sale_id = s.id
            JOIN locations l ON s.location_id = l.id
            WHERE si.vendor_id = ? AND date(s.sale_date) BETWEEN ? AND ?
            GROUP BY s.sale_date, l.name
            ORDER BY s.sale_date DESC
        """, get_conn(), params=(vid, d1.isoformat(), d2.isoformat()))
        if not sales.empty:
            st.dataframe(sales, use_container_width=True)
            total = sales["gross"].sum()
            fee_pct = read_sql("SELECT fee_percent FROM vendors WHERE id=?", get_conn(), params=(vid,)).iloc[0,0]
            fee = total * (fee_pct/100)
            net = total - fee
            c1, c2, c3 = st.columns(3)
            c1.metric("Gross", f"${total:.2f}")
            c2.metric(f"Location Fee ({fee_pct}%)", f"${fee:.2f}")
            c3.metric("Net to Producer", f"${net:.2f}")
        else:
            st.info("No sales in period.")

    elif page == "My Sales Report":
        st.header(f"{vname} — Sales")
        d1 = st.date_input("From", date.today()-timedelta(days=30))
        d2 = st.date_input("To", date.today())
        sales = read_sql("""
            SELECT s.sale_date as DateTime, l.name as Location,
                   p.name as Product, si.quantity as Qty,
                   si.unit_price as Price, si.line_total as Total, s.payment_method as Payment
            FROM sale_items si 
            JOIN sales s ON si.sale_id=s.id 
            JOIN products p ON si.product_id=p.id
            JOIN locations l ON s.location_id = l.id
            WHERE si.vendor_id=? AND date(s.sale_date) BETWEEN ? AND ?
            ORDER BY s.sale_date DESC
        """, get_conn(), params=(vid, d1.isoformat(), d2.isoformat()))
        if not sales.empty:
            st.dataframe(sales, use_container_width=True)
            total = sales["Total"].sum()
            fee_pct = read_sql("SELECT fee_percent FROM vendors WHERE id=?", get_conn(), params=(vid,)).iloc[0,0]
            fee = total * (fee_pct/100)
            net = total - fee
            c1,c2,c3 = st.columns(3)
            c1.metric("Gross", f"${total:.2f}")
            c2.metric(f"Fee ({fee_pct}%)", f"${fee:.2f}")
            c3.metric("Net", f"${net:.2f}")
            col1, col2 = st.columns(2)
            with col1:
                st.download_button("Excel", to_excel(sales), f"{vname}_sales.xlsx")
            with col2:
                st.download_button("CSV", sales.to_csv(index=False), f"{vname}_sales.csv")
        else:
            st.info("No sales in period.")

# ==================== CUSTOMER CHECKOUT ====================
elif st.session_state.role == "customer":
    # Handle return from Stripe Checkout
    qp = st.query_params
    if qp.get("payment") == "success" and st.session_state.get("pending_checkout"):
        pending = st.session_state.pending_checkout
        stripe_key = get_setting("stripe_secret_key")
        if stripe_key:
            stripe.api_key = stripe_key
            try:
                sess = stripe.checkout.Session.retrieve(pending["session_id"])
                if sess.payment_status == "paid":
                    conn = get_conn()
                    c = conn.cursor()
                    c.execute("INSERT INTO sales (location_id, total_amount, payment_method) VALUES (?,?,?)",
                              (pending["location_id"], pending["total"], "Card"))
                    sale_id = c.lastrowid
                    for item in pending["cart"]:
                        c.execute("""INSERT INTO sale_items (sale_id, product_id, vendor_id, quantity, unit_price, line_total)
                                     VALUES (?,?,?,?,?,?)""",
                                  (sale_id, item["product_id"], item["vendor_id"], item["qty"], item["price"], item["price"]*item["qty"]))
                        c.execute("UPDATE location_inventory SET inventory = inventory - ? WHERE location_id=? AND product_id=?",
                                  (item["qty"], pending["location_id"], item["product_id"]))
                    conn.commit()
                    conn.close()
                    # Split funds to location and producers
                    ok, result = split_and_transfer(sale_id, pending["cart"], pending["location_id"], pending["total"])
                    if ok:
                        st.success(f"Payment received. Purchase #{sale_id} for ${pending['total']:.2f} completed. Transfers created: {len(result)}")
                    else:
                        st.warning(f"Payment recorded (#{sale_id}) but transfer failed: {result}. Check Stripe accounts.")
                    st.session_state.cart = []
                    st.session_state.pending_checkout = None
                    st.query_params.clear()
                    st.balloons()
                    st.rerun()
            except Exception as e:
                st.error(f"Could not confirm payment: {e}")
    
    st.header("Checkout")
    loc_name = st.session_state.get("location_name", "")
    loc_id = st.session_state.get("location_id")
    if loc_id:
        loc_logo = read_sql("SELECT logo_url FROM locations WHERE id=?", get_conn(), params=(loc_id,))
        logo = loc_logo.iloc[0].get("logo_url") if not loc_logo.empty else None
        if logo:
            st.image(logo, width=120)
    if loc_name:
        st.subheader(loc_name)
    tab_scan, tab_pickup = st.tabs(["Scan Items", "Pickup Order"])
    with tab_scan:
        st.caption("Scan a barcode or type it below to add items.")
        # Customer identification
        if not st.session_state.get("checkout_customer_id"):
            cust_input = st.text_input("Customer QR or Email (optional)", placeholder="Scan QR or enter email")
            if cust_input:
                cust = read_sql("SELECT id, name, email FROM customers WHERE login_token=? OR email=?", get_conn(), params=(cust_input.strip(), cust_input.strip()))
                if not cust.empty:
                    st.session_state.checkout_customer_id = int(cust.iloc[0].id)
                    st.session_state.checkout_customer_name = cust.iloc[0].name
                    st.success(f"Customer: {cust.iloc[0].name}")
                    st.rerun()
                else:
                    st.warning("Customer not found. Continuing as guest.")
        else:
            st.info(f"Customer: {st.session_state.get('checkout_customer_name')}")
            if st.button("Clear Customer"):
                st.session_state.checkout_customer_id = None
                st.session_state.checkout_customer_name = None
                st.rerun()
        barcode_input = st.text_input("Barcode", key="cust_barcode", placeholder="Scan or type barcode")
    
    if "cart" not in st.session_state:
        st.session_state.cart = []
    
    if st.session_state.get("clear_barcode"):
        st.session_state.cust_barcode = ""
        st.session_state.clear_barcode = False
    barcode_input = st.text_input("Barcode", key="cust_barcode", placeholder="Scan or type barcode")
    if barcode_input and barcode_input != st.session_state.get("last_barcode"):
        st.session_state.last_barcode = barcode_input
        loc_id = st.session_state.get("location_id")
        loc_id = st.session_state.get("location_id")
        if not loc_id:
            st.error("No location selected.")
        else:
            prod = read_sql("""
                SELECT p.id, p.name, p.price, p.vendor_id, v.name as producer_name,
                       COALESCE(li.inventory, 0) as inventory
                FROM products p
                JOIN vendors v ON p.vendor_id = v.id
                JOIN location_vendors lv ON lv.vendor_id = v.id AND lv.location_id = ?
                LEFT JOIN location_inventory li ON li.product_id = p.id AND li.location_id = ?
                WHERE p.barcode = ?
            """, get_conn(), params=(loc_id, loc_id, barcode_input.strip()))
            
            if not prod.empty and prod.iloc[0].inventory > 0:
                p = prod.iloc[0]
                existing = next((i for i in st.session_state.cart if i["product_id"]==p.id), None)
                if existing:
                    if existing["qty"] < p.inventory:
                        existing["qty"] += 1
                else:
                    st.session_state.cart.append({
                        "product_id": int(p.id), "name": p.name, "price": float(p.price),
                        "qty": 1, "vendor_id": int(p.vendor_id), "producer_name": p.producer_name
                    })
                st.success(f"Added {p.name}")
                st.session_state.clear_barcode = True
                st.rerun()
            else:
                st.error("Not found or out of stock at this location")
    
    if st.session_state.cart:
        st.markdown("---")
        st.subheader("Your Order")
        cart_df = pd.DataFrame(st.session_state.cart)
        cart_df["line_total"] = cart_df["price"] * cart_df["qty"]
        
        # Group by producer for cleaner display
        for producer in cart_df["producer_name"].unique():
            st.markdown(f"**{producer}**")
            vdf = cart_df[cart_df.producer_name == producer]
            st.dataframe(vdf[["name","qty","price","line_total"]].rename(columns={
                "name": "Item", "qty": "Qty", "price": "Price", "line_total": "Total"
            }), use_container_width=True, hide_index=True)
        
        total = cart_df["line_total"].sum()
        st.metric("Total Due", f"${total:.2f}")
        
        st.markdown("---")
        payment_method = st.selectbox("Payment Method", ["Cash", "Card", "Other"])
        
        amount_tendered = 0.0
        change_due = 0.0
        if payment_method == "Cash":
            amount_tendered = st.number_input("Amount Tendered", min_value=0.0, value=float(total), step=0.25, format="%.2f")
            change_due = max(0.0, amount_tendered - total)
            if amount_tendered >= total:
                st.success(f"Change Due: **${change_due:.2f}**")
            else:
                st.warning(f"Still owed: **${total - amount_tendered:.2f}**")
        
        col1, col2 = st.columns(2)
        with col1:
            can_complete = (payment_method != "Cash") or (amount_tendered >= total)
            if payment_method == "Card":
                if st.button("Pay with Card", type="primary", use_container_width=True):
                    stripe_key = get_setting("stripe_secret_key")
                    if not stripe_key:
                        st.error("Stripe is not configured. Ask the System Manager to add the Stripe Secret Key in Settings.")
                    else:
                        try:
                            stripe.api_key = stripe_key
                            line_items = []
                            for item in st.session_state.cart:
                                line_items.append({
                                    "price_data": {
                                        "currency": "usd",
                                        "product_data": {"name": item["name"]},
                                        "unit_amount": int(item["price"] * 100),
                                    },
                                    "quantity": item["qty"],
                                })
                            session = stripe.checkout.Session.create(
                                line_items=line_items,
                                mode="payment",
                                success_url=st.context.url + "?payment=success",
                                cancel_url=st.context.url + "?payment=cancel",
                            )
                            st.session_state.pending_checkout = {
                                "session_id": session.id,
                                "cart": st.session_state.cart.copy(),
                                "total": total,
                                "location_id": st.session_state.get("location_id"),
                            }
                            st.markdown(f"[Click here to pay]({session.url})")
                            st.info("After payment, return to this page to complete the sale.")
                        except Exception as e:
                            st.error(f"Could not start payment: {e}")
            else:
                if st.button("Complete Purchase", type="primary", use_container_width=True, disabled=not can_complete):
                    conn = get_conn()
                    c = conn.cursor()
                    loc_id = st.session_state.get("location_id")
                    c.execute("INSERT INTO sales (location_id, total_amount, payment_method, customer_id) VALUES (?,?,?,?)", 
                              (loc_id, float(total), payment_method, st.session_state.get("checkout_customer_id")))
                    sale_id = c.lastrowid
                    for item in st.session_state.cart:
                        c.execute("""INSERT INTO sale_items (sale_id, product_id, vendor_id, quantity, unit_price, line_total)
                                     VALUES (?,?,?,?,?,?)""", (sale_id, item["product_id"], item["vendor_id"],
                                     item["qty"], float(item["price"]), float(item["price"])*item["qty"]))
                        c.execute("UPDATE location_inventory SET inventory = inventory - ? WHERE location_id=? AND product_id=?",
                                  (item["qty"], loc_id, item["product_id"]))
                        log_inventory_change(item["product_id"], -item["qty"], "Sale", f"Sale #{sale_id}")
                    conn.commit()
                    conn.close()
                    st.success(f"Thank you! Purchase #{sale_id} for ${total:.2f} completed ({payment_method}).")
                    if payment_method == "Cash" and change_due > 0:
                        st.info(f"Please give customer **${change_due:.2f}** in change.")
                    st.session_state.cart = []
                    st.balloons()
                    st.rerun()
        with col2:
            if st.button("Clear Cart", use_container_width=True):
                st.session_state.cart = []
                st.rerun()
    else:
        st.info("Your cart is empty. Scan a product to begin.")
    with tab_pickup:
        st.subheader("Pickup Predelivery Order")
        order_num = st.text_input("Enter Order Number", placeholder="PRE-XXXXXX", key="cust_loc_pickup")
        if order_num:
            order = read_sql("SELECT * FROM predelivery_orders WHERE order_number=?", get_conn(), params=(order_num.strip(),))
            if order.empty:
                st.error("Order not found.")
            else:
                o = order.iloc[0]
                st.write(f"Customer: {o.customer_name}")
                st.write(f"Status: {o.status}")
                items = read_sql("""SELECT p.name, pi.quantity FROM predelivery_items pi 
                                    JOIN products p ON pi.product_id=p.id WHERE pi.order_id=?""", 
                                 get_conn(), params=(int(o.id),))
                if not items.empty:
                    st.dataframe(items, use_container_width=True)
                if o.status == "Ready for Delivery":
                    if st.button("Mark as Picked Up", type="primary", key="cust_pick_btn"):
                        conn = get_conn()
                        conn.execute("UPDATE predelivery_orders SET status='Picked Up' WHERE id=?", (int(o.id),))
                        conn.commit()
                        conn.close()
                        st.success("Order marked as picked up.")
                        st.rerun()
                elif o.status == "Picked Up":
                    st.info("Already picked up.")
                else:
                    st.warning("Order is not ready for pickup.")

st.caption(f"Database: {DB_MODE} · Barcode labels, PDF reports, Excel exports, and Stripe Connect structure included.")

