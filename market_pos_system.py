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
    icon_b64 = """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"""
    st.markdown(f"""
    <div style="background:#1B4D3E; color:white; padding:12px 20px; display:flex; align-items:center; gap:16px; border-radius:0 0 8px 8px; margin-bottom:16px;">
        <img src="data:image/png;base64,{icon_b64}" style="width:48px; height:48px; border-radius:10px;" alt="FFM">
        <div>
            <div style="font-size:1.5rem; font-weight:700; margin:0;">Farm Fresh Montana</div>
            <div style="font-size:0.85rem; opacity:0.9; margin:0;">Local Farms. Real Food. Strong Communities.</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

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

