import vozvrat_module
import os
import io
import json
import sqlite3
import unicodedata
import base64
import traceback
import threading
import time
try:
    import psycopg2
except ImportError as e:
    print(f"psycopg2 not found ({e}), attempting auto-install psycopg2-binary...")
    try:
        import subprocess, sys
        subprocess.check_call([sys.executable, "-m", "pip", "install", "psycopg2-binary"])
        import psycopg2
        print("Successfully auto-installed and imported psycopg2!")
    except Exception as err:
        print("Auto-install of psycopg2-binary failed:", err)
        psycopg2 = None
from flask import Flask, request, jsonify, render_template, send_file, redirect, session, url_for, make_response
from werkzeug.security import generate_password_hash, check_password_hash
from functools import wraps
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.url_map.strict_slashes = False
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max upload size
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "DoreGenceAdminSecretKey1991")

ADMIN_USERNAME = os.environ.get("FLASK_ADMIN_USER", "DoreGence")
ADMIN_PASSWORD = os.environ.get("FLASK_ADMIN_PASS", "Aslanov1991")

@app.after_request
def add_cors_headers(response):
    response.headers["Access-Control-Allow-Origin"] = "*"
    response.headers["Access-Control-Expose-Headers"] = "Content-Disposition"
    response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"
    return response

def admin_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get('admin_logged_in'):
            if request.path in ["/admin", "/download_excel", "/download_discrepancies_excel", "/download_counted_excel"]:
                return redirect(url_for("login"))
            else:
                return jsonify({"status": "error", "message": "Giriş icazəsi yoxdur!"}), 401
        return f(*args, **kwargs)
    return decorated_function

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        if request.is_json:
            data = request.json or {}
            username = data.get("username", "").strip()
            password = data.get("password", "").strip()
        else:
            username = request.form.get("username", "").strip()
            password = request.form.get("password", "").strip()
            
        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session['admin_logged_in'] = True
            return jsonify({"status": "success", "message": "Giriş uğurludur."})
        else:
            return jsonify({"status": "error", "message": "İstifadəçi adı və ya şifrə yanlışdır!"}), 401
            
    if session.get('admin_logged_in'):
        return redirect(url_for("admin"))
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.pop('admin_logged_in', None)
    return redirect(url_for("login"))

DATABASE_URL = os.environ.get("DATABASE_URL")

# --- DATABASE SETUP ---

_db_pool = None
_db_lock = threading.Lock()
_sqlite_conn = None
_use_sqlite_fallback = False

def get_db_type():
    global _use_sqlite_fallback
    if _use_sqlite_fallback:
        return "sqlite"
    return "postgres" if DATABASE_URL else "sqlite"

def _setup_pg_pool():
    global _db_pool
    if psycopg2 is None:
        raise ImportError("DATABASE_URL konfiqurasiya edilib, lakin 'psycopg2' kitabxanası quraşdırılmayıb!")
    from psycopg2.pool import ThreadedConnectionPool
    _db_pool = ThreadedConnectionPool(minconn=2, maxconn=10, dsn=DATABASE_URL)

def _setup_sqlite():
    global _sqlite_conn
    _sqlite_conn = sqlite3.connect("inventory.db", check_same_thread=False)
    _sqlite_conn.row_factory = sqlite3.Row
    _sqlite_conn.execute("PRAGMA journal_mode=WAL")
    _sqlite_conn.execute("PRAGMA synchronous=NORMAL")
    _sqlite_conn.execute("PRAGMA cache_size=-8000")

def get_db_connection():
    global _db_pool, _sqlite_conn, _use_sqlite_fallback
    if DATABASE_URL and not _use_sqlite_fallback:
        try:
            if _db_pool is None:
                with _db_lock:
                    if _db_pool is None:
                        _setup_pg_pool()
            conn = _db_pool.getconn()
            # Check if connection is alive (Neon idle wake-up)
            if conn.closed != 0:
                try:
                    _db_pool.putconn(conn, close=True)
                except Exception:
                    pass
                conn = _db_pool.getconn()
            else:
                try:
                    with conn.cursor() as cur:
                        cur.execute("SELECT 1")
                except Exception:
                    try:
                        _db_pool.putconn(conn, close=True)
                    except Exception:
                        pass
                    conn = _db_pool.getconn()
            return conn
        except Exception as e:
            print("PostgreSQL connection error, retrying...", e)
            try:
                with _db_lock:
                    _db_pool = None
                    _setup_pg_pool()
                return _db_pool.getconn()
            except Exception as e2:
                print("PostgreSQL retry failed, falling back to SQLite:", e2)
                _use_sqlite_fallback = True
                init_db()
            
    if _sqlite_conn is None:
        with _db_lock:
            if _sqlite_conn is None:
                _setup_sqlite()
    return _sqlite_conn

def _return_connection(conn):
    if DATABASE_URL and _db_pool and not _use_sqlite_fallback:
        try:
            _db_pool.putconn(conn)
        except Exception:
            pass

def execute_query(query, params=None, commit=True, fetch=False):
    db_type = get_db_type()
    if db_type == "sqlite":
        query = query.replace("%s", "?")
    
    conn = get_db_connection()
    cursor = conn.cursor()
    try:
        if params:
            cursor.execute(query, params)
        else:
            cursor.execute(query)
            
        if fetch:
            rows = cursor.fetchall()
            if db_type == "sqlite":
                result = [dict(row) for row in rows]
            else:
                colnames = [desc[0] for desc in cursor.description]
                result = [dict(zip(colnames, row)) for row in rows]
            return result
        
        if commit:
            conn.commit()
            
        return cursor.lastrowid if db_type == "sqlite" else None
    finally:
        cursor.close()
        if db_type == "sqlite":
            pass  # SQLite connection persists
        else:
            _return_connection(conn)

def init_db():
    global _use_sqlite_fallback
    db_type = get_db_type()
    print(f"Database type: {db_type}")
    
    if db_type == "postgres":
        try:
            # Test connection to PostgreSQL
            conn = get_db_connection()
            cursor = conn.cursor()
            cursor.execute("SELECT 1")
            cursor.close()
            _return_connection(conn)
        except Exception as e:
            print("PostgreSQL initialization failed. Falling back to SQLite:", e)
            _use_sqlite_fallback = True
            db_type = "sqlite"
            print("Verilənlər bazası növü SQLite-a dəyişdirildi.")
            
    if db_type == "postgres":
        create_excel_table = """
        CREATE TABLE IF NOT EXISTS excel_template (
            id INT PRIMARY KEY,
            filename TEXT,
            file_bytes BYTEA
        )
        """
        create_products_table = """
        CREATE TABLE IF NOT EXISTS products (
            barcode VARCHAR(100) PRIMARY KEY,
            kod VARCHAR(100),
            brend VARCHAR(255),
            adi VARCHAR(255),
            qaliq NUMERIC,
            qiymet NUMERIC,
            yeni NUMERIC,
            operator VARCHAR(100),
            order_num INTEGER,
            row_idx INTEGER
        )
        """
        create_operators_table = """
        CREATE TABLE IF NOT EXISTS operators (
            username VARCHAR(100) PRIMARY KEY,
            pin VARCHAR(50)
        )
        """
        create_scan_logs_table = """
        CREATE TABLE IF NOT EXISTS scan_logs (
            id SERIAL PRIMARY KEY,
            barcode VARCHAR(100),
            operator VARCHAR(100),
            qty NUMERIC,
            mode VARCHAR(50),
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
        create_operator_counts_table = """
        CREATE TABLE IF NOT EXISTS operator_counts (
            barcode VARCHAR(100),
            operator VARCHAR(100),
            qty NUMERIC,
            PRIMARY KEY (barcode, operator)
        )
        """
    else:
        create_excel_table = """
        CREATE TABLE IF NOT EXISTS excel_template (
            id INTEGER PRIMARY KEY,
            filename TEXT,
            file_bytes BLOB
        )
        """
        create_products_table = """
        CREATE TABLE IF NOT EXISTS products (
            barcode TEXT PRIMARY KEY,
            kod TEXT,
            brend TEXT,
            adi TEXT,
            qaliq REAL,
            qiymet REAL,
            yeni REAL,
            operator TEXT,
            order_num INTEGER,
            row_idx INTEGER
        )
        """
        create_operators_table = """
        CREATE TABLE IF NOT EXISTS operators (
            username TEXT PRIMARY KEY,
            pin TEXT
        )
        """
        create_scan_logs_table = """
        CREATE TABLE IF NOT EXISTS scan_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            barcode TEXT,
            operator TEXT,
            qty REAL,
            mode TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
        create_operator_counts_table = """
        CREATE TABLE IF NOT EXISTS operator_counts (
            barcode TEXT,
            operator TEXT,
            qty REAL,
            PRIMARY KEY (barcode, operator)
        )
        """
        
    conn = get_db_connection()
    cursor = conn.cursor()
    try:
        cursor.execute(create_excel_table)
        cursor.execute(create_products_table)
        cursor.execute(create_operators_table)
        cursor.execute(create_scan_logs_table)
        cursor.execute(create_operator_counts_table)
        vozvrat_module.init_vozvrat_db(cursor.execute, is_postgres=(get_db_type() == 'postgres'))
        conn.commit()
    finally:
        cursor.close()
        if get_db_type() == "postgres":
            _return_connection(conn)
        
    # Migration: Add 'kod' column to products table if missing
    try:
        execute_query("ALTER TABLE products ADD COLUMN kod TEXT")
    except Exception:
        pass
    
    # Create performance indexes
    try:
        execute_query("CREATE INDEX IF NOT EXISTS idx_operator_counts_barcode ON operator_counts(barcode)")
    except Exception:
        pass
    try:
        execute_query("CREATE INDEX IF NOT EXISTS idx_operator_counts_barcode_operator ON operator_counts(barcode, operator)")
    except Exception:
        pass
    try:
        execute_query("CREATE INDEX IF NOT EXISTS idx_products_operator ON products(operator)")
    except Exception:
        pass
    try:
        execute_query("CREATE INDEX IF NOT EXISTS idx_scan_logs_barcode ON scan_logs(barcode)")
    except Exception:
        pass
        
    # Vozvrat mallar: Artikl sahəsini məhsulların 5 rəqəmli kodları ilə avtomatik sinxronlaşdırırıq
    try:
        if get_db_type() == "postgres":
            execute_query("""
                UPDATE vozvrat_mallar m
                SET artikl = p.kod
                FROM products p
                WHERE m.barkod = p.barcode
                  AND p.kod IS NOT NULL AND p.kod != ''
                  AND (m.artikl IS NULL OR m.artikl = '' OR m.artikl = 'KOD TAPILMADI' OR m.artikl LIKE '\\_%' OR m.artikl = 'SATISA_YARAR' OR LENGTH(m.artikl) NOT IN (4, 5, 6))
            """)
            execute_query("""
                UPDATE vozvrat_mallar
                SET artikl = 'KOD TAPILMADI'
                WHERE artikl IS NULL OR artikl = '' OR artikl LIKE '\\_%' OR artikl = 'SATISA_YARAR' OR LENGTH(artikl) NOT IN (4, 5, 6) OR artikl ~ '[^0-9]'
            """)
    except Exception:
        pass
        
    # Seed default operators if empty
    ops = execute_query("SELECT * FROM operators", fetch=True)
    if not ops:
        default_ops = [
            ("Orxan", "1234"),
            ("Elmir", "2222"),
            ("Perviz", "3333"),
            ("Namiq", "4444"),
            ("Vuqar", "5555")
        ]
        
        # Try to load from local file if exists
        if os.path.exists("operatorlar.txt"):
            try:
                loaded_ops = []
                with open("operatorlar.txt", "r", encoding="utf-8") as f:
                    for line in f:
                        line = line.strip()
                        if line and ":" in line:
                            parts = line.split(":", 1)
                            loaded_ops.append((parts[0].strip(), parts[1].strip()))
                if loaded_ops:
                    default_ops = loaded_ops
            except Exception as e:
                print("operatorlar.txt read error:", e)
                
        for username, pin in default_ops:
            try:
                if db_type == "postgres":
                    execute_query("INSERT INTO operators (username, pin) VALUES (%s, %s) ON CONFLICT (username) DO NOTHING", (username, pin))
                else:
                    execute_query("INSERT OR IGNORE INTO operators (username, pin) VALUES (%s, %s)", (username, pin))
            except Exception as e:
                print(f"Failed to insert operator {username}:", e)

# Run DB initialization on startup
init_db()

# --- UTILITIES ---

def normalize_header(text):
    if not text:
        return ""
    text = str(text).strip()
    replacements = {
        'İ': 'i', 'I': 'i', 'İ': 'i', 'ı': 'i',
        'Ə': 'e', 'ə': 'e',
        'Ö': 'o', 'ö': 'o',
        'Ü': 'u', 'ü': 'u',
        'Ğ': 'g', 'ğ': 'g',
        'Ç': 'c', 'ç': 'c',
        'Ş': 's', 'ş': 's'
    }
    for orig, rep in replacements.items():
        text = text.replace(orig, rep)
    text = text.lower()
    text = unicodedata.normalize('NFD', text)
    text = ''.join(c for c in text if unicodedata.category(c) != 'Mn')
    return " ".join(text.split())

def clean_operator_string(operator_str):
    if not operator_str:
        return ""
    parts = str(operator_str).split(",")
    clean_parts = []
    for part in parts:
        part = part.strip()
        if not part:
            continue
        if ":" in part:
            name = part.split(":")[0].strip()
            if name:
                clean_parts.append(name)
        else:
            clean_parts.append(part)
    return ", ".join(clean_parts)

active_operators = {}

# --- SIMPLE CACHE for /get_products ---
_products_cache = None
_products_cache_time = 0
CACHE_TTL = 5  # seconds

def invalidate_products_cache():
    global _products_cache, _products_cache_time
    _products_cache = None
    _products_cache_time = 0

@app.before_request
def update_operator_activity():
    if request.method == "GET":
        operator = request.args.get("operator")
    elif request.method == "POST" and request.path in ["/add_count", "/api/sync"]:
        if request.is_json:
            operator = (request.json or {}).get("operator")
        else:
            operator = request.args.get("operator")
    else:
        return
    if operator:
        operator = operator.strip()
        if operator:
            active_operators[operator] = time.time()

# --- PWA ROUTES ---
@app.route("/manifest.json")
def serve_manifest():
    manifest_data = {
        "name": "Doregroup Anbar Sayımı",
        "short_name": "Doregroup",
        "description": "Doregroup Mobil Anbar Sayımı və Qaytarma (Vozvrat) Sistemi",
        "start_url": "/",
        "scope": "/",
        "display": "standalone",
        "background_color": "#f8fafc",
        "theme_color": "#0f172a",
        "orientation": "portrait",
        "icons": [
            {
                "src": "/static/icon-192.png",
                "sizes": "192x192",
                "type": "image/png",
                "purpose": "any maskable"
            },
            {
                "src": "/static/icon-512.png",
                "sizes": "512x512",
                "type": "image/png",
                "purpose": "any maskable"
            }
        ]
    }
    return jsonify(manifest_data)

@app.route("/sw.js")
def serve_sw():
    sw_code = """
    const CACHE_NAME = 'doregroup-anbar-v24';
    const STATIC_ASSETS = [
        '/html5-qrcode.min.js',
        '/static/icon-192.png',
        '/static/icon-512.png'
    ];

    self.addEventListener('install', (e) => {
        e.waitUntil(
            caches.open(CACHE_NAME).then((cache) => cache.addAll(STATIC_ASSETS)).then(() => self.skipWaiting())
        );
    });

    self.addEventListener('activate', (e) => {
        e.waitUntil(
            caches.keys().then((keys) => Promise.all(
                keys.map((key) => (key !== CACHE_NAME ? caches.delete(key) : null))
            )).then(() => self.clients.claim())
        );
    });

    // Network-first: həmişə ən yeni versiyanı gətirir, yalnız oflayn olanda keşdən verir
    self.addEventListener('fetch', (e) => {
        if (e.request.method !== 'GET') return;
        const url = e.request.url;
        if (url.includes('/api/') || url.includes('/add_count') || url.includes('/get_products') || url.includes('/get_product_details') || url.includes('/download_')) {
            return;
        }
        e.respondWith(
            fetch(e.request).then((response) => {
                if (response && response.status === 200 && response.type === 'basic') {
                    const clone = response.clone();
                    caches.open(CACHE_NAME).then((cache) => cache.put(e.request, clone));
                }
                return response;
            }).catch(() => caches.match(e.request).then((cached) => cached || (e.request.mode === 'navigate' ? caches.match('/') : undefined)))
        );
    });
    """
    return app.response_class(sw_code.strip(), mimetype="application/javascript")

@app.route("/api/active_operators")
def get_active_operators_api():
    now = time.time()
    expired = [op for op, last_act in active_operators.items() if now - last_act > 60]
    for op in expired:
        active_operators.pop(op, None)
        
    ops_list = []
    for name, last_act in sorted(active_operators.items(), key=lambda x: x[0]):
        elapsed = int(now - last_act)
        if elapsed < 5:
            time_str = "İndi"
        elif elapsed < 60:
            time_str = f"{elapsed} saniyə əvvəl"
        else:
            time_str = f"{elapsed // 60} dəqiqə əvvəl"
        ops_list.append({
            "name": name,
            "last_activity": last_act,
            "time_str": time_str
        })
        
    return jsonify({"status": "success", "operators": ops_list})

# --- CONTROLLER / ROUTER ---

@app.route("/")
def index():
    return render_template("operator.html")

@app.route("/admin")
@admin_required
def admin():
    return render_template("admin.html")

@app.route("/html5-qrcode.min.js")
def serve_qrcode_js():
    if os.path.exists("html5-qrcode.min.js"):
        return send_file("html5-qrcode.min.js", mimetype="application/javascript")
    else:
        return redirect("https://unpkg.com/html5-qrcode/html5-qrcode.min.js")

def sync_operators_to_file():
    try:
        ops = execute_query("SELECT username, pin FROM operators ORDER BY username ASC", fetch=True)
        with open("operatorlar.txt", "w", encoding="utf-8") as f:
            for op in ops:
                f.write(f"{op['username']}:{op['pin']}\n")
    except Exception as e:
        print("Failed to sync operators to file:", e)

@app.route("/api/operators", methods=["GET", "POST"])
@admin_required
def manage_operators():
    if request.method == "POST":
        data = request.json or {}
        username = data.get("username", "").strip()
        pin = data.get("pin", "").strip()
        old_username = data.get("old_username", "").strip()
        if not username or not pin:
            return jsonify({"status": "error", "message": "Ad və PIN daxil edilməlidir!"}), 400
        try:
            if old_username and old_username != username:
                execute_query("UPDATE operators SET username = %s, pin = %s WHERE username = %s", (username, pin, old_username))
                execute_query("UPDATE products SET operator = %s WHERE operator = %s", (username, old_username))
            else:
                db_type = get_db_type()
                if db_type == "postgres":
                    execute_query("INSERT INTO operators (username, pin) VALUES (%s, %s) ON CONFLICT (username) DO UPDATE SET pin = EXCLUDED.pin", (username, pin))
                else:
                    execute_query("INSERT OR REPLACE INTO operators (username, pin) VALUES (%s, %s)", (username, pin))
            
            sync_operators_to_file()
            return jsonify({"status": "success", "message": "Operator məlumatları yadda saxlanıldı."})
        except Exception as e:
            return jsonify({"status": "error", "message": str(e)}), 500
    else:
        try:
            ops = execute_query("SELECT username, pin FROM operators ORDER BY username ASC", fetch=True)
            return jsonify({"status": "success", "operators": ops})
        except Exception as e:
            return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/operators/<username>", methods=["DELETE"])
@admin_required
def delete_operator(username):
    username = username.strip()
    if not username:
        return jsonify({"status": "error", "message": "İstifadəçi adı boşdur!"}), 400
    try:
        execute_query("DELETE FROM operators WHERE username = %s", (username,))
        sync_operators_to_file()
        return jsonify({"status": "success", "message": "Operator silindi."})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

# --- API ENDPOINTS ---

@app.route("/get_allowed_operators", methods=["GET"])
def get_allowed_operators():
    try:
        ops = execute_query("SELECT username FROM operators ORDER BY username ASC", fetch=True)
        names = [o['username'] for o in ops] if ops else ["Orxan", "Elmir", "Perviz", "Namiq", "Vuqar"]
        return jsonify({"status": "success", "operators": names})
    except Exception as e:
        return jsonify({"status": "success", "operators": ["Orxan", "Elmir", "Perviz", "Namiq", "Vuqar"]})

def verify_pin(stored_pin, provided_pin):
    if not stored_pin or not provided_pin:
        return False
    if stored_pin == provided_pin:
        return True
    try:
        return check_password_hash(stored_pin, provided_pin)
    except Exception:
        return False

@app.route("/login_operator", methods=["GET"])
def login_operator():
    name = request.args.get("name", "").strip()
    pin = request.args.get("pin", "").strip()
    
    if not name or not pin:
        return jsonify({"status": "error", "message": "Ad və PIN daxil edilməlidir!"}), 400
        
    try:
        res = execute_query("SELECT pin FROM operators WHERE username = %s", (name,), fetch=True)
        if res and verify_pin(res[0]['pin'], pin):
            return jsonify({"status": "success"})
        return jsonify({"status": "error", "message": "Yanlış PIN kod!"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/get_product_details", methods=["GET"])
def get_product_details():
    barcode = request.args.get("barcode", "").strip()
    operator = request.args.get("operator", "").strip()
    if not barcode:
        return jsonify({"status": "error", "message": "Barkod boş ola bilməz!"}), 400
        
    try:
        res = execute_query("SELECT * FROM products WHERE barcode = %s", (barcode,), fetch=True)
        if res:
            p = res[0]
            
            own_count = None
            if operator:
                own_res = execute_query("SELECT qty FROM operator_counts WHERE barcode = %s AND operator = %s", (barcode, operator), fetch=True)
                if own_res:
                    own_count = float(own_res[0]['qty'])
            
            breakdown_res = execute_query("SELECT operator FROM operator_counts WHERE barcode = %s AND qty > 0 ORDER BY operator ASC", (barcode,), fetch=True)
            breakdown_str = ", ".join([r['operator'] for r in breakdown_res]) if breakdown_res else ""
            
            if not breakdown_str and p['yeni'] is not None:
                op_val = p['operator'] or 'Naməlum'
                clean_parts = []
                for part in op_val.split(","):
                    clean_parts.append(part.split(":")[0].strip())
                breakdown_str = ", ".join(clean_parts)
                
            return jsonify({
                "status": "success",
                "product": {
                    "barcode": p["barcode"],
                    "kod": p.get("kod", ""),
                    "brend": p["brend"],
                    "adi": p["adi"],
                    "qaliq": float(p["qaliq"]) if p["qaliq"] is not None else 0.0,
                    "qiymet": float(p["qiymet"]) if p["qiymet"] is not None else 0.0,
                    "yeni": float(p["yeni"]) if p["yeni"] is not None else None,
                    "operator": breakdown_str if breakdown_str else (p["operator"] or ""),
                    "own_qty": own_count
                }
            })
        else:
            return jsonify({"status": "error", "message": "Məhsul tapılmadı"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/scan_logs/<barcode>", methods=["GET"])
def get_scan_logs(barcode):
    barcode = barcode.strip()
    try:
        logs = execute_query("SELECT operator, qty, mode, created_at FROM scan_logs WHERE barcode = %s ORDER BY id DESC", (barcode,), fetch=True)
        formatted_logs = []
        for log in logs:
            dt_val = log.get("created_at")
            if isinstance(dt_val, str):
                dt_str = dt_val.split(".")[0]
            elif dt_val:
                dt_str = dt_val.strftime("%Y-%m-%d %H:%M:%S")
            else:
                dt_str = "-"
            formatted_logs.append({
                "operator": log["operator"],
                "qty": float(log["qty"]) if log["qty"] is not None else 0.0,
                "mode": log["mode"],
                "created_at": dt_str
            })
        return jsonify({"status": "success", "logs": formatted_logs})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/operator_counts/<barcode>", methods=["GET"])
def get_operator_counts(barcode):
    barcode = barcode.strip()
    try:
        rows = execute_query(
            "SELECT operator, qty FROM operator_counts WHERE barcode = %s AND qty > 0 ORDER BY operator ASC",
            (barcode,), fetch=True
        )
        counts = [{"operator": r["operator"], "qty": float(r["qty"])} for r in rows]
        return jsonify({"status": "success", "counts": counts})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/get_products", methods=["GET"])
def get_products():
    global _products_cache, _products_cache_time
    now = time.time()
    if _products_cache is not None and (now - _products_cache_time) < CACHE_TTL:
        return jsonify(_products_cache)
    
    try:
        prods = execute_query("SELECT * FROM products ORDER BY row_idx ASC, barcode ASC", fetch=True)
        
        total_items = len(prods)
        total_counted = sum(1 for p in prods if p['yeni'] is not None)
        
        surplus_qty = 0.0
        shortage_qty = 0.0
        total_diff_val = 0.0
        
        products_dict = {}
        for p in prods:
            yeni = float(p['yeni']) if p['yeni'] is not None else None
            qaliq = float(p['qaliq']) if p['qaliq'] is not None else 0.0
            qiymet = float(p['qiymet']) if p['qiymet'] is not None else 0.0
            
            p_formatted = {
                'row': p['row_idx'],
                'kod': p.get('kod', ''),
                'brend': p['brend'],
                'adi': p['adi'],
                'qaliq': qaliq,
                'qiymet': qiymet,
                'yeni': yeni,
                'order': p['order_num'] or 0,
                'operator': p['operator'] or ""
            }
            products_dict[p['barcode']] = p_formatted
            
            if yeni is not None:
                diff = yeni - qaliq
                if diff > 0:
                    surplus_qty += diff
                else:
                    shortage_qty += abs(diff)
                total_diff_val += diff * qiymet
                
        _products_cache = {
            "products": products_dict,
            "stats": {
                "total_items": total_items,
                "total_counted": total_counted,
                "surplus_qty": surplus_qty,
                "shortage_qty": shortage_qty,
                "total_diff_val": total_diff_val
            }
        }
        _products_cache_time = now
        return jsonify(_products_cache)
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/add_count", methods=["GET", "POST"])
def add_count():
    # Supports both GET (for compatibility with mobile client code) and POST
    if request.method == "POST":
        data = request.json or {}
        barcode = data.get("barcode", "").strip()
        qty_str = str(data.get("qty", "0")).strip()
        mode = data.get("mode", "add")
        operator = data.get("operator", "").strip()
        name = data.get("name", "").strip()
        price_str = str(data.get("price", "0")).strip()
        stock_str = str(data.get("stock", "0")).strip()
    else:
        barcode = request.args.get("barcode", "").strip()
        qty_str = request.args.get("qty", "0").strip()
        mode = request.args.get("mode", "add")
        operator = request.args.get("operator", "").strip()
        name = request.args.get("name", "").strip()
        price_str = request.args.get("price", "0").strip()
        stock_str = request.args.get("stock", "0").strip()
        
    if not barcode:
        return jsonify({"status": "error", "message": "Barkod daxil edin!"}), 400
        
    try:
        # Check if product exists
        res = execute_query("SELECT * FROM products WHERE barcode = %s", (barcode,), fetch=True)
        
        if res:
            p = res[0]
            if mode in ["reset", "delete"]:
                execute_query(
                    "UPDATE products SET yeni = NULL, operator = '', order_num = 0 WHERE barcode = %s",
                    (barcode,)
                )
                execute_query("DELETE FROM operator_counts WHERE barcode = %s", (barcode,))
                op_log = operator if operator else "Admin"
                execute_query(
                    "INSERT INTO scan_logs (barcode, operator, qty, mode) VALUES (%s, %s, 0, %s)",
                    (barcode, op_log, mode)
                )
                p['yeni'] = None
                p['operator'] = ""
                invalidate_products_cache()
            else:
                try:
                    qty = float(qty_str)
                except ValueError:
                    return jsonify({"status": "error", "message": "Yanlış say miqdarı!"}), 400
                    
                op_name = operator if operator else "Admin"
                current_own = 0.0
                own_res = execute_query("SELECT qty FROM operator_counts WHERE barcode = %s AND operator = %s", (barcode, op_name), fetch=True)
                if own_res:
                    current_own = float(own_res[0]['qty'])
                    
                if mode == "add":
                    new_own = current_own + qty
                else:  # 'set' mode
                    new_own = qty
                    
                db_type = get_db_type()
                if db_type == "postgres":
                    execute_query(
                        "INSERT INTO operator_counts (barcode, operator, qty) VALUES (%s, %s, %s) ON CONFLICT (barcode, operator) DO UPDATE SET qty = EXCLUDED.qty",
                        (barcode, op_name, new_own)
                    )
                else:
                    execute_query(
                        "INSERT OR REPLACE INTO operator_counts (barcode, operator, qty) VALUES (%s, %s, %s)",
                        (barcode, op_name, new_own)
                    )
                
                # Calculate total summed count
                sum_res = execute_query("SELECT SUM(qty) as total FROM operator_counts WHERE barcode = %s", (barcode,), fetch=True)
                new_yeni = float(sum_res[0]['total']) if sum_res and sum_res[0]['total'] is not None else new_own
                
                # Generate breakdown list of operators who counted this product
                ops_res = execute_query("SELECT operator, qty FROM operator_counts WHERE barcode = %s AND qty > 0 ORDER BY operator ASC", (barcode,), fetch=True)
                operators_list = ", ".join([f"{row['operator']}:{float(row['qty']):.2f}" for row in ops_res]) if ops_res else op_name
                
                execute_query(
                    "UPDATE products SET yeni = %s, operator = %s, order_num = (SELECT COALESCE(MAX(order_num), 0) + 1 FROM products) WHERE barcode = %s",
                    (new_yeni, operators_list, barcode)
                )
                op_log = operator if operator else "Admin"
                execute_query(
                    "INSERT INTO scan_logs (barcode, operator, qty, mode) VALUES (%s, %s, %s, %s)",
                    (barcode, op_log, qty, mode)
                )
                p['yeni'] = new_yeni
                p['operator'] = operators_list
                
            invalidate_products_cache()
            return jsonify({"status": "success", "product": {
                "barcode": p["barcode"],
                "brend": p["brend"],
                "adi": p["adi"],
                "qaliq": float(p["qaliq"]) if p["qaliq"] is not None else 0.0,
                "qiymet": float(p["qiymet"]) if p["qiymet"] is not None else 0.0,
                "yeni": float(p["yeni"]) if p["yeni"] is not None else None,
                "operator": p["operator"]
            }})
        else:
            # Manual addition of a new product
            if mode in ["reset", "delete"]:
                return jsonify({"status": "success", "message": "Məhsul tapılmadı, sıfırlamağa ehtiyac yoxdur"})
                
            if not name:
                return jsonify({"status": "error", "message": "Məhsul tapılmadı və brend adı yazılmadı!"}), 404
                
            try:
                price = float(price_str)
                stock = float(stock_str)
                qty = float(qty_str)
            except ValueError:
                return jsonify({"status": "error", "message": "Parametrlər düzgün ədəd formatında deyil!"}), 400
                
            op_name = operator if operator else "Admin"
            db_type = get_db_type()
            if db_type == "postgres":
                execute_query(
                    "INSERT INTO operator_counts (barcode, operator, qty) VALUES (%s, %s, %s) ON CONFLICT (barcode, operator) DO UPDATE SET qty = EXCLUDED.qty",
                    (barcode, op_name, qty)
                )
            else:
                execute_query(
                    "INSERT OR REPLACE INTO operator_counts (barcode, operator, qty) VALUES (%s, %s, %s)",
                    (barcode, op_name, qty)
                )
                
            # Insert into database with row_idx = NULL (manually added, will be appended to Excel)
            kod_param = request.args.get("kod", "").strip() or None
            operators_list = op_name if qty > 0 else ""
            execute_query(
                "INSERT INTO products (barcode, kod, brend, adi, qaliq, qiymet, yeni, operator, order_num, row_idx) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, (SELECT COALESCE(MAX(order_num), 0) + 1 FROM products), NULL)",
                (barcode, kod_param, name, "", stock, price, qty if qty > 0 else None, operators_list)
            )
            op_log = operator if operator else "Admin"
            execute_query(
                "INSERT INTO scan_logs (barcode, operator, qty, mode) VALUES (%s, %s, %s, %s)",
                (barcode, op_log, qty, "add")
            )
            
            invalidate_products_cache()
            return jsonify({"status": "success", "product": {
                "barcode": barcode,
                "brend": name,
                "adi": "",
                "qaliq": stock,
                "qiymet": price,
                "yeni": qty if qty > 0 else None,
                "operator": operators_list
            }})
            
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/sync", methods=["POST"])
def sync_offline_queue():
    data = request.json or {}
    queue = data.get("queue", [])
    operator = data.get("operator", "").strip()
    
    if not queue:
        return jsonify({"status": "success", "message": "Sinxronizasiya ediləcək məlumat yoxdur"})
        
    success_count = 0
    errors = []
    
    try:
        success_count = 0
        errors = []
        
        op_name = operator if operator else "Admin"
        
        for item in queue:
            barcode = item.get("barcode", "").strip()
            qty = float(item.get("qty", 0.0))
            mode = item.get("mode", "set")
            
            if not barcode:
                continue
                
            res = execute_query("SELECT * FROM products WHERE barcode = %s", (barcode,), fetch=True)
            if res:
                p = res[0]
                
                # Fetch own count
                current_own = 0.0
                own_res = execute_query("SELECT qty FROM operator_counts WHERE barcode = %s AND operator = %s", (barcode, op_name), fetch=True)
                if own_res:
                    current_own = float(own_res[0]['qty'])
                    
                if mode == "add":
                    new_own = current_own + qty
                else:
                    new_own = qty
                    
                db_type = get_db_type()
                if db_type == "postgres":
                    execute_query(
                        "INSERT INTO operator_counts (barcode, operator, qty) VALUES (%s, %s, %s) ON CONFLICT (barcode, operator) DO UPDATE SET qty = EXCLUDED.qty",
                        (barcode, op_name, new_own)
                    )
                else:
                    execute_query(
                        "INSERT OR REPLACE INTO operator_counts (barcode, operator, qty) VALUES (%s, %s, %s)",
                        (barcode, op_name, new_own)
                    )
                
                # Total sum
                sum_res = execute_query("SELECT SUM(qty) as total FROM operator_counts WHERE barcode = %s", (barcode,), fetch=True)
                new_yeni = float(sum_res[0]['total']) if sum_res and sum_res[0]['total'] is not None else new_own
                
                # Operators list (breakdown format)
                ops_res = execute_query("SELECT operator, qty FROM operator_counts WHERE barcode = %s AND qty > 0 ORDER BY operator ASC", (barcode,), fetch=True)
                operators_list = ", ".join([f"{row['operator']}:{float(row['qty']):.2f}" for row in ops_res]) if ops_res else op_name
                
                execute_query(
                    "UPDATE products SET yeni = %s, operator = %s, order_num = (SELECT COALESCE(MAX(order_num), 0) + 1 FROM products) WHERE barcode = %s",
                    (new_yeni, operators_list, barcode)
                )
                
                # Log scan
                execute_query(
                    "INSERT INTO scan_logs (barcode, operator, qty, mode) VALUES (%s, %s, %s, %s)",
                    (barcode, op_name, qty, mode)
                )
                success_count += 1
            else:
                errors.append(f"Məhsul tapılmadı: {barcode}")
                
        invalidate_products_cache()
        return jsonify({"status": "success", "synced": success_count, "errors": errors})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

def find_col_index(header_dict, synonyms, exclude_indices=None):
    if exclude_indices is None:
        exclude_indices = set()
    # 1. Exact Match first
    for syn in synonyms:
        norm_syn = normalize_header(syn)
        for h_key, col_idx in header_dict.items():
            if col_idx in exclude_indices:
                continue
            if norm_syn == h_key:
                return col_idx
    # 2. Substring Match with collision protection
    for syn in synonyms:
        norm_syn = normalize_header(syn)
        for h_key, col_idx in header_dict.items():
            if col_idx in exclude_indices:
                continue
            # Never let 'kod' match 'barkod' or vice versa
            if any(k in norm_syn for k in ['kod', 'артикул', 'artikul', 'item_code']) and 'barkod' in h_key:
                continue
            if 'barkod' in norm_syn and any(k == h_key for k in ['kod', 'kodu', 'код', 'artikul']):
                continue
            if norm_syn in h_key or h_key in norm_syn:
                return col_idx
    return None

barkod_synonyms = [
    'barkod', 'barkkod', 'barcode', 'strixkod', 'strix-kod', 'strix_kod',
    'ean', 'shtrihkod', 'штрихкод', 'штрих-код', 'bar_code',
    'sh_kod', 'bar_kod', 'barkod_no', 'barkkod_no',
    'sto_kategori_kodu', 'sto_barkod', 'stok_barkod', 'barkodu'
]

kod_synonyms = [
    'kod', 'kodu', 'product_code', 'mal_kodu', 'mehsul_kodu',
    'kod_mehsul', 'kod_mal', 'код', 'артикул', 'artikul', 'item_code', 'item_id',
    'sto_kod', 'sto_kodu', 'stok_kodu'
]

brend_synonyms = [
    'brend', 'brand', 'marka', 'istehsalci', 'производитель',
    'фирма', 'firma', 'vendor', 'manufacturer', 'malin_markasi',
    'taminatci', 'supplier',
    'sto_uretici_kodu', 'sto_marka', 'sto_marka_kodu', 'uretici'
]

adi_synonyms = [
    'mehsulun adi', 'mehsulun_adi', 'malin adi', 'malin_adi',
    'adi', 'name', 'mehsul', 'description', 'nomenklatura',
    'наименование', 'название', 'товар', 'urun_adi', 'tam_adi',
    'mehsul_adi', 'item_name', 'aciglama',
    'sto_isim', 'sto_adi', 'stok_adi'
]

qaliq_synonyms = [
    'anbar qaligi', 'anbar_qaligi', 'anbar qaliq', 'anbar', 'shemkir anbar',
    'qaliq', 'stock', 'sistem qaligi',
    'sistem_qaligi', 'miqdar', 'sayi', 'say', 'qaliq_miqdari', 'остаток',
    'количество', 'stok_miktari', 'stok', 'sto_stok', 'balance', 'qty',
    'quantity', 'son_qaliq', 'tek_qaliq', 'mevcut'
]

qiymet_synonyms = [
    'mehsulun qiymeti', 'mehsulun_qiymeti', 'qiymet', 'qiymeti',
    'price', 'satis_qiymeti', 'satis qiymeti', 'satis_qiymet', 'satis qiymet',
    'satiş qiyməti', 'satiş qiymət', 'maya_qiymeti', 'maya qiymeti', 'цена',
    'стоимость', 'fiyat', 'sto_fiyat', 'cost', 'unit_price', 'qiymat', 'mebleg',
    'perakende', 'pərakəndə', 'retail', 'qiymet azn', 'qiymeti azn',
    'qiymet (azn)', 'qiymeti (azn)'
]

@app.route("/upload_excel", methods=["POST"])
@admin_required
def upload_excel():
    if 'file' not in request.files:
        return jsonify({"status": "error", "message": "Fayl seçilməyib!"}), 400
        
    file = request.files['file']
    if file.filename == '':
        return jsonify({"status": "error", "message": "Boş fayl adı!"}), 400
        
    if not file.filename.endswith('.xlsx'):
        return jsonify({"status": "error", "message": "Yalnız .xlsx (Excel) faylları qəbul olunur!"}), 400
        
    try:
        file_bytes = file.read()
        
        # Verify it loads correctly before saving
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)
        sheet = wb.active
        
        # Map headers with Smart Alias Matcher
        headers = {}
        for col in range(1, sheet.max_column + 1):
            val = sheet.cell(row=1, column=col).value
            if val:
                headers[normalize_header(val)] = col

        barkod_col = find_col_index(headers, barkod_synonyms)
        kod_col = find_col_index(headers, kod_synonyms, exclude_indices={barkod_col} if barkod_col else set())

        # If barkod_col is missing but kod_col exists, use kod_col as fallback barcode
        if not barkod_col and kod_col:
            barkod_col = kod_col
            kod_col = None

        brend_col = find_col_index(headers, brend_synonyms)
        adi_col = find_col_index(headers, adi_synonyms, exclude_indices={brend_col} if brend_col else set())

        if not brend_col:
            brend_col = adi_col
            if brend_col == adi_col:
                adi_col = None

        anbar_qaligi_col = find_col_index(headers, qaliq_synonyms)
        qiymet_col = find_col_index(headers, qiymet_synonyms)

        missing_cols = []
        if not brend_col: missing_cols.append("Brend (və ya Adı/Məhsulun Adı)")
        if not anbar_qaligi_col: missing_cols.append("Anbar Qalıq (və ya Qalıq/Miqdar/Остаток)")
        if not barkod_col: missing_cols.append("Barkod (və ya Штрихкод/Code)")

        if missing_cols:
            return jsonify({
                "status": "error",
                "message": f"Excel faylında aşağıdakı vacib sütunlar tapılmadı: {', '.join(missing_cols)}"
            }), 400
            
        # Clear all old products, counts, and logs so nothing is ever stacked
        execute_query("DELETE FROM operator_counts")
        execute_query("DELETE FROM scan_logs")
        execute_query("DELETE FROM products")
        
        # Store template in database
        db_type = get_db_type()
        if db_type == "postgres":
            param_bytes = psycopg2.Binary(file_bytes)
            execute_query(
                "INSERT INTO excel_template (id, filename, file_bytes) VALUES (1, %s, %s) ON CONFLICT (id) DO UPDATE SET filename = EXCLUDED.filename, file_bytes = EXCLUDED.file_bytes",
                (file.filename, param_bytes)
            )
        else:
            param_bytes = sqlite3.Binary(file_bytes)
            execute_query(
                "INSERT OR REPLACE INTO excel_template (id, filename, file_bytes) VALUES (1, %s, %s)",
                (file.filename, param_bytes)
            )
            
        def parse_num(val):
            if val is None:
                return 0.0
            if isinstance(val, (int, float)):
                return float(val)
            s = str(val).strip().replace(" ", "").replace("\xa0", "").replace(",", ".")
            try:
                return float(s)
            except ValueError:
                return 0.0

        # Load products from Excel
        products_to_insert = []
        seen_barcodes = set()
        
        for row_idx in range(2, sheet.max_row + 1):
            barcode_val = sheet.cell(row=row_idx, column=barkod_col).value
            barcode_str = ""
            if barcode_val is not None:
                if isinstance(barcode_val, float):
                    barcode_str = str(int(barcode_val)).strip()
                else:
                    barcode_str = str(barcode_val).strip()
                    
            kod_val = ""
            if kod_col:
                k_val = sheet.cell(row=row_idx, column=kod_col).value
                if k_val is not None:
                    if isinstance(k_val, float):
                        kod_val = str(int(k_val)).strip()
                    else:
                        kod_val = str(k_val).strip()

            # If barcode is empty, fallback to product code so barcode-less products can be counted!
            if not barcode_str:
                if kod_val:
                    barcode_str = kod_val
                else:
                    continue

            if barcode_str in seen_barcodes:
                continue
                
            seen_barcodes.add(barcode_str)

            brend_val = str(sheet.cell(row=row_idx, column=brend_col).value or "Naməlum Brend").strip()
            adi_val = ""
            if adi_col:
                adi_val = str(sheet.cell(row=row_idx, column=adi_col).value or "").strip()
            elif brend_val and " - " in brend_val:
                parts = brend_val.split(" - ", 1)
                brend_val = parts[0].strip()
                adi_val = parts[1].strip()
                
            qaliq_val = sheet.cell(row=row_idx, column=anbar_qaligi_col).value
            qaliq = parse_num(qaliq_val)
                
            qiymet_val = sheet.cell(row=row_idx, column=qiymet_col).value if qiymet_col else 0.0
            qiymet = parse_num(qiymet_val)
                
            yeni_col = headers.get('yeni sayim') or headers.get('real say')
            yeni = None
            if yeni_col:
                yeni_val = sheet.cell(row=row_idx, column=yeni_col).value
                if yeni_val is not None and not str(yeni_val).startswith('='):
                    try:
                        yeni = float(yeni_val)
                    except ValueError:
                        yeni = None
                        
            operator_col = headers.get('operator') or headers.get('sayimci') or headers.get('user')
            operator = ""
            if operator_col:
                operator_val = str(sheet.cell(row=row_idx, column=operator_col).value or "").strip()
                clean_parts = []
                for part in operator_val.split(","):
                    clean_parts.append(part.split(":")[0].strip())
                operator = ", ".join(clean_parts)
                
            products_to_insert.append((
                barcode_str, kod_val, brend_val, adi_val, qaliq, qiymet, yeni, operator, 0, row_idx
            ))

        # Bulk insert
        conn = get_db_connection()
        cursor = conn.cursor()
        try:
            insert_query = "INSERT INTO products (barcode, kod, brend, adi, qaliq, qiymet, yeni, operator, order_num, row_idx) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)"
            if db_type == "sqlite":
                insert_query = insert_query.replace("%s", "?")
                
            cursor.executemany(insert_query, products_to_insert)
            conn.commit()
        finally:
            cursor.close()
            if db_type == "postgres":
                _return_connection(conn)
            
        invalidate_products_cache()
        return jsonify({"status": "success", "message": f"Yeni Excel uğurla yükləndi: {len(products_to_insert)} məhsul daxil edildi. Bütün köhnə məlumatlar tamamilə sıfırlandı."})
    except Exception as e:
        return jsonify({"status": "error", "message": f"Yükləmə xətası: {str(e)}"}), 500
        return jsonify({"status": "error", "message": f"Fayl oxunarkən xəta baş verdi: {str(e)}"}), 500


def is_summary_row(barkod_val, kod_val, brend_val, adi_val):
    combined = (str(barkod_val) + " " + str(kod_val) + " " + str(brend_val) + " " + str(adi_val)).lower()
    keywords = ['yekun', 'cemi', 'cem', 'total', 'итого', 'всего', 'summary', 'subtotal', 'cəmi', 'cəm']
    for kw in keywords:
        if kw in combined:
            return True
    return False


def merge_excel_files_data(files_list):
    """
    files_list: list of tuples (filename, file_bytes)
    Returns openpyxl.Workbook matching Picture 3 structure
    """
    merged_products = {}
    
    barkod_synonyms = ['barkod', 'barkkod', 'barcode', 'strixkod', 'strix-kod', 'strix_kod', 'ean', 'shtrihkod', 'штрихкод', 'bar_code', 'sh_kod', 'bar_kod', 'barkod_no', 'barkkod_no']
    kod_synonyms = ['kod', 'kodu', 'product_code', 'mal_kodu', 'mehsul_kodu', 'kod_mehsul', 'kod_mal', 'код', 'артикул', 'artikul', 'item_code', 'item_id']
    brend_synonyms = ['brend', 'brand', 'marka', 'istehsalci', 'производитель', 'фирма', 'firma', 'vendor', 'manufacturer', 'malin_markasi', 'taminatci', 'supplier']
    adi_synonyms = ['mehsulun adi', 'mehsulun_adi', 'malin adi', 'malin_adi', 'adi', 'name', 'mehsul', 'description', 'nomenklatura', 'наименование', 'название', 'товар', 'urun_adi', 'tam_adi', 'mehsul_adi', 'item_name', 'aciglama']
    qaliq_synonyms = ['sistem qaligi', 'sistem_qaligi', 'anbar qaligi', 'anbar_qaligi', 'qaliq', 'stock', 'qaliq_miqdari', 'остаток', 'stok_miktari', 'stok', 'balance', 'qty', 'quantity', 'son_qaliq', 'tek_qaliq', 'mevcut']
    sayim_synonyms = ['yeni sayim', 'yeni_sayim', 'sayim', 'sayilan', 'sayim miqdari', 'sayim_miqdari', 'sayilan_miqdar', 'sayim_miqdar', 'faktiki sayim', 'faktiki_sayim', 'miqdar', 'sayi', 'say', 'количество', 'fakt', 'yeni_sayim_miqdari', 'real say']
    qiymet_synonyms = ['qiymet', 'qiymeti', 'mehsulun qiymeti', 'mehsulun_qiymeti', 'price', 'satis_qiymeti', 'satis qiymeti', 'satis_qiymet', 'satis qiymet', 'satiş qiyməti', 'maya_qiymeti', 'maya qiymeti', 'цена', 'стоимость', 'fiyat', 'cost', 'unit_price', 'qiymat', 'mebleg', 'perakende']
    operator_synonyms = ['operator', 'sayimci', 'user', 'istifadəçi', 'operatorlar', 'sayımçı']

    for filename, file_bytes in files_list:
        try:
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
            sheet = wb.active
        except Exception:
            continue
            
        headers = {}
        for col in range(1, sheet.max_column + 1):
            val = sheet.cell(row=1, column=col).value
            if val is not None:
                headers[normalize_header(val)] = col

        def get_col_idx(synonyms):
            for syn in synonyms:
                norm_syn = normalize_header(syn)
                for h_key, col_idx in headers.items():
                    if norm_syn == h_key or norm_syn in h_key or h_key in norm_syn:
                        return col_idx
            return None

        barkod_col = get_col_idx(barkod_synonyms)
        kod_col = get_col_idx(kod_synonyms)
        brend_col = get_col_idx(brend_synonyms)
        adi_col = get_col_idx(adi_synonyms)
        qaliq_col = get_col_idx(qaliq_synonyms)
        sayim_col = get_col_idx(sayim_synonyms)
        qiymet_col = get_col_idx(qiymet_synonyms)
        operator_col = get_col_idx(operator_synonyms)

        if not sayim_col:
            sayim_col = qaliq_col

        for row in range(2, sheet.max_row + 1):
            barkod_val = str(sheet.cell(row=row, column=barkod_col).value or "").strip() if barkod_col else ""
            if barkod_val.endswith(".0"): barkod_val = barkod_val[:-2]

            kod_val = str(sheet.cell(row=row, column=kod_col).value or "").strip() if kod_col else ""
            if kod_val.endswith(".0"): kod_val = kod_val[:-2]

            brend_val = str(sheet.cell(row=row, column=brend_col).value or "").strip() if brend_col else ""
            adi_val = str(sheet.cell(row=row, column=adi_col).value or "").strip() if adi_col else ""
            operator_val = str(sheet.cell(row=row, column=operator_col).value or "").strip() if operator_col else ""

            if is_summary_row(barkod_val, kod_val, brend_val, adi_val):
                continue

            raw_count = sheet.cell(row=row, column=sayim_col).value if sayim_col else 0
            try:
                count_num = float(raw_count) if raw_count is not None else 0.0
            except (ValueError, TypeError):
                count_num = 0.0

            raw_qaliq = sheet.cell(row=row, column=qaliq_col).value if qaliq_col else 0
            try:
                qaliq_num = float(raw_qaliq) if raw_qaliq is not None else 0.0
            except (ValueError, TypeError):
                qaliq_num = 0.0

            raw_qiymet = sheet.cell(row=row, column=qiymet_col).value if qiymet_col else 0
            try:
                qiymet_num = float(raw_qiymet) if raw_qiymet is not None else 0.0
            except (ValueError, TypeError):
                qiymet_num = 0.0

            product_key = barkod_val or kod_val or normalize_header(adi_val)
            if not product_key:
                continue

            clean_filename = os.path.basename(filename)

            if product_key not in merged_products:
                merged_products[product_key] = {
                    'barkod': barkod_val,
                    'kod': kod_val,
                    'brend': brend_val,
                    'adi': adi_val,
                    'anbar_qaligi': qaliq_num,
                    'yeni_sayim': count_num,
                    'qiymet': qiymet_num,
                    'operators': [operator_val] if operator_val else [],
                    'sources': [clean_filename]
                }
            else:
                existing = merged_products[product_key]
                existing['yeni_sayim'] += count_num
                if not existing['anbar_qaligi'] and qaliq_num:
                    existing['anbar_qaligi'] = qaliq_num
                if not existing['qiymet'] and qiymet_num:
                    existing['qiymet'] = qiymet_num
                if not existing['brend'] and brend_val:
                    existing['brend'] = brend_val
                if not existing['adi'] and adi_val:
                    existing['adi'] = adi_val
                if operator_val and operator_val not in existing['operators']:
                    existing['operators'].append(operator_val)
                if clean_filename not in existing['sources']:
                    existing['sources'].append(clean_filename)

    out_wb = openpyxl.Workbook()
    out_sheet = out_wb.active
    out_sheet.title = "Yekun Sayım"

    out_sheet.views.sheetView[0].showGridLines = True

    # Header matching Picture 3
    headers_list = [
        "No", "Kod", "Barkod", "Brend", "Məhsulun Adı",
        "Qiymət", "Sistem Qalıq", "Yeni Sayım", "Say Fərqi",
        "Qiymət Fərqi", "Operator", "Keçdiyi Fayllar"
    ]
    out_sheet.append(headers_list)
    out_sheet.row_dimensions[1].height = 28

    sorted_products = sorted(
        merged_products.values(),
        key=lambda x: (x['brend'].lower(), x['adi'].lower(), x['barkod'])
    )

    total_qaliq = 0
    total_sayim = 0
    total_ferq = 0
    total_mebleg_ferqi = 0.0

    for idx, prod in enumerate(sorted_products, 1):
        r = idx + 1
        qaliq = prod['anbar_qaligi']
        sayim = prod['yeni_sayim']
        qiymet = prod['qiymet']
        operators_str = ", ".join(prod['operators']) if prod['operators'] else ""
        sources_str = ", ".join(prod['sources'])

        q_disp = int(qaliq) if qaliq.is_integer() else round(qaliq, 2)
        s_disp = int(sayim) if sayim.is_integer() else round(sayim, 2)

        # Dynamic Excel Formulas as requested by user:
        # Say Fərqi = Yeni Sayım - Sistem Qalıq (=H{r}-G{r})
        # Qiymət Fərqi = Say Fərqi * Qiymət (=I{r}*F{r})
        say_ferqi_formula = f"=H{r}-G{r}"
        qiymet_ferqi_formula = f"=I{r}*F{r}"

        out_sheet.append([
            idx,
            prod['kod'],
            prod['barkod'],
            prod['brend'],
            prod['adi'],
            round(qiymet, 2),
            q_disp,
            s_disp,
            say_ferqi_formula,
            qiymet_ferqi_formula,
            operators_str,
            sources_str
        ])

    last_row = len(sorted_products) + 2
    data_last_row = last_row - 1

    total_row = [
        "YEKUN CƏM", "", "", "", "",
        "",
        f"=SUM(G2:G{data_last_row})",
        f"=SUM(H2:H{data_last_row})",
        f"=SUM(I2:I{data_last_row})",
        f"=SUM(J2:J{data_last_row})",
        "",
        f"Cəmi {len(sorted_products)} çeşit məhsul"
    ]
    out_sheet.append(total_row)

    # Enable AutoFilter for header row
    last_col_letter = get_column_letter(len(headers_list))
    out_sheet.auto_filter.ref = f"A1:{last_col_letter}{out_sheet.max_row}"

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")
    right_align = Alignment(horizontal="right", vertical="center")
    left_wrap_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )

    for col in range(1, len(headers_list) + 1):
        cell = out_sheet.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = thin_border

    green_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    red_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    
    green_font = Font(name="Segoe UI", size=10, bold=True, color="15803D")
    red_font = Font(name="Segoe UI", size=10, bold=True, color="B91C1C")
    data_font = Font(name="Segoe UI", size=10, bold=False, color="1E293B")
    
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    for r in range(2, last_row):
        out_sheet.row_dimensions[r].height = 22
        is_even = (r % 2 == 0)
        row_bg = zebra_fill if is_even else white_fill

        for c in range(1, len(headers_list) + 1):
            cell = out_sheet.cell(row=r, column=c)
            cell.font = data_font
            cell.border = thin_border
            cell.fill = row_bg
            
            if c == 1:
                cell.alignment = center_align
                cell.number_format = '0'
            elif c in [2, 3]:
                cell.alignment = center_align
                cell.number_format = '@'
            elif c in [4, 5, 11]:
                cell.alignment = left_wrap_align
            elif c in [6, 10]:
                cell.alignment = right_align
                cell.number_format = '#,##0.00'
            elif c in [7, 8, 9]:
                cell.alignment = right_align
                cell.number_format = '#,##0' if isinstance(cell.value, int) else '#,##0.00'
            elif c == 12:
                cell.alignment = left_wrap_align

        idx_prod = r - 2
        prod_data = sorted_products[idx_prod]
        ferq_calc = prod_data['yeni_sayim'] - prod_data['anbar_qaligi']
        cell_f = out_sheet.cell(row=r, column=9)
        cell_m = out_sheet.cell(row=r, column=10)
        
        if ferq_calc > 0:
            cell_f.fill = green_fill
            cell_f.font = green_font
            cell_m.fill = green_fill
            cell_m.font = green_font
        elif ferq_calc < 0:
            cell_f.fill = red_fill
            cell_f.font = red_font
            cell_m.fill = red_fill
            cell_m.font = red_font

    out_sheet.row_dimensions[last_row].height = 26
    summary_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    summary_font = Font(name="Segoe UI", size=10, bold=True, color="0F172A")
    
    for c in range(1, len(headers_list) + 1):
        cell = out_sheet.cell(row=last_row, column=c)
        cell.fill = summary_fill
        cell.font = summary_font
        cell.border = thin_border
        if c in [7, 8, 9]:
            cell.alignment = right_align
            cell.number_format = '#,##0'
        elif c in [6, 10]:
            cell.alignment = right_align
            cell.number_format = '#,##0.00'
        else:
            cell.alignment = center_align if c == 1 else left_align

    min_widths = {
        1: 10,   # No
        2: 16,   # Kod
        3: 20,   # Barkod
        4: 22,   # Brend
        5: 45,   # Məhsulun Adı
        6: 14,   # Qiymət
        7: 18,   # Sistem Qalıq
        8: 18,   # Yeni Sayım
        9: 18,   # Say Fərqi
        10: 20,  # Qiymət Fərqi
        11: 20,  # Operator
        12: 40   # Keçdiyi Fayllar
    }

    for col_idx in range(1, len(headers_list) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in out_sheet[col_letter]:
            val_str = str(cell.value or '')
            if cell.row == 1:
                max_len = max(max_len, len(val_str) + 6)
            else:
                max_len = max(max_len, len(val_str) + 3)
        
        calculated_width = max(max_len, min_widths.get(col_idx, 15))
        out_sheet.column_dimensions[col_letter].width = calculated_width

    return out_wb


@app.route("/merge_excel_files", methods=["POST"])
@admin_required
def merge_excel_files():
    uploaded_files = request.files.getlist('files')
    if not uploaded_files:
        if 'file' in request.files:
            uploaded_files = [request.files['file']]
            
    if not uploaded_files or len(uploaded_files) == 0:
        return jsonify({"status": "error", "message": "Zəhmət olmasa ən azı 1 Excel faylı yükləyin!"}), 400

    files_list = []
    for f in uploaded_files:
        if f and f.filename and f.filename.endswith('.xlsx'):
            files_list.append((f.filename, f.read()))

    if len(files_list) == 0:
        return jsonify({"status": "error", "message": "Heç bir keçərli .xlsx faylı tapılmadı!"}), 400

    try:
        out_wb = merge_excel_files_data(files_list)
        out_stream = io.BytesIO()
        out_wb.save(out_stream)
        out_stream.seek(0)
        
        return send_file(
            out_stream,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="Yekun_Birlesdirilmis_Sayim.xlsx"
        )
    except Exception as e:
        return jsonify({"status": "error", "message": f"Fayllar birləşdirilərkən xəta baş verdi: {str(e)}"}), 500


@app.route("/import_counted_excel", methods=["POST"])
@admin_required
def import_counted_excel():
    uploaded_files = request.files.getlist('files')
    if not uploaded_files:
        return jsonify({"status": "error", "message": "Fayl seçilməyib."}), 400

    merged_data = {}

    barkod_synonyms = ['barkod', 'barkkod', 'barcode', 'strixkod', 'strix-kod', 'strix_kod', 'ean', 'shtrihkod', 'штрихкод']
    kod_synonyms = ['kod', 'kodu', 'product_code', 'mal_kodu', 'mehsul_kodu', 'kod_mehsul', 'kod_mal']
    brend_synonyms = ['brend', 'brand', 'marka', 'istehsalci', 'firma']
    adi_synonyms = ['mehsulun adi', 'mehsulun_adi', 'malin adi', 'malin_adi', 'adi', 'name', 'mehsul']
    qaliq_synonyms = ['sistem qaligi', 'sistem_qaligi', 'anbar qaligi', 'qaliq', 'stock']
    sayim_synonyms = ['yeni sayim', 'yeni_sayim', 'sayim', 'sayilan', 'sayim miqdari', 'sayilan_miqdar', 'miqdar', 'say']
    qiymet_synonyms = ['qiymet', 'qiymeti', 'mehsulun qiymeti', 'price', 'satis_qiymeti']
    operator_synonyms = ['operator', 'sayimci', 'user', 'istifadəçi']

    try:
        for file in uploaded_files:
            if not file.filename.lower().endswith('.xlsx'):
                continue

            file_bytes = file.read()
            try:
                wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
                sheet = wb.active
            except Exception:
                continue

            headers = {}
            for col in range(1, sheet.max_column + 1):
                val = sheet.cell(row=1, column=col).value
                if val is not None:
                    headers[normalize_header(val)] = col

            barkod_col = find_col_index(headers, barkod_synonyms)
            kod_col = find_col_index(headers, kod_synonyms, exclude_indices={barkod_col} if barkod_col else set())
            brend_col = find_col_index(headers, brend_synonyms)
            adi_col = find_col_index(headers, adi_synonyms, exclude_indices={brend_col} if brend_col else set())
            qaliq_col = find_col_index(headers, qaliq_synonyms)
            sayim_col = find_col_index(headers, sayim_synonyms)
            qiymet_col = find_col_index(headers, qiymet_synonyms)
            operator_col = find_col_index(headers, operator_synonyms)

            if not sayim_col:
                sayim_col = qaliq_col

            for row in range(2, sheet.max_row + 1):
                barkod_val = str(sheet.cell(row=row, column=barkod_col).value or "").strip() if barkod_col else ""
                if barkod_val.endswith(".0"): barkod_val = barkod_val[:-2]

                kod_val = str(sheet.cell(row=row, column=kod_col).value or "").strip() if kod_col else ""
                if kod_val.endswith(".0"): kod_val = kod_val[:-2]

                brend_val = str(sheet.cell(row=row, column=brend_col).value or "").strip() if brend_col else ""
                adi_val = str(sheet.cell(row=row, column=adi_col).value or "").strip() if adi_col else ""
                operator_val = str(sheet.cell(row=row, column=operator_col).value or "").strip() if operator_col else "Excel Geri Yükləmə"

                if is_summary_row(barkod_val, kod_val, brend_val, adi_val):
                    continue

                raw_count = sheet.cell(row=row, column=sayim_col).value if sayim_col else None
                if raw_count is not None and str(raw_count).startswith('='):
                    continue
                count_num = None
                if raw_count is not None and str(raw_count).strip() not in ['', 'None']:
                    try:
                        count_num = float(raw_count)
                    except (ValueError, TypeError):
                        count_num = None

                raw_qaliq = sheet.cell(row=row, column=qaliq_col).value if qaliq_col else None
                qaliq_num = None
                if raw_qaliq is not None:
                    try:
                        qaliq_num = float(raw_qaliq)
                    except (ValueError, TypeError):
                        qaliq_num = None

                raw_qiymet = sheet.cell(row=row, column=qiymet_col).value if qiymet_col else None
                qiymet_num = None
                if raw_qiymet is not None:
                    try:
                        qiymet_num = float(raw_qiymet)
                    except (ValueError, TypeError):
                        qiymet_num = None

                key = barkod_val or kod_val or normalize_header(adi_val)
                if not key:
                    continue

                if key not in merged_data:
                    merged_data[key] = {
                        'barkod': barkod_val,
                        'kod': kod_val,
                        'brend': brend_val,
                        'adi': adi_val,
                        'qaliq': qaliq_num,
                        'qiymet': qiymet_num,
                        'yeni': count_num,
                        'operators': [operator_val] if operator_val else []
                    }
                else:
                    item = merged_data[key]
                    if count_num is not None:
                        if item['yeni'] is None:
                            item['yeni'] = count_num
                        else:
                            item['yeni'] += count_num
                    if item['qaliq'] is None and qaliq_num is not None:
                        item['qaliq'] = qaliq_num
                    if item['qiymet'] is None and qiymet_num is not None:
                        item['qiymet'] = qiymet_num
                    if not item['brend'] and brend_val:
                        item['brend'] = brend_val
                    if not item['adi'] and adi_val:
                        item['adi'] = adi_val
                    if operator_val and operator_val not in item['operators']:
                        item['operators'].append(operator_val)

        conn = get_db_connection()
        cursor = conn.cursor()
        imported_count = 0
        updated_items = 0

        for key, item in merged_data.items():
            b_val = item['barkod'] or item['kod']
            k_val = item['kod'] or item['barkod']
            op_str = ", ".join(item['operators']) if item['operators'] else "Excel Geri Yükləmə"
            qaliq_val = item['qaliq'] if item['qaliq'] is not None else 0.0
            qiymet_val = item['qiymet'] if item['qiymet'] is not None else 0.0
            yeni_val = item['yeni']

            if get_db_type() == "postgres":
                cursor.execute("SELECT barcode FROM products WHERE barcode = %s OR kod = %s LIMIT 1", (b_val, k_val))
            else:
                cursor.execute("SELECT barcode FROM products WHERE barcode = ? OR kod = ? LIMIT 1", (b_val, k_val))

            row_db = cursor.fetchone()
            if row_db:
                db_barcode = row_db[0]
                if yeni_val is not None:
                    if item['qaliq'] is not None and item['qiymet'] is not None:
                        if get_db_type() == "postgres":
                            cursor.execute("UPDATE products SET yeni = %s, qaliq = %s, qiymet = %s, operator = %s WHERE barcode = %s", (yeni_val, qaliq_val, qiymet_val, op_str, db_barcode))
                        else:
                            cursor.execute("UPDATE products SET yeni = ?, qaliq = ?, qiymet = ?, operator = ? WHERE barcode = ?", (yeni_val, qaliq_val, qiymet_val, op_str, db_barcode))
                    elif item['qaliq'] is not None:
                        if get_db_type() == "postgres":
                            cursor.execute("UPDATE products SET yeni = %s, qaliq = %s, operator = %s WHERE barcode = %s", (yeni_val, qaliq_val, op_str, db_barcode))
                        else:
                            cursor.execute("UPDATE products SET yeni = ?, qaliq = ?, operator = ? WHERE barcode = ?", (yeni_val, qaliq_val, op_str, db_barcode))
                    else:
                        if get_db_type() == "postgres":
                            cursor.execute("UPDATE products SET yeni = %s, operator = %s WHERE barcode = %s", (yeni_val, op_str, db_barcode))
                        else:
                            cursor.execute("UPDATE products SET yeni = ?, operator = ? WHERE barcode = ?", (yeni_val, op_str, db_barcode))
                    updated_items += 1
            else:
                final_barcode = b_val or f"BAR_{int(time.time()*1000)}"
                final_code = k_val
                if get_db_type() == "postgres":
                    cursor.execute(
                        "INSERT INTO products (barcode, kod, brend, adi, qaliq, qiymet, yeni, operator) VALUES (%s, %s, %s, %s, %s, %s, %s, %s)",
                        (final_barcode, final_code, item['brend'], item['adi'], qaliq_val, qiymet_val, yeni_val, op_str)
                    )
                else:
                    cursor.execute(
                        "INSERT INTO products (barcode, kod, brend, adi, qaliq, qiymet, yeni, operator) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                        (final_barcode, final_code, item['brend'], item['adi'], qaliq_val, qiymet_val, yeni_val, op_str)
                    )
                imported_count += 1

        conn.commit()
    except Exception as e:
        return jsonify({"status": "error", "message": f"Yükləmə xətası: {str(e)}"}), 500
    finally:
        cursor.close()
        if get_db_type() == "postgres":
            _return_connection(conn)

    invalidate_products_cache()
    return jsonify({
        "status": "success",
        "message": f"Sayılmış məhsullar sistemə yükləndi: {updated_items} məhsulun sayımı və qalığı yeniləndi, {imported_count} yeni məhsul daxil edildi."
    })


def apply_excel_styling(sheet, text_columns=None, label_col=None, summary_cols=None):
    """Apply common Excel styling, AutoFilter and total row to a sheet."""
    text_columns = text_columns or []
    label_col = label_col or 2
    summary_cols = summary_cols or []
    
    # AutoFilter
    if sheet.max_row > 0 and sheet.max_column > 0:
        last_col_letter = get_column_letter(sheet.max_column)
        sheet.auto_filter.ref = f"A1:{last_col_letter}{sheet.max_row}"
    
    # Design tokens
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    border_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=border_side, right=border_side, top=border_side, bottom=border_side)
    
    # Header styling
    sheet.row_dimensions[1].height = 28
    for col_idx in range(1, sheet.max_column + 1):
        cell = sheet.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = cell_border
    
    # Data rows styling
    for row_idx in range(2, sheet.max_row + 1):
        sheet.row_dimensions[row_idx].height = 20
        for col_idx in range(1, sheet.max_column + 1):
            cell = sheet.cell(row=row_idx, column=col_idx)
            cell.border = cell_border
            cell.font = Font(name="Segoe UI", size=10)
            if col_idx in text_columns:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # Total row
    total_row = sheet.max_row + 1
    sheet.cell(row=total_row, column=label_col, value="YEKUN CƏMİ:")
    
    for col_idx in summary_cols:
        col_letter = get_column_letter(col_idx)
        sheet.cell(row=total_row, column=col_idx, value=f"=SUM({col_letter}2:{col_letter}{total_row-1})")
    
    total_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    sheet.row_dimensions[total_row].height = 24
    for col_idx in range(1, sheet.max_column + 1):
        cell = sheet.cell(row=total_row, column=col_idx)
        cell.fill = total_fill
        cell.border = cell_border
        if col_idx == label_col:
            cell.font = Font(name="Segoe UI", size=10, bold=True)
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif col_idx in summary_cols:
            cell.font = Font(name="Segoe UI", size=10, bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # Auto-adjust column widths
    for col in sheet.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            if val_str.startswith('='):
                val_str = "100.00 AZN"
            if len(val_str) > max_len:
                max_len = len(val_str)
        sheet.column_dimensions[col_letter].width = max(max_len + 4, 12)
    
    sheet.views.sheetView[0].showGridLines = True


@app.route("/download_excel", methods=["GET"])
@admin_required
def download_excel():
    try:
        # Get products
        all_db_products = execute_query("SELECT * FROM products ORDER BY row_idx ASC, barcode ASC", fetch=True)
        if not all_db_products:
            return "Sistemdə hələ heç bir məhsul yoxdur.", 404

        # Load template if available
        res = execute_query("SELECT filename, file_bytes FROM excel_template WHERE id = 1", fetch=True)
        wb = None
        filename = "yekun_sayim.xlsx"
        
        if res and res[0].get('file_bytes'):
            try:
                filename = res[0].get('filename') or "yekun_sayim.xlsx"
                file_bytes = res[0]['file_bytes']
                wb = openpyxl.load_workbook(io.BytesIO(bytes(file_bytes)), data_only=False)
                sheet = wb.active
            except Exception as e:
                print("Could not load original template workbook, will generate clean Excel:", e)
                wb = None

        if wb is not None:
            # Map headers
            headers = {}
            for col in range(1, sheet.max_column + 1):
                val = sheet.cell(row=1, column=col).value
                if val:
                    headers[normalize_header(val)] = col
                    
            # Calculation columns check
            yeni_sayim_col = headers.get('yeni sayim') or headers.get('real say')
            say_ferqi_col = headers.get('say ferqi')
            qiymet_ferqi_col = headers.get('qiymet ferqi')
            operator_col = headers.get('operator') or headers.get('sayimci') or headers.get('user')
            
            max_col = sheet.max_column
            if not yeni_sayim_col:
                max_col += 1
                sheet.cell(row=1, column=max_col, value="Yeni Sayim")
                yeni_sayim_col = max_col
            if not say_ferqi_col:
                max_col += 1
                sheet.cell(row=1, column=max_col, value="Say ferqi")
                say_ferqi_col = max_col
            if not qiymet_ferqi_col:
                max_col += 1
                sheet.cell(row=1, column=max_col, value="Qiymet ferqi")
                qiymet_ferqi_col = max_col
            if not operator_col:
                max_col += 1
                sheet.cell(row=1, column=max_col, value="Operator")
                operator_col = max_col
                
            qiymet_col = find_col_index(headers, qiymet_synonyms)
            if not qiymet_col:
                max_col += 1
                sheet.cell(row=1, column=max_col, value="Qiyməti")
                qiymet_col = max_col

            yeni_letter = get_column_letter(yeni_sayim_col)
            qaliq_letter = get_column_letter(find_col_index(headers, qaliq_synonyms) or 1)
            say_ferqi_letter = get_column_letter(say_ferqi_col)
            qiymet_letter = get_column_letter(qiymet_col)
            
            # Write back existing rows
            for p in all_db_products:
                row = p['row_idx']
                if row:
                    yeni_val = float(p['yeni']) if p['yeni'] is not None else None
                    sheet.cell(row=row, column=yeni_sayim_col, value=yeni_val)
                    sheet.cell(row=row, column=say_ferqi_col, value=f"={yeni_letter}{row}-{qaliq_letter}{row}")
                    sheet.cell(row=row, column=qiymet_ferqi_col, value=f"={say_ferqi_letter}{row}*{qiymet_letter}{row}")
                    sheet.cell(row=row, column=operator_col, value=clean_operator_string(p['operator']) if yeni_val is not None else None)
                    
            # Append manual products
            barkod_col = find_col_index(headers, barkod_synonyms)
            kod_col = find_col_index(headers, kod_synonyms, exclude_indices={barkod_col} if barkod_col else set())
            if not barkod_col and kod_col:
                barkod_col = kod_col
                kod_col = None

            brend_col = find_col_index(headers, brend_synonyms)
            adi_col = find_col_index(headers, adi_synonyms, exclude_indices={brend_col} if brend_col else set())
            anbar_qaligi_col = find_col_index(headers, qaliq_synonyms) or 1
            
            for p in all_db_products:
                if not p['row_idx']:  # Added manually
                    new_row = sheet.max_row + 1
                    sheet.cell(row=new_row, column=barkod_col, value=p['barcode'])
                    if kod_col and p.get('kod'):
                        sheet.cell(row=new_row, column=kod_col, value=p['kod'])
                    sheet.cell(row=new_row, column=brend_col, value=p['brend'])
                    if adi_col:
                        sheet.cell(row=new_row, column=adi_col, value=p['adi'])
                    sheet.cell(row=new_row, column=anbar_qaligi_col, value=float(p['qaliq']))
                    sheet.cell(row=new_row, column=qiymet_col, value=float(p['qiymet']))
                    yeni_val = float(p['yeni']) if p['yeni'] is not None else None
                    sheet.cell(row=new_row, column=yeni_sayim_col, value=yeni_val)
                    sheet.cell(row=new_row, column=say_ferqi_col, value=f"={yeni_letter}{new_row}-{qaliq_letter}{new_row}")
                    sheet.cell(row=new_row, column=qiymet_ferqi_col, value=f"={say_ferqi_letter}{new_row}*{qiymet_letter}{new_row}")
                    sheet.cell(row=new_row, column=operator_col, value=clean_operator_string(p['operator']))
            
            # Styling
            text_columns = [brend_col, adi_col] if adi_col else [brend_col]
            apply_excel_styling(
                sheet,
                text_columns=text_columns,
                label_col=brend_col or 2,
                summary_cols=[yeni_sayim_col, say_ferqi_col, qiymet_ferqi_col]
            )
            
            out = io.BytesIO()
            wb.save(out)
            out.seek(0)
            wb.close()
            
            out_filename = f"yekun_sayim_neticesi_{filename}" if not filename.startswith("yekun_sayim_neticesi") else filename
            return send_file(
                out,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                as_attachment=True,
                download_name=out_filename
            )
        else:
            # Clean fallback workbook with all products (both counted and uncounted)
            wb = openpyxl.Workbook()
            sheet = wb.active
            sheet.title = "Yekun Sayim Neticesi"
            
            headers_list = ["No", "Kod", "Barkod", "Brend", "Məhsulun Adı", "Qiymət", "Sistem Qalığı", "Yeni Sayım", "Say Fərqi", "Qiymət Fərqi", "Operator"]
            sheet.append(headers_list)
            
            for idx, p in enumerate(all_db_products, 1):
                r_idx = idx + 1
                yeni_val = float(p['yeni']) if p['yeni'] is not None else None
                qaliq_val = float(p['qaliq']) if p['qaliq'] is not None else 0.0
                qiymet_val = float(p['qiymet']) if p['qiymet'] is not None else 0.0
                
                row_data = [
                    idx,
                    p.get('kod') or '',
                    p['barcode'],
                    p['brend'],
                    p['adi'],
                    qiymet_val,
                    qaliq_val,
                    yeni_val,
                    f"=H{r_idx}-G{r_idx}",
                    f"=I{r_idx}*F{r_idx}",
                    clean_operator_string(p['operator']) if yeni_val is not None else ''
                ]
                sheet.append(row_data)
                
            apply_excel_styling(
                sheet,
                text_columns=[4, 5],
                label_col=5,
                summary_cols=[7, 8, 9, 10]
            )
            
            out = io.BytesIO()
            wb.save(out)
            out.seek(0)
            wb.close()
            
            return send_file(
                out,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                as_attachment=True,
                download_name="yekun_sayim_neticesi.xlsx"
            )
    except Exception as e:
        return f"Hesabat yaradılarkən xəta: {str(e)}", 500

@app.route("/download_discrepancies_excel", methods=["GET"])
@admin_required
def download_discrepancies_excel():
    try:
        # Get products
        all_db_products = execute_query("SELECT * FROM products ORDER BY row_idx ASC, barcode ASC", fetch=True)
        
        # Filter products with differences (counted and yeni != qaliq)
        diff_products = []
        for p in all_db_products:
            yeni_val = float(p['yeni']) if p['yeni'] is not None else None
            qaliq_val = float(p['qaliq'])
            if yeni_val is not None and yeni_val != qaliq_val:
                diff_products.append(p)
                
        # Create a new workbook
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Ferq Hesabati"
        
        # Headers
        headers = ["No", "Kod", "Barkod", "Brend", "Məhsulun Adı", "Qiymət", "Sistem Qalığı", "Yeni Sayım", "Say Fərqi", "Qiymət Fərqi", "Operator"]
        sheet.append(headers)
        
        # Fill data
        row_num = 1
        for p in diff_products:
            row_num += 1
            yeni_val = float(p['yeni'])
            qaliq_val = float(p['qaliq'])
            diff_qty = yeni_val - qaliq_val
            diff_price = diff_qty * float(p['qiymet'])
            
            row_data = [
                row_num - 1,
                p.get('kod') or '',
                p['barcode'],
                p['brend'],
                p['adi'],
                float(p['qiymet']),
                qaliq_val,
                yeni_val,
                diff_qty,
                diff_price,
                clean_operator_string(p['operator'])
            ]
            sheet.append(row_data)
            
        # Add formulas and styling
        for r_idx in range(2, sheet.max_row + 1):
            sheet.cell(row=r_idx, column=9, value=f"=H{r_idx}-G{r_idx}")
            sheet.cell(row=r_idx, column=10, value=f"=I{r_idx}*F{r_idx}")
        
        apply_excel_styling(
            sheet,
            text_columns=[4, 5],
            label_col=5,
            summary_cols=[7, 8, 9, 10]
        )
        
        # Save in memory buffer
        out = io.BytesIO()
        wb.save(out)
        out.seek(0)
        wb.close()
        
        return send_file(
            out,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="ferqler_hesabati.xlsx"
        )
    except Exception as e:
        return f"Hesabat yaradılarkən xəta: {str(e)}", 500

@app.route("/download_counted_excel", methods=["GET"])
@admin_required
def download_counted_excel():
    try:
        # Get products
        all_db_products = execute_query("SELECT * FROM products ORDER BY row_idx ASC, barcode ASC", fetch=True)
        
        # Filter products that are counted (yeni is not None)
        counted_products = []
        for p in all_db_products:
            yeni_val = float(p['yeni']) if p['yeni'] is not None else None
            if yeni_val is not None:
                counted_products.append(p)
                
        # Create a new workbook
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Sayilan Mehsullar"
        
        # Headers
        headers = ["No", "Kod", "Barkod", "Brend", "Məhsulun Adı", "Qiymət", "Sistem Qalığı", "Yeni Sayım", "Say Fərqi", "Qiymət Fərqi", "Operator"]
        sheet.append(headers)
        
        # Fill data
        row_num = 1
        for p in counted_products:
            row_num += 1
            yeni_val = float(p['yeni'])
            qaliq_val = float(p['qaliq'])
            diff_qty = yeni_val - qaliq_val
            diff_price = diff_qty * float(p['qiymet'])
            
            row_data = [
                row_num - 1,
                p.get('kod') or '',
                p['barcode'],
                p['brend'],
                p['adi'],
                float(p['qiymet']),
                qaliq_val,
                yeni_val,
                diff_qty,
                diff_price,
                clean_operator_string(p['operator'])
            ]
            sheet.append(row_data)
            
        # Add formulas and styling
        for r_idx in range(2, sheet.max_row + 1):
            sheet.cell(row=r_idx, column=9, value=f"=H{r_idx}-G{r_idx}")
            sheet.cell(row=r_idx, column=10, value=f"=I{r_idx}*F{r_idx}")
        
        apply_excel_styling(
            sheet,
            text_columns=[4, 5],
            label_col=5,
            summary_cols=[7, 8, 9, 10]
        )
        
        # Save in memory buffer
        out = io.BytesIO()
        wb.save(out)
        out.seek(0)
        wb.close()
        
        return send_file(
            out,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="sayilanlar_hesabati.xlsx"
        )
    except Exception as e:
        return f"Hesabat yaradılarkən xəta: {str(e)}", 500

@app.route("/reset_inventory", methods=["POST"])
@admin_required
def reset_inventory():
    try:
        execute_query("UPDATE products SET yeni = NULL, operator = '', order_num = 0")
        execute_query("DELETE FROM scan_logs")
        execute_query("DELETE FROM operator_counts")
        invalidate_products_cache()
        return jsonify({"status": "success", "message": "Bütün sayımlar sıfırlandı!"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


# ==========================================
# VOZVRAT / XARAB MAL QAYTARMA MODULU
# ==========================================


@app.route("/vozvrat", methods=["GET"])
@admin_required
def vozvrat_page():
    return render_template("vozvrat.html")

@app.route("/api/vozvrat/upload", methods=["POST"])
def api_vozvrat_upload():
    try:
        operator_name = request.form.get("operator") or session.get("operator_name") or "Anonim"
        manual_bolge = request.form.get("bolge")
        manual_anbar = (request.form.get("anbar") or "").strip()
        
        # Çoxvərəqli faktura dəstəyi (bir neçə şəkil)
        uploaded_files = request.files.getlist("images")
        if not uploaded_files:
            uploaded_files = request.files.getlist("image")
        if not uploaded_files and "image" in request.files:
            uploaded_files = [request.files["image"]]
            
        valid_files = []
        for idx, f in enumerate(uploaded_files):
            if f:
                if not getattr(f, "filename", None) or f.filename.strip() == "":
                    f.filename = f"faktura_page_{idx+1}.jpg"
                valid_files.append(f)
        if not valid_files:
            return jsonify({"status": "error", "message": "Zəhmət olmasa ən azı 1 faktura vərəqi seçin!"}), 400
            
        images_data = []
        b64_list = []
        rel_paths = []
        
        upload_folder = os.path.join(app.root_path, "static", "uploads", "vozvrat")
        os.makedirs(upload_folder, exist_ok=True)
        now_ts = int(time.time())
        
        for idx, file in enumerate(valid_files):
            img_bytes = file.read()
            mime_type = file.content_type or "image/jpeg"
            images_data.append((img_bytes, mime_type))
            
            b64_list.append(base64.b64encode(img_bytes).decode('ascii'))
            
            # Diskə yazmağa cəhd
            try:
                safe_name = f"{now_ts}_p{idx+1}_{file.filename}"
                img_path = os.path.join(upload_folder, safe_name)
                with open(img_path, "wb") as f_out:
                    f_out.write(img_bytes)
                rel_paths.append(f"/static/uploads/vozvrat/{safe_name}")
            except Exception:
                pass

        page_count = len(images_data)
        img_b64 = json.dumps(b64_list) if page_count > 1 else (b64_list[0] if b64_list else "")
        rel_img_path = json.dumps(rel_paths) if page_count > 1 else (rel_paths[0] if rel_paths else "")
        
        # Gemini AI ilə bütün vərəqləri birgə oxuyuruq
        data = vozvrat_module.parse_vozvrat_invoice_image(images_data, manual_bolge=manual_bolge)
        
        faktura_no = str(data.get("faktura_no") or f"SMK-{now_ts}").strip()
        detected_anbar = str(data.get("anbar") or "").strip()
        
        # 3 Anbardan hansına qəbul ediləcəyinə istifadəçi qərar verir
        if manual_anbar in ["SHEMKIR YARARSIZ MALLAR ANBARI", "SHEMKIR ANBARI", "SHEMKIR SIT ANBARI"]:
            anbar = manual_anbar
        elif manual_anbar:
            anbar = manual_anbar
        elif detected_anbar:
            anbar = detected_anbar
        else:
            anbar = "SHEMKIR YARARSIZ MALLAR ANBARI"
            
        data["anbar"] = anbar
            
        tarix = str(data.get("tarix") or datetime.now().strftime("%d.%m.%Y")).strip()
        bolge = manual_bolge if manual_bolge else (data.get("bolge") or "Gəncə")
        data["bolge"] = bolge
        temsilci = data.get("temsilci") or ""
        temsilci_kod = data.get("temsilci_kod") or ""
        alici = data.get("alici") or ""
        unvan = data.get("unvan") or ""
        teslimatci = data.get("teslimatci") or ""
        toplam_miqdar = float(data.get("toplam_miqdar") or 0)
        cemi_qiymet = float(data.get("cemi_qiymet") or 0)
        endirimi = float(data.get("endirimi") or 0)
        yekun_mebleg = float(data.get("yekun_mebleg") or 0)
        mallar = data.get("mallar") or []
        
        # Eger faktura artiq bazada varsa evvelkini silirik
        old = execute_query("SELECT id FROM vozvrat_fakturalar WHERE faktura_no = %s" if get_db_type() == "postgres" else "SELECT id FROM vozvrat_fakturalar WHERE faktura_no = ?", (faktura_no,), fetch=True)
        if old:
            f_id = old[0]["id"]
            q_del_m = "DELETE FROM vozvrat_mallar WHERE faktura_id = %s" if get_db_type() == "postgres" else "DELETE FROM vozvrat_mallar WHERE faktura_id = ?"
            q_del_f = "DELETE FROM vozvrat_fakturalar WHERE id = %s" if get_db_type() == "postgres" else "DELETE FROM vozvrat_fakturalar WHERE id = ?"
            execute_query(q_del_m, (f_id,))
            execute_query(q_del_f, (f_id,))
            
        # Bazaya fakturani daxil et (page_count ile)
        q_ins_f = """
        INSERT INTO vozvrat_fakturalar 
        (faktura_no, anbar, page_count, tarix, bolge, temsilci, temsilci_kod, alici, unvan, teslimatci, toplam_miqdar, cemi_qiymet, endirimi, yekun_mebleg, sekil_path, sekil_base64, operator)
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
        """ if get_db_type() == "postgres" else """
        INSERT INTO vozvrat_fakturalar 
        (faktura_no, anbar, page_count, tarix, bolge, temsilci, temsilci_kod, alici, unvan, teslimatci, toplam_miqdar, cemi_qiymet, endirimi, yekun_mebleg, sekil_path, sekil_base64, operator)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """
        execute_query(q_ins_f, (faktura_no, anbar, page_count, tarix, bolge, temsilci, temsilci_kod, alici, unvan, teslimatci, toplam_miqdar, cemi_qiymet, endirimi, yekun_mebleg, rel_img_path, img_b64, operator_name))
        
        # id-ni gotur ve sekil_path-i dinamik /api/vozvrat/image/{id} kimi teyin et
        cur_f = execute_query("SELECT id FROM vozvrat_fakturalar WHERE faktura_no = %s" if get_db_type() == "postgres" else "SELECT id FROM vozvrat_fakturalar WHERE faktura_no = ?", (faktura_no,), fetch=True)
        f_id = cur_f[0]["id"] if cur_f else 1
        dyn_path = f"/api/vozvrat/image/{f_id}"
        execute_query("UPDATE vozvrat_fakturalar SET sekil_path = %s WHERE id = %s" if get_db_type() == "postgres" else "UPDATE vozvrat_fakturalar SET sekil_path = ? WHERE id = ?", (dyn_path, f_id))
        
        # Mallari daxil et
        q_ins_m = """
        INSERT INTO vozvrat_mallar
        (faktura_id, faktura_no, bolge, artikl, barkod, malin_adi, miqdar, qiymet, endirim_faiz, endirimli_qiymet, cem)
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
        """ if get_db_type() == "postgres" else """
        INSERT INTO vozvrat_mallar
        (faktura_id, faktura_no, bolge, artikl, barkod, malin_adi, miqdar, qiymet, endirim_faiz, endirimli_qiymet, cem)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """
        for m in mallar:
            barkod_val = str(m.get("barkod") or "").strip()
            raw_artikl = str(m.get("artikl") or "").strip()
            malin_adi = str(m.get("malin_adi") or "").strip()
            
            # Anbar bazasindan (products) mehsulun real 5 reqemli kodunu axtaririq
            real_kod = ""
            if barkod_val:
                p_rows = execute_query(
                    "SELECT kod FROM products WHERE barcode = %s AND kod IS NOT NULL AND kod != '' LIMIT 1" if get_db_type() == "postgres" else "SELECT kod FROM products WHERE barcode = ? AND kod IS NOT NULL AND kod != '' LIMIT 1",
                    (barkod_val,), fetch=True
                )
                if p_rows and p_rows[0].get("kod"):
                    real_kod = str(p_rows[0]["kod"]).strip()
                    
            if not real_kod and malin_adi:
                p_rows = execute_query(
                    "SELECT kod FROM products WHERE LOWER(adi) = LOWER(%s) AND kod IS NOT NULL AND kod != '' LIMIT 1" if get_db_type() == "postgres" else "SELECT kod FROM products WHERE LOWER(adi) = LOWER(?) AND kod IS NOT NULL AND kod != '' LIMIT 1",
                    (malin_adi,), fetch=True
                )
                if p_rows and p_rows[0].get("kod"):
                    real_kod = str(p_rows[0]["kod"]).strip()
                    
            # Kod tapilmadi halinda deqiq 'KOD TAPILMADI' yazilir
            if real_kod and real_kod.isdigit() and len(real_kod) in (4, 5, 6):
                final_artikl = real_kod
            elif raw_artikl.isdigit() and len(raw_artikl) in (4, 5, 6):
                final_artikl = raw_artikl
            elif barkod_val.isdigit() and len(barkod_val) in (4, 5, 6):
                final_artikl = barkod_val
            else:
                final_artikl = "KOD TAPILMADI"
            m["artikl"] = final_artikl
            
            execute_query(q_ins_m, (
                f_id,
                faktura_no,
                bolge,
                final_artikl,
                barkod_val,
                malin_adi,
                float(m.get("miqdar") or 0),
                float(m.get("qiymet") or 0),
                float(m.get("endirim_faiz") or 0),
                float(m.get("endirimli_qiymet") or 0),
                float(m.get("cem") or 0)
            ))
            
        return jsonify({
            "status": "success",
            "message": f"Faktura {faktura_no} uğurla qəbul edildi!",
            "data": data
        })
    except Exception as e:
        traceback.print_exc()
        return jsonify({"status": "error", "message": f"Fakturanı oxuyarkən xəta: {str(e)}"}), 500

@app.route("/api/vozvrat/list", methods=["GET"])
def api_vozvrat_list():
    try:
        bolge_filter = (request.args.get("bolge") or "").strip()
        anbar_filter = (request.args.get("anbar") or "").strip()
        cols = "id, faktura_no, anbar, COALESCE(page_count, 1) as page_count, tarix, bolge, temsilci, temsilci_kod, alici, unvan, teslimatci, toplam_miqdar, cemi_qiymet, endirimi, yekun_mebleg, sekil_path, operator, created_at"
        
        conditions = []
        params = []
        is_pg = (get_db_type() == "postgres")
        ph = "%s" if is_pg else "?"
        
        if bolge_filter:
            conditions.append(f"bolge = {ph}")
            params.append(bolge_filter)
            
        if anbar_filter:
            conditions.append(f"UPPER(anbar) LIKE {ph}")
            params.append(f"%{anbar_filter.upper()}%")
            
        where_clause = f"WHERE {' AND '.join(conditions)}" if conditions else ""
        q = f"SELECT {cols} FROM vozvrat_fakturalar {where_clause} ORDER BY id DESC"
        fakturalar = execute_query(q, tuple(params) if params else None, fetch=True)
            
        return jsonify({"status": "success", "fakturalar": fakturalar})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/vozvrat/update_anbar", methods=["POST"])
def api_vozvrat_update_anbar():
    try:
        data = request.get_json(silent=True) or request.form
        faktura_id = data.get("faktura_id")
        yeni_anbar = (data.get("anbar") or "").strip()
        if not faktura_id or not yeni_anbar:
            return jsonify({"status": "error", "message": "Faktura ID və anbar adı tələb olunur"}), 400
            
        is_pg = (get_db_type() == "postgres")
        ph = "%s" if is_pg else "?"
        q = f"UPDATE vozvrat_fakturalar SET anbar = {ph} WHERE id = {ph}"
        execute_query(q, (yeni_anbar, faktura_id))
        return jsonify({"status": "success", "message": f"Fakturanın anbarı '{yeni_anbar}' olaraq yeniləndi!"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/vozvrat/update_bolge", methods=["POST"])
def api_vozvrat_update_bolge():
    try:
        data = request.get_json(silent=True) or request.form
        faktura_id = data.get("faktura_id")
        yeni_bolge = (data.get("bolge") or "").strip()
        if not faktura_id or yeni_bolge not in ["Şəmkir", "Gəncə"]:
            return jsonify({"status": "error", "message": "Düzgün faktura ID və bölgə ('Şəmkir' və ya 'Gəncə') tələb olunur"}), 400
            
        is_pg = (get_db_type() == "postgres")
        ph = "%s" if is_pg else "?"
        execute_query(f"UPDATE vozvrat_fakturalar SET bolge = {ph} WHERE id = {ph}", (yeni_bolge, faktura_id))
        execute_query(f"UPDATE vozvrat_mallar SET bolge = {ph} WHERE faktura_id = {ph}", (yeni_bolge, faktura_id))
        return jsonify({"status": "success", "message": f"Fakturanın bölgəsi '{yeni_bolge}' olaraq yeniləndi!"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/vozvrat/items/<int:faktura_id>", methods=["GET"])
def api_vozvrat_items(faktura_id):
    try:
        is_pg = (get_db_type() == "postgres")
        ph = "%s" if is_pg else "?"
        f_rows = execute_query(
            f"SELECT id, faktura_no, tarix, bolge, anbar, temsilci, alici, toplam_miqdar, yekun_mebleg FROM vozvrat_fakturalar WHERE id = {ph}",
            (faktura_id,), fetch=True
        )
        if not f_rows:
            return jsonify({"status": "error", "message": "Faktura tapılmadı"}), 404
        items = execute_query(
            f"SELECT id, artikl, barkod, malin_adi, miqdar, qiymet, endirim_faiz, endirimli_qiymet, cem FROM vozvrat_mallar WHERE faktura_id = {ph} ORDER BY id ASC",
            (faktura_id,), fetch=True
        ) or []
        return jsonify({"status": "success", "faktura": f_rows[0], "items": items})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/vozvrat/update_item", methods=["POST"])
def api_vozvrat_update_item():
    try:
        data = request.get_json(silent=True) or request.form
        item_id = data.get("item_id")
        if not item_id:
            return jsonify({"status": "error", "message": "Mal ID tələb olunur"}), 400

        miqdar = float(data.get("miqdar", 0))
        cem = float(data.get("cem", 0))
        malin_adi = (data.get("malin_adi") or "").strip()
        artikl = (data.get("artikl") or "").strip()

        is_pg = (get_db_type() == "postgres")
        ph = "%s" if is_pg else "?"
        row = execute_query(f"SELECT faktura_id FROM vozvrat_mallar WHERE id = {ph}", (item_id,), fetch=True)
        if not row:
            return jsonify({"status": "error", "message": "Mal sətiri tapılmadı"}), 404
        faktura_id = row[0]["faktura_id"]

        execute_query(
            f"UPDATE vozvrat_mallar SET artikl = {ph}, malin_adi = {ph}, miqdar = {ph}, cem = {ph} WHERE id = {ph}",
            (artikl, malin_adi, miqdar, cem, item_id)
        )
        # Fakturanın ümumi sayını və məbləğini avtomatik yenidən hesabla
        totals = execute_query(
            f"SELECT COALESCE(SUM(miqdar), 0) AS t_miq, COALESCE(SUM(cem), 0) AS t_cem FROM vozvrat_mallar WHERE faktura_id = {ph}",
            (faktura_id,), fetch=True
        )
        if totals:
            t_miq = float(totals[0]["t_miq"] or 0)
            t_cem = float(totals[0]["t_cem"] or 0)
            execute_query(
                f"UPDATE vozvrat_fakturalar SET toplam_miqdar = {ph}, yekun_mebleg = {ph} WHERE id = {ph}",
                (t_miq, t_cem, faktura_id)
            )
        return jsonify({"status": "success", "message": "Mal sətiri yeniləndi!"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/vozvrat/search_product", methods=["GET"])
def api_vozvrat_search_product():
    try:
        q_text = (request.args.get("q") or "").strip().lower()
        bolge = (request.args.get("bolge") or "").strip()
        anbar = (request.args.get("anbar") or "").strip()

        if len(q_text) < 2:
            return jsonify({"status": "success", "items": [], "summary": {"total_rows": 0, "total_qty": 0, "total_cem": 0, "unique_invoices": 0}})

        is_pg = (get_db_type() == "postgres")
        ph = "%s" if is_pg else "?"
        like_val = f"%{q_text}%"

        sql = f"""
            SELECT m.id, m.faktura_id, f.faktura_no, f.tarix, f.bolge, f.anbar, f.temsilci, f.alici,
                   m.artikl, m.barkod, m.malin_adi, m.miqdar, m.cem
            FROM vozvrat_mallar m
            JOIN vozvrat_fakturalar f ON m.faktura_id = f.id
            WHERE (
                LOWER(COALESCE(m.malin_adi, '')) LIKE {ph}
                OR LOWER(COALESCE(m.barkod, '')) LIKE {ph}
                OR LOWER(COALESCE(m.artikl, '')) LIKE {ph}
            )
        """
        params = [like_val, like_val, like_val]
        if bolge:
            sql += f" AND f.bolge = {ph}"
            params.append(bolge)
        if anbar:
            sql += f" AND UPPER(COALESCE(f.anbar, '')) LIKE {ph}"
            params.append(f"%{anbar.upper()}%")

        sql += " ORDER BY f.id DESC, m.id ASC LIMIT 200"
        rows = execute_query(sql, tuple(params), fetch=True) or []

        total_qty = sum(float(r.get("miqdar") or 0) for r in rows)
        total_cem = sum(float(r.get("cem") or 0) for r in rows)
        unique_inv = len(set(r.get("faktura_id") for r in rows))

        return jsonify({
            "status": "success",
            "items": rows,
            "summary": {
                "total_rows": len(rows),
                "total_qty": round(total_qty, 2),
                "total_cem": round(total_cem, 2),
                "unique_invoices": unique_inv
            }
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/vozvrat/image/<int:faktura_id>")
def api_vozvrat_image(faktura_id):
    try:
        page = int(request.args.get("page", 0))
        q = "SELECT sekil_base64, sekil_path FROM vozvrat_fakturalar WHERE id = %s" if get_db_type() == "postgres" else "SELECT sekil_base64, sekil_path FROM vozvrat_fakturalar WHERE id = ?"
        rows = execute_query(q, (faktura_id,), fetch=True)
        if not rows or not rows[0]:
            return "Faktura tapılmadı", 404
            
        row = rows[0]
        b64 = row.get("sekil_base64")
        if b64:
            if str(b64).startswith("["):
                try:
                    pages = json.loads(b64)
                    target_b64 = pages[page] if 0 <= page < len(pages) else pages[0]
                    raw_bytes = base64.b64decode(target_b64)
                except Exception:
                    raw_bytes = base64.b64decode(b64)
            else:
                raw_bytes = base64.b64decode(b64)
                
            resp = make_response(raw_bytes)
            resp.headers["Content-Type"] = "image/jpeg"
            resp.headers["Cache-Control"] = "public, max-age=604800"
            return resp
            
        p = row.get("sekil_path")
        if p:
            if str(p).startswith("["):
                try:
                    paths = json.loads(p)
                    target_p = paths[page] if 0 <= page < len(paths) else paths[0]
                except Exception:
                    target_p = p
            else:
                target_p = p
                
            if target_p.startswith("/static/"):
                disk_p = os.path.join(app.root_path, target_p.lstrip("/"))
                if os.path.exists(disk_p):
                    return send_file(disk_p, mimetype="image/jpeg")
                
        return "Şəkil tapılmadı", 404
    except Exception as e:
        return f"Xəta: {str(e)}", 500

@app.route("/static/uploads/vozvrat/<path:filename>")
def serve_vozvrat_static(filename):
    try:
        folder = os.path.join(app.root_path, "static", "uploads", "vozvrat")
        disk_path = os.path.join(folder, filename)
        if os.path.exists(disk_path):
            return send_file(disk_path, mimetype="image/jpeg")
            
        like_p = f"%{filename}%"
        q = "SELECT sekil_base64 FROM vozvrat_fakturalar WHERE sekil_path LIKE %s LIMIT 1" if get_db_type() == "postgres" else "SELECT sekil_base64 FROM vozvrat_fakturalar WHERE sekil_path LIKE ? LIMIT 1"
        rows = execute_query(q, (like_p,), fetch=True)
        if rows and rows[0].get("sekil_base64"):
            raw_bytes = base64.b64decode(rows[0]["sekil_base64"])
            resp = make_response(raw_bytes)
            resp.headers["Content-Type"] = "image/jpeg"
            return resp
            
        return "Şəkil tapılmadı", 404
    except Exception as e:
        return f"Xəta: {str(e)}", 500

@app.route("/api/vozvrat/reset", methods=["POST"])
@admin_required
def api_vozvrat_reset():
    try:
        execute_query("DELETE FROM vozvrat_mallar")
        execute_query("DELETE FROM vozvrat_fakturalar")
        
        # Diskdeki muveqqeti fayllari da temizle
        upload_folder = os.path.join(app.root_path, "static", "uploads", "vozvrat")
        if os.path.exists(upload_folder):
            for fname in os.listdir(upload_folder):
                fpath = os.path.join(upload_folder, fname)
                try:
                    if os.path.isfile(fpath):
                        os.remove(fpath)
                except Exception:
                    pass
                    
        return jsonify({"status": "success", "message": "Bütün qaytarma (vozvrat) fakturaları və şəkillər uğurla sıfırlandı!"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/vozvrat/delete/<int:faktura_id>", methods=["DELETE", "POST"])
@admin_required
def api_vozvrat_delete(faktura_id):
    try:
        q_m = "DELETE FROM vozvrat_mallar WHERE faktura_id = %s" if get_db_type() == "postgres" else "DELETE FROM vozvrat_mallar WHERE faktura_id = ?"
        q_f = "DELETE FROM vozvrat_fakturalar WHERE id = %s" if get_db_type() == "postgres" else "DELETE FROM vozvrat_fakturalar WHERE id = ?"
        execute_query(q_m, (faktura_id,))
        execute_query(q_f, (faktura_id,))
        return jsonify({"status": "success", "message": "Faktura uğurla silindi!"})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/download_vozvrat_excel", methods=["GET"])
def download_vozvrat_excel():
    try:
        bolge_filter = (request.args.get("bolge") or "").strip()
        anbar_filter = (request.args.get("anbar") or "").strip()
        is_pg = (get_db_type() == "postgres")
        ph = "%s" if is_pg else "?"
        
        f_conds = []
        m_conds = []
        params = []
        
        if bolge_filter:
            f_conds.append(f"bolge = {ph}")
            m_conds.append(f"m.bolge = {ph}")
            params.append(bolge_filter)
            
        if anbar_filter:
            f_conds.append(f"UPPER(anbar) LIKE {ph}")
            m_conds.append(f"UPPER(f.anbar) LIKE {ph}")
            params.append(f"%{anbar_filter.upper()}%")
            
        where_f = f"WHERE {' AND '.join(f_conds)}" if f_conds else ""
        where_m = f"WHERE {' AND '.join(m_conds)}" if m_conds else ""
        
        q_f = f"SELECT * FROM vozvrat_fakturalar {where_f} ORDER BY id ASC"
        q_m = f"""
            SELECT m.*, 
                   COALESCE(NULLIF(p.kod, ''), m.artikl) AS real_kod,
                   f.anbar, f.temsilci, f.alici, f.tarix 
            FROM vozvrat_mallar m 
            JOIN vozvrat_fakturalar f ON m.faktura_id = f.id 
            LEFT JOIN products p ON m.barkod = p.barcode
            {where_m}
            ORDER BY m.id ASC
        """
        fakturalar = execute_query(q_f, tuple(params) if params else None, fetch=True)
        mallar = execute_query(q_m, tuple(params) if params else None, fetch=True)
            
        for m in mallar:
            real_k = str(m.get("real_kod") or "").strip()
            cur_a = str(m.get("artikl") or "").strip()
            if real_k and real_k.isdigit() and len(real_k) in (4, 5, 6):
                m["artikl"] = real_k
            elif cur_a and cur_a.isdigit() and len(cur_a) in (4, 5, 6):
                m["artikl"] = cur_a
            else:
                m["artikl"] = "KOD TAPILMADI"
                
        wb = vozvrat_module.build_vozvrat_excel(fakturalar, mallar)
        out = io.BytesIO()
        wb.save(out)
        out.seek(0)
        wb.close()
        
        suffix = ""
        if bolge_filter:
            suffix += f"_{bolge_filter}"
        if anbar_filter:
            suffix += f"_{anbar_filter[:8]}"
        filename = f"Vozvrat_Hesabati{suffix}_{datetime.now().strftime('%d_%m_%Y')}.xlsx"
        return send_file(
            out,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=filename
        )
    except Exception as e:
        traceback.print_exc()
        return f"Excel hesabat yaradılarkən xəta: {str(e)}", 500

if __name__ == "__main__":
    # Hugging Face Spaces dynamically binds the port, but must listen on 7860
    port = int(os.environ.get("PORT", 7860))
    app.run(host="0.0.0.0", port=port, debug=False)
