#!/usr/bin/env python3
from __future__ import annotations

import hashlib
import hmac
import json
import os
import re
import secrets
import shutil
import urllib.parse
from datetime import datetime
from http import HTTPStatus
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from uuid import uuid4
from xml.sax.saxutils import escape

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / 'data'
UPLOAD_DIR = BASE_DIR / 'uploads'
STATIC_DIR = BASE_DIR / 'static'
DB_FILE = DATA_DIR / 'products.json'
USERS_FILE = DATA_DIR / 'users.json'
CREDS_FILE = DATA_DIR / 'initial_admin_credentials.txt'
HOST = '0.0.0.0'
PORT = 8766
SESSION_COOKIE = 'sg_session'
SESSION_TTL_SECONDS = 60 * 60 * 12
DEFAULT_FAMILIES = [
    'Bebidas', 'Vinos', 'Cervezas', 'Licores', 'Carnes', 'Pescados', 'Mariscos',
    'Embutidos', 'Quesos', 'Conservas', 'Frutas', 'Verduras', 'Postres', 'Limpieza', 'Otros'
]
SESSIONS: dict[str, dict] = {}

DATA_DIR.mkdir(exist_ok=True)
UPLOAD_DIR.mkdir(exist_ok=True)
STATIC_DIR.mkdir(exist_ok=True)
if not DB_FILE.exists():
    DB_FILE.write_text('[]', encoding='utf-8')
if not USERS_FILE.exists():
    USERS_FILE.write_text('[]', encoding='utf-8')


class UploadedFile:
    def __init__(self, filename: str, content: bytes):
        self.filename = filename
        self.content = content


class MultiDict(dict):
    def getfirst(self, key, default=''):
        return self.get(key, default)


# -------------------------------
# Persistence helpers
# -------------------------------

def load_products():
    try:
        return json.loads(DB_FILE.read_text(encoding='utf-8'))
    except Exception:
        return []


def save_products(products):
    DB_FILE.write_text(json.dumps(products, ensure_ascii=False, indent=2), encoding='utf-8')


def load_users():
    try:
        return json.loads(USERS_FILE.read_text(encoding='utf-8'))
    except Exception:
        return []


def save_users(users):
    USERS_FILE.write_text(json.dumps(users, ensure_ascii=False, indent=2), encoding='utf-8')


# -------------------------------
# Security helpers
# -------------------------------

def slugify(name: str) -> str:
    name = name.lower().strip()
    name = re.sub(r'[^a-z0-9áéíóúñü]+', '-', name, flags=re.I)
    return name.strip('-') or 'producto'


def now_iso():
    return datetime.now().isoformat(timespec='seconds')


def hash_password(password: str, salt: str | None = None) -> str:
    salt = salt or secrets.token_hex(16)
    hashed = hashlib.pbkdf2_hmac('sha256', password.encode('utf-8'), salt.encode('utf-8'), 200_000)
    return f'{salt}${hashed.hex()}'


def verify_password(password: str, stored: str) -> bool:
    try:
        salt, expected = stored.split('$', 1)
    except ValueError:
        return False
    current = hash_password(password, salt).split('$', 1)[1]
    return hmac.compare_digest(current, expected)


def public_user(user: dict) -> dict:
    return {
        'id': user['id'],
        'username': user['username'],
        'name': user['name'],
        'role': user['role'],
        'active': user.get('active', True),
        'created': user.get('created', ''),
        'updated': user.get('updated', ''),
    }


def get_user_by_username(username: str) -> dict | None:
    username = username.strip().lower()
    return next((u for u in load_users() if u['username'].lower() == username), None)


def get_user_by_id(user_id: str) -> dict | None:
    return next((u for u in load_users() if u['id'] == user_id), None)


def bootstrap_admin():
    users = load_users()
    if users:
        return
    password = secrets.token_urlsafe(10)
    admin = {
        'id': uuid4().hex,
        'username': 'admin',
        'name': 'Administrador',
        'role': 'admin',
        'active': True,
        'password_hash': hash_password(password),
        'created': now_iso(),
        'updated': now_iso(),
    }
    save_users([admin])
    CREDS_FILE.write_text(
        f'Usuario inicial: admin\nContraseña inicial: {password}\nCámbiala desde el panel de usuarios.\n',
        encoding='utf-8'
    )


def cleanup_sessions():
    now = datetime.now().timestamp()
    dead = [token for token, data in SESSIONS.items() if now - data['created_at'] > SESSION_TTL_SECONDS]
    for token in dead:
        SESSIONS.pop(token, None)


def create_session(user: dict) -> str:
    cleanup_sessions()
    token = secrets.token_urlsafe(32)
    SESSIONS[token] = {
        'user_id': user['id'],
        'created_at': datetime.now().timestamp(),
    }
    return token


def get_current_user(handler) -> dict | None:
    cleanup_sessions()
    raw = handler.headers.get('Cookie', '')
    if not raw:
        return None
    cookie = SimpleCookie()
    cookie.load(raw)
    morsel = cookie.get(SESSION_COOKIE)
    if not morsel:
        return None
    session = SESSIONS.get(morsel.value)
    if not session:
        return None
    return get_user_by_id(session['user_id'])


def require_auth(handler):
    user = get_current_user(handler)
    if user and user.get('active', True):
        return user
    if handler.path.startswith('/api/'):
        handler.json_response({'error': 'No autenticado.'}, status=401)
    else:
        handler.redirect('/login')
    return None


def require_admin(handler):
    user = require_auth(handler)
    if not user:
        return None
    if user.get('role') != 'admin':
        handler.json_response({'error': 'Permisos insuficientes.'}, status=403)
        return None
    return user


# -------------------------------
# Excel export
# -------------------------------

def build_excel_xml(products):
    rows = []
    for p in products:
        rows.append([
            p.get('nombre', ''),
            p.get('descripcion', ''),
            p.get('familia', ''),
            f"{float(p.get('precio', 0)):.2f}",
            p.get('imagen_nombre', ''),
            p.get('imagen_url', ''),
            p.get('creado', ''),
            p.get('actualizado', ''),
        ])

    def cell(value, style='Default'):
        return f'<Cell ss:StyleID="{style}"><Data ss:Type="String">{escape(str(value))}</Data></Cell>'

    xml_rows = [
        '<Row ss:AutoFitHeight="0" ss:Height="24">'
        + ''.join(cell(h, 'Header') for h in ['Nombre', 'Descripción', 'Familia', 'Precio (€)', 'Imagen', 'Ruta imagen', 'Creado', 'Actualizado'])
        + '</Row>'
    ]
    for row in rows:
        xml_rows.append(
            '<Row>'
            + cell(row[0])
            + cell(row[1])
            + cell(row[2])
            + f'<Cell ss:StyleID="Currency"><Data ss:Type="Number">{escape(row[3])}</Data></Cell>'
            + cell(row[4])
            + cell(row[5])
            + cell(row[6])
            + cell(row[7])
            + '</Row>'
        )

    return f'''<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="Default" ss:Name="Normal">
   <Alignment ss:Vertical="Top" ss:WrapText="1"/>
   <Font ss:FontName="Calibri" ss:Size="11"/>
  </Style>
  <Style ss:ID="Header">
   <Alignment ss:Vertical="Center" ss:WrapText="1"/>
   <Font ss:Bold="1" ss:Color="#FFFFFF" ss:Size="11"/>
   <Interior ss:Color="#0F766E" ss:Pattern="Solid"/>
  </Style>
  <Style ss:ID="Currency">
   <NumberFormat ss:Format="#.##0,00 €"/>
   <Alignment ss:Vertical="Top"/>
  </Style>
 </Styles>
 <Worksheet ss:Name="Productos">
  <Table>
   <Column ss:Width="140"/>
   <Column ss:Width="280"/>
   <Column ss:Width="110"/>
   <Column ss:Width="75"/>
   <Column ss:Width="170"/>
   <Column ss:Width="240"/>
   <Column ss:Width="120"/>
   <Column ss:Width="120"/>
   {''.join(xml_rows)}
  </Table>
 </Worksheet>
</Workbook>'''.encode('utf-8')


# -------------------------------
# HTTP handler
# -------------------------------
class Handler(BaseHTTPRequestHandler):
    server_version = 'SociedadProductosV2/2.0'

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == '/login':
            return self.serve_file(STATIC_DIR / 'login.html', 'text/html; charset=utf-8')
        if path == '/logo.svg':
            return self.serve_file(STATIC_DIR / 'logo.svg', 'image/svg+xml')
        if path == '/logout':
            return self.logout()
        if path == '/':
            if not require_auth(self):
                return
            return self.serve_file(STATIC_DIR / 'index.html', 'text/html; charset=utf-8')
        if path.startswith('/uploads/'):
            if not require_auth(self):
                return
            rel = path[len('/uploads/'):]
            return self.serve_file(UPLOAD_DIR / rel, self.guess_type(rel))
        if path == '/api/session':
            user = get_current_user(self)
            return self.json_response({'authenticated': bool(user), 'user': public_user(user) if user else None})
        if path == '/api/products':
            if not require_auth(self):
                return
            return self.json_response({'products': load_products(), 'families': DEFAULT_FAMILIES})
        if path == '/api/users':
            if not require_admin(self):
                return
            return self.json_response({'users': [public_user(u) for u in load_users()]})
        if path == '/export.xls':
            if not require_auth(self):
                return
            products = load_products()
            payload = build_excel_xml(products)
            filename = f"productos_sociedad_{datetime.now().strftime('%Y%m%d_%H%M')}.xls"
            self.send_response(HTTPStatus.OK)
            self.send_header('Content-Type', 'application/vnd.ms-excel; charset=utf-8')
            self.send_header('Content-Disposition', f'attachment; filename="{filename}"')
            self.send_header('Content-Length', str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)
            return
        self.send_error(HTTPStatus.NOT_FOUND, 'No encontrado')

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        if path == '/api/login':
            return self.login()
        if path == '/api/products':
            if not require_auth(self):
                return
            return self.create_product()
        if path.startswith('/api/products/') and path.endswith('/delete'):
            if not require_auth(self):
                return
            product_id = path.split('/')[3]
            return self.delete_product(product_id)
        if path.startswith('/api/products/'):
            if not require_auth(self):
                return
            product_id = path.split('/')[3]
            return self.update_product(product_id)
        if path == '/api/users':
            if not require_admin(self):
                return
            return self.create_user()
        if path.startswith('/api/users/') and path.endswith('/password'):
            if not require_admin(self):
                return
            user_id = path.split('/')[3]
            return self.change_user_password(user_id)
        if path.startswith('/api/users/') and path.endswith('/toggle'):
            if not require_admin(self):
                return
            user_id = path.split('/')[3]
            return self.toggle_user(user_id)
        if path.startswith('/api/users/') and path.endswith('/delete'):
            if not require_admin(self):
                return
            user_id = path.split('/')[3]
            return self.delete_user(user_id)
        self.send_error(HTTPStatus.NOT_FOUND, 'No encontrado')

    def do_HEAD(self):
        self.send_response(HTTPStatus.OK)
        self.end_headers()

    # ---------- auth ----------
    def login(self):
        form = self.parse_form()
        if isinstance(form, tuple):
            return self.json_response({'error': form[1]}, status=400)
        username = form.getfirst('username', '').strip()
        password = form.getfirst('password', '')
        user = get_user_by_username(username)
        if not user or not user.get('active', True) or not verify_password(password, user['password_hash']):
            return self.json_response({'error': 'Usuario o contraseña incorrectos.'}, status=401)
        token = create_session(user)
        self.send_response(HTTPStatus.OK)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Set-Cookie', f'{SESSION_COOKIE}={token}; HttpOnly; Path=/; SameSite=Lax; Max-Age={SESSION_TTL_SECONDS}')
        payload = json.dumps({'ok': True, 'user': public_user(user)}, ensure_ascii=False).encode('utf-8')
        self.send_header('Content-Length', str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)

    def logout(self):
        raw = self.headers.get('Cookie', '')
        cookie = SimpleCookie()
        cookie.load(raw)
        morsel = cookie.get(SESSION_COOKIE)
        if morsel:
            SESSIONS.pop(morsel.value, None)
        self.send_response(HTTPStatus.FOUND)
        self.send_header('Location', '/login')
        self.send_header('Set-Cookie', f'{SESSION_COOKIE}=; HttpOnly; Path=/; Max-Age=0; SameSite=Lax')
        self.end_headers()

    # ---------- products ----------
    def create_product(self):
        form = self.parse_form()
        if isinstance(form, tuple):
            return self.json_response({'error': form[1]}, status=400)
        products = load_products()
        # Required fields: nombre, precio, familia
        nombre = form.getfirst('nombre', '').strip()
        familia = form.getfirst('familia', '').strip()
        precio_raw = form.getfirst('precio', '')
        if not nombre or not familia or precio_raw.strip() == '':
            return self.json_response({'error': 'Faltan campos obligatorios: nombre, precio y/o familia.'}, status=400)
        try:
            precio = float(precio_raw)
        except Exception:
            return self.json_response({'error': 'Precio inválido.'}, status=400)
        image_info = self.save_uploaded_file(form['imagen']) if 'imagen' in form and getattr(form.get('imagen'), 'filename', None) else None
        product = {
            'id': uuid4().hex,
            'nombre': nombre,
            'descripcion': form.getfirst('descripcion', '').strip(),
            'familia': familia,
            'precio': precio,
            'imagen_nombre': image_info['filename'] if image_info else '',
            'imagen_url': image_info['url'] if image_info else '',
            'creado': now_iso(),
            'actualizado': now_iso(),
        }
        products.insert(0, product)
        save_products(products)
        return self.json_response({'ok': True, 'product': product}, status=201)

    def update_product(self, product_id):
        form = self.parse_form()
        if isinstance(form, tuple):
            return self.json_response({'error': form[1]}, status=400)
        products = load_products()
        product = next((p for p in products if p['id'] == product_id), None)
        if not product:
            return self.json_response({'error': 'Producto no encontrado.'}, status=404)
        # Update required fields: nombre, familia, precio (imagen optional)
        nombre = form.getfirst('nombre', '').strip()
        familia = form.getfirst('familia', '').strip()
        precio_raw = form.getfirst('precio', '')
        if not nombre or not familia or precio_raw.strip() == '':
            return self.json_response({'error': 'Faltan campos obligatorios: nombre, precio y/o familia.'}, status=400)
        try:
            precio = float(precio_raw)
        except Exception:
            return self.json_response({'error': 'Precio inválido.'}, status=400)
        product['nombre'] = nombre
        product['descripcion'] = form.getfirst('descripcion', '').strip()
        product['familia'] = familia
        product['precio'] = precio
        image_field = form.get('imagen')
        if getattr(image_field, 'filename', None):
            # remove old image if exists
            if product.get('imagen_url'):
                old_path = UPLOAD_DIR / Path(product['imagen_url']).name
                if old_path.exists() and old_path.is_file():
                    old_path.unlink()
            image_info = self.save_uploaded_file(image_field)
            product['imagen_nombre'] = image_info['filename']
            product['imagen_url'] = image_info['url']
        product['actualizado'] = now_iso()
        save_products(products)
        return self.json_response({'ok': True, 'product': product})

    def delete_product(self, product_id):
        products = load_products()
        remaining = []
        removed = None
        for p in products:
            if p['id'] == product_id:
                removed = p
            else:
                remaining.append(p)
        if not removed:
            return self.json_response({'error': 'Producto no encontrado.'}, status=404)
        # Remove uploaded image if exists and is a file (be defensive)
        imagen_url = removed.get('imagen_url','')
        if imagen_url:
            candidate = UPLOAD_DIR / Path(imagen_url).name
            if candidate.exists() and candidate.is_file():
                candidate.unlink()
        save_products(remaining)
        return self.json_response({'ok': True})

    # ---------- users ----------
    def create_user(self):
        form = self.parse_form()
        if isinstance(form, tuple):
            return self.json_response({'error': form[1]}, status=400)
        username = form.getfirst('username', '').strip()
        name = form.getfirst('name', '').strip()
        password = form.getfirst('password', '')
        role = form.getfirst('role', 'editor').strip() or 'editor'
        if not username or not name or not password:
            return self.json_response({'error': 'Faltan datos obligatorios.'}, status=400)
        if get_user_by_username(username):
            return self.json_response({'error': 'Ese usuario ya existe.'}, status=409)
        users = load_users()
        user = {
            'id': uuid4().hex,
            'username': username,
            'name': name,
            'role': 'admin' if role == 'admin' else 'editor',
            'active': True,
            'password_hash': hash_password(password),
            'created': now_iso(),
            'updated': now_iso(),
        }
        users.append(user)
        save_users(users)
        return self.json_response({'ok': True, 'user': public_user(user)}, status=201)

    def change_user_password(self, user_id):
        form = self.parse_form()
        if isinstance(form, tuple):
            return self.json_response({'error': form[1]}, status=400)
        new_password = form.getfirst('password', '')
        if len(new_password) < 4:
            return self.json_response({'error': 'La contraseña es demasiado corta.'}, status=400)
        users = load_users()
        user = next((u for u in users if u['id'] == user_id), None)
        if not user:
            return self.json_response({'error': 'Usuario no encontrado.'}, status=404)
        user['password_hash'] = hash_password(new_password)
        user['updated'] = now_iso()
        save_users(users)
        return self.json_response({'ok': True})

    def toggle_user(self, user_id):
        current = require_admin(self)
        if not current:
            return
        users = load_users()
        user = next((u for u in users if u['id'] == user_id), None)
        if not user:
            return self.json_response({'error': 'Usuario no encontrado.'}, status=404)
        if user['id'] == current['id'] and user.get('active', True):
            return self.json_response({'error': 'No puedes desactivarte a ti mismo.'}, status=400)
        user['active'] = not user.get('active', True)
        user['updated'] = now_iso()
        save_users(users)
        return self.json_response({'ok': True, 'active': user['active']})

    def delete_user(self, user_id):
        current = require_admin(self)
        if not current:
            return
        users = load_users()
        user = next((u for u in users if u['id'] == user_id), None)
        if not user:
            return self.json_response({'error': 'Usuario no encontrado.'}, status=404)
        if user['id'] == current['id']:
            return self.json_response({'error': 'No puedes borrarte a ti mismo.'}, status=400)
        users = [u for u in users if u['id'] != user_id]
        save_users(users)
        return self.json_response({'ok': True})

    # ---------- multipart ----------
    def parse_form(self):
        content_type = self.headers.get('Content-Type', '')
        if 'multipart/form-data' not in content_type:
            return (False, 'Formato de envío inválido.')
        m = re.search(r'boundary=(.+)', content_type)
        if not m:
            return (False, 'Boundary no encontrado.')
        boundary = m.group(1).strip().strip('"').encode('utf-8')
        length = int(self.headers.get('Content-Length', 0))
        body = self.rfile.read(length)
        return self.parse_multipart_bytes(body, boundary)

    def parse_multipart_bytes(self, body: bytes, boundary: bytes):
        result = MultiDict()
        delimiter = b'--' + boundary
        parts = body.split(delimiter)
        for part in parts:
            part = part.strip()
            if not part or part == b'--':
                continue
            if part.endswith(b'--'):
                part = part[:-2].strip()
            headers_raw, sep, content = part.partition(b'\r\n\r\n')
            if not sep:
                continue
            header_lines = headers_raw.decode('utf-8', errors='ignore').split('\r\n')
            headers = {}
            for line in header_lines:
                if ':' in line:
                    k, v = line.split(':', 1)
                    headers[k.strip().lower()] = v.strip()
            dispo = headers.get('content-disposition', '')
            name_m = re.search(r'name="([^"]+)"', dispo)
            if not name_m:
                continue
            name = name_m.group(1)
            file_m = re.search(r'filename="([^"]*)"', dispo)
            content = content.rstrip(b'\r\n')
            if file_m and file_m.group(1):
                result[name] = UploadedFile(file_m.group(1), content)
            else:
                result[name] = content.decode('utf-8', errors='ignore')
        return result

    def save_uploaded_file(self, field):
        if not getattr(field, 'filename', None):
            return None
        original = Path(field.filename).name
        ext = Path(original).suffix.lower() or '.bin'
        filename = f"{slugify(Path(original).stem)}-{uuid4().hex[:8]}{ext}"
        target = UPLOAD_DIR / filename
        with target.open('wb') as f:
            f.write(field.content)
        return {'filename': original, 'url': f'/uploads/{filename}'}

    # ---------- utilities ----------
    def serve_file(self, path: Path, content_type: str):
        if not path.exists() or not path.is_file():
            return self.send_error(HTTPStatus.NOT_FOUND, 'No encontrado')
        data = path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header('Content-Type', content_type)
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def json_response(self, payload, status=200):
        data = json.dumps(payload, ensure_ascii=False).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def guess_type(self, name: str):
        ext = Path(name).suffix.lower()
        return {
            '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.png': 'image/png', '.webp': 'image/webp', '.gif': 'image/gif', '.svg': 'image/svg+xml'
        }.get(ext, 'application/octet-stream')

    def redirect(self, location: str):
        self.send_response(HTTPStatus.FOUND)
        self.send_header('Location', location)
        self.end_headers()

    def log_message(self, format, *args):
        return


if __name__ == '__main__':
    bootstrap_admin()
    httpd = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f'Servidor v2 listo en http://{HOST}:{PORT}')
    httpd.serve_forever()
