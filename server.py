"""TeleCMI Asset Portal server. Needs only Python 3.9+ (no extra packages).

  python server.py            this computer only
  python server.py --lan      also reachable from other computers on the office network
"""
import argparse, getpass, hashlib, hmac, io, json, os, re, secrets, socket, sqlite3, ssl, sys, threading, time, zipfile
from http import HTTPStatus
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlsplit

HERE = Path(__file__).resolve().parent
MAX_FILE = 20 * 1024 * 1024
SESSION_HOURS = 10
LOCK = threading.RLock()
SESSIONS, ONLINE, FAILS = {}, {}, {}
DATA = HERE / "data"
SUPER = "Super Admin"
ADMINS = ("Admin", SUPER)
# GitHub Codespaces: visitors arrive through GitHub's https forwarder, so they all look "local"
CLOUD = os.environ.get("CODESPACES") == "true"


class Err(Exception):
    def __init__(self, status, message, **extra):
        self.status, self.message, self.extra = status, message, extra


def db():
    c = sqlite3.connect(DATA / "portal.db", timeout=20)
    c.row_factory = sqlite3.Row
    return c


def query(sql, args=()):
    c = db()
    try:
        with c:
            cur = c.execute(sql, args)
            return [dict(r) for r in cur.fetchall()], cur.lastrowid
    finally:
        c.close()


def init():
    (DATA / "files").mkdir(parents=True, exist_ok=True)
    c = db()
    c.executescript("""
      create table if not exists users(name text primary key collate nocase, role text, salt text, hash text, created text);
      create table if not exists files(id integer primary key, name text, deleted integer default 0);
      create table if not exists versions(file_id integer, v integer, at real, by text, note text, counts text, size integer,
                                          primary key(file_id, v));
    """)
    with c:  # portals set up before the Super Admin role: the first Admin account becomes Super Admin
        if not c.execute("select 1 from users where role=?", (SUPER,)).fetchone():
            c.execute("update users set role=? where rowid=(select min(rowid) from users where role='Admin')", (SUPER,))
    c.close()


def pw_hash(password, salt):
    return hashlib.pbkdf2_hmac("sha256", password.encode(), bytes.fromhex(salt), 200_000).hex()


def check_credentials_format(name, password):
    if not re.fullmatch(r"[\w .@-]{3,40}", name or ""):
        raise Err(400, "Username: 3 to 40 letters, numbers, spaces, . _ @ -")
    if not 8 <= len(password or "") <= 200:
        raise Err(400, "Password needs at least 8 characters.")


def create_user(name, password, role):
    check_credentials_format(name, password)
    if role not in ("User",) + ADMINS:
        raise Err(400, "Unknown role.")
    salt = secrets.token_hex(16)
    try:
        query("insert into users values(?,?,?,?,?)", (name, role, salt, pw_hash(password, salt), time.strftime("%d-%m-%Y")))
    except sqlite3.IntegrityError:
        raise Err(400, "That username already exists.")


def counts_header(value):
    try:
        data = json.loads(value or "{}")
        return json.dumps({str(k)[:60]: int(v) for k, v in list(data.items())[:60]})
    except (ValueError, TypeError, AttributeError):
        return "{}"


def check_xlsx(body):
    try:
        with zipfile.ZipFile(io.BytesIO(body)) as z:
            if "xl/workbook.xml" not in z.namelist() or sum(i.file_size for i in z.infolist()) > 200 * 1024 * 1024:
                raise ValueError
    except (zipfile.BadZipFile, ValueError):
        raise Err(400, "That is not a valid .xlsx file.")


def version_path(file_id, v):
    return DATA / "files" / str(int(file_id)) / f"v{int(v):05d}.xlsx"


def latest(file_id):
    rows, _ = query("select v.*, f.name from versions v join files f on f.id=v.file_id "
                    "where f.id=? and f.deleted=0 order by v.v desc limit 1", (file_id,))
    if not rows:
        raise Err(404, "File not found.")
    return rows[0]


def add_version(file_id, v, body, user, note, counts):
    """Every version is a new file on disk; nothing is ever overwritten."""
    path = version_path(file_id, v)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_bytes(body)
    os.replace(tmp, path)
    query("insert into versions values(?,?,?,?,?,?,?)", (file_id, v, time.time(), user, note[:200], counts, len(body)))


def others_online(file_id, me):
    now = time.time()
    return sorted({name for (fid, name), seen in ONLINE.items() if fid == file_id and now - seen < 25 and name != me})


class Handler(BaseHTTPRequestHandler):
    server_version = "AssetPortal"
    sys_version = ""
    timeout = 60

    def log_message(self, fmt, *args):
        if "/api/ping" not in self.path:
            super().log_message(fmt, *args)

    # ----- plumbing -----
    def send(self, status, body=b"", ctype="application/json", headers=()):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        for k, v in headers:
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def json(self, data, status=200, headers=()):
        self.send(status, json.dumps(data).encode(), headers=headers)

    def token(self):
        cookie = SimpleCookie(self.headers.get("Cookie", ""))
        return cookie["session"].value if "session" in cookie else ""

    def user(self, admin=False, super_admin=False):
        with LOCK:
            s = SESSIONS.get(self.token())
            if not s or s["until"] < time.time():
                raise Err(401, "Please log in.")
            rows, _ = query("select name, role from users where name=?", (s["name"],))
        if not rows:
            raise Err(401, "Please log in.")
        if super_admin and rows[0]["role"] != SUPER:
            raise Err(403, "Only the Super Admin can do this.")
        if admin and rows[0]["role"] not in ADMINS:
            raise Err(403, "Only an Admin can do this.")
        return rows[0]

    def body(self, limit):
        try:
            n = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            raise Err(400, "Bad request.")
        if n < 0 or n > limit:
            raise Err(413, "The file is too large (20 MB limit).")
        return self.rfile.read(n)

    def payload(self):
        try:
            data = json.loads(self.body(10_000) or b"{}")
        except ValueError:
            raise Err(400, "Bad request.")
        if not isinstance(data, dict):
            raise Err(400, "Bad request.")
        return {k: str(v) for k, v in data.items()}

    def start_session(self, name):
        token = secrets.token_urlsafe(32)
        with LOCK:
            SESSIONS[token] = {"name": name, "until": time.time() + SESSION_HOURS * 3600}
        secure = "; Secure" if self.server.tls or CLOUD else ""
        return [("Set-Cookie", f"session={token}; HttpOnly; SameSite=Strict; Path=/{secure}")]

    def dispatch(self, method):
        try:
            url = urlsplit(self.path)
            q = {k: v[0] for k, v in parse_qs(url.query).items()}
            # other websites cannot add this header, so they cannot act with your login
            if method != "GET" and self.headers.get("X-Portal") != "1":
                raise Err(403, "Request refused.")
            self.route(method, url.path, q)
        except Err as e:
            self.close_connection = True
            self.json({"error": e.message, **e.extra}, e.status)
        except (BrokenPipeError, ConnectionResetError):
            pass
        except Exception as e:  # keep the server running and tell the user
            self.log_error("%r", e)
            self.close_connection = True
            self.json({"error": "The server hit a problem. See the server window."}, 500)

    def do_GET(self): self.dispatch("GET")
    def do_POST(self): self.dispatch("POST")
    def do_PUT(self): self.dispatch("PUT")
    def do_DELETE(self): self.dispatch("DELETE")

    # ----- routes -----
    def route(self, method, path, q):
        local = not CLOUD and self.client_address[0] in ("127.0.0.1", "::1")
        if method == "GET" and path in ("/", "/index.html"):
            return self.send(200, (HERE / "app.html").read_bytes(), "text/html; charset=utf-8")
        if method == "GET" and path == "/api/state":
            has_users = bool(query("select 1 from users limit 1")[0])
            try:
                me = self.user()
            except Err:
                me = None
            return self.json({"setup": not has_users, "canSetup": local, "user": me})
        if method == "POST" and path == "/api/setup":
            data = self.payload()
            with LOCK:
                if query("select 1 from users limit 1")[0]:
                    raise Err(403, "The Super Admin account already exists.")
                if not local:
                    raise Err(403, "Create the Super Admin on the server computer itself.")
                create_user(data.get("name", "").strip(), data.get("password", ""), SUPER)
            return self.json({"ok": True}, headers=self.start_session(data["name"].strip()))
        if method == "POST" and path == "/api/login":
            data = self.payload()
            name, ip = data.get("name", "").strip(), self.client_address[0]
            key = (ip, name.lower())
            with LOCK:
                recent = [t for t in FAILS.get(key, []) if time.time() - t < 300]
                if len(recent) >= 5:
                    raise Err(429, "Too many wrong passwords. Wait 5 minutes.")
            rows, _ = query("select * from users where name=?", (name,))
            u = rows[0] if rows else None
            digest = pw_hash(data.get("password", "")[:200], u["salt"] if u else "00")
            if not u or not hmac.compare_digest(digest, u["hash"]):
                with LOCK:
                    FAILS[key] = recent + [time.time()]
                raise Err(401, "Wrong username or password.")
            return self.json({"user": {"name": u["name"], "role": u["role"]}}, headers=self.start_session(u["name"]))
        if method == "POST" and path == "/api/logout":
            with LOCK:
                SESSIONS.pop(self.token(), None)
            return self.json({"ok": True})

        me = self.user()
        if path == "/api/users":
            if method == "GET":
                self.user(admin=True)
                return self.json(query("select name, role, created from users order by name")[0])
            if method == "POST":
                self.user(admin=True)
                data = self.payload()
                role = data.get("role", "User")
                if role != "User" and me["role"] != SUPER:
                    raise Err(403, "Only the Super Admin can create Admin logins.")
                create_user(data.get("name", "").strip(), data.get("password", ""), role)
                return self.json({"ok": True})
        m = re.fullmatch(r"/api/users/(.+)", path)
        if m:
            from urllib.parse import unquote
            self.user(admin=True)
            name = unquote(m[1])
            target = query("select role from users where name=?", (name,))[0]
            if not target:
                raise Err(404, "Login not found.")
            if target[0]["role"] != "User" and me["role"] != SUPER:
                raise Err(403, "Only the Super Admin can change Admin logins.")
            if method == "PUT":
                data = self.payload()
                check_credentials_format("abc", data.get("password", ""))
                salt = secrets.token_hex(16)
                query("update users set salt=?, hash=? where name=?", (salt, pw_hash(data["password"], salt), name))
            elif method == "DELETE":
                if name.lower() == me["name"].lower():
                    raise Err(400, "You cannot remove your own login.")
                query("delete from users where name=?", (name,))
            else:
                raise Err(405, "Not allowed.")
            with LOCK:  # signed-in sessions of that account end now
                for t, s in list(SESSIONS.items()):
                    if s["name"].lower() == name.lower() and t != self.token():
                        del SESSIONS[t]
            return self.json({"ok": True})

        # removing a file only hides it; the Super Admin can see and bring back removed files
        if path == "/api/removed" and method == "GET":
            self.user(super_admin=True)
            return self.json(query("""select f.id, f.name, v.v, v.at, v.by from files f join versions v on v.file_id=f.id
                                      where f.deleted=1 and v.v=(select max(v) from versions where file_id=f.id)
                                      order by v.at desc""")[0])
        m = re.fullmatch(r"/api/removed/(\d{1,9})", path)
        if m and method == "POST":
            self.user(super_admin=True)
            query("update files set deleted=0 where id=?", (int(m[1]),))
            return self.json({"ok": True})

        if path == "/api/files":
            if method == "GET":
                rows, _ = query("""select f.id, f.name, v.v, v.at, v.by, v.counts from files f join versions v on v.file_id=f.id
                                   where f.deleted=0 and v.v=(select max(v) from versions where file_id=f.id)
                                   order by v.at desc""")
                for r in rows:
                    r["counts"] = json.loads(r["counts"])
                    with LOCK:
                        r["online"] = others_online(r["id"], me["name"])
                return self.json(rows)
            if method == "POST":
                body = self.body(MAX_FILE)
                check_xlsx(body)
                name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", q.get("name", "workbook.xlsx"))[-150:]
                with LOCK:
                    _, file_id = query("insert into files(name) values(?)", (name,))
                    add_version(file_id, 1, body, me["name"], "Uploaded", counts_header(self.headers.get("X-Counts")))
                return self.json({"id": file_id, "v": 1})
        m = re.fullmatch(r"/api/files/(\d{1,9})(/versions|/ping)?", path)
        if m:
            fid, sub = int(m[1]), m[2]
            head = latest(fid)
            if sub == "/versions" and method == "GET":
                rows, _ = query("select v, at, by, note, size from versions where file_id=? order by v desc", (fid,))
                return self.json(rows)
            if sub == "/ping" and method == "GET":
                with LOCK:
                    ONLINE[(fid, me["name"])] = time.time()
                    online = others_online(fid, me["name"])
                return self.json({"v": head["v"], "by": head["by"], "online": online, "role": me["role"]})
            if not sub and method == "GET":
                try:
                    v = int(q.get("v", head["v"]))
                except ValueError:
                    raise Err(400, "Bad request.")
                p = version_path(fid, v)
                if not p.is_file():
                    raise Err(404, "That version does not exist.")
                return self.send(200, p.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                 [("X-Version", str(v)), ("X-Name", quote(head["name"]))])
            if not sub and method == "PUT":
                body = self.body(MAX_FILE)
                check_xlsx(body)
                with LOCK:  # one save at a time; a save made on an old copy is refused
                    head = latest(fid)
                    if q.get("base") != str(head["v"]):
                        raise Err(409, f"{head['by']} saved a newer version.", v=head["v"], by=head["by"])
                    v = head["v"] + 1
                    add_version(fid, v, body, me["name"], q.get("note", "Saved"), counts_header(self.headers.get("X-Counts")))
                return self.json({"v": v})
            if not sub and method == "DELETE":
                self.user(super_admin=True)
                query("update files set deleted=1 where id=?", (fid,))  # copies stay on disk
                return self.json({"ok": True})
        raise Err(404, "Not found.")


def first_admin():
    """In Codespaces the Super Admin is typed in the terminal, not on the web page."""
    if query("select 1 from users limit 1")[0]:
        return
    if not sys.stdin.isatty():
        sys.exit("No Super Admin yet. Run 'python3 server.py' in a terminal to create one.")
    print("\nCreate the Super Admin login (the password is not shown while you type).")
    while True:
        name = input("  Super Admin username: ").strip()
        password = getpass.getpass("  Password (8 or more characters): ")
        if password != getpass.getpass("  Type the password again: "):
            print("  The passwords do not match.")
            continue
        try:
            return create_user(name, password, SUPER)
        except Err as e:
            print("  " + e.message)


def lan_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("10.255.255.255", 1))
        return s.getsockname()[0]
    except OSError:
        return "this-computer-ip"
    finally:
        s.close()


def main():
    global DATA
    ap = argparse.ArgumentParser(description="TeleCMI Asset Portal")
    ap.add_argument("--lan", action="store_true", help="let other computers on the network connect")
    ap.add_argument("--port", type=int, default=8000)
    ap.add_argument("--data", default=str(HERE.parent / "asset-portal-data" if CLOUD else HERE / "data"), help="folder for accounts and saved files")
    ap.add_argument("--cert", help="TLS certificate file (turns on https)")
    ap.add_argument("--key", help="TLS key file")
    args = ap.parse_args()
    DATA = Path(args.data).resolve()
    init()
    if CLOUD:
        first_admin()
    for row in query("select name from users where role=?", (SUPER,))[0]:
        print(f"Super Admin login: {row['name']}")
    srv = ThreadingHTTPServer(("0.0.0.0" if args.lan else "127.0.0.1", args.port), Handler)
    srv.tls = bool(args.cert)
    if args.cert:
        ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        ctx.load_cert_chain(args.cert, args.key)
        srv.socket = ctx.wrap_socket(srv.socket, server_side=True)
    scheme = "https" if args.cert else "http"
    print(f"\nAsset Portal is running.\n  On this computer : {scheme}://localhost:{args.port}")
    if args.lan:
        print(f"  For other users  : {scheme}://{lan_ip()}:{args.port}")
    print(f"  Saved files are in: {DATA}\nKeep this window open. Press Ctrl+C to stop.\n", flush=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()