import os
import io
import sqlite3
import datetime

from flask import Flask, request, jsonify, render_template, send_file
from werkzeug.utils import secure_filename
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
import requests as req
from PIL import Image as PImage

BASE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(BASE, "data.db")
UPLOAD_DIR = os.path.join(BASE, "static", "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

app = Flask(__name__)


# ---------- helpers ----------
def now():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M")


def get_db():
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    return conn


def init_db():
    conn = get_db()
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS kits (
            kit_id          TEXT PRIMARY KEY,
            kit_name        TEXT NOT NULL,
            kit_class       TEXT,
            use_case        TEXT,
            description     TEXT,
            robot_required  TEXT,
            support_status  TEXT,
            published_price REAL,
            price_currency  TEXT,
            publish_on_site TEXT,
            notes           TEXT,
            created_at      TEXT,
            updated_at      TEXT
        );
        CREATE TABLE IF NOT EXISTS items (
            item_id        TEXT PRIMARY KEY,
            kit_id         TEXT NOT NULL,
            item_name      TEXT NOT NULL,
            category       TEXT,
            qty            REAL DEFAULT 1,
            landed_cost    REAL,
            cost_ccy       TEXT,
            supplier       TEXT,
            image_url      TEXT,
            notes          TEXT,
            created_at     TEXT,
            updated_at     TEXT,
            FOREIGN KEY(kit_id) REFERENCES kits(kit_id)
        );
        CREATE TABLE IF NOT EXISTS settings (
            key   TEXT PRIMARY KEY,
            value TEXT
        );
        """
    )
    # migrations for already-created databases
    icols = [r[1] for r in conn.execute("PRAGMA table_info(items)")]
    if "cost_ccy" not in icols:
        conn.execute("ALTER TABLE items ADD COLUMN cost_ccy TEXT")
    kcols = [r[1] for r in conn.execute("PRAGMA table_info(kits)")]
    if "price_currency" not in kcols:
        conn.execute("ALTER TABLE kits ADD COLUMN price_currency TEXT")
    if not conn.execute("SELECT 1 FROM settings WHERE key='fx_rate'").fetchone():
        conn.execute("INSERT INTO settings(key,value) VALUES('fx_rate','7.2')")
    # migration: allow items.kit_id to be NULL (standalone items)
    iinfo = conn.execute("PRAGMA table_info(items)").fetchall()
    kit_col = next((r for r in iinfo if r[1] == "kit_id"), None)
    if kit_col and kit_col[3] == 1:  # notnull flag == 1 means NOT NULL
        conn.execute("ALTER TABLE items RENAME TO items_old")
        conn.execute(
            """
            CREATE TABLE items (
                item_id        TEXT PRIMARY KEY,
                kit_id         TEXT,
                item_name      TEXT NOT NULL,
                category       TEXT,
                qty            REAL DEFAULT 1,
                landed_cost    REAL,
                cost_ccy       TEXT,
                supplier       TEXT,
                image_url      TEXT,
                notes          TEXT,
                created_at     TEXT,
                updated_at     TEXT,
                FOREIGN KEY(kit_id) REFERENCES kits(kit_id)
            );
            """
        )
        conn.execute(
            """INSERT INTO items (item_id, kit_id, item_name, category, qty, landed_cost,
               cost_ccy, supplier, image_url, notes, created_at, updated_at)
               SELECT item_id, kit_id, item_name, category, qty, landed_cost,
                      cost_ccy, supplier, image_url, notes, created_at, updated_at
               FROM items_old"""
        )
        conn.execute("DROP TABLE items_old")
    conn.commit()
    conn.close()


def get_fx():
    conn = get_db()
    r = conn.execute("SELECT value FROM settings WHERE key='fx_rate'").fetchone()
    conn.close()
    try:
        return float(r["value"]) if r else 7.2
    except Exception:
        return 7.2


def convert(amount, frm, to, fx):
    if amount is None:
        return None
    if frm == to:
        return amount
    if to == "元" and frm == "USD":
        return amount * fx
    if to == "USD" and frm == "元":
        return amount / fx
    return amount


def used_kit_nums():
    conn = get_db()
    rows = conn.execute(
        "SELECT CAST(SUBSTR(kit_id,6) AS INTEGER) AS n FROM kits WHERE kit_id LIKE 'KIT-%'"
    ).fetchall()
    conn.close()
    return {int(r["n"]) for r in rows if r["n"] is not None}


def used_item_nums():
    conn = get_db()
    rows = conn.execute(
        "SELECT CAST(SUBSTR(item_id,5) AS INTEGER) AS n FROM items WHERE item_id LIKE 'ITM-%'"
    ).fetchall()
    conn.close()
    return {int(r["n"]) for r in rows if r["n"] is not None}


def next_kit_id():
    """找最小空闲正整数 —— 删掉的号会被复用（如删掉 001 后新建仍是 001）"""
    used = used_kit_nums()
    n = 1
    while n in used:
        n += 1
    return f"KIT-{n:03d}"


def next_item_id():
    used = used_item_nums()
    n = 1
    while n in used:
        n += 1
    return f"ITM-{n:04d}"


def normalize_kit_id(raw):
    """把用户手填内容统一成 KIT-00N 格式；非法/空返回 None"""
    if raw is None:
        return None
    s = str(raw).strip().upper().replace("KIT-", "").replace("KIT", "")
    s = "".join(ch for ch in s if ch.isdigit())
    if not s:
        return None
    return f"KIT-{int(s):03d}"


def normalize_item_id(raw):
    if raw is None:
        return None
    s = str(raw).strip().upper().replace("ITM-", "").replace("ITM", "")
    s = "".join(ch for ch in s if ch.isdigit())
    if not s:
        return None
    return f"ITM-{int(s):04d}"


# ---------- meta (dropdowns) ----------
META = {
    "kit_class": ["Complete cell", "Tool kit", "Software kit", "Add-on", "Spare parts"],
    "robot_required": ["Yes", "No", "Included"],
    "support_status": [
        "Supported — production",
        "Supported — beta",
        "In development",
        "Roadmap",
        "Not supported",
    ],
    "publish_on_site": ["Yes", "No"],
    "category": [
        "Robot arm",
        "End effector",
        "Camera / 3D vision",
        "Mounting & structure",
        "Robot base",
        "Linear motion / 7th axis",
        "Edge compute",
        "PLC & control",
        "Pneumatics & vacuum",
        "Process tool",
        "Cable & accessory",
        "Consumable",
        "Software licence",
        "Service",
    ],
}


# ---------- API ----------
@app.route("/")
def index():
    return render_template("index.html", meta=META)


@app.route("/api/meta")
def meta():
    return jsonify(META)


@app.route("/api/next_ids")
def next_ids():
    return jsonify({"kit_id": next_kit_id(), "item_id": next_item_id()})


@app.route("/api/kits")
def list_kits():
    conn = get_db()
    kits = [dict(r) for r in conn.execute("SELECT * FROM kits ORDER BY kit_id").fetchall()]
    items = conn.execute("SELECT * FROM items").fetchall()
    conn.close()
    fx = get_fx()
    # roll-ups (cost converted into each kit's own price currency)
    by_kit = {}
    for it in items:
        it = dict(it)
        kit = next((k for k in kits if k["kit_id"] == it["kit_id"]), None)
        kprice_ccy = (kit or {}).get("price_currency") or "USD"
        cost_ccy = it["cost_ccy"] or "元"
        qty = it["qty"] or 0
        cost = it["landed_cost"] or 0
        c = convert(cost, cost_ccy, kprice_ccy, fx)
        d = by_kit.setdefault(it["kit_id"], {"lines": 0, "cost": 0.0})
        d["lines"] += 1
        d["cost"] += qty * c
    for k in kits:
        kprice_ccy = k["price_currency"] or "USD"
        d = by_kit.get(k["kit_id"], {"lines": 0, "cost": 0.0})
        bom_cost = d["cost"]
        pub = k["published_price"] or 0
        k["price_currency"] = kprice_ccy
        k["_lines"] = d["lines"]
        k["_bom_cost"] = round(bom_cost, 2)
        k["_profit"] = round(pub - bom_cost, 2)
        k["_gm"] = round((pub - bom_cost) / pub * 100, 1) if pub else None
    return jsonify(kits)


@app.route("/api/kits", methods=["POST"])
def create_kit():
    data = request.get_json(silent=True) or {}
    kit_id = normalize_kit_id(data.get("kit_id"))
    conn = get_db()
    if kit_id and conn.execute("SELECT 1 FROM kits WHERE kit_id=?", (kit_id,)).fetchone():
        conn.close()
        return jsonify({"error": f"套件编号 {kit_id} 已存在"}), 409
    if not kit_id:
        kit_id = next_kit_id()
    ts = now()
    conn.execute(
        """INSERT INTO kits (kit_id, kit_name, kit_class, use_case, description,
           robot_required, support_status, published_price, price_currency, publish_on_site, notes, created_at, updated_at)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        (
            kit_id,
            data.get("kit_name", ""),
            data.get("kit_class"),
            data.get("use_case"),
            data.get("description"),
            data.get("robot_required"),
            data.get("support_status"),
            data.get("published_price") or None,
            data.get("price_currency") or "USD",
            data.get("publish_on_site"),
            data.get("notes"),
            ts,
            ts,
        ),
    )
    conn.commit()
    conn.close()
    return jsonify({"kit_id": kit_id}), 201


@app.route("/api/kits/<kit_id>", methods=["PUT"])
def update_kit(kit_id):
    data = request.get_json(silent=True) or {}
    new_id = normalize_kit_id(data.get("kit_id"))
    conn = get_db()
    if new_id and new_id != kit_id:
        if conn.execute("SELECT 1 FROM kits WHERE kit_id=?", (new_id,)).fetchone():
            conn.close()
            return jsonify({"error": f"套件编号 {new_id} 已存在"}), 409
        # 改号：同步更新其下元件的 kit_id，保持归属一致
        conn.execute("UPDATE items SET kit_id=? WHERE kit_id=?", (new_id, kit_id))
        conn.execute("UPDATE kits SET kit_id=? WHERE kit_id=?", (new_id, kit_id))
        conn.commit()
        kit_id = new_id
    fields = ["kit_name", "kit_class", "use_case", "description",
              "robot_required", "support_status", "published_price",
              "price_currency", "publish_on_site", "notes"]
    sets = ", ".join(f"{f}=?" for f in fields)
    vals = [data.get(f) for f in fields]
    vals.append(now())
    vals.append(kit_id)
    conn.execute(f"UPDATE kits SET {sets}, updated_at=? WHERE kit_id=?", vals)
    conn.commit()
    conn.close()
    return jsonify({"ok": True, "kit_id": kit_id})


@app.route("/api/kits/<kit_id>", methods=["DELETE"])
def delete_kit(kit_id):
    conn = get_db()
    conn.execute("DELETE FROM items WHERE kit_id=?", (kit_id,))
    conn.execute("DELETE FROM kits WHERE kit_id=?", (kit_id,))
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/items")
def list_items():
    kit_id = request.args.get("kit_id")
    standalone = request.args.get("standalone") == "1"
    conn = get_db()
    if standalone:
        rows = conn.execute(
            "SELECT * FROM items WHERE kit_id IS NULL OR kit_id='' ORDER BY item_id"
        ).fetchall()
    elif kit_id:
        rows = conn.execute(
            "SELECT * FROM items WHERE kit_id=? ORDER BY item_id", (kit_id,)
        ).fetchall()
    else:
        rows = conn.execute("SELECT * FROM items ORDER BY kit_id, item_id").fetchall()
    conn.close()
    out = []
    for r in rows:
        r = dict(r)
        qty = r["qty"] or 0
        cost = r["landed_cost"] or 0
        r["_line_cost"] = round(qty * cost, 2)
        out.append(r)
    return jsonify(out)


@app.route("/api/items", methods=["POST"])
def create_item():
    data = request.get_json(silent=True) or {}
    item_id = normalize_item_id(data.get("item_id"))
    conn = get_db()
    if item_id and conn.execute("SELECT 1 FROM items WHERE item_id=?", (item_id,)).fetchone():
        conn.close()
        return jsonify({"error": f"元件编号 {item_id} 已存在"}), 409
    if not item_id:
        item_id = next_item_id()
    ts = now()
    conn.execute(
        """INSERT INTO items (item_id, kit_id, item_name, category, qty, landed_cost,
           cost_ccy, supplier, image_url, notes, created_at, updated_at)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
        (
            item_id,
            data.get("kit_id"),
            data.get("item_name", ""),
            data.get("category"),
            data.get("qty") if data.get("qty") not in (None, "") else 1,
            data.get("landed_cost") or None,
            data.get("cost_ccy") or "元",
            data.get("supplier"),
            data.get("image_url"),
            data.get("notes"),
            ts,
            ts,
        ),
    )
    conn.commit()
    conn.close()
    return jsonify({"item_id": item_id}), 201


@app.route("/api/items/<item_id>", methods=["PUT"])
def update_item(item_id):
    data = request.get_json(silent=True) or {}
    new_id = normalize_item_id(data.get("item_id"))
    conn = get_db()
    if new_id and new_id != item_id:
        if conn.execute("SELECT 1 FROM items WHERE item_id=?", (new_id,)).fetchone():
            conn.close()
            return jsonify({"error": f"元件编号 {new_id} 已存在"}), 409
        conn.execute("UPDATE items SET item_id=? WHERE item_id=?", (new_id, item_id))
        conn.commit()
        item_id = new_id
    fields = ["kit_id", "item_name", "category", "qty", "landed_cost",
              "cost_ccy", "supplier", "image_url", "notes"]
    sets = ", ".join(f"{f}=?" for f in fields)
    vals = [data.get(f) for f in fields]
    vals.append(now())
    vals.append(item_id)
    conn.execute(f"UPDATE items SET {sets}, updated_at=? WHERE item_id=?", vals)
    conn.commit()
    conn.close()
    return jsonify({"ok": True, "item_id": item_id})


@app.route("/api/items/<item_id>", methods=["DELETE"])
def delete_item(item_id):
    conn = get_db()
    conn.execute("DELETE FROM items WHERE item_id=?", (item_id,))
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/settings")
def get_settings():
    return jsonify({"fx_rate": get_fx()})


@app.route("/api/settings", methods=["PUT"])
def put_settings():
    data = request.get_json(silent=True) or {}
    v = data.get("fx_rate")
    if v is not None:
        try:
            f = float(v)
        except Exception:
            f = None
        if f:
            conn = get_db()
            conn.execute(
                "INSERT INTO settings(key,value) VALUES('fx_rate',?) "
                "ON CONFLICT(key) DO UPDATE SET value=?",
                (str(f), str(f)),
            )
            conn.commit()
            conn.close()
    return jsonify({"fx_rate": get_fx()})


@app.route("/api/upload", methods=["POST"])
def upload():
    f = request.files.get("file")
    if not f:
        return jsonify({"error": "no file"}), 400
    ext = os.path.splitext(secure_filename(f.filename))[1].lower()
    if ext not in (".png", ".jpg", ".jpeg", ".gif", ".webp"):
        ext = ".png"
    name = datetime.datetime.now().strftime("%Y%m%d%H%M%S") + os.urandom(3).hex() + ext
    f.save(os.path.join(UPLOAD_DIR, name))
    return jsonify({"url": "/static/uploads/" + name})


@app.route("/api/export")
def export():
    conn = get_db()
    kits = [dict(r) for r in conn.execute("SELECT * FROM kits ORDER BY kit_id").fetchall()]
    items = [dict(r) for r in conn.execute("SELECT * FROM items ORDER BY kit_id, item_id").fetchall()]
    conn.close()
    fx = get_fx()

    # roll-ups (cost converted into each kit's own price currency)
    by_kit = {}
    for it in items:
        kprice_ccy = next((k["price_currency"] or "USD" for k in kits if k["kit_id"] == it["kit_id"]), "USD")
        cost_ccy = it["cost_ccy"] or "元"
        qty = it["qty"] or 0
        c = convert(it["landed_cost"] or 0, cost_ccy, kprice_ccy, fx)
        d = by_kit.setdefault(it["kit_id"], {"lines": 0, "cost": 0.0})
        d["lines"] += 1
        d["cost"] += qty * c

    wb = openpyxl.Workbook()
    head_fill = PatternFill("solid", fgColor="2F6FED")
    head_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="E6E8EB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ---- Kit_Master sheet ----
    ws1 = wb.active
    ws1.title = "Kit_Master"
    h1 = ["Kit ID", "Kit name", "Kit class", "Use case", "Description (website)",
          "Robot required?", "ORNA support status", "Lines in BOM",
          "BOM landed cost", "Published kit price", "Kit gross profit", "Kit GM %",
          "Price ccy", "Publish on site", "Notes"]
    ws1.append(h1)
    for k in kits:
        d = by_kit.get(k["kit_id"], {"lines": 0, "cost": 0.0})
        pub = k["published_price"] or 0
        kprice_ccy = k["price_currency"] or "USD"
        gm = round((pub - d["cost"]) / pub * 100, 1) if pub else None
        ws1.append([
            k["kit_id"], k["kit_name"], k["kit_class"], k["use_case"], k["description"],
            k["robot_required"], k["support_status"], d["lines"],
            round(d["cost"], 2), pub, round(pub - d["cost"], 2), gm,
            kprice_ccy, k["publish_on_site"], k["notes"],
        ])

    # ---- Kit_BOM sheet (with embedded photos) ----
    ws2 = wb.create_sheet("Kit_BOM")
    h2 = ["Item ID", "Kit ID", "Item name", "Category", "Qty",
          "Landed cost / unit", "Supplier", "Image URL", "Cost ccy", "Notes", "图片"]
    ws2.append(h2)
    for it in items:
        ws2.append([
            it["item_id"], it["kit_id"], it["item_name"], it["category"], it["qty"] or 0,
            it["landed_cost"], it["supplier"], it["image_url"], it["cost_ccy"] or "元",
            it["notes"], "",
        ])

    # styling
    for ws in (ws1, ws2):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=c)
            cell.fill = head_fill
            cell.font = head_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        for row in ws.iter_rows():
            for cell in row:
                cell.border = border
        for col in ws.columns:
            width = max((len(str(c.value)) for c in col if c.value not in (None, "")), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 48)
        ws.freeze_panes = "A2"

    # embed photos in the last column of Kit_BOM (用 PIL 缩放，保持原始比例，清晰可见)
    img_col = get_column_letter(ws2.max_column)
    THUMB = 96  # 目标最大边长(px)
    ws2.column_dimensions[img_col].width = THUMB / 7.0 + 2
    for r, it in enumerate(items, start=2):
        url = it["image_url"]
        if not url:
            continue
        data = _load_image(url)
        if not data:
            continue
        try:
            im = PImage.open(io.BytesIO(data))
            im.thumbnail((THUMB, THUMB))
            buf = io.BytesIO()
            im.save(buf, format="PNG")
            img = XLImage(buf)
            ws2.add_image(img, f"{img_col}{r}")
            ws2.row_dimensions[r].height = THUMB + 6
        except Exception:
            pass

    name = request.args.get("name")
    if not name:
        name = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    if not name.lower().endswith(".xlsx"):
        name += ".xlsx"

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True,
                     download_name=name)


def _load_image(url):
    try:
        if url.startswith("/static/"):
            p = os.path.join(BASE, url.lstrip("/"))
            if os.path.exists(p):
                return open(p, "rb").read()
        elif url.startswith("http"):
            r = req.get(url, timeout=10, headers={"User-Agent": "Mozilla/5.0"})
            if r.ok and r.headers.get("content-type", "").startswith("image"):
                return r.content
    except Exception:
        return None
    return None


if __name__ == "__main__":
    init_db()
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
