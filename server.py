from flask import Flask, request, render_template_string, jsonify
import win32print
import requests as http
import os
import threading
import webbrowser
from dotenv import load_dotenv

load_dotenv()

app = Flask(__name__)

PRINTER_NAME = os.getenv("PRINTER_NAME", "ZDesigner GX420d")
API_URL      = os.getenv("API_URL", "").rstrip("/")
EMAIL        = os.getenv("EMAIL", "")
PASSWORD     = os.getenv("PASSWORD", "")

_token = None

# ---------------------------------------------------------------------------
# Auth — read-only API access (login + GET only, never modifies data)
# ---------------------------------------------------------------------------

def login():
    global _token
    resp = http.post(f"{API_URL}/api/auth/login", json={"email": EMAIL, "password": PASSWORD}, timeout=10)
    resp.raise_for_status()
    _token = resp.json()["token"]


def auth_headers():
    if not _token:
        login()
    return {"Authorization": f"Bearer {_token}"}


def api_get(path):
    """Read-only GET with auto-relogin on 401. Never writes to the API."""
    global _token
    for attempt in range(2):
        resp = http.get(f"{API_URL}{path}", headers=auth_headers(), timeout=30)
        if resp.status_code == 401 and attempt == 0:
            login()
            continue
        resp.raise_for_status()
        return resp.json()

# ---------------------------------------------------------------------------
# ZPL
# ---------------------------------------------------------------------------

CONFIG = (
    "CT~~CD,~CC^~CT~\n"
    "^XA~TA000~JSN^LT0^MNW^MTD^PON^PMN^LH0,0^JMA^PR5,5~SD15^JUS^LRN^CI0^XZ\n"
)


def sanitize(value: str) -> str:
    return value.replace("^", "").replace("~", "")


def single_block(bv: str, cm: str, rs: str, qty: int) -> str:
    lx = 20 if len(bv) > 9 else 30
    return (
        "^XA\n"
        "^MMT\n"
        "^PW609\n"
        "^LL0233\n"
        "^LS0\n"
        f"^FO{lx},8^BY2\n"
        "^BCN,80,N,N,N\n"
        f"^FD{bv}^FS\n"
        f"^FT0,131^A@N,34,33,TT0003M_^FB304,1,,C^FH\\^CI17^F8^FD{bv}^FS^CI0\n"
        f"^FT0,167^A@N,24,24,TT0003M_^FB304,1,,C^FH\\^CI17^F8^FD{cm}^FS^CI0\n"
        f"^FT0,199^A@N,34,33,TT0003M_^FB304,1,,C^FH\\^CI17^F8^FD{rs}^FS^CI0\n"
        f"^PQ{qty},0,1,Y^XZ\n"
    )


def double_block(bv: str, cm: str, rs: str, qty: int) -> str:
    lx = 20 if len(bv) > 9 else 30
    rx = 325 if len(bv) > 9 else 335
    return (
        "^XA\n"
        "^MMT\n"
        "^PW609\n"
        "^LL0233\n"
        "^LS0\n"
        f"^FO{lx},8^BY2\n"
        "^BCN,80,N,N,N\n"
        f"^FD{bv}^FS\n"
        f"^FT0,131^A@N,34,33,TT0003M_^FB304,1,,C^FH\\^CI17^F8^FD{bv}^FS^CI0\n"
        f"^FT0,167^A@N,24,24,TT0003M_^FB304,1,,C^FH\\^CI17^F8^FD{cm}^FS^CI0\n"
        f"^FT0,199^A@N,34,33,TT0003M_^FB304,1,,C^FH\\^CI17^F8^FD{rs}^FS^CI0\n"
        f"^FO{rx},8^BY2\n"
        "^BCN,80,N,N,N\n"
        f"^FD{bv}^FS\n"
        f"^FT305,131^A@N,34,33,TT0003M_^FB304,1,,C^FH\\^CI17^F8^FD{bv}^FS^CI0\n"
        f"^FT305,167^A@N,24,24,TT0003M_^FB304,1,,C^FH\\^CI17^F8^FD{cm}^FS^CI0\n"
        f"^FT305,199^A@N,34,33,TT0003M_^FB304,1,,C^FH\\^CI17^F8^FD{rs}^FS^CI0\n"
        f"^PQ{qty},0,1,Y^XZ\n"
    )


def build_zpl(barcode_value: str, rs_value: str, car_model: str, copies: int) -> str:
    bv = sanitize(barcode_value)
    rs = sanitize(rs_value)
    cm = sanitize(car_model)
    pairs     = copies // 2
    remainder = copies % 2
    zpl = CONFIG
    if pairs > 0:
        zpl += double_block(bv, cm, rs, pairs)
    if remainder:
        zpl += single_block(bv, cm, rs, 1)
    return zpl


def send_to_printer(zpl: str) -> None:
    printer = win32print.OpenPrinter(PRINTER_NAME)
    try:
        win32print.StartDocPrinter(printer, 1, ("ZPL Label", None, "RAW"))
        try:
            win32print.StartPagePrinter(printer)
            win32print.WritePrinter(printer, zpl.encode("utf-8"))
            win32print.EndPagePrinter(printer)
        finally:
            win32print.EndDocPrinter(printer)
    finally:
        win32print.ClosePrinter(printer)

# ---------------------------------------------------------------------------
# HTML
# ---------------------------------------------------------------------------

PAGE = """
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>Label Printer</title>
  <style>
    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

    body {
      font-family: Arial, sans-serif;
      background: #f4f6f9;
      min-height: 100vh;
    }

    header {
      background: #1e293b;
      color: #fff;
      padding: 16px 24px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
    }
    header span { font-size: 20px; font-weight: bold; white-space: nowrap; }

    #search {
      flex: 1;
      max-width: 420px;
      padding: 8px 14px;
      border-radius: 7px;
      border: none;
      font-size: 14px;
      outline: none;
      background: #334155;
      color: #fff;
    }
    #search::placeholder { color: #94a3b8; }
    #search:focus { background: #3f5168; }

    #count { font-size: 13px; color: #94a3b8; white-space: nowrap; }

    #status {
      text-align: center;
      padding: 40px;
      color: #64748b;
      font-size: 15px;
    }

    .table-wrap { padding: 20px 24px; }

    table {
      width: 100%;
      border-collapse: collapse;
      background: #fff;
      border-radius: 10px;
      overflow: hidden;
      box-shadow: 0 1px 4px rgba(0,0,0,.08);
    }

    thead tr {
      background: #1e293b;
      color: #94a3b8;
      font-size: 11px;
      text-transform: uppercase;
      letter-spacing: .6px;
    }
    thead th { padding: 12px 16px; text-align: left; font-weight: 600; }

    tbody tr {
      border-bottom: 1px solid #f1f5f9;
      cursor: pointer;
      transition: background .1s;
    }
    tbody tr:last-child { border-bottom: none; }
    tbody tr:hover { background: #eff6ff; }

    td { padding: 13px 16px; font-size: 14px; color: #1e293b; }
    td.barcode { font-family: monospace; font-size: 13px; color: #64748b; white-space: nowrap; }
    td.title   { font-weight: 500; }
    td.price   { font-weight: 700; color: #2563eb; white-space: nowrap; }
    td.category { font-size: 12px; color: #94a3b8; }
    td.qty      { font-size: 13px; color: #475569; text-align: center; }

    /* Overlay */
    #overlay {
      display: none;
      position: fixed;
      inset: 0;
      background: rgba(0,0,0,.45);
      z-index: 100;
      align-items: center;
      justify-content: center;
    }
    #overlay.active { display: flex; }

    #modal {
      background: #fff;
      border-radius: 14px;
      padding: 28px 28px 24px;
      width: 340px;
      box-shadow: 0 20px 60px rgba(0,0,0,.25);
    }
    #modal h2 { font-size: 17px; font-weight: 700; color: #1e293b; margin-bottom: 18px; }

    .field { margin-bottom: 14px; }
    .field label {
      display: block;
      font-size: 12px;
      font-weight: 600;
      color: #64748b;
      margin-bottom: 4px;
      text-transform: uppercase;
      letter-spacing: .4px;
    }
    .field input {
      width: 100%;
      padding: 9px 12px;
      border: 1.5px solid #e2e8f0;
      border-radius: 7px;
      font-size: 14px;
      color: #1e293b;
      background: #f8fafc;
    }
    .field input:not([readonly]):focus {
      outline: none;
      border-color: #3b82f6;
      background: #fff;
    }
    .field input[readonly] { color: #475569; cursor: default; }

    .modal-actions { display: flex; gap: 10px; margin-top: 20px; }
    .btn {
      flex: 1;
      padding: 10px;
      border: none;
      border-radius: 7px;
      font-size: 14px;
      font-weight: 600;
      cursor: pointer;
      transition: opacity .15s;
    }
    .btn:hover { opacity: .88; }
    .btn-print  { background: #2563eb; color: #fff; }
    .btn-cancel { background: #e2e8f0; color: #475569; }

    #toast {
      position: fixed;
      bottom: 24px;
      left: 50%;
      transform: translateX(-50%) translateY(80px);
      background: #1e293b;
      color: #fff;
      padding: 10px 22px;
      border-radius: 8px;
      font-size: 14px;
      transition: transform .25s;
      z-index: 200;
    }
    #toast.show { transform: translateX(-50%) translateY(0); }
  </style>
</head>
<body>

<header>
  <span>Label Printer</span>
  <input id="search" type="text" placeholder="Search barcode, name or category..." autocomplete="off">
  <span id="count"></span>
</header>

<div id="status">Loading products...</div>
<div class="table-wrap" style="display:none" id="table-wrap">
  <table>
    <thead>
      <tr>
        <th>Barcode</th>
        <th>Product</th>
        <th>Category</th>
        <th>Qty</th>
        <th>Price</th>
      </tr>
    </thead>
    <tbody id="tbody"></tbody>
  </table>
</div>

<!-- Print overlay -->
<div id="overlay">
  <div id="modal">
    <h2>Print Label</h2>
    <div class="field">
      <label>Barcode</label>
      <input id="f-barcode" readonly>
    </div>
    <div class="field">
      <label>Description</label>
      <input id="f-model">
    </div>
    <div class="field">
      <label>Price</label>
      <input id="f-price" readonly>
    </div>
    <div class="field">
      <label>Copies</label>
      <input id="f-copies" type="number" value="1" min="1" max="99">
    </div>
    <div class="modal-actions">
      <button class="btn btn-cancel" onclick="closeModal()">Cancel</button>
      <button class="btn btn-print"  onclick="submitPrint()">Print</button>
    </div>
  </div>
</div>

<div id="toast"></div>

<script>
  let allProducts = [];

  async function loadProducts() {
    try {
      const res = await fetch('/products');
      if (!res.ok) throw new Error(await res.text());
      allProducts = await res.json();
      document.getElementById('status').style.display = 'none';
      document.getElementById('table-wrap').style.display = 'block';
      renderTable(allProducts);
    } catch (e) {
      document.getElementById('status').textContent = 'Failed to load products: ' + e.message;
    }
  }

  function formatPrice(p) {
    if (p === null || p === undefined || p === '') return '';
    return 'RS: ' + Number(p).toLocaleString() + '/-';
  }

  function renderTable(products) {
    const tbody = document.getElementById('tbody');
    const count = document.getElementById('count');
    count.textContent = products.length + ' items';
    tbody.innerHTML = '';
    products.forEach(p => {
      const barcode  = p.barcode   || p.sku  || p.code || '';
      const title    = p.title     || p.name || '';
      const category = p.category  || '';
      const qty      = p.quantity  ?? p.stock ?? p.qty ?? '';
      const price    = formatPrice(p.price ?? p.sellingPrice ?? '');

      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td class="barcode">${barcode}</td>
        <td class="title">${title}</td>
        <td class="category">${category}</td>
        <td class="qty">${qty}</td>
        <td class="price">${price}</td>
      `;
      tr.addEventListener('click', () => openModal(barcode, title, price));
      tbody.appendChild(tr);
    });
  }

  document.getElementById('search').addEventListener('input', function () {
    const words = this.value.toLowerCase().trim().split(/\s+/).filter(Boolean);
    if (!words.length) { renderTable(allProducts); return; }
    renderTable(allProducts.filter(p => {
      const hay = [p.barcode, p.title, p.category].join(' ').toLowerCase();
      return words.every(w => hay.includes(w));
    }));
  });

  function openModal(barcode, title, price) {
    document.getElementById('f-barcode').value = barcode;
    document.getElementById('f-model').value   = title;
    document.getElementById('f-price').value   = price;
    document.getElementById('f-copies').value  = 1;
    document.getElementById('overlay').classList.add('active');
    document.getElementById('f-copies').focus();
  }

  function closeModal() {
    document.getElementById('overlay').classList.remove('active');
  }


  document.getElementById('f-copies').addEventListener('keydown', function(e) {
    if (e.key === 'Enter') submitPrint();
    if (e.key === 'Escape') closeModal();
  });

  async function submitPrint() {
    const barcode_value = document.getElementById('f-barcode').value;
    const car_model     = document.getElementById('f-model').value;
    const rs_value      = document.getElementById('f-price').value;
    const copies        = document.getElementById('f-copies').value;

    const btn = document.querySelector('.btn-print');
    btn.disabled = true;
    btn.textContent = 'Printing...';

    try {
      const res = await fetch('/print', {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({ barcode_value, car_model, rs_value, copies })
      });
      const text = await res.text();
      if (!res.ok) throw new Error(text);
      closeModal();
      showToast('Printed ' + copies + ' label(s)');
    } catch (e) {
      showToast('Print error: ' + e.message);
    } finally {
      btn.disabled = false;
      btn.textContent = 'Print';
    }
  }

  function showToast(msg) {
    const t = document.getElementById('toast');
    t.textContent = msg;
    t.classList.add('show');
    setTimeout(() => t.classList.remove('show'), 3000);
  }

  loadProducts();
</script>
</body>
</html>
"""

# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.route("/")
def index():
    return render_template_string(PAGE)


@app.route("/products")
def products():
    try:
        data = api_get("/api/products")
        return jsonify(data if isinstance(data, list) else data.get("products", data.get("items", [])))
    except Exception as e:
        return str(e), 502


@app.route("/print", methods=["POST"])
def print_label():
    barcode_value = request.form.get("barcode_value", "").strip()
    rs_value      = request.form.get("rs_value",      "").strip()
    car_model     = request.form.get("car_model",     "").strip()

    try:
        copies = max(1, min(99, int(request.form.get("copies", "1") or "1")))
    except ValueError:
        copies = 1

    if not all([barcode_value, rs_value, car_model]):
        return "Error: all fields are required.", 400

    zpl = build_zpl(barcode_value, rs_value, car_model, copies)

    try:
        send_to_printer(zpl)
    except Exception as e:
        return f"Print error: {e}", 500

    return f"Printed {copies} label(s) successfully.", 200


if __name__ == "__main__":
    login()
    threading.Timer(1.5, lambda: webbrowser.open("http://localhost:8000")).start()
    app.run(host="0.0.0.0", port=8000, debug=False)
