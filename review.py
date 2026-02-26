#!/usr/bin/env python3
"""
Manual review web app for LinkedIn scraper output.
Reads review_state.json, serves a side-by-side screenshot + field editor,
and saves corrections directly to the spreadsheet.
"""

import json
import sys
import threading
from pathlib import Path

import openpyxl
from flask import Flask, jsonify, render_template_string, request, send_file
from werkzeug.serving import make_server

SCRIPT_DIR = Path(__file__).parent
STATE_FILE = SCRIPT_DIR / "review_state.json"

# Must match scraper.py EXTRACTED_FIELDS
EXTRACTED_FIELDS = [
    "full_name",
    "current_title",
    "current_employer",
    "current_location",
    "prev_title",
    "prev_employer",
    "current_start_date",
    "followers_connections",
]

app = Flask(__name__)
_server = None


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def load_state():
    with open(STATE_FILE) as f:
        return json.load(f)


def save_state(current_index):
    state = load_state()
    state["current_index"] = current_index
    with open(STATE_FILE, "w") as f:
        json.dump(state, f, indent=2)


def find_field_columns(ws):
    """Scan header row for EXTRACTED_FIELDS names. Returns {field: col_idx}."""
    mapping = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val in EXTRACTED_FIELDS:
            mapping[val] = col
    return mapping


def load_profile(index):
    """Return fields dict + screenshot info for profile at index."""
    state = load_state()
    profiles = state["profiles"]
    if index < 0 or index >= len(profiles):
        return None

    profile = profiles[index]
    row = profile["row"]
    screenshot_filename = profile["screenshot"]
    screenshots_folder = Path(state["screenshots_folder"])
    screenshot_path = screenshots_folder / screenshot_filename
    has_screenshot = screenshot_path.exists()

    wb = openpyxl.load_workbook(state["spreadsheet"])
    ws = wb.active
    field_cols = find_field_columns(ws)

    fields = {}
    for field in EXTRACTED_FIELDS:
        col = field_cols.get(field)
        fields[field] = str(ws.cell(row=row, column=col).value or "") if col else ""

    return {
        "index": index,
        "total": len(profiles),
        "row": row,
        "fields": fields,
        "screenshot_filename": screenshot_filename,
        "has_screenshot": has_screenshot,
    }


def save_profile(index, fields):
    """Write updated field values for profile at index back to the spreadsheet."""
    state = load_state()
    profiles = state["profiles"]
    if index < 0 or index >= len(profiles):
        return False

    row = profiles[index]["row"]
    wb = openpyxl.load_workbook(state["spreadsheet"])
    ws = wb.active
    field_cols = find_field_columns(ws)

    for field, value in fields.items():
        col = field_cols.get(field)
        if col:
            ws.cell(row=row, column=col, value=value if value != "" else None)

    wb.save(state["spreadsheet"])
    return True


# ---------------------------------------------------------------------------
# HTML template
# ---------------------------------------------------------------------------

HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>LinkedIn Profile Review</title>
<style>
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  body {
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    font-size: 14px;
    background: #f0f2f5;
    color: #1a1a1a;
    height: 100vh;
    display: flex;
    flex-direction: column;
  }

  /* ── Header ── */
  header {
    position: sticky;
    top: 0;
    z-index: 100;
    background: #0a66c2;
    color: #fff;
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 0 24px;
    height: 52px;
    box-shadow: 0 2px 6px rgba(0,0,0,.25);
    flex-shrink: 0;
  }

  header h1 { font-size: 16px; font-weight: 600; letter-spacing: .3px; }

  .nav-controls { display: flex; align-items: center; gap: 12px; }

  .counter {
    font-size: 13px;
    opacity: .9;
    min-width: 80px;
    text-align: center;
  }

  .btn {
    padding: 6px 18px;
    border: none;
    border-radius: 20px;
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
    transition: background .15s, opacity .15s;
  }
  .btn:disabled { opacity: .4; cursor: default; }
  .btn-prev { background: rgba(255,255,255,.2); color: #fff; }
  .btn-prev:hover:not(:disabled) { background: rgba(255,255,255,.3); }
  .btn-next { background: #fff; color: #0a66c2; }
  .btn-next:hover:not(:disabled) { background: #e8f0fe; }
  .btn-done { background: #057642; color: #fff; }
  .btn-done:hover { background: #046236; }

  /* ── Main panels ── */
  .panels {
    display: flex;
    flex: 1;
    overflow: hidden;
  }

  .panel-screenshot {
    width: 50%;
    background: #1a1a1a;
    overflow-y: auto;
    display: flex;
    align-items: flex-start;
    justify-content: center;
    padding: 16px;
  }

  .panel-screenshot img {
    max-width: 100%;
    border-radius: 4px;
    box-shadow: 0 4px 20px rgba(0,0,0,.6);
  }

  .no-screenshot {
    margin: auto;
    text-align: center;
    color: #aaa;
    background: #2a2a2a;
    border: 1px dashed #555;
    border-radius: 8px;
    padding: 40px 32px;
    max-width: 320px;
  }
  .no-screenshot .icon { font-size: 48px; margin-bottom: 12px; }
  .no-screenshot p { font-size: 13px; line-height: 1.6; }

  .panel-fields {
    width: 50%;
    overflow-y: auto;
    padding: 24px;
    background: #fff;
    border-left: 1px solid #e0e0e0;
  }

  .field-group { margin-bottom: 20px; }

  .field-label {
    display: block;
    font-size: 11px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: .6px;
    color: #666;
    margin-bottom: 5px;
  }

  .field-input {
    width: 100%;
    border: 1px solid #d0d0d0;
    border-radius: 6px;
    padding: 8px 10px;
    font-size: 14px;
    font-family: inherit;
    line-height: 1.5;
    resize: none;
    overflow: hidden;
    transition: border-color .15s, box-shadow .15s;
    background: #fafafa;
  }
  .field-input:focus {
    outline: none;
    border-color: #0a66c2;
    box-shadow: 0 0 0 3px rgba(10,102,194,.15);
    background: #fff;
  }

  /* ── Spinner overlay ── */
  .spinner-overlay {
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(255,255,255,.6);
    z-index: 200;
    align-items: center;
    justify-content: center;
  }
  .spinner-overlay.active { display: flex; }
  .spinner {
    width: 40px; height: 40px;
    border: 4px solid #ddd;
    border-top-color: #0a66c2;
    border-radius: 50%;
    animation: spin .7s linear infinite;
  }
  @keyframes spin { to { transform: rotate(360deg); } }

  /* ── Toast ── */
  .toast {
    position: fixed;
    bottom: 24px;
    left: 50%;
    transform: translateX(-50%) translateY(80px);
    background: #333;
    color: #fff;
    padding: 10px 20px;
    border-radius: 6px;
    font-size: 13px;
    transition: transform .3s ease;
    z-index: 300;
  }
  .toast.show { transform: translateX(-50%) translateY(0); }
</style>
</head>
<body>

<header>
  <h1>LinkedIn Profile Review</h1>
  <div class="nav-controls">
    <button class="btn btn-prev" id="btnPrev" onclick="navigate('prev')">&#8592; Prev</button>
    <span class="counter" id="counter">&#8230;</span>
    <button class="btn btn-next" id="btnNext" onclick="navigate('next')">Next &#8594;</button>
  </div>
</header>

<div class="panels">
  <div class="panel-screenshot" id="screenshotPanel"></div>
  <div class="panel-fields" id="fieldsPanel"></div>
</div>

<div class="spinner-overlay" id="spinner"><div class="spinner"></div></div>
<div class="toast" id="toast"></div>

<script>
const FIELDS = {{ fields_json | safe }};
let currentIndex = 0;
let totalProfiles = 0;

// ── Auto-resize textareas ──
function autoResize(el) {
  el.style.height = 'auto';
  el.style.height = el.scrollHeight + 'px';
}

function showSpinner() { document.getElementById('spinner').classList.add('active'); }
function hideSpinner() { document.getElementById('spinner').classList.remove('active'); }

function showToast(msg) {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.classList.add('show');
  setTimeout(() => t.classList.remove('show'), 2500);
}

function renderProfile(data) {
  currentIndex = data.index;
  totalProfiles = data.total;

  // Counter
  document.getElementById('counter').textContent = (currentIndex + 1) + ' / ' + totalProfiles;

  // Nav buttons
  document.getElementById('btnPrev').disabled = currentIndex <= 0;

  const btnNext = document.getElementById('btnNext');
  const isLast = currentIndex >= totalProfiles - 1;
  btnNext.textContent = isLast ? 'Done' : 'Next \u2192';
  btnNext.className = 'btn ' + (isLast ? 'btn-done' : 'btn-next');
  btnNext.onclick = isLast ? done : () => navigate('next');

  // Screenshot panel
  const sp = document.getElementById('screenshotPanel');
  if (data.has_screenshot) {
    sp.innerHTML = '<img src="/screenshot/' + encodeURIComponent(data.screenshot_filename) + '" alt="Profile screenshot">';
  } else {
    sp.innerHTML = `
      <div class="no-screenshot">
        <div class="icon">&#128247;</div>
        <p>Screenshot not available<br><small>${data.screenshot_filename}</small></p>
      </div>`;
  }

  // Fields panel
  const fp = document.getElementById('fieldsPanel');
  fp.innerHTML = FIELDS.map(field => {
    const val = (data.fields[field] || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
    return `
      <div class="field-group">
        <label class="field-label" for="f_${field}">${field}</label>
        <textarea class="field-input" id="f_${field}" name="${field}" rows="1"
                  oninput="autoResize(this)">${val}</textarea>
      </div>`;
  }).join('');

  // Trigger resize for all textareas
  fp.querySelectorAll('textarea').forEach(autoResize);
}

function collectFields() {
  const fields = {};
  FIELDS.forEach(field => {
    const el = document.getElementById('f_' + field);
    fields[field] = el ? el.value : '';
  });
  return fields;
}

async function navigate(direction) {
  showSpinner();
  try {
    const res = await fetch('/api/navigate', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        index: currentIndex,
        fields: collectFields(),
        direction: direction,
      }),
    });
    if (!res.ok) { showToast('Error: ' + res.statusText); return; }
    const data = await res.json();
    if (data.error) { showToast(data.error); return; }
    renderProfile(data);
    window.scrollTo(0, 0);
    document.getElementById('fieldsPanel').scrollTop = 0;
  } catch (e) {
    showToast('Network error');
  } finally {
    hideSpinner();
  }
}

async function done() {
  showSpinner();
  try {
    await fetch('/api/done', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ index: currentIndex, fields: collectFields() }),
    });
  } catch (e) {
    // Server shutting down will cause a network error — that's expected
  }
  window.close();
}

// ── Keyboard shortcuts ──
document.addEventListener('keydown', e => {
  if (e.target.tagName === 'TEXTAREA') return;
  if (e.key === 'ArrowLeft') navigate('prev');
  if (e.key === 'ArrowRight') navigate('next');
});

// ── Initial load ──
(async function init() {
  showSpinner();
  try {
    // Load state to find current_index
    const stateRes = await fetch('/api/state');
    const state = await stateRes.json();
    const idx = state.current_index || 0;

    const res = await fetch('/api/profile/' + idx);
    const data = await res.json();
    renderProfile(data);
  } catch (e) {
    document.getElementById('fieldsPanel').innerHTML = '<p style="color:red;padding:24px">Failed to load profile data.</p>';
  } finally {
    hideSpinner();
  }
})();
</script>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.route("/")
def index():
    fields_json = json.dumps(EXTRACTED_FIELDS)
    return render_template_string(HTML, fields_json=fields_json)


@app.route("/api/state")
def api_state():
    state = load_state()
    return jsonify({"current_index": state.get("current_index", 0)})


@app.route("/api/profile/<int:index>")
def api_profile(index):
    data = load_profile(index)
    if data is None:
        return jsonify({"error": "Profile index out of range"}), 404
    return jsonify(data)


@app.route("/api/navigate", methods=["POST"])
def api_navigate():
    body = request.get_json(force=True)
    index = body.get("index", 0)
    fields = body.get("fields", {})
    direction = body.get("direction", "next")

    # Save current edits
    save_profile(index, fields)

    # Compute next index
    state = load_state()
    total = len(state["profiles"])
    if direction == "next":
        next_index = min(index + 1, total - 1)
    else:
        next_index = max(index - 1, 0)

    save_state(next_index)

    data = load_profile(next_index)
    if data is None:
        return jsonify({"error": "Profile index out of range"}), 404
    return jsonify(data)


@app.route("/api/done", methods=["POST"])
def api_done():
    body = request.get_json(force=True)
    save_profile(body.get("index", 0), body.get("fields", {}))
    # Shut down the server after responding
    threading.Thread(target=_shutdown).start()
    return jsonify({"status": "done"})


def _shutdown():
    import time as _time
    _time.sleep(0.5)
    _server.shutdown()


@app.route("/screenshot/<filename>")
def serve_screenshot(filename):
    state = load_state()
    screenshots_folder = Path(state["screenshots_folder"])
    filepath = screenshots_folder / filename
    if not filepath.exists():
        return "Screenshot not found", 404
    return send_file(filepath, mimetype="image/png")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    if not STATE_FILE.exists():
        print(f"ERROR: {STATE_FILE} not found. Run scraper.py first.")
        sys.exit(1)
    global _server
    print("Starting review app at http://localhost:5001")
    _server = make_server("127.0.0.1", 5001, app)
    _server.serve_forever()
