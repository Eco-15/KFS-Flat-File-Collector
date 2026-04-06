#!/usr/bin/env python3
"""
KFS Flat File Tools — Combined Web UI
Handles both Labor Ledger (LLCP) and GL Collector conversions.

Run:  python3 app.py
Then: http://localhost:5050
"""

import io
import importlib.util
import tempfile
from datetime import datetime
from pathlib import Path

from flask import Flask, redirect, render_template_string, request, send_file

# ── Locate both converter scripts ─────────────────────────────────────────────
_HERE = Path(__file__).parent

def _load(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    mod  = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod

ll_convert = _load("ll", _HERE / "scripts" / "kfs-labor-ledger" / "convert.py").convert
gl_convert = _load("gl", _HERE / "scripts" / "kfs-flat-file"    / "convert.py").convert

# ── Flask ──────────────────────────────────────────────────────────────────────
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16 MB

# ── HTML template ──────────────────────────────────────────────────────────────
PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>KFS Flat File Tools</title>
  <style>
    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

    :root {
      --blue:   #0071e3;
      --blue-h: #0058b9;
      --bg:     #f5f5f7;
      --card:   #ffffff;
      --text:   #1d1d1f;
      --muted:  #6e6e73;
      --border: #d2d2d7;
    }

    body {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      background: var(--bg);
      min-height: 100vh;
      color: var(--text);
    }

    header {
      background: rgba(255,255,255,.85);
      backdrop-filter: saturate(180%) blur(20px);
      -webkit-backdrop-filter: saturate(180%) blur(20px);
      border-bottom: 1px solid var(--border);
      position: sticky;
      top: 0;
      z-index: 100;
    }
    .header-inner {
      max-width: 960px;
      margin: 0 auto;
      padding: 0 32px;
      height: 56px;
      display: flex;
      align-items: center;
      gap: 32px;
    }
    .wordmark {
      font-size: 15px;
      font-weight: 700;
      color: var(--text);
      white-space: nowrap;
      flex-shrink: 0;
    }
    .wordmark span { color: var(--blue); }

    main {
      max-width: 960px;
      margin: 0 auto;
      padding: 48px 32px 80px;
      display: flex;
      gap: 28px;
      align-items: flex-start;
    }

    .card {
      background: var(--card);
      border-radius: 18px;
      box-shadow: 0 2px 20px rgba(0,0,0,.08);
      padding: 40px 44px;
      flex: 1;
    }

    .card-title { font-size: 20px; font-weight: 700; margin-bottom: 6px; }
    .card-sub   { font-size: 14px; color: var(--muted); margin-bottom: 32px; line-height: 1.5; }

    .field-label {
      font-size: 11px;
      font-weight: 700;
      letter-spacing: .07em;
      text-transform: uppercase;
      color: var(--muted);
      margin-bottom: 8px;
    }

    .drop-zone {
      border: 1.5px dashed var(--border);
      border-radius: 12px;
      padding: 32px 20px;
      text-align: center;
      cursor: pointer;
      position: relative;
      transition: border-color .2s, background .2s;
    }
    .drop-zone:hover, .drop-zone.drag-over {
      border-color: var(--blue);
      background: #f0f7ff;
    }
    .drop-zone input {
      position: absolute; inset: 0;
      opacity: 0; cursor: pointer;
      width: 100%; height: 100%;
    }
    .drop-icon { font-size: 30px; margin-bottom: 8px; }
    .drop-text { font-size: 14px; font-weight: 500; }
    .drop-hint { font-size: 12px; color: #8e8e93; margin-top: 3px; }
    .file-name { margin-top: 10px; font-size: 13px; color: var(--blue); font-weight: 500; min-height: 18px; }

    .btn {
      margin-top: 22px;
      width: 100%;
      padding: 13px;
      background: var(--blue);
      color: #fff;
      border: none;
      border-radius: 10px;
      font-size: 14px;
      font-weight: 600;
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 8px;
      transition: background .15s, transform .1s;
    }
    .btn:hover    { background: var(--blue-h); }
    .btn:active   { transform: scale(.98); }
    .btn:disabled { background: #b0b0b8; cursor: not-allowed; }

    .spinner {
      display: none;
      width: 16px; height: 16px;
      border: 2.5px solid rgba(255,255,255,.4);
      border-top-color: #fff;
      border-radius: 50%;
      animation: spin .7s linear infinite;
    }
    @keyframes spin { to { transform: rotate(360deg); } }

    .alert {
      margin-top: 16px;
      padding: 11px 14px;
      border-radius: 9px;
      font-size: 13px;
      display: none;
      line-height: 1.5;
    }
    .alert-error   { background: #fff2f2; color: #c0392b; border: 1px solid #f5c6c6; }
    .alert-success { background: #f0fff4; color: #27ae60; border: 1px solid #b2dfdb; }

    .note {
      margin-top: 24px;
      padding-top: 16px;
      border-top: 1px solid #f0f0f0;
      font-size: 11px;
      color: #aeaeb2;
    }

    .divider {
      width: 1px;
      min-height: 400px;
      background: var(--border);
      flex-shrink: 0;
      margin-top: 8px;
    }

    @media (max-width: 700px) {
      main { flex-direction: column; }
      .divider { width: 100%; height: 1px; min-height: unset; margin: 0; }
      .card { padding: 28px 24px; }
      .header-inner { padding: 0 20px; }
    }
  </style>
</head>
<body>

<header>
  <div class="header-inner">
    <div class="wordmark">KFS <span>Flat File</span> Tools</div>
  </div>
</header>

<main>

  <!-- Labor Ledger -->
  <div class="card" id="ll-card">
    <div class="card-title">Labor Ledger</div>
    <div class="card-sub">Upload an LLCP Excel template (.xlsm) and download the KFS Labor Ledger flat file.</div>

    <div class="field-label">Excel Template (.xlsm)</div>
    <div class="drop-zone" id="ll-drop">
      <input type="file" id="ll-input" accept=".xlsm">
      <div class="drop-icon">📂</div>
      <div class="drop-text">Drop file or click to browse</div>
      <div class="drop-hint">.xlsm files only</div>
    </div>
    <div class="file-name" id="ll-fname"></div>

    <button class="btn" id="ll-btn">
      <span id="ll-label">Convert &amp; Download</span>
      <div class="spinner" id="ll-spin"></div>
    </button>

    <div class="alert alert-error"   id="ll-err"></div>
    <div class="alert alert-success" id="ll-ok"></div>
    <div class="note">295-char fixed-width records &middot; Upload date set to today</div>
  </div>

  <div class="divider"></div>

  <!-- GL Collector -->
  <div class="card" id="gl-card">
    <div class="card-title">GL Collector</div>
    <div class="card-sub">Upload a KFS GL Collector Excel template (.xlsm) and download the batch upload file.</div>

    <div class="field-label">Excel Template (.xlsm)</div>
    <div class="drop-zone" id="gl-drop">
      <input type="file" id="gl-input" accept=".xlsm">
      <div class="drop-icon">📂</div>
      <div class="drop-text">Drop file or click to browse</div>
      <div class="drop-hint">.xlsm files only</div>
    </div>
    <div class="file-name" id="gl-fname"></div>

    <button class="btn" id="gl-btn">
      <span id="gl-label">Convert &amp; Download</span>
      <div class="spinner" id="gl-spin"></div>
    </button>

    <div class="alert alert-error"   id="gl-err"></div>
    <div class="alert alert-success" id="gl-ok"></div>
    <div class="note">Header + GL entries + trailer &middot; All record lengths validated</div>
  </div>

</main>

<script>
  function makeUploader(prefix, endpoint) {
    const input  = document.getElementById(prefix + '-input');
    const drop   = document.getElementById(prefix + '-drop');
    const fname  = document.getElementById(prefix + '-fname');
    const btn    = document.getElementById(prefix + '-btn');
    const lbl    = document.getElementById(prefix + '-label');
    const spin   = document.getElementById(prefix + '-spin');
    const errBox = document.getElementById(prefix + '-err');
    const okBox  = document.getElementById(prefix + '-ok');

    input.addEventListener('change', () => {
      fname.textContent = input.files[0] ? '\u2713 ' + input.files[0].name : '';
      errBox.style.display = 'none';
      okBox.style.display  = 'none';
    });

    drop.addEventListener('dragover',  e => { e.preventDefault(); drop.classList.add('drag-over'); });
    drop.addEventListener('dragleave', ()  => drop.classList.remove('drag-over'));
    drop.addEventListener('drop', e => {
      e.preventDefault();
      drop.classList.remove('drag-over');
      if (e.dataTransfer.files.length) {
        // Assign dropped file to the hidden input
        const dt = new DataTransfer();
        dt.items.add(e.dataTransfer.files[0]);
        input.files = dt.files;
        input.dispatchEvent(new Event('change'));
      }
    });

    btn.addEventListener('click', async () => {
      const file = input.files[0];
      if (!file) {
        errBox.textContent = 'Please select a file first.';
        errBox.style.display = 'block';
        return;
      }

      btn.disabled         = true;
      lbl.style.display    = 'none';
      spin.style.display   = 'block';
      errBox.style.display = 'none';
      okBox.style.display  = 'none';

      const data = new FormData();
      data.append('file', file);

      try {
        const res = await fetch(endpoint, { method: 'POST', body: data });
        if (!res.ok) {
          errBox.textContent = await res.text();
          errBox.style.display = 'block';
        } else {
          const blob  = await res.blob();
          const cd    = res.headers.get('Content-Disposition') || '';
          const match = cd.match(/filename="?([^"]+)"?/);
          const name  = match ? match[1] : 'output.txt';
          const url   = URL.createObjectURL(blob);
          Object.assign(document.createElement('a'), { href: url, download: name }).click();
          URL.revokeObjectURL(url);
          okBox.textContent = '\u2713 Downloaded ' + name;
          okBox.style.display = 'block';
        }
      } catch (err) {
        errBox.textContent = 'Network error: ' + err.message;
        errBox.style.display = 'block';
      } finally {
        btn.disabled       = false;
        lbl.style.display  = 'inline';
        spin.style.display = 'none';
      }
    });
  }

  makeUploader('ll', '/convert/ll');
  makeUploader('gl', '/convert/gl');
</script>
</body>
</html>
"""


# ── Routes ─────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template_string(PAGE)


def _run_convert(converter, prefix):
    if "file" not in request.files:
        return "No file uploaded.", 400
    upload = request.files["file"]
    if not upload.filename.lower().endswith(".xlsm"):
        return "File must be a .xlsm Excel template.", 400

    with tempfile.TemporaryDirectory() as tmp:
        in_path  = Path(tmp) / upload.filename
        out_path = in_path.with_suffix(".txt")
        upload.save(str(in_path))
        try:
            converter(str(in_path), str(out_path))
        except AssertionError as e:
            return f"Validation error: {e}", 422
        except Exception as e:
            msg = str(e)
            if "entry" in msg.lower() or "sheet" in msg.lower() or "worksheet" in msg.lower():
                return "Could not read the Excel file. Make sure the template is unmodified and contains an 'Entry' sheet.", 422
            return f"Conversion failed: {msg}", 500

        today = datetime.today().strftime("%Y-%m-%d")
        return send_file(
            io.BytesIO(out_path.read_bytes()),
            mimetype="text/plain",
            as_attachment=True,
            download_name=f"{prefix} {today}.txt",
        )


@app.route("/convert/ll", methods=["POST"])
def convert_ll():
    return _run_convert(ll_convert, "KFS LL Upload")


@app.route("/convert/gl", methods=["POST"])
def convert_gl():
    return _run_convert(gl_convert, "KFS GL Upload")


# ── Entry point ────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import os, webbrowser
    port = int(os.environ.get("PORT", 5050))
    print(f"\n  KFS Flat File Tools")
    print(f"  http://localhost:{port}\n")
    if not os.environ.get("RAILWAY_ENVIRONMENT"):
        webbrowser.open(f"http://localhost:{port}")
    app.run(host="0.0.0.0", port=port, debug=False)
