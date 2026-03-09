"""
chemilocalDB - 시약 Substructure 검색 시스템
PyQt6 서버 컨트롤러 + Flask 웹 검색 UI
"""

import sys
import threading
import time
import json
import ssl
import io
import webbrowser
import urllib.request
import openpyxl
from pathlib import Path

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFileDialog, QTextEdit, QFrame, QProgressBar,
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtGui import QFont, QIcon

from flask import Flask, render_template_string, request, jsonify, send_file
from rdkit import Chem
from rdkit.Chem import Draw
from werkzeug.serving import make_server


# ──────────────────────────────────────────────
#  Flask 웹 앱
# ──────────────────────────────────────────────

flask_app = Flask(__name__, static_folder="static")
REAGENTS = []
DB_PATH = ""

WEB_HTML = r"""
<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<title>chemilocalDB</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;600;700&display=swap');

  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Outfit', 'Segoe UI', sans-serif; background: #f0f2f5; color: #333; }

  .header {
    background: linear-gradient(135deg, #1a1a2e 0%, #16213e 50%, #0f3460 100%);
    color: white; padding: 16px 28px; display: flex; align-items: center; justify-content: space-between;
    position: relative; overflow: hidden;
  }
  .header::before {
    content: "";
    position: absolute; top: -50%; left: -10%; width: 200px; height: 200px;
    background: radial-gradient(circle, rgba(52,152,219,0.15) 0%, transparent 70%);
    border-radius: 50%;
  }
  .header::after {
    content: "";
    position: absolute; bottom: -60%; right: 5%; width: 180px; height: 180px;
    background: radial-gradient(circle, rgba(46,204,113,0.1) 0%, transparent 70%);
    border-radius: 50%;
  }
  .header-left { display: flex; align-items: center; gap: 14px; z-index: 1; }
  .header-right { z-index: 1; font-size: 12px; opacity: 0.7; }
  .header-right a { color: #7ec8e3; text-decoration: none; }
  .header-right a:hover { text-decoration: underline; }

  .logo-text { font-size: 24px; font-weight: 700; letter-spacing: -0.5px; }
  .logo-sub { font-size: 12px; opacity: 0.6; font-weight: 300; }

  /* molecule decoration */
  .mol-deco {
    position: absolute; opacity: 0.06; font-size: 100px; z-index: 0;
    pointer-events: none; user-select: none;
  }
  .mol-deco.d1 { top: -15px; left: 60%; }
  .mol-deco.d2 { top: -10px; right: 15%; transform: rotate(30deg); font-size: 70px; }

  .container { display: flex; gap: 14px; padding: 14px; height: calc(100vh - 62px); }

  .editor-panel { flex: 0 0 500px; display: flex; flex-direction: column; gap: 12px; }

  .card {
    background: white; border-radius: 10px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.06); padding: 14px;
  }

  .ketcher-frame { width: 100%; height: 420px; border: 1px solid #e0e0e0; border-radius: 8px; }

  .controls { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
  .smiles-input {
    flex: 1; padding: 9px 14px; border: 1.5px solid #ddd;
    border-radius: 8px; font-size: 14px; min-width: 120px;
    transition: border 0.2s;
  }
  .smiles-input:focus { outline: none; border-color: #3498db; }

  .btn {
    padding: 9px 20px; border: none; border-radius: 8px;
    font-size: 13px; cursor: pointer; font-weight: 600;
    transition: all 0.2s; letter-spacing: 0.3px;
  }
  .btn-search { background: #3498db; color: white; }
  .btn-search:hover { background: #2980b9; transform: translateY(-1px); box-shadow: 0 2px 8px rgba(52,152,219,0.3); }
  .btn-clear { background: #e74c3c; color: white; }
  .btn-clear:hover { background: #c0392b; }
  .btn-text { background: #27ae60; color: white; }
  .btn-text:hover { background: #219a52; }

  .status { font-size: 12px; color: #999; margin-top: 6px; }

  .result-panel {
    flex: 1; background: white; border-radius: 10px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.06);
    display: flex; flex-direction: column; overflow: hidden;
  }
  .result-header { padding: 14px 18px; border-bottom: 1px solid #f0f0f0; }
  .result-header h3 { font-size: 16px; color: #1a1a2e; font-weight: 600; }
  .count { font-size: 13px; color: #999; margin-top: 4px; }
  .result-body { flex: 1; overflow-y: auto; }

  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th {
    background: #f8f9fb; position: sticky; top: 0; z-index: 1;
    font-weight: 600; color: #555; font-size: 12px; text-transform: uppercase; letter-spacing: 0.5px;
  }
  th, td { padding: 8px 12px; text-align: left; border-bottom: 1px solid #f3f3f3; }
  tr:hover { background: #f0f7ff; }
  .mol-img { width: 140px; height: 95px; border-radius: 4px; background: #fafafa; }

  .footer {
    text-align: center; padding: 8px; font-size: 11px; color: #bbb;
    border-top: 1px solid #f0f0f0; background: #fafafa;
  }
  .footer a { color: #7ec8e3; text-decoration: none; }
</style>
</head>
<body>

<div class="header">
  <span class="mol-deco d1">&#9004;</span>
  <span class="mol-deco d2">&#9883;</span>
  <div class="header-left">
    <div>
      <div class="logo-text">chemilocalDB</div>
      <div class="logo-sub">Local Reagent Substructure Search</div>
    </div>
  </div>
  <div class="header-right">
    <a href="https://github.com/ssrihappy/chemilocalDB" target="_blank">github.com/ssrihappy/chemilocalDB</a>
  </div>
</div>

<div class="container">
  <div class="editor-panel">
    <div class="card">
      <iframe id="ketcher-frame" class="ketcher-frame"
              src="/static/ketcher/standalone/index.html"></iframe>
    </div>
    <div class="card">
      <div class="controls">
        <button class="btn btn-search" onclick="searchFromKetcher()">&#128269; Search (Editor)</button>
        <button class="btn btn-clear" onclick="clearAll()">Clear</button>
      </div>
      <div class="controls" style="margin-top:8px;">
        <input type="text" id="smiles-input" class="smiles-input" placeholder="SMILES / SMARTS direct input">
        <button class="btn btn-search" onclick="searchBySmiles()">Search</button>
      </div>
      <div class="controls" style="margin-top:8px;">
        <input type="text" id="name-input" class="smiles-input" placeholder="Reagent name / CAS number">
        <button class="btn btn-text" onclick="searchByText()">Text Search</button>
      </div>
      <div class="status" id="status">Ready | DB: {{ total }} reagents loaded</div>
    </div>
  </div>

  <div class="result-panel">
    <div class="result-header">
      <h3>Search Results</h3>
      <div class="count" id="result-count"></div>
    </div>
    <div class="result-body">
      <table>
        <thead>
          <tr>
            <th>Structure</th>
            <th>Code</th>
            <th>CAS No.</th>
            <th>Name</th>
            <th>Volume</th>
            <th>Company</th>
          </tr>
        </thead>
        <tbody id="results"></tbody>
      </table>
    </div>
    <div class="footer">
      chemilocalDB &middot; <a href="https://github.com/ssrihappy/chemilocalDB" target="_blank">github.com/ssrihappy/chemilocalDB</a>
    </div>
  </div>
</div>

<script>
function getKetcher() {
  var f = document.getElementById("ketcher-frame");
  return (f && f.contentWindow && f.contentWindow.ketcher) ? f.contentWindow.ketcher : null;
}

async function searchFromKetcher() {
  var k = getKetcher();
  if (!k) { alert("Ketcher is still loading..."); return; }
  try {
    var smiles = await k.getSmiles();
    if (!smiles || !smiles.trim()) { alert("Draw a structure first."); return; }
    document.getElementById("smiles-input").value = smiles;
    doSearch(smiles);
  } catch(e) { alert("SMILES conversion failed: " + e.message); }
}

function searchBySmiles() {
  var s = document.getElementById("smiles-input").value.trim();
  if (!s) { alert("Enter SMILES."); return; }
  doSearch(s);
}

function searchByText() {
  var q = document.getElementById("name-input").value.trim();
  if (!q) { alert("Enter search text."); return; }
  setStatus("Searching...");
  fetch("/search_text", { method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify({query:q}) })
    .then(r=>r.json()).then(showResults).catch(e=>setStatus("Error: "+e));
}

function doSearch(smiles) {
  setStatus("Searching...");
  fetch("/search", { method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify({smiles:smiles}) })
    .then(r=>r.json()).then(showResults).catch(e=>setStatus("Error: "+e));
}

function showResults(data) {
  if (data.error) { setStatus("Error: "+data.error); return; }
  setStatus("Done.");
  document.getElementById("result-count").textContent = data.results.length + " reagents found";
  var tb = document.getElementById("results"); tb.innerHTML = "";
  data.results.forEach(function(r) {
    var tr = document.createElement("tr");
    tr.innerHTML =
      "<td><img class='mol-img' src='/mol_image?smiles="+encodeURIComponent(r.smiles)+"' onerror='this.style.display=\"none\"'></td>"+
      "<td>"+r.code+"</td><td>"+r.cas+"</td><td>"+r.name+"</td><td>"+r.volume+"</td><td>"+r.company+"</td>";
    tb.appendChild(tr);
  });
}

function clearAll() {
  var k = getKetcher(); if(k) k.setMolecule("");
  document.getElementById("smiles-input").value="";
  document.getElementById("name-input").value="";
  document.getElementById("results").innerHTML="";
  document.getElementById("result-count").textContent="";
  setStatus("Ready.");
}
function setStatus(m) { document.getElementById("status").textContent=m; }
</script>
</body>
</html>
"""


@flask_app.route("/")
def index():
    return render_template_string(WEB_HTML, total=len(REAGENTS))


@flask_app.route("/mol_image")
def mol_image():
    smiles = request.args.get("smiles", "")
    mol = Chem.MolFromSmiles(smiles)
    if mol is None:
        return "", 204
    img = Draw.MolToImage(mol, size=(200, 140))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return send_file(buf, mimetype="image/png")


@flask_app.route("/search", methods=["POST"])
def search():
    data = request.get_json()
    smiles = data.get("smiles", "").strip()
    if not smiles:
        return jsonify({"error": "SMILES is empty."})
    query_mol = Chem.MolFromSmarts(smiles)
    if query_mol is None:
        query_mol = Chem.MolFromSmiles(smiles)
    if query_mol is None:
        return jsonify({"error": "Invalid structure."})
    results = []
    for r in REAGENTS:
        mol = Chem.MolFromSmiles(r["smiles"])
        if mol and mol.HasSubstructMatch(query_mol):
            results.append(r)
    return jsonify({"results": results})


@flask_app.route("/search_text", methods=["POST"])
def search_text():
    data = request.get_json()
    query = data.get("query", "").strip().lower()
    if not query:
        return jsonify({"error": "Query is empty."})
    results = [r for r in REAGENTS if query in r["name"].lower() or query in r["cas"].lower()]
    return jsonify({"results": results})


# ──────────────────────────────────────────────
#  DB 로드
# ──────────────────────────────────────────────

def load_db(path: str) -> tuple[int, int]:
    """엑셀 DB를 메모리에 로드. (전체, SMILES유효) 튜플 반환"""
    global REAGENTS, DB_PATH
    DB_PATH = path
    REAGENTS = []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    total = 0
    for row in ws.iter_rows(min_row=4, values_only=True):
        total += 1
        if len(row) < 7:
            continue
        smiles = row[6]  # G열
        if not smiles or str(smiles).strip().upper() == "N/A":
            continue
        mol = Chem.MolFromSmiles(str(smiles))
        if mol is None:
            continue
        REAGENTS.append({
            "code": str(row[0] or ""),
            "cas": str(row[1] or ""),
            "name": str(row[2] or ""),
            "volume": str(row[3] or ""),
            "company": str(row[4] or ""),
            "smiles": str(smiles),
        })
    wb.close()
    return total, len(REAGENTS)


# ──────────────────────────────────────────────
#  SMILES Generator (백그라운드 스레드)
# ──────────────────────────────────────────────

PUBCHEM_BASE = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound"
SSL_CTX = ssl.create_default_context()
HEADERS = {"User-Agent": "chemilocalDB/1.0"}


def _pubchem_smiles(identifier: str) -> str | None:
    url = f"{PUBCHEM_BASE}/name/{urllib.request.quote(identifier)}/property/CanonicalSMILES/JSON"
    try:
        req = urllib.request.Request(url, headers=HEADERS)
        with urllib.request.urlopen(req, timeout=10, context=SSL_CTX) as resp:
            data = json.loads(resp.read())
            props = data["PropertyTable"]["Properties"][0]
            for key in props:
                if "SMILES" in key.upper():
                    return props[key]
    except Exception:
        pass
    return None


class SmilesGeneratorThread(QThread):
    progress = pyqtSignal(int, int, str)   # current, total, message
    finished_signal = pyqtSignal(int, int)  # success, fail

    def __init__(self, db_path):
        super().__init__()
        self.db_path = db_path
        self._stop = False

    def stop(self):
        self._stop = True

    def run(self):
        wb = openpyxl.load_workbook(self.db_path)
        ws = wb[wb.sheetnames[0]]

        # 빈 SMILES 행 수집
        targets = []
        for row_idx in range(4, ws.max_row + 1):
            smiles_val = ws.cell(row=row_idx, column=7).value
            if smiles_val and str(smiles_val).strip():
                continue  # 이미 값이 있으면 스킵
            targets.append(row_idx)

        total = len(targets)
        if total == 0:
            self.progress.emit(0, 0, "All rows already have SMILES.")
            self.finished_signal.emit(0, 0)
            wb.close()
            return

        success = 0
        fail = 0

        for i, row_idx in enumerate(targets):
            if self._stop:
                break

            cas = str(ws.cell(row=row_idx, column=2).value or "").strip()
            name = str(ws.cell(row=row_idx, column=3).value or "").strip()

            smiles = None
            if cas:
                smiles = _pubchem_smiles(cas)
            if not smiles and name:
                clean = name.split(",")[0].strip()
                smiles = _pubchem_smiles(clean)

            if smiles:
                ws.cell(row=row_idx, column=7, value=smiles)
                success += 1
                tag = "OK"
            else:
                ws.cell(row=row_idx, column=7, value="N/A")
                fail += 1
                tag = "N/A"

            self.progress.emit(i + 1, total, f"[{i+1}/{total}] {tag} | {cas} | {name}")

            # 중간 저장 (300개마다)
            if (i + 1) % 300 == 0:
                wb.save(self.db_path)

            time.sleep(0.22)

        wb.save(self.db_path)
        wb.close()
        self.finished_signal.emit(success, fail)


# ──────────────────────────────────────────────
#  Flask 서버 스레드
# ──────────────────────────────────────────────

class FlaskThread(QThread):
    def __init__(self, port=5000):
        super().__init__()
        self.port = port
        self.server = None

    def run(self):
        self.server = make_server("127.0.0.1", self.port, flask_app)
        self.server.serve_forever()

    def stop(self):
        if self.server:
            self.server.shutdown()


# ──────────────────────────────────────────────
#  PyQt6 메인 윈도우
# ──────────────────────────────────────────────

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("chemilocalDB - Server Controller")
        self.setFixedSize(560, 480)

        self.db_path = ""
        self.flask_thread = None
        self.smiles_thread = None

        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setSpacing(12)
        layout.setContentsMargins(20, 20, 20, 20)

        # ── Title ──
        title = QLabel("chemilocalDB")
        title.setFont(QFont("Segoe UI", 22, QFont.Weight.Bold))
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title.setStyleSheet("color: #1a1a2e;")
        layout.addWidget(title)

        subtitle = QLabel("Local Reagent Substructure Search System")
        subtitle.setAlignment(Qt.AlignmentFlag.AlignCenter)
        subtitle.setStyleSheet("color: #888; font-size: 12px;")
        layout.addWidget(subtitle)

        # ── separator ──
        line = QFrame()
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #ddd;")
        layout.addWidget(line)

        # ── DB 선택 ──
        db_row = QHBoxLayout()
        self.db_label = QLabel("No database selected")
        self.db_label.setStyleSheet("color: #666; font-size: 13px;")
        db_row.addWidget(self.db_label, 1)
        self.btn_db = QPushButton("Select DB (.xlsx)")
        self.btn_db.setStyleSheet(self._btn_style("#3498db"))
        self.btn_db.clicked.connect(self.select_db)
        db_row.addWidget(self.btn_db)
        layout.addLayout(db_row)

        # ── 서버 컨트롤 ──
        srv_row = QHBoxLayout()
        self.btn_start = QPushButton("Server Start")
        self.btn_start.setStyleSheet(self._btn_style("#27ae60"))
        self.btn_start.clicked.connect(self.toggle_server)
        self.btn_start.setEnabled(False)
        srv_row.addWidget(self.btn_start)

        self.btn_open = QPushButton("Open Browser")
        self.btn_open.setStyleSheet(self._btn_style("#2c3e50"))
        self.btn_open.clicked.connect(lambda: webbrowser.open("http://localhost:5000"))
        self.btn_open.setEnabled(False)
        srv_row.addWidget(self.btn_open)

        self.server_status = QLabel("Server OFF")
        self.server_status.setStyleSheet("color: #e74c3c; font-weight: bold; font-size: 13px;")
        self.server_status.setAlignment(Qt.AlignmentFlag.AlignCenter)
        srv_row.addWidget(self.server_status)
        layout.addLayout(srv_row)

        # ── SMILES Generator ──
        line2 = QFrame()
        line2.setFrameShape(QFrame.Shape.HLine)
        line2.setStyleSheet("color: #ddd;")
        layout.addWidget(line2)

        smiles_row = QHBoxLayout()
        self.btn_smiles = QPushButton("SMILES Generator")
        self.btn_smiles.setStyleSheet(self._btn_style("#8e44ad"))
        self.btn_smiles.clicked.connect(self.run_smiles_generator)
        self.btn_smiles.setEnabled(False)
        smiles_row.addWidget(self.btn_smiles)

        self.btn_stop_smiles = QPushButton("Stop")
        self.btn_stop_smiles.setStyleSheet(self._btn_style("#e74c3c"))
        self.btn_stop_smiles.clicked.connect(self.stop_smiles_generator)
        self.btn_stop_smiles.setEnabled(False)
        smiles_row.addWidget(self.btn_stop_smiles)
        layout.addLayout(smiles_row)

        self.progress_bar = QProgressBar()
        self.progress_bar.setStyleSheet("""
            QProgressBar { border: 1px solid #ddd; border-radius: 6px; height: 18px; text-align: center; font-size: 11px; }
            QProgressBar::chunk { background: #8e44ad; border-radius: 5px; }
        """)
        layout.addWidget(self.progress_bar)

        # ── 로그 ──
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setStyleSheet("background: #1a1a2e; color: #7ec8e3; font-family: Consolas; font-size: 12px; border-radius: 6px; padding: 8px;")
        self.log.setMaximumHeight(140)
        layout.addWidget(self.log)

        # ── Footer ──
        footer = QLabel("github.com/ssrihappy/chemilocalDB")
        footer.setAlignment(Qt.AlignmentFlag.AlignCenter)
        footer.setStyleSheet("color: #aaa; font-size: 11px;")
        layout.addWidget(footer)

        self._log("chemilocalDB ready. Select a database file to begin.")

    def _btn_style(self, color):
        return f"""
            QPushButton {{
                background: {color}; color: white; border: none;
                border-radius: 6px; padding: 10px 20px;
                font-size: 13px; font-weight: bold;
            }}
            QPushButton:hover {{ background: {color}dd; }}
            QPushButton:disabled {{ background: #bbb; }}
        """

    def _log(self, msg):
        self.log.append(msg)

    # ── DB 선택 ──
    def select_db(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select Reagent DB", "", "Excel Files (*.xlsx)")
        if not path:
            return
        self.db_path = path
        self.db_label.setText(Path(path).name)
        self._log(f"DB selected: {path}")

        total, valid = load_db(path)
        self._log(f"Loaded: {total} total rows, {valid} with valid SMILES")
        self.btn_start.setEnabled(True)
        self.btn_smiles.setEnabled(True)

    # ── 서버 ON/OFF ──
    def toggle_server(self):
        if self.flask_thread and self.flask_thread.isRunning():
            self.flask_thread.stop()
            self.flask_thread.wait()
            self.flask_thread = None
            self.server_status.setText("Server OFF")
            self.server_status.setStyleSheet("color: #e74c3c; font-weight: bold; font-size: 13px;")
            self.btn_start.setText("Server Start")
            self.btn_start.setStyleSheet(self._btn_style("#27ae60"))
            self.btn_open.setEnabled(False)
            self._log("Server stopped.")
        else:
            if not self.db_path:
                self._log("ERROR: No DB selected.")
                return
            load_db(self.db_path)
            self.flask_thread = FlaskThread(5000)
            self.flask_thread.start()
            self.server_status.setText("Server ON  (localhost:5000)")
            self.server_status.setStyleSheet("color: #27ae60; font-weight: bold; font-size: 13px;")
            self.btn_start.setText("Server Stop")
            self.btn_start.setStyleSheet(self._btn_style("#e74c3c"))
            self.btn_open.setEnabled(True)
            self._log("Server started at http://localhost:5000")
            webbrowser.open("http://localhost:5000")

    # ── SMILES Generator ──
    def run_smiles_generator(self):
        if not self.db_path:
            self._log("ERROR: No DB selected.")
            return
        self.btn_smiles.setEnabled(False)
        self.btn_stop_smiles.setEnabled(True)
        self.progress_bar.setValue(0)
        self._log("SMILES Generator started... (empty cells only)")

        self.smiles_thread = SmilesGeneratorThread(self.db_path)
        self.smiles_thread.progress.connect(self._on_smiles_progress)
        self.smiles_thread.finished_signal.connect(self._on_smiles_done)
        self.smiles_thread.start()

    def stop_smiles_generator(self):
        if self.smiles_thread:
            self.smiles_thread.stop()
            self._log("SMILES Generator stopping...")

    def _on_smiles_progress(self, current, total, msg):
        if total > 0:
            self.progress_bar.setMaximum(total)
            self.progress_bar.setValue(current)
        self._log(msg)

    def _on_smiles_done(self, success, fail):
        self._log(f"SMILES Generator done. Success: {success}, Failed(N/A): {fail}")
        self.btn_smiles.setEnabled(True)
        self.btn_stop_smiles.setEnabled(False)
        # DB 리로드
        if self.db_path:
            total, valid = load_db(self.db_path)
            self._log(f"DB reloaded: {valid} valid SMILES")

    def closeEvent(self, event):
        if self.flask_thread and self.flask_thread.isRunning():
            self.flask_thread.stop()
            self.flask_thread.wait()
        if self.smiles_thread and self.smiles_thread.isRunning():
            self.smiles_thread.stop()
            self.smiles_thread.wait()
        event.accept()


# ──────────────────────────────────────────────
#  메인
# ──────────────────────────────────────────────

if __name__ == "__main__":
    qt_app = QApplication(sys.argv)
    qt_app.setStyle("Fusion")
    window = MainWindow()
    window.show()
    sys.exit(qt_app.exec())
