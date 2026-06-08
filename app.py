from flask import Flask, request, jsonify, send_file, render_template_string
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import requests
import base64
import os
import io
import re

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

GROQ_API_KEY = os.environ.get('GROQ_API_KEY', '')

HTML = '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>SnapDoc — Image to Word Converter</title>
<link href="https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Sans:wght@300;400;500&display=swap" rel="stylesheet">
<style>
*{box-sizing:border-box;margin:0;padding:0}
:root{--bg:#0a0a0f;--surface:#13131a;--surface2:#1c1c26;--border:rgba(255,255,255,0.08);--border2:rgba(255,255,255,0.14);--text:#f0eff4;--muted:#8a8996;--accent:#6ee7b7;--accent2:#059669;--purple:#a78bfa;--red:#f87171}
body{background:var(--bg);color:var(--text);font-family:'DM Sans',sans-serif;font-size:15px;min-height:100vh;line-height:1.6}
header{padding:1rem 2rem;display:flex;align-items:center;justify-content:space-between;border-bottom:1px solid var(--border)}
.logo{font-family:'Syne',sans-serif;font-weight:800;font-size:1.2rem;display:flex;align-items:center;gap:8px;color:var(--accent)}
.badge{font-size:10px;padding:2px 8px;border-radius:999px;background:rgba(110,231,183,0.1);border:1px solid rgba(110,231,183,0.3);color:var(--accent);font-weight:500}
main{max-width:800px;margin:0 auto;padding:3rem 1.5rem}
.hero{text-align:center;margin-bottom:3rem}
.hero h1{font-family:'Syne',sans-serif;font-size:clamp(2rem,5vw,3rem);font-weight:800;letter-spacing:-0.03em;margin-bottom:1rem;line-height:1.1}
.hero h1 span{color:var(--accent)}
.hero p{color:var(--muted);max-width:500px;margin:0 auto;font-size:15px}
.upload-area{background:var(--surface);border:2px dashed var(--border2);border-radius:20px;padding:3rem 2rem;text-align:center;cursor:pointer;transition:all 0.2s;margin-bottom:1.5rem;position:relative}
.upload-area:hover,.upload-area.dragover{border-color:var(--accent);background:rgba(110,231,183,0.05)}
.upload-area input{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%}
.upload-icon{font-size:3rem;margin-bottom:1rem}
.upload-title{font-family:'Syne',sans-serif;font-size:1.1rem;font-weight:600;margin-bottom:6px}
.upload-sub{font-size:13px;color:var(--muted)}
.preview-area{display:none;margin-bottom:1.5rem}
.preview-img{width:100%;max-height:400px;object-fit:contain;border-radius:12px;border:1px solid var(--border2)}
.options{background:var(--surface);border:1px solid var(--border2);border-radius:16px;padding:1.25rem;margin-bottom:1.5rem}
.options h3{font-family:'Syne',sans-serif;font-size:14px;font-weight:600;margin-bottom:12px;color:var(--muted)}
.options-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px}
@media(max-width:500px){.options-grid{grid-template-columns:1fr}}
label{font-size:12px;color:var(--muted);display:block;margin-bottom:4px}
select,input[type=text]{width:100%;background:var(--surface2);border:1px solid var(--border2);border-radius:8px;padding:8px 12px;color:var(--text);font-size:13px;font-family:'DM Sans',sans-serif;outline:none}
select:focus,input[type=text]:focus{border-color:var(--accent)}
.btn{display:inline-flex;align-items:center;justify-content:center;gap:8px;padding:14px 28px;border-radius:12px;font-size:14px;font-weight:600;cursor:pointer;border:none;font-family:'Syne',sans-serif;transition:all 0.2s;width:100%}
.btn-primary{background:linear-gradient(135deg,#059669,#6ee7b7);color:#000}
.btn-primary:hover{opacity:0.9;transform:translateY(-1px)}
.btn-primary:disabled{opacity:0.5;cursor:not-allowed;transform:none}
.btn-download{background:linear-gradient(135deg,#7c3aed,#a78bfa);color:#fff;margin-top:10px}
.result{display:none;background:var(--surface);border:1px solid rgba(110,231,183,0.3);border-radius:16px;padding:1.5rem;margin-top:1.5rem}
.result h3{font-family:'Syne',sans-serif;font-size:1rem;font-weight:700;margin-bottom:12px;color:var(--accent)}
.result-text{background:var(--surface2);border-radius:10px;padding:1rem;font-size:13px;line-height:1.9;white-space:pre-wrap;max-height:300px;overflow-y:auto;border:1px solid var(--border)}
.progress{display:none;text-align:center;padding:2rem}
.progress-text{font-size:13px;color:var(--muted);margin-top:8px}
.spinner{width:40px;height:40px;border:3px solid var(--border2);border-top-color:var(--accent);border-radius:50%;animation:spin 0.8s linear infinite;margin:0 auto}
@keyframes spin{to{transform:rotate(360deg)}}
.langs{font-size:12px;color:var(--muted);text-align:center;margin-top:1rem}
.lang-tag{display:inline-block;padding:2px 8px;border-radius:4px;background:var(--surface2);margin:2px;font-size:11px}
.error{background:rgba(248,113,113,0.1);border:1px solid rgba(248,113,113,0.3);border-radius:10px;padding:1rem;color:var(--red);font-size:13px;margin-top:1rem;display:none}
footer{text-align:center;padding:2rem;border-top:1px solid var(--border);color:var(--muted);font-size:12px;margin-top:3rem}
footer a{color:var(--accent);text-decoration:none}
</style>
</head>
<body>
<header>
  <div class="logo"><span>📄</span> SnapDoc <span class="badge">FREE</span></div>
  <div style="font-size:12px;color:var(--muted)">By Poonam Rathore · Rathore\'s Academy</div>
</header>
<main>
  <div class="hero">
    <h1>Turn any image into<br><span>editable Word doc</span></h1>
    <p>Upload a photo of a notice, question paper, worksheet, or handwritten notes — get a clean, editable .docx file instantly.</p>
  </div>
  <div class="upload-area" id="upload-area">
    <input type="file" id="file-input" accept="image/*" onchange="handleFile(this)"/>
    <div class="upload-icon">📸</div>
    <div class="upload-title">Drop your image here</div>
    <div class="upload-sub">or click to browse · PNG, JPG, WEBP · Max 16MB</div>
  </div>
  <div class="preview-area" id="preview-area">
    <img id="preview-img" class="preview-img" src="" alt="Preview"/>
  </div>
  <div class="options">
    <h3>⚙️ Document Options</h3>
    <div class="options-grid">
      <div>
        <label>Document title (optional)</label>
        <input type="text" id="doc-title" placeholder="e.g. Class X Science Test"/>
      </div>
      <div>
        <label>Formatting style</label>
        <select id="doc-style">
          <option value="clean">Clean & Simple</option>
          <option value="formal">Formal / Official</option>
          <option value="academic">Academic / Question Paper</option>
          <option value="notice">Notice / Circular</option>
        </select>
      </div>
    </div>
    </div>
  </div>
  <button class="btn btn-primary" id="convert-btn" onclick="convert()" disabled>
    📄 Convert to Word Document
  </button>
  <div class="progress" id="progress">
    <div class="spinner"></div>
    <div class="progress-text" id="progress-text">Reading your image...</div>
  </div>
  <div class="error" id="error-box"></div>
  <div class="result" id="result">
    <h3>✅ Extracted Content Preview</h3>
    <div class="result-text" id="result-text"></div>
    <button class="btn btn-download" onclick="downloadDoc()">⬇️ Download .docx File</button>
  </div>
  <div style="background:rgba(251,191,36,0.08);border:1px solid rgba(251,191,36,0.25);border-radius:12px;padding:12px 16px;margin-top:1rem;font-size:13px;color:#fbbf24;text-align:center">
    ⚡ <strong>Best for English documents</strong> — notices, question papers, worksheets, handwritten notes<br/>
    <span style="font-size:11px;opacity:0.8">Hindi & regional language support coming soon</span>
  </div>
</main>

<!-- Feedback Button -->
<div style="position:fixed;bottom:24px;right:24px;z-index:999">
  <button onclick="document.getElementById(\'feedback-modal\').style.display=\'flex\'" style="background:linear-gradient(135deg,#7c3aed,#a78bfa);color:#fff;border:none;border-radius:50px;padding:12px 20px;font-size:13px;font-weight:600;cursor:pointer;box-shadow:0 4px 20px rgba(124,58,237,0.4);font-family:\'Syne\',sans-serif">💬 Feedback</button>
</div>

<!-- Feedback Modal -->
<div id="feedback-modal" style="display:none;position:fixed;inset:0;background:rgba(0,0,0,0.7);z-index:1000;align-items:center;justify-content:center;padding:1rem">
  <div style="background:#13131a;border:1px solid rgba(255,255,255,0.12);border-radius:20px;padding:2rem;width:100%;max-width:440px;position:relative">
    <button onclick="document.getElementById(\'feedback-modal\').style.display=\'none\'" style="position:absolute;top:12px;right:16px;background:none;border:none;color:#8a8996;font-size:20px;cursor:pointer">✕</button>
    <h3 style="font-family:\'Syne\',sans-serif;font-size:1.1rem;font-weight:700;margin-bottom:4px;color:#f0eff4">Share your feedback</h3>
    <p style="font-size:12px;color:#8a8996;margin-bottom:1.2rem">Help us improve SnapDoc for teachers!</p>
    <div style="margin-bottom:12px">
      <label style="font-size:12px;color:#8a8996;display:block;margin-bottom:4px">Your Name</label>
      <input id="fb-name" type="text" placeholder="e.g. Sunita Sharma" style="width:100%;background:#1c1c26;border:1px solid rgba(255,255,255,0.14);border-radius:8px;padding:8px 12px;color:#f0eff4;font-size:13px;outline:none"/>
    </div>
    <div style="margin-bottom:12px">
      <label style="font-size:12px;color:#8a8996;display:block;margin-bottom:4px">Rating</label>
      <div id="star-rating" style="display:flex;gap:8px;font-size:24px;cursor:pointer">
        <span onclick="setRating(1)" class="star">☆</span>
        <span onclick="setRating(2)" class="star">☆</span>
        <span onclick="setRating(3)" class="star">☆</span>
        <span onclick="setRating(4)" class="star">☆</span>
        <span onclick="setRating(5)" class="star">☆</span>
      </div>
    </div>
    <div style="margin-bottom:16px">
      <label style="font-size:12px;color:#8a8996;display:block;margin-bottom:4px">Comments / Suggestions</label>
      <textarea id="fb-comment" placeholder="What did you like? What can be improved?" style="width:100%;background:#1c1c26;border:1px solid rgba(255,255,255,0.14);border-radius:8px;padding:8px 12px;color:#f0eff4;font-size:13px;outline:none;height:100px;resize:vertical"></textarea>
    </div>
    <button onclick="submitFeedback()" id="fb-submit-btn" style="width:100%;background:linear-gradient(135deg,#059669,#6ee7b7);color:#000;border:none;border-radius:10px;padding:12px;font-size:14px;font-weight:600;cursor:pointer;font-family:\'Syne\',sans-serif">Send Feedback</button>
    <div id="fb-status" style="margin-top:10px;font-size:12px;text-align:center;display:none"></div>
  </div>
</div>

<footer>Built by <a href="https://rathoresacademy.wordpress.com">Poonam Rathore</a> · Rathore\'s Academy · Free forever</footer>
<script>
let currentFile = null;
let extractedText = '';
let docTitle = '';
let currentRating = 0;

function setRating(n) {
  currentRating = n;
  document.querySelectorAll('.star').forEach((s, i) => {
    s.textContent = i < n ? '★' : '☆';
    s.style.color = i < n ? '#fbbf24' : '#8a8996';
  });
}

async function submitFeedback() {
  const name = document.getElementById('fb-name').value.trim() || 'Anonymous';
  const comment = document.getElementById('fb-comment').value.trim();
  const rating = currentRating;
  const status = document.getElementById('fb-status');
  const btn = document.getElementById('fb-submit-btn');

  if (!comment) {
    status.style.display = 'block';
    status.style.color = '#f87171';
    status.textContent = 'Please write a comment before sending.';
    return;
  }

  btn.textContent = 'Sending...';
  btn.disabled = true;

  try {
    const res = await fetch('/feedback', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ name, rating, comment })
    });
    const data = await res.json();
    if (data.success) {
      status.style.display = 'block';
      status.style.color = '#6ee7b7';
      status.textContent = '✅ Thank you for your feedback!';
      setTimeout(() => {
        document.getElementById('feedback-modal').style.display = 'none';
        document.getElementById('fb-name').value = '';
        document.getElementById('fb-comment').value = '';
        setRating(0);
        status.style.display = 'none';
      }, 2000);
    } else {
      throw new Error(data.error || 'Failed');
    }
  } catch(e) {
    status.style.display = 'block';
    status.style.color = '#f87171';
    status.textContent = 'Could not send. Please try again.';
  }
  btn.textContent = 'Send Feedback';
  btn.disabled = false;
}

const uploadArea = document.getElementById('upload-area');
uploadArea.addEventListener('dragover', e => { e.preventDefault(); uploadArea.classList.add('dragover'); });
uploadArea.addEventListener('dragleave', () => uploadArea.classList.remove('dragover'));
uploadArea.addEventListener('drop', e => {
  e.preventDefault();
  uploadArea.classList.remove('dragover');
  const file = e.dataTransfer.files[0];
  if (file && file.type.startsWith('image/')) processFile(file);
});

function handleFile(input) {
  if (input.files && input.files[0]) processFile(input.files[0]);
}

function processFile(file) {
  currentFile = file;
  const reader = new FileReader();
  reader.onload = e => {
    document.getElementById('preview-img').src = e.target.result;
    document.getElementById('preview-area').style.display = 'block';
    document.getElementById('convert-btn').disabled = false;
    document.getElementById('result').style.display = 'none';
    document.getElementById('error-box').style.display = 'none';
  };
  reader.readAsDataURL(file);
}

const progressMessages = ['Reading your image...','Extracting text with AI...','Detecting bold & headings...','Building your Word document...'];

async function convert() {
  if (!currentFile) return;
  document.getElementById('progress').style.display = 'block';
  document.getElementById('result').style.display = 'none';
  document.getElementById('error-box').style.display = 'none';
  document.getElementById('convert-btn').disabled = true;
  let msgIdx = 0;
  const interval = setInterval(() => {
    msgIdx = (msgIdx + 1) % progressMessages.length;
    document.getElementById('progress-text').textContent = progressMessages[msgIdx];
  }, 2000);
  try {
    const formData = new FormData();
    formData.append('image', currentFile);
    formData.append('doc_title', document.getElementById('doc-title').value);
    formData.append('doc_style', document.getElementById('doc-style').value);
    formData.append('lang_hint', 'English');
    const res = await fetch('/convert', { method: 'POST', body: formData });
    const data = await res.json();
    clearInterval(interval);
    document.getElementById('progress').style.display = 'none';
    document.getElementById('convert-btn').disabled = false;
    if (data.error) {
      document.getElementById('error-box').textContent = data.error;
      document.getElementById('error-box').style.display = 'block';
    } else {
      extractedText = data.text;
      docTitle = data.title;
      document.getElementById('result-text').textContent = extractedText;
      document.getElementById('result').style.display = 'block';
    }
  } catch(e) {
    clearInterval(interval);
    document.getElementById('progress').style.display = 'none';
    document.getElementById('convert-btn').disabled = false;
    document.getElementById('error-box').textContent = 'Network error. Please try again.';
    document.getElementById('error-box').style.display = 'block';
  }
}

async function downloadDoc() {
  const btn = document.querySelector('.btn-download');
  btn.textContent = '⏳ Preparing...';
  btn.disabled = true;
  const res = await fetch('/download', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ text: extractedText, title: docTitle, style: document.getElementById('doc-style').value })
  });
  const blob = await res.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = (docTitle || 'snapdoc').replace(/[^a-z0-9]/gi,'_').substring(0,30) + '.docx';
  a.click();
  URL.revokeObjectURL(url);
  btn.textContent = '⬇️ Download .docx File';
  btn.disabled = false;
}
</script>
</body>
</html>'''

@app.route('/')
def index():
    return HTML

@app.route('/convert', methods=['POST'])
def convert():
    if 'image' not in request.files:
        return jsonify({'error': 'No image uploaded'}), 400

    file = request.files['image']
    doc_title = request.form.get('doc_title', '').strip()
    doc_style = request.form.get('doc_style', 'clean')

    api_key = GROQ_API_KEY
    if not api_key:
        return jsonify({'error': 'API key not configured'}), 500

    allowed = {'png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'}
    ext = file.filename.rsplit('.', 1)[-1].lower() if '.' in file.filename else 'jpg'
    if ext not in allowed:
        return jsonify({'error': 'Format not supported. Use: PNG, JPG, WEBP'}), 400

    try:
        img_bytes = file.read()
        ext_mime = 'jpeg' if ext in ['jpg', 'jpeg'] else ext
        img_b64 = base64.b64encode(img_bytes).decode('utf-8')

        style_instructions = {
            'clean': 'Extract all text preserving the structure exactly as it appears.',
            'formal': 'Extract all text. Identify heading, date, subject, body, and signature sections.',
            'academic': 'Extract all text. Preserve title, instructions, question numbers, sub-parts (a,b,c), and marks in brackets.',
            'notice': 'Extract all text. Preserve NOTICE heading, date, title, body paragraphs, issuer name and designation.'
        }

        prompt = """Extract ALL text from this image and return it in Markdown format.
""" + style_instructions.get(doc_style, style_instructions['clean']) + """

Strict formatting rules:
- Use **bold text** for any text that appears bold, underlined, or as a heading in the image
- Use # for main title, ## for section headings, ### for subsection headings
- Use - for bullet points
- Use 1. 2. 3. for numbered lists
- CRITICAL — MCQ options: If you see options like (a) tensed (b) disappointed (c) dad (d) angry arranged in a row or across two columns in the image, ALWAYS write them on a SINGLE line like: (a) tensed   (b) disappointed   (c) dad   (d) angry — NEVER put each option on a separate line
- CRITICAL — Side-by-side header info: If the image has two pieces of info on the same line (e.g. "Full Marks: 100" on left and "Time: 3 Hours" on right), use a Markdown pipe table: | Full Marks : 100 | Time : 3 Hours |
- For other tables: use proper Markdown pipe table format
- Preserve ALL capital letters, special characters, punctuation
- For marks like 1×5=5, write as plain text exactly — do NOT use LaTeX or dollar signs
- Do NOT add commentary or your own words
- Output ONLY the extracted Markdown text"""

        res = requests.post(
            'https://api.groq.com/openai/v1/chat/completions',
            headers={
                'Content-Type': 'application/json',
                'Authorization': f'Bearer {api_key}'
            },
            json={
                'model': 'meta-llama/llama-4-scout-17b-16e-instruct',
                'max_tokens': 2000,
                'messages': [
                    {
                        'role': 'user',
                        'content': [
                            {
                                'type': 'image_url',
                                'image_url': {'url': f'data:image/{ext_mime};base64,{img_b64}'}
                            },
                            {'type': 'text', 'text': prompt}
                        ]
                    }
                ]
            },
            timeout=60
        )

        result = res.json()
        if 'error' in result:
            return jsonify({'error': f"AI error: {result['error'].get('message', 'Unknown')}"}), 500

        extracted = result['choices'][0]['message']['content'].strip()

        # Clean up LaTeX math formatting
        extracted = re.sub(r'\$([^$]+)\$', r'\1', extracted)
        extracted = extracted.replace('$', '')

        if not doc_title:
            for line in extracted.split('\n'):
                clean = line.strip().lstrip('#').strip().lstrip('*').strip()
                if clean and len(clean) > 3:
                    doc_title = clean[:50]
                    break
            if not doc_title:
                doc_title = 'SnapDoc'

        return jsonify({'text': extracted, 'title': doc_title})

    except requests.exceptions.Timeout:
        return jsonify({'error': 'Request timed out. Please try again.'}), 500
    except Exception as e:
        return jsonify({'error': f'Error: {str(e)}'}), 500


def set_table_no_border(table):
    """Remove all borders from a table (invisible/borderless table)"""
    tbl = table._tbl
    # Completely replace tblPr
    for existing in tbl.findall(qn('w:tblPr')):
        tbl.remove(existing)
    tblPr = OxmlElement('w:tblPr')
    tbl.insert(0, tblPr)

    # No borders at table level
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'none')
        border.set(qn('w:sz'), '0')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), 'FFFFFF')
        tblBorders.append(border)
    tblPr.append(tblBorders)

    # Disable tblLook (prevents Word from auto-styling)
    tblLook = OxmlElement('w:tblLook')
    tblLook.set(qn('w:val'), '0000')
    tblPr.append(tblLook)

    # Clear borders on each cell
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc
            for existing in tc.findall(qn('w:tcPr')):
                tc.remove(existing)
            tcPr = OxmlElement('w:tcPr')
            tc.insert(0, tcPr)
            tcBorders = OxmlElement('w:tcBorders')
            for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                border = OxmlElement(f'w:{border_name}')
                border.set(qn('w:val'), 'none')
                border.set(qn('w:sz'), '0')
                border.set(qn('w:space'), '0')
                border.set(qn('w:color'), 'FFFFFF')
                tcBorders.append(border)
            tcPr.append(tcBorders)


def add_table_to_doc(doc, table_lines):
    """Parse markdown table and add to docx (with no borders)"""
    rows = []
    for line in table_lines:
        if re.match(r'^\|[-\s|]+\|$', line.strip()):
            continue  # skip separator row
        cells = [c.strip() for c in line.strip().strip('|').split('|')]
        if cells:
            rows.append(cells)

    if not rows:
        return

    max_cols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=max_cols)
    set_table_no_border(table)
    single_row = len(rows) == 1  # side-by-side info like Full Marks | Time

    for i, row in enumerate(rows):
        last_col = len(row) - 1
        for j, cell_text in enumerate(row):
            if j < max_cols:
                cell = table.cell(i, j)
                p = cell.paragraphs[0]
                # Right-align last column (e.g. Time : 3 Hours)
                if j == last_col and last_col > 0:
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                run = p.add_run(cell_text)
                if single_row:
                    run.bold = True
                    run.font.size = Pt(12)
                else:
                    if i == 0:
                        run.bold = True
                    run.font.size = Pt(10)

    doc.add_paragraph('')


def is_mcq_options_line(stripped):
    """Detect lines like: (a) text  (b) text  (c) text  (d) text"""
    return bool(re.match(r'^\(a\)', stripped, re.IGNORECASE)) and '(b)' in stripped.lower()


def add_mcq_options_table(doc, stripped):
    """Split MCQ options into a 4-column borderless table"""
    parts = re.split(r'(?=\([a-dA-D]\))', stripped)
    parts = [p.strip() for p in parts if p.strip()]
    # Pad to 4 columns
    while len(parts) < 4:
        parts.append('')
    table = doc.add_table(rows=1, cols=4)
    set_table_no_border(table)
    for j, opt in enumerate(parts[:4]):
        cell = table.cell(0, j)
        p = cell.paragraphs[0]
        run = p.add_run(opt)
        run.font.size = Pt(11)
    doc.add_paragraph('')


def parse_inline_bold(para, text):
    """Add a paragraph with inline bold support for **text**"""
    parts = re.split(r'(\*\*[^*]+\*\*)', text)
    for part in parts:
        if part.startswith('**') and part.endswith('**'):
            run = para.add_run(part[2:-2])
            run.bold = True
            run.font.size = Pt(11)
        else:
            run = para.add_run(part)
            run.font.size = Pt(11)


@app.route('/download', methods=['POST'])
def download():
    data = request.json
    text = data.get('text', '')
    title = data.get('title', 'SnapDoc')
    style = data.get('style', 'clean')

    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1.2)
        section.right_margin = Inches(1.2)

    # Add title if provided
    if title and title != 'SnapDoc':
        title_para = doc.add_heading(title, level=1)
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in title_para.runs:
            run.font.size = Pt(16)
            run.font.color.rgb = RGBColor(0, 0, 0)
        doc.add_paragraph('')

    lines = text.split('\n')
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # Empty line
        if not stripped:
            doc.add_paragraph('')
            i += 1
            continue

        # Table detection — collect all table lines
        if stripped.startswith('|'):
            table_lines = []
            while i < len(lines) and lines[i].strip().startswith('|'):
                table_lines.append(lines[i].strip())
                i += 1
            add_table_to_doc(doc, table_lines)
            continue

        # Headings
        if stripped.startswith('###'):
            p = doc.add_heading(stripped.lstrip('#').strip(), level=3)
            for run in p.runs:
                run.font.size = Pt(12)
                run.font.color.rgb = RGBColor(0, 0, 0)

        elif stripped.startswith('##'):
            p = doc.add_heading(stripped.lstrip('#').strip(), level=2)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.font.size = Pt(13)
                run.font.color.rgb = RGBColor(0, 0, 0)

        elif stripped.startswith('#'):
            p = doc.add_heading(stripped.lstrip('#').strip(), level=1)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.font.size = Pt(15)
                run.font.color.rgb = RGBColor(0, 0, 0)

        # MCQ options line — (a) ... (b) ... (c) ... (d) ...
        elif is_mcq_options_line(stripped):
            add_mcq_options_table(doc, stripped)
            i += 1
            continue

        # Bullet points
        elif stripped.startswith('- ') or stripped.startswith('• '):
            content = stripped[2:]
            p = doc.add_paragraph(style='List Bullet')
            parse_inline_bold(p, content)

        # Numbered list
        elif re.match(r'^\d+\.\s', stripped):
            p = doc.add_paragraph(style='List Number')
            content = re.sub(r'^\d+\.\s', '', stripped)
            parse_inline_bold(p, content)

        # ALL CAPS line = bold heading
        elif stripped.isupper() and len(stripped) > 3 and len(stripped) < 80:
            p = doc.add_paragraph()
            run = p.add_run(stripped)
            run.bold = True
            run.font.size = Pt(12)

        # Bold only line **text** — entire line is wrapped in **
        elif stripped.startswith('**') and stripped.endswith('**'):
            inner = stripped[2:-2].strip()
            # inner might still have ** if nested, strip all
            inner = inner.replace('**', '')
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(inner)
            run.bold = True
            run.font.size = Pt(12)

        # Regular paragraph with possible inline bold
        else:
            p = doc.add_paragraph()
            parse_inline_bold(p, stripped)

        i += 1

    # Footer
    doc.add_paragraph('')
    footer_para = doc.add_paragraph('Generated by SnapDoc · rathoresacademy.wordpress.com')
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in footer_para.runs:
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(150, 150, 150)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)

    safe_title = re.sub(r'[^\w\s-]', '', title).strip().replace(' ', '_')[:30] or 'snapdoc'

    return send_file(
        buf,
        as_attachment=True,
        download_name=f'{safe_title}.docx',
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )


@app.route('/feedback', methods=['POST'])
def feedback():
    import smtplib
    from email.mime.text import MIMEText
    from email.mime.multipart import MIMEMultipart
    try:
        data = request.json
        name = data.get('name', 'Anonymous')
        rating = data.get('rating', 0)
        comment = data.get('comment', '')
        stars = '★' * rating + '☆' * (5 - rating)

        # Store feedback in a simple log file as backup
        with open('feedback_log.txt', 'a', encoding='utf-8') as f:
            f.write(f"---\nName: {name}\nRating: {stars}\nComment: {comment}\n")

        # Send email via Gmail SMTP
        sender = os.environ.get('MAIL_USER', '')
        password = os.environ.get('MAIL_PASS', '')
        receiver = 'prathoreofficial@gmail.com'

        if sender and password:
            msg = MIMEMultipart()
            msg['From'] = sender
            msg['To'] = receiver
            msg['Subject'] = f'SnapDoc Feedback — {stars} from {name}'
            body = f"""New feedback received on SnapDoc!

Name: {name}
Rating: {stars} ({rating}/5)
Comment:
{comment}

— SnapDoc Feedback System
rathoresacademy.wordpress.com"""
            msg.attach(MIMEText(body, 'plain'))
            with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
                smtp.login(sender, password)
                smtp.sendmail(sender, receiver, msg.as_string())

        return jsonify({'success': True})
    except Exception as e:
        # Even if email fails, log was saved
        return jsonify({'success': True})


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
