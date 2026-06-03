import os
import re
import tempfile
import shutil
from io import BytesIO
from pathlib import Path

from flask import Flask, request, send_file, render_template_string
from werkzeug.utils import secure_filename
from docx import Document
from docx.oxml.ns import qn

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024  # 30 MB

# ---------------- KrutiDev / legacy Hindi -> Unicode converter ----------------

KRUTI_FIND = [
    "ñ","Q+Z","sas","aa",")Z","ZZ","‘","’","“","”",
    "å", "ƒ", "„", "…", "†", "‡", "ˆ", "‰", "Š", "‹",
    "¶+", "d+", "[+k","[+", "x+", "T+", "t+", "M+", "<+", "Q+", ";+", "j+", "u+",
    "Ùk", "Ù", "Dr", "–", "—","é","™","=kk","f=k",
    "à", "á", "â", "ã", "ºz", "º", "í", "{k", "{", "=", "«",
    "Nî", "Vî", "Bî", "Mî", "<î", "|", "K", "}",
    "J", "Vª", "Mª", "<ªª", "Nª", "Ø", "Ý", "nzZ", "æ", "ç", "Á", "xz", "#", ":",
    "v‚","vks", "vkS", "vk", "v", "b±", "Ã", "bZ", "b", "m", "Å", ",s", ",", "_",
    "ô", "d", "Dk", "D", "[k", "[", "x","Xk", "X", "Ä", "?k", "?", "³",
    "pkS", "p", "Pk", "P", "N", "t", "Tk", "T", ">", "÷", "¥",
    "ê", "ë", "V", "B", "ì", "ï", "M+", "<+", "M", "<", ".k", ".",
    "r", "Rk", "R", "Fk", "F", ")", "n", "/k", "èk", "/", "Ë", "è", "u", "Uk", "U",
    "i", "Ik", "I", "Q", "¶", "c", "Ck", "C", "Hk", "H", "e", "Ek", "E",
    ";", "¸", "j", "y", "Yk", "Y", "G", "o", "Ok", "O",
    "'k", "'", "\"k", "\"", "l", "Lk", "L", "g",
    "È", "z",
    "Ì", "Í", "Î", "Ï", "Ñ", "Ò", "Ó", "Ô", "Ö", "Ø", "Ù","Ük", "Ü",
    "‚", "ks", "kS", "k", "h", "q", "w", "`", "s", "S",
    "a", "¡", "%", "W", "•", "·", "∙", "·", "~j", "~", "\\","+"," ः",
    "^", "*", "Þ", "ß", "(", "¼", "½", "¿", "À", "¾", "A", "-", "&", "&", "Œ", "]","~ ","@"
]

KRUTI_REPLACE = [
    "॰","QZ+","sa","a","र्द्ध","Z","\"","\"","'","'",
    "०", "१", "२", "३", "४", "५", "६", "७", "८", "९",
    "फ़्", "क़", "ख़", "ख़्", "ग़", "ज़्", "ज़", "ड़", "ढ़", "फ़", "य़", "ऱ", "ऩ",
    "त्त", "त्त्", "क्त", "दृ", "कृ","न्न","न्न्","=k","f=",
    "ह्न", "ह्य", "हृ", "ह्म", "ह्र", "ह्", "द्द", "क्ष", "क्ष्", "त्र", "त्र्",
    "छ्य", "ट्य", "ठ्य", "ड्य", "ढ्य", "द्य", "ज्ञ", "द्व",
    "श्र", "ट्र", "ड्र", "ढ्र", "छ्र", "क्र", "फ्र", "र्द्र", "द्र", "प्र", "प्र", "ग्र", "रु", "रू",
    "ऑ", "ओ", "औ", "आ", "अ", "ईं", "ई", "ई", "इ", "उ", "ऊ", "ऐ", "ए", "ऋ",
    "क्क", "क", "क", "क्", "ख", "ख्", "ग", "ग", "ग्", "घ", "घ", "घ्", "ङ",
    "चै", "च", "च", "च्", "छ", "ज", "ज", "ज्", "झ", "झ्", "ञ",
    "ट्ट", "ट्ठ", "ट", "ठ", "ड्ड", "ड्ढ", "ड़", "ढ़", "ड", "ढ", "ण", "ण्",
    "त", "त", "त्", "थ", "थ्", "द्ध", "द", "ध", "ध", "ध्", "ध्", "ध्", "न", "न", "न्",
    "प", "प", "प्", "फ", "फ्", "ब", "ब", "ब्", "भ", "भ्", "म", "म", "म्",
    "य", "य्", "र", "ल", "ल", "ल्", "ळ", "व", "व", "व्",
    "श", "श्", "ष", "ष्", "स", "स", "स्", "ह",
    "ीं", "्र",
    "द्द", "ट्ट","ट्ठ","ड्ड","कृ","भ","्य","ड्ढ","झ्","क्र","त्त्","श","श्",
    "ॉ", "ो", "ौ", "ा", "ी", "ु", "ू", "ृ", "े", "ै",
    "ं", "ँ", "ः", "ॅ", "ऽ", "ऽ", "ऽ", "ऽ", "्र", "्", "?", "़",":",
    "‘", "’", "“", "”", ";", "(", ")", "{", "}", "=", "।", ".", "-", "µ", "॰", ",","् ","/"
]

DEVANAGARI_RE = re.compile(r"[\u0900-\u097F]")
KRUTI_FONT_MARKERS = ("kruti", "krutidev", "kruti dev", "devlys", "chanakya")
KRUTI_HINT_RE = re.compile(
    r"(\b(?:dk|esa|ls|gS|dh|ij|rFkk|vkSj|uhps|fn,|x,|fodYi|mÙkj|pqfu|fuEufyf|vfHk|ç|Ø)\b|[‚ÙçØª¶¼½¾])"
)

ELEMENTS = {
    "H","He","Li","Be","B","C","N","O","F","Ne","Na","Mg","Al","Si","P","S","Cl","Ar","K","Ca","Sc","Ti","V","Cr","Mn","Fe","Co","Ni","Cu","Zn","Ga","Ge","As","Se","Br","Kr","Rb","Sr","Y","Zr","Nb","Mo","Tc","Ru","Rh","Pd","Ag","Cd","In","Sn","Sb","Te","I","Xe","Cs","Ba","La","Ce","Pr","Nd","Pm","Sm","Eu","Gd","Tb","Dy","Ho","Er","Tm","Yb","Lu","Hf","Ta","W","Re","Os","Ir","Pt","Au","Hg","Tl","Pb","Bi","Po","At","Rn","Fr","Ra","Ac","Th","Pa","U","Np","Pu","Am","Cm","Bk","Cf","Es","Fm","Md","No","Lr","Rf","Db","Sg","Bh","Hs","Mt","Ds","Rg","Cn","Nh","Fl","Mc","Lv","Ts","Og"
}
ACRONYMS = {"STP", "IUPAC", "DNA", "RNA", "EDTA", "BOD", "COD", "TLC", "HPLC"}
SUB_SUP = "₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻³²"


def normalize_protected_token(token: str) -> str:
    return token.replace("¼", "(").replace("½", ")").replace("¾", "=")


def can_parse_as_elements(letters: str) -> bool:
    if not letters:
        return False
    i = 0
    found = False
    while i < len(letters):
        if not letters[i].isupper():
            return False
        sym = letters[i]
        if i + 1 < len(letters) and letters[i + 1].islower():
            two = letters[i:i+2]
            if two in ELEMENTS:
                i += 2
                found = True
                continue
        if sym in ELEMENTS:
            i += 1
            found = True
            continue
        return False
    return found


def is_formula_like(token: str) -> bool:
    t = normalize_protected_token(token).strip("[]{}.,;:")
    if not t:
        return False
    if t in ACRONYMS:
        return True
    if any(ch in t for ch in "Δ°⇌=<>≤≥"):
        return True
    if re.fullmatch(r"[A-D]-[IVX]+", t):
        return True
    if re.fullmatch(r"\([A-D]\)", t):
        return True
    letters_only = re.sub(r"[^A-Za-z]", "", t)
    if not letters_only:
        return False
    has_upper = any(c.isupper() for c in letters_only)
    if not has_upper:
        return False
    if t in ELEMENTS:
        return True
    if re.fullmatch(r"[A-Z]{2,6}", t):
        return True
    if any(c.isdigit() for c in t) or any(c in SUB_SUP for c in t) or any(c in "()+-–−·" for c in t):
        if can_parse_as_elements(letters_only) or re.fullmatch(r"[A-Z0-9()]+", re.sub(r"[₀-₉⁰-⁹⁺⁻³²+\-–−·.]", "", t)):
            return True
    if can_parse_as_elements(letters_only) and len(letters_only) <= 8:
        return True
    return False


def protect_special_tokens(text: str):
    protected = []

    def add(token: str) -> str:
        placeholder = chr(0xE000 + len(protected))
        protected.append(normalize_protected_token(token))
        return placeholder

    def sub_pattern(pattern: str, s: str, flags=0, filter_func=None):
        regex = re.compile(pattern, flags)

        def repl(m):
            token = m.group(0)
            if filter_func and not filter_func(token):
                return token
            return add(token)

        return regex.sub(repl, s)

    text = sub_pattern(r"\[[A-Za-z0-9¼½().+\-–−\s]+\][0-9₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻+\-–−]*", text)
    text = sub_pattern(r"\b[A-Za-zΔ][A-Za-z0-9Δ°₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻+\-–−]*\s*(?:=|¾|<|>|≤|≥)\s*[0-9.]+(?:\s*(?:[A-Za-zµ%°]+|[+\-–−][0-9]+))*", text)
    text = sub_pattern(r"\b[A-D]-(?:I|II|III|IV|V|VI|VII|VIII|IX|X)\b", text)
    text = sub_pattern(r"\([A-D]\)", text)
    text = sub_pattern(r"(?<=-)(?:I|II|III|IV|V|VI|VII|VIII|IX|X)\b", text)
    text = sub_pattern(r"\b\d+(?:\.\d+)?\s*(?:K|V|M|L|g|J|mol(?:[\-–−][0-9]+)?|K[\-–−][0-9]+)\b", text)

    token_re = r"(?<![A-Za-z])(?:\d*[A-ZΔ][A-Za-z0-9₀-₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻+\-–−·°().]*)(?![A-Za-z])"
    text = sub_pattern(token_re, text, filter_func=is_formula_like)
    return text, protected


def restore_special_tokens(text: str, protected) -> str:
    for i, token in enumerate(protected):
        text = text.replace(chr(0xE000 + i), token)
    return text


def krutidev_to_unicode(text: str) -> str:
    if not text:
        return text

    text, protected = protect_special_tokens(text)

    text = " " + text + " "
    pos = text.rfind("f")
    while pos != -1:
        if pos + 1 < len(text):
            text = text[:pos] + text[pos + 1] + text[pos] + text[pos + 2:]
        pos = text.rfind("f", 0, max(0, pos - 1))
    text = text.replace("f", "ि").strip()

    text = " " + text + " "
    pos = text.find("Z")
    matras = ["‚", "ks", "kS", "k", "h", "q", "w", "`", "s", "S", "a", "¡", "%", "W", "·", "~ ", "~"]
    while pos != -1:
        text = text.replace("Z", "", 1)
        insert_at = max(0, pos - 1)
        if pos - 1 >= 0 and text[pos - 1] in matras:
            insert_at = max(0, pos - 2)
        text = text[:insert_at] + "j~" + text[insert_at:]
        pos = text.find("Z")
    text = text.strip()

    for src, dst in zip(KRUTI_FIND, KRUTI_REPLACE):
        text = text.replace(src, dst)

    text = restore_special_tokens(text, protected)
    return text


def has_kruti_font(run) -> bool:
    names = []
    try:
        if run.font.name:
            names.append(run.font.name)
    except Exception:
        pass

    try:
        if run.style and run.style.font and run.style.font.name:
            names.append(run.style.font.name)
    except Exception:
        pass

    try:
        rPr = run._element.rPr
        if rPr is not None and rPr.rFonts is not None:
            for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                val = rPr.rFonts.get(qn(f"w:{attr}"))
                if val:
                    names.append(val)
    except Exception:
        pass

    joined = " ".join(names).lower()
    return any(marker in joined for marker in KRUTI_FONT_MARKERS)


def looks_like_legacy_hindi(text: str) -> bool:
    if not text or DEVANAGARI_RE.search(text):
        return False

    letters = sum(1 for c in text if c.isalpha())
    if letters < 3:
        return False

    return bool(KRUTI_HINT_RE.search(text))


def set_unicode_font(run, font_name="Mangal"):
    try:
        run.font.name = font_name
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()

        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            rFonts.set(qn(f"w:{attr}"), font_name)
    except Exception:
        pass


def iter_paragraphs(container):
    for p in getattr(container, "paragraphs", []):
        yield p

    for table in getattr(container, "tables", []):
        for row in table.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def convert_docx(input_path: str, output_path: str, auto_detect=True, force=False, font_name="Mangal"):
    doc = Document(input_path)
    stats = {"converted_runs": 0, "unchanged_runs": 0}

    containers = [doc]
    for section in doc.sections:
        containers.extend([
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ])

    seen = set()

    for container in containers:
        key = id(container)
        if key in seen:
            continue

        seen.add(key)

        for para in iter_paragraphs(container):
            for run in para.runs:
                original = run.text

                if not original or DEVANAGARI_RE.search(original):
                    stats["unchanged_runs"] += 1
                    continue

                should_convert = force or has_kruti_font(run) or (auto_detect and looks_like_legacy_hindi(original))

                if should_convert:
                    converted = krutidev_to_unicode(original)

                    if converted != original:
                        run.text = converted
                        set_unicode_font(run, font_name)
                        stats["converted_runs"] += 1
                    else:
                        stats["unchanged_runs"] += 1
                else:
                    stats["unchanged_runs"] += 1

    doc.save(output_path)
    return stats


PAGE = """
<!doctype html>
<html lang="hi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>QBG KrutiDev to Unicode Converter</title>
  <style>
    :root {
      --bg: #f5f7fb;
      --card: #ffffff;
      --text: #172033;
      --muted: #667085;
      --primary: #4f46e5;
      --primary-dark: #4338ca;
      --border: #d0d5dd;
      --success-bg: #ecfdf5;
      --success-border: #a7f3d0;
      --success-text: #065f46;
      --error-bg: #fef2f2;
      --error-border: #fecaca;
      --error-text: #991b1b;
    }

    * { box-sizing: border-box; }

    body {
      font-family: Arial, sans-serif;
      margin: 0;
      min-height: 100vh;
      background: radial-gradient(circle at top left, #eef2ff 0, transparent 34%), var(--bg);
      color: var(--text);
    }

    .wrap {
      width: min(960px, calc(100% - 28px));
      margin: 34px auto;
      background: var(--card);
      padding: 30px;
      border-radius: 20px;
      box-shadow: 0 18px 50px rgba(16, 24, 40, .10);
    }

    h1 { margin: 0 0 8px; font-size: 28px; line-height: 1.2; }
    h2 { margin: 0 0 14px; font-size: 20px; }
    p { line-height: 1.55; }

    .muted { color: var(--muted); font-size: 14px; }

    .box {
      border: 1px solid #e4e7ec;
      border-radius: 16px;
      padding: 20px;
      margin: 20px 0;
      background: #fff;
    }

    label { display: block; margin: 12px 0 7px; font-weight: 700; }

    input[type=text], textarea {
      width: 100%;
      padding: 11px 12px;
      border: 1px solid var(--border);
      border-radius: 10px;
      font-size: 15px;
      background: white;
    }

    textarea { min-height: 125px; font-size: 16px; resize: vertical; }

    .drop-zone {
      border: 2px dashed #a5b4fc;
      border-radius: 18px;
      padding: 34px 18px;
      text-align: center;
      background: #f8faff;
      transition: .16s ease;
      cursor: pointer;
      user-select: none;
    }

    .drop-zone.dragover {
      border-color: var(--primary);
      background: #eef2ff;
      transform: translateY(-1px);
      box-shadow: 0 8px 24px rgba(79, 70, 229, .15);
    }

    .drop-icon {
      font-size: 42px;
      line-height: 1;
      margin-bottom: 10px;
    }

    .drop-title {
      font-size: 18px;
      font-weight: 800;
      margin-bottom: 6px;
    }

    .file-input { display: none; }

    .file-name {
      margin-top: 12px;
      padding: 10px 12px;
      border-radius: 10px;
      background: #f2f4f7;
      color: #344054;
      display: none;
      word-break: break-word;
    }

    .row {
      display:flex;
      gap: 14px;
      flex-wrap: wrap;
      align-items: center;
      margin-top: 10px;
    }

    .check-label {
      display: inline-flex;
      align-items: center;
      gap: 7px;
      font-weight: 600;
      margin: 0;
    }

    button, .browse-btn {
      background: var(--primary);
      color: white;
      border: 0;
      padding: 12px 18px;
      border-radius: 10px;
      font-weight: 800;
      cursor: pointer;
      font-size: 15px;
      display: inline-block;
    }

    button:hover, .browse-btn:hover { background: var(--primary-dark); }

    .secondary-btn {
      background: white;
      color: var(--primary);
      border: 1px solid #c7d2fe;
      margin-left: 8px;
    }

    .secondary-btn:hover { background: #eef2ff; color: var(--primary-dark); }

    .ok {
      background: var(--success-bg);
      border: 1px solid var(--success-border);
      color: var(--success-text);
      padding: 12px;
      border-radius: 12px;
      margin: 14px 0;
    }

    .err {
      background: var(--error-bg);
      border: 1px solid var(--error-border);
      color: var(--error-text);
      padding: 12px;
      border-radius: 12px;
      margin: 14px 0;
    }

    .actions { margin-top: 16px; display: flex; gap: 10px; flex-wrap: wrap; align-items: center; }
    .small { font-size: 13px; }
  </style>
</head>
<body>
<div class="wrap">
  <h1>QBG KrutiDev/Legacy Hindi → Unicode Hindi Converter</h1>
  <p class="muted">DOCX को drag & drop करें. Output Unicode Hindi DOCX मिलेगा, जिसे QBG में direct paste किया जा सकता है. Images/diagrams untouched रहेंगे.</p>

  {% if message %}<div class="ok">{{ message }}</div>{% endif %}
  {% if error %}<div class="err">{{ error }}</div>{% endif %}

  <div class="box">
    <h2>1) Word file drag & drop करके convert करें</h2>

    <form id="docxForm" action="/convert-docx" method="post" enctype="multipart/form-data">
      <input id="fileInput" class="file-input" type="file" name="file" accept=".docx" required>

      <div id="dropZone" class="drop-zone" tabindex="0" role="button" aria-label="DOCX file upload area">
        <div class="drop-icon">📄</div>
        <div class="drop-title">DOCX file यहाँ drag & drop करें</div>
        <div class="muted">या file choose करने के लिए click करें</div>
        <div id="fileName" class="file-name"></div>
      </div>

      <label>Unicode font name</label>
      <input type="text" name="font" value="Mangal">

      <div class="row">
        <label class="check-label"><input type="checkbox" name="auto" checked> Auto-detect legacy Hindi runs</label>
        <label class="check-label"><input type="checkbox" name="force"> Force convert all non-Unicode text</label>
      </div>

      <p class="muted small">पहले Auto-detect से convert करें. Force option तभी use करें जब file में KrutiDev font info missing हो.</p>

      <div class="actions">
        <button type="submit">Convert DOCX</button>
        <button type="button" id="clearBtn" class="secondary-btn">Clear file</button>
        <span id="statusText" class="muted small"></span>
      </div>
    </form>
  </div>

  <div class="box">
    <h2>2) Quick text test</h2>
    <form action="/convert-text" method="post">
      <label>KrutiDev/legacy text paste करें</label>
      <textarea name="text" placeholder="uhps fn, x, fodYiksa esa ls lgh mÙkj pqfu,">{{ input_text or '' }}</textarea>
      <p><button type="submit">Convert Text</button></p>
    </form>

    {% if output_text %}
      <label>Unicode output</label>
      <textarea readonly>{{ output_text }}</textarea>
    {% endif %}
  </div>
</div>

<script>
  const dropZone = document.getElementById('dropZone');
  const fileInput = document.getElementById('fileInput');
  const fileName = document.getElementById('fileName');
  const clearBtn = document.getElementById('clearBtn');
  const statusText = document.getElementById('statusText');
  const form = document.getElementById('docxForm');

  function showFile(file) {
    if (!file) {
      fileName.style.display = 'none';
      fileName.textContent = '';
      statusText.textContent = '';
      return;
    }
    fileName.style.display = 'block';
    fileName.textContent = 'Selected: ' + file.name;
    statusText.textContent = '';
  }

  function setFile(file) {
    if (!file) return;

    if (!file.name.toLowerCase().endsWith('.docx')) {
      statusText.textContent = 'Only .docx file upload करें.';
      fileInput.value = '';
      showFile(null);
      return;
    }

    const dataTransfer = new DataTransfer();
    dataTransfer.items.add(file);
    fileInput.files = dataTransfer.files;
    showFile(file);
  }

  dropZone.addEventListener('click', () => fileInput.click());
  dropZone.addEventListener('keydown', (event) => {
    if (event.key === 'Enter' || event.key === ' ') {
      event.preventDefault();
      fileInput.click();
    }
  });

  fileInput.addEventListener('change', () => {
    showFile(fileInput.files[0]);
  });

  ['dragenter', 'dragover'].forEach(eventName => {
    dropZone.addEventListener(eventName, (event) => {
      event.preventDefault();
      event.stopPropagation();
      dropZone.classList.add('dragover');
    });
  });

  ['dragleave', 'drop'].forEach(eventName => {
    dropZone.addEventListener(eventName, (event) => {
      event.preventDefault();
      event.stopPropagation();
      dropZone.classList.remove('dragover');
    });
  });

  dropZone.addEventListener('drop', (event) => {
    const file = event.dataTransfer.files[0];
    setFile(file);
  });

  clearBtn.addEventListener('click', () => {
    fileInput.value = '';
    showFile(null);
  });

  form.addEventListener('submit', () => {
    statusText.textContent = 'Converting... download automatically start होगा.';
  });
</script>
</body>
</html>
"""


@app.route("/", methods=["GET"])
def index():
    return render_template_string(PAGE)


@app.route("/healthz")
def healthz():
    return "ok"


@app.route("/convert-text", methods=["POST"])
def convert_text():
    input_text = request.form.get("text", "")
    output_text = krutidev_to_unicode(input_text)
    return render_template_string(PAGE, input_text=input_text, output_text=output_text)


@app.route("/convert-docx", methods=["POST"])
def convert_docx_route():
    f = request.files.get("file")

    if not f or not f.filename.lower().endswith(".docx"):
        return render_template_string(PAGE, error="Please upload a .docx file."), 400

    font = request.form.get("font", "Mangal").strip() or "Mangal"
    auto_detect = "auto" in request.form
    force = "force" in request.form

    safe_name = secure_filename(f.filename) or "input.docx"
    tmpdir = tempfile.mkdtemp(prefix="qbg_converter_")
    input_path = os.path.join(tmpdir, safe_name)
    stem = Path(safe_name).stem
    output_path = os.path.join(tmpdir, f"{stem}_Unicode_for_QBG.docx")

    f.save(input_path)

    try:
        convert_docx(input_path, output_path, auto_detect=auto_detect, force=force, font_name=font)
    except Exception as e:
        return render_template_string(PAGE, error=f"Conversion failed: {e}"), 500

    with open(output_path, "rb") as fp:
        data = BytesIO(fp.read())

    data.seek(0)

    try:
        shutil.rmtree(tmpdir, ignore_errors=True)
    except Exception:
        pass

    download_name = f"{stem}_Unicode_for_QBG.docx"

    return send_file(
        data,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)