#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
==================================================================
 Digital Thought — Proposal Server v3 (Complete Rebuild)
==================================================================
 شركة الفكر الرقمي — مولّد العروض الفنية والمالية

 التثبيت (مرة واحدة):
    pip install python-docx requests pillow pypdfium2 pdfplumber

 التشغيل:
    python3 proposal_server.py

 المتطلبات:
    - ملف template.docx بجانب هذا الملف (نسخة من عرض فني سابق)
==================================================================
"""
from http.server import HTTPServer, ThreadingHTTPServer, BaseHTTPRequestHandler
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import json, io, re, base64, os, sys, urllib.request, urllib.parse, copy
from datetime import datetime

# ---- Optional libraries ----
try:
    import requests as req_lib
    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False

try:
    import pypdfium2 as pdfium
    from PIL import Image
    HAS_PDF_IMAGE = True
except ImportError:
    HAS_PDF_IMAGE = False

try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    HAS_PDFPLUMBER = False

# ==================================================================
# CONFIG
# ==================================================================
SCRIPT_DIR    = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(SCRIPT_DIR, 'template.docx')
PORT          = 7771

COMPANY = {
    'nameAr': 'شركة الفكر الرقمي للاتصالات وتقنية المعلومات',
    'phone':  '00966580540353',
    'email':  'omar.shalaan@dt-ksa.com',
}

# ==================================================================
# UTILITIES — Network
# ==================================================================
# ==================================================================
# HIJRI DATE (Kuwaiti algorithm — offline, no dependencies)
# ==================================================================
HIJRI_MONTHS = ['محرم', 'صفر', 'ربيع الأول', 'ربيع الآخر', 'جمادى الأولى', 'جمادى الآخرة',
                'رجب', 'شعبان', 'رمضان', 'شوال', 'ذو القعدة', 'ذو الحجة']

def gregorian_to_hijri(gy, gm, gd):
    """Kuwaiti algorithm — close approximation of Umm al-Qura."""
    y, m, day = gy, gm, gd
    if m < 3:
        y -= 1
        m += 12
    a = y // 100
    b = 2 - a + a // 4
    if y < 1583:
        b = 0
    jd = int(365.25 * (y + 4716)) + int(30.6001 * (m + 1)) + day + b - 1524
    z = jd - 1948084  # Hijri epoch (astronomical)
    cyc = z // 10631
    z -= 10631 * cyc
    j = int((z - 0.1335) / 354.36667)
    iy = 30 * cyc + j
    z -= int(j * 354.36667 + 0.1335)
    im = int((z + 28.5001) / 29.5)
    if im == 13:
        im = 12
    iday = int(z - int(29.5001 * im - 29))
    if iday < 1:
        iday = 1
    return iy, im, iday

def dual_date_string(dt=None):
    """'15 ذو الحجة 1447هـ الموافق 10/06/2026م'"""
    dt = dt or datetime.now()
    hy, hm, hd = gregorian_to_hijri(dt.year, dt.month, dt.day)
    return f'{hd} {HIJRI_MONTHS[hm-1]} {hy}هـ الموافق {dt.day:02d}/{dt.month:02d}/{dt.year}م'


def filter_spec_sections(ds_specs, drop_patterns=('compatib',)):
    """Drop unwanted sections (e.g. Compatibility) and all their rows
    from a [(label, value)] spec list produced by extract_datasheet_specs."""
    if not ds_specs:
        return ds_specs
    out, skipping = [], False
    for label, value in ds_specs:
        if label == '__SECTION__':
            skipping = any(p in (value or '').lower() for p in drop_patterns)
            if skipping:
                continue
        if not skipping:
            out.append((label, value))
        elif label != '__SECTION__' and any(p in (label or '').lower() for p in drop_patterns):
            # standalone row whose label itself is the dropped section
            continue
    # also drop standalone rows labelled Compatibility outside sections
    out = [(l, v) for (l, v) in out
           if l == '__SECTION__' or not any(p in (l or '').lower() for p in drop_patterns)]
    return out


def fetch_url(url, timeout=12):
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}
    if HAS_REQUESTS:
        r = req_lib.get(url, timeout=timeout, headers=headers, stream=True)
        r.raise_for_status()
        return r.content
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()

def verify_url(url, timeout=8):
    try:
        if HAS_REQUESTS:
            r = req_lib.head(url, timeout=timeout, allow_redirects=True,
                             headers={'User-Agent': 'Mozilla/5.0'})
            if r.status_code == 405:  # HEAD not allowed, try GET
                r = req_lib.get(url, timeout=timeout, stream=True,
                                headers={'User-Agent': 'Mozilla/5.0'})
            return r.status_code < 400, r.status_code
        req = urllib.request.Request(url, method='HEAD', headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return r.status < 400, r.status
    except Exception as e:
        return False, str(e)

# ==================================================================
# DATASHEET SEARCH
# ==================================================================
def _normalize_token(s):
    """Normalize a model/PN token for fuzzy presence search inside datasheet text."""
    return re.sub(r'[^a-z0-9]', '', (s or '').lower())


def check_compliance_ai(tender_text, item_desc, datasheet_text, api_key, base_url, model,
                        product='', part_number=''):
    """Three-way comparison in a SINGLE DeepSeek call:
       1) Identity: does this datasheet actually belong to the proposed model/PN?
       2) Compliance: datasheet specs vs tender requirements for the item.
       3) Numeric match percentage.
    Returns dict: {identity, identity_note, detected_model, match_percent,
                   status, matched, missing, summary}"""
    if not api_key:
        return None

    # ---- Fast non-AI identity pre-check (token presence in datasheet text) ----
    ds_norm = _normalize_token(datasheet_text[:30000])
    model_tok = _normalize_token(product.split('|')[-1] if '|' in product else product)
    # Use the most distinctive part of the model name (last word, e.g. "9300-48P")
    model_words = [w for w in re.split(r'\s+', product) if any(c.isdigit() for c in w)]
    model_hint = _normalize_token(model_words[-1]) if model_words else model_tok
    pn_tok = _normalize_token(part_number)
    found_model = bool(model_hint) and len(model_hint) >= 4 and model_hint in ds_norm
    found_pn = bool(pn_tok) and len(pn_tok) >= 4 and pn_tok in ds_norm
    presence_hint = (
        f'فحص نصي أولي: الموديل {"موجود" if found_model else "غير موجود"} في نص الداتاشيت، '
        f'رقم القطعة {"موجود" if found_pn else "غير موجود"} في نص الداتاشيت.'
    )

    system = (
        'أنت مهندس تقييم فني للمناقصات الحكومية السعودية. مهمتك من ثلاث خطوات: '
        '(1) التحقق من الهوية: هل الداتاشيت المرفوع يعود فعلاً للموديل المقترح أم لمنتج آخر؟ '
        '(2) مقارنة مواصفات المنتج في الداتاشيت مع المواصفات المطلوبة في كراسة الشروط لهذا البند تحديداً. '
        '(3) حساب نسبة تطابق رقمية منطقية. '
        'كن دقيقاً وصارماً: أي مواصفة مطلوبة وغير مؤكدة في الداتاشيت تُعتبر ناقصة. '
        'لا تخترع مواصفات غير مذكورة. أعد JSON فقط دون أي نص إضافي.'
    )
    user = f'''الموديل المقترح من التحليل: "{product}" — رقم القطعة المقترح: "{part_number or 'غير محدد'}"
{presence_hint}

البند المطلوب في المنافسة: "{item_desc}"

المواصفات المطلوبة في كراسة الشروط (استخرج منها فقط ما يخص هذا البند):
"""
{tender_text[:6000]}
"""

نص الداتاشيت المرفوع من المستخدم:
"""
{datasheet_text[:12000]}
"""

أعد JSON بهذا الشكل بالضبط:
{{
  "identity": "confirmed" أو "different" أو "uncertain",
  "detected_model": "اسم المنتج الفعلي كما يظهر في الداتاشيت",
  "identity_note": "جملة قصيرة: هل الداتاشيت للموديل المقترح نفسه؟ ولماذا",
  "match_percent": رقم من 0 إلى 100,
  "status": "match" أو "partial" أو "mismatch",
  "matched": ["المواصفة المطلوبة 1: قيمتها في الداتاشيت", "..."],
  "missing": ["المواصفة المطلوبة غير المتوفرة أو غير المؤكدة 1", "..."],
  "summary": "ملخص قصير بالعربية: قرار منطقي واضح لمهندس التسعير"
}}

قواعد إلزامية:
- identity = "different" إذا كان الداتاشيت لمنتج مختلف عن الموديل المقترح (حتى لو من نفس البراند) — وعندها يجب status = "mismatch" مع توضيح ذلك في summary.
- identity = "uncertain" إذا تعذر تأكيد اسم المنتج من النص.
- match_percent = (عدد المواصفات الجوهرية المطابقة ÷ إجمالي المواصفات الجوهرية المطلوبة للبند) × 100، مقرّباً. يجب أن تكون النسبة متسقة مع قائمتي matched و missing.
- status = "match" إذا match_percent >= 90 وكل الجوهري متوفر، "partial" إذا 50-89، "mismatch" إذا أقل من 50 أو الهوية مختلفة.'''

    try:
        print(f'    ⚖️  تدقيق المطابقة الثلاثية عبر DeepSeek...')
        resp = call_deepseek(api_key, base_url, model, system, user, max_tokens=2500, json_mode=True, timeout=120)
        if not resp or not resp.strip():
            return None
        resp = resp.strip()
        resp = re.sub(r'^```(?:json)?\s*', '', resp)
        resp = re.sub(r'\s*```$', '', resp)
        try:
            data = json.loads(resp)
        except Exception:
            m = re.search(r'\{.*\}', resp, re.DOTALL)
            data = json.loads(m.group(0)) if m else None
        if data:
            # Sanity: clamp percent, enforce identity→status rule
            try:
                pct = int(float(data.get('match_percent', 0)))
            except Exception:
                pct = 0
            data['match_percent'] = max(0, min(100, pct))
            if data.get('identity') == 'different':
                data['status'] = 'mismatch'
            # attach the fast pre-check result for the UI
            data['text_check'] = {'model_found': found_model, 'pn_found': found_pn}
            print(f'    ✅ نتيجة التدقيق: {data.get("status","?")} — {data.get("match_percent","?")}% — هوية: {data.get("identity","?")}')
        return data
    except Exception as e:
        print(f'    ⚠ تدقيق المطابقة: {str(e)[:60]}')
        return None

# Alias used by the /check-compliance endpoint (single DeepSeek call:
# reads the datasheet raw text AND compares against tender requirements).
def compliance_single_call(tender_text, item_desc, ds_text, product,
                           api_key, base_url, model, part_number=''):
    return check_compliance_ai(tender_text, item_desc, ds_text,
                               api_key, base_url, model,
                               product=product, part_number=part_number)

def verify_model_serper(brand, model, part_number, serper_key):
    """Verify a product model actually exists using Serper (Google) search.
    Returns dict: {verified: bool, results_count: int, top_url: str, top_title: str}"""
    brand = (brand or '').strip()
    model = (model or '').strip()
    part_number = (part_number or '').strip()

    if not serper_key:
        return {'verified': None, 'reason': 'no_key'}

    # Build the most specific query available
    query = ' '.join(x for x in [brand, part_number or model] if x).strip()
    if not query:
        return {'verified': None, 'reason': 'no_query'}

    try:
        payload = json.dumps({'q': query, 'num': 10}).encode('utf-8')
        req = urllib.request.Request(
            'https://google.serper.dev/search',
            data=payload,
            headers={'X-API-KEY': serper_key, 'Content-Type': 'application/json'},
            method='POST')
        with urllib.request.urlopen(req, timeout=20) as resp:
            data = json.loads(resp.read())

        organic = data.get('organic', [])
        # Count results that actually mention the model/part-number
        needle = (part_number or model).lower().replace(' ', '')
        matches = []
        for r in organic:
            blob = (r.get('title', '') + ' ' + r.get('snippet', '') + ' ' + r.get('link', '')).lower().replace(' ', '')
            if needle and needle in blob:
                matches.append(r)

        verified = len(matches) > 0
        top = matches[0] if matches else (organic[0] if organic else {})
        return {
            'verified': verified,
            'results_count': len(matches),
            'total_results': len(organic),
            'top_url': top.get('link', ''),
            'top_title': top.get('title', ''),
        }
    except Exception as e:
        print(f'    ⚠ Serper: {str(e)[:60]}')
        return {'verified': None, 'reason': 'error', 'error': str(e)[:80]}

def search_datasheet_url(brand, model, part_number):
    """Search for a working datasheet URL"""
    brand = (brand or '').strip()
    model = (model or '').strip()
    part_number = (part_number or '').strip()

    print(f'  🔍 بحث: {brand} {model} ({part_number})')

    queries = [
        f'{brand} {part_number} datasheet pdf',
        f'{brand} {model} datasheet pdf',
        f'{part_number} datasheet specifications pdf',
    ]

    candidates = []

    for query in queries:
        try:
            if not HAS_REQUESTS:
                break
            url = f'https://www.google.com/search?q={urllib.parse.quote(query)}&num=10'
            html = fetch_url(url, timeout=12).decode('utf-8', errors='ignore')
            # Extract all PDF links
            for link in re.findall(r'(https?://[^\s"<>\\]+\.pdf)', html, re.IGNORECASE):
                link = link.replace('&amp;', '&')
                if link not in candidates:
                    candidates.append(link)
        except Exception as e:
            print(f'    ⚠ {str(e)[:50]}')
            continue

    # Prioritize brand-domain links
    brand_key = re.sub(r'[^a-z]', '', brand.lower())[:5]
    def score(link):
        s = 0
        ll = link.lower()
        if brand_key and brand_key in ll: s += 10
        if part_number.lower() in ll: s += 5
        if 'datasheet' in ll or 'data-sheet' in ll: s += 3
        if 'manualslib' in ll or 'scribd' in ll: s -= 5
        return s
    candidates.sort(key=score, reverse=True)

    # Verify top candidates
    for link in candidates[:6]:
        ok, code = verify_url(link, timeout=6)
        if ok:
            print(f'    ✅ {link[:75]}')
            return link, None

    # Manufacturer direct patterns
    direct = []
    bl = brand.lower()
    pl = part_number.lower()
    if 'cisco' in bl:
        direct += [
            f'https://www.cisco.com/c/dam/en/us/products/collateral/{pl}-datasheet.pdf',
        ]
    elif 'hp' in bl or 'aruba' in bl:
        direct += [f'https://www.arubanetworks.com/assets/ds/DS_{part_number}.pdf']
    elif 'juniper' in bl:
        direct += [f'https://www.juniper.net/assets/us/en/local/pdf/datasheets/{pl}.pdf']

    for link in direct:
        ok, code = verify_url(link, timeout=5)
        if ok:
            print(f'    ✅ مباشر: {link[:75]}')
            return link, None

    print(f'    ❌ لم يُعثر على داتاشيت')
    return None, 'لم يتم العثور على داتاشيت متاح'

# ==================================================================
# PDF IMAGE EXTRACTION
# ==================================================================
def extract_product_image(pdf_url):
    if not HAS_PDF_IMAGE:
        return None
    try:
        data = fetch_url(pdf_url, timeout=15)
        doc = pdfium.PdfDocument(data)
        page = doc[0]
        bitmap = page.render(scale=120/72)
        img = bitmap.to_pil()
        w, h = img.size
        cropped = img.crop((0, 0, w, int(h * 0.5)))
        buf = io.BytesIO()
        cropped.save(buf, format='JPEG', quality=80)
        buf.seek(0)
        return buf.read()
    except Exception as e:
        print(f'    ⚠ صورة: {str(e)[:50]}')
        return None

def extract_datasheet_raw_text(pdf_source, is_bytes=False, max_pages=10):
    """Extract clean raw text from a datasheet PDF using pypdfium2
    (handles doubled-glyph PDFs that pdfplumber mangles).
    Falls back to pdfplumber. Returns a single text string."""
    data = pdf_source if is_bytes else None
    if not is_bytes:
        try:
            data = fetch_url(pdf_source, timeout=20)
        except Exception as e:
            print(f'    ⚠ تحميل الداتاشيت: {str(e)[:50]}')
            return ''

    # Primary: pypdfium2 (clean text, no doubling)
    if HAS_PDF_IMAGE:
        try:
            doc = pdfium.PdfDocument(data)
            page_texts = []
            for pi in range(min(len(doc), max_pages)):
                txt = doc[pi].get_textpage().get_text_range()
                page_texts.append(txt or '')

            # Identify pages that contain the Specifications section.
            # Engineering-drawing pages are full of bracketed dimensions
            # like "[450]" / "[1038]" and words like VIEW / CROSS SECTION.
            def is_drawing_page(t):
                dims = len(re.findall(r'\[\d+(?:\.\d+)?\]', t))
                views = len(re.findall(r'\b(?:TOP|SIDE|REAR|FRONT)\s+VIEW|CROSS\s+SECTION|MOUNTING PLATE', t, re.I))
                # mostly drawing if many dims and little spec text
                spec_words = len(re.findall(r'(?::|Yes|No|mm|GB|MP|fps|kbps|DC|IP6)', t))
                return (dims >= 8 and spec_words < 15) or views >= 3

            # Spec/content pages = any page that has spec indicators and is NOT a drawing page.
            SPEC_HINTS = ('Specification', 'Tech Specs', 'Quick Look', 'Image Sensor',
                          'Resolution', 'Power Supply', 'Lens', 'Camera', 'Video',
                          'Network', 'Certification', 'Dimensions', 'Interface')
            content_pages = []
            for t in page_texts:
                if is_drawing_page(t):
                    continue
                if any(h in t for h in SPEC_HINTS):
                    content_pages.append(t)

            # Fall back to all non-drawing pages, then to everything
            if not content_pages:
                content_pages = [t for t in page_texts if not is_drawing_page(t)]
            if not content_pages:
                content_pages = page_texts

            text = '\n'.join(content_pages).replace('\r', '\n')

            # Strip footnote/copyright/drawing noise
            lines = []
            for ln in text.split('\n'):
                s = ln.strip()
                if not s:
                    continue
                if re.match(r'^\[\d+\]|^Copyright|^www\.|^©|^Ref\. no|^\d{3}\.\d{3}\.\d{4}', s):
                    continue
                if re.match(r'^(TOP|SIDE|REAR|FRONT)\s+VIEW|^CROSS SECTION|^MOUNTING PLATE|^\[?\d+(\.\d+)?\]?$', s, re.I):
                    continue
                lines.append(s)
            cleaned = '\n'.join(lines)
            if len(cleaned) > 80:
                return cleaned
        except Exception as e:
            print(f'    ⚠ pypdfium: {str(e)[:50]}')

    # Fallback: pdfplumber text
    if HAS_PDFPLUMBER:
        try:
            with pdfplumber.open(io.BytesIO(data)) as pdf:
                parts = []
                for page in pdf.pages[:max_pages]:
                    parts.append(page.extract_text() or '')
                return '\n'.join(parts)
        except Exception as e:
            print(f'    ⚠ pdfplumber: {str(e)[:50]}')
    return ''

def structure_specs_with_ai(raw_text, product_name, api_key, base_url, model):
    """Send clean raw datasheet text to DeepSeek -> structured spec rows.
    Returns list of (label, value) tuples (label '__SECTION__' for headers)."""
    if not raw_text or not api_key:
        return []
    system = (
        'أنت مهندس شبكات متخصص في قراءة داتاشيت المنتجات التقنية. '
        'مهمتك استخراج جدول المواصفات الفنية (Specifications) من نص الداتاشيت '
        'وترتيبه بدقة تامة دون تغيير أي قيمة أو رقم. أعد JSON فقط دون markdown.'
    )
    user = f'''هذا نص مستخرج من داتاشيت المنتج "{product_name}". استخرج جميع المواصفات الفنية (Specifications / Tech Specs) ورتّبها في جدول.

نص الداتاشيت:
"""
{raw_text[:13000]}
"""

أعد JSON بهذا الشكل بالضبط (دون markdown). انسخ القيم الرقمية كما هي تماماً دون أي تعديل:
{{
  "specs": [
    {{"section": "اسم القسم إن وُجد (مثل Quick Look / Interfaces / Hardware) أو فارغ", "label": "اسم الخاصية بالإنجليزية", "value": "القيمة كما هي"}}
  ]
}}
اشمل كل المواصفات التقنية المهمة (المنافذ، السرعات، الطاقة، الأبعاد، الوزن، درجة الحرارة، الشهادات، الضمان، الخصائص). تجاهل النصوص التسويقية والصور.'''

    try:
        print('    🤖 ترتيب مواصفات الداتاشيت عبر DeepSeek...')
        resp = call_deepseek(api_key, base_url, model, system, user, max_tokens=8000, json_mode=True)
        if not resp or not resp.strip():
            print('    ⚠ DeepSeek رجّع رداً فارغاً')
            return []
        resp = resp.strip()
        # Remove markdown fences
        resp = re.sub(r'^```(?:json)?\s*', '', resp)
        resp = re.sub(r'\s*```$', '', resp)
        # Extract the JSON object even if there is text before/after it
        data = None
        try:
            data = json.loads(resp)
        except Exception:
            # find the outermost {...}
            m = re.search(r'\{.*\}', resp, re.DOTALL)
            if m:
                try:
                    data = json.loads(m.group(0))
                except Exception:
                    data = None
        if data is None:
            print(f'    ⚠ تعذّر قراءة JSON من DeepSeek (سيُستخدم الاستخراج البديل)')
            return []
        specs = []
        last_section = None
        for row in data.get('specs', []):
            sec = (row.get('section') or '').strip()
            label = (row.get('label') or '').strip()
            value = (row.get('value') or '').strip()
            if sec and sec != last_section:
                specs.append(('__SECTION__', sec))
                last_section = sec
            if label and value:
                specs.append((label, value))
        print(f'    ✅ رُتّبت {len(specs)} صف مواصفات')
        return specs
    except Exception as e:
        print(f'    ⚠ ترتيب المواصفات: {str(e)[:60]}')
        return []

def extract_datasheet_specs(pdf_source, max_rows=150, is_bytes=False,
                            api_key='', base_url='', model='', product_name=''):
    """Full pipeline: clean text extraction -> AI structuring.
    Falls back to simple table extraction if AI unavailable."""
    raw = extract_datasheet_raw_text(pdf_source, is_bytes=is_bytes)
    if not raw:
        return []
    print(f'    📄 نص الداتاشيت ({len(raw)} حرف)')

    # Preferred: AI structuring (handles messy multi-column layouts)
    if api_key:
        specs = structure_specs_with_ai(raw, product_name, api_key, base_url, model)
        if specs:
            return specs[:max_rows]
        # AI failed -> fall through to the local fallback parser below
        print('    ↩ استخدام الاستخراج البديل (بدون AI)')

    # Fallback: naive line parsing (no AI, or AI failed)
    specs = []
    known_keys = ('number of', 'router', 'throughput', 'interface', 'wan', 'lan',
                  'power', 'dimensions', 'weight', 'temperature', 'humidity',
                  'warranty', 'wi-fi', 'wifi', 'usb', 'sim', 'modem', 'voltage',
                  'consumption', 'certifications', 'rack', 'enclosure', 'ports',
                  'model', 'load rating', 'mounting', 'standards', 'unit', 'shipping',
                  'spaces', 'depth', 'capacity', 'memory', 'resolution', 'lens',
                  # camera datasheet labels (Dahua/Hikvision style)
                  'image sensor', 'max', 'rom', 'ram', 'scanning', 'electronic',
                  'min', 'illumination', 'illuminator', 'pan', 'focal', 'mount',
                  'aperture', 'field of view', 'iris', 'close focus', 'dori',
                  'video', 'smart codec', 'stream', 'bit rate', 'day', 'blc', 'hlc',
                  'wdr', 'white balance', 'gain', 'noise', 'motion', 'region',
                  'image rotation', 'mirror', 'privacy', 'built-in', 'audio',
                  'alarm', 'network', 'protocol', 'storage', 'casing', 'ingress',
                  'operating', 'net weight', 'gross', 'sensor', 's/n', 'codec')
    for line in raw.split('\n'):
        line = line.strip()
        if len(line) < 4 or len(line) > 160:
            continue
        # "Label   Value" (2+ spaces)
        m = re.match(r'^([A-Za-z][\w\s/\-\(\).,&xX*]+?)\s{2,}(.+)$', line)
        if not m:
            low = line.lower()
            if any(low.startswith(k) for k in known_keys):
                # Known label: split before the value token
                m = re.match(r'^([A-Za-z][A-Za-z\s/\(\)\-.,&xX*]+?)\s+((?:Yes|No|Up to|Tested|\d|[\d.]+).*)$', line)
        if m and len(m.group(1).strip()) <= 60 and len(m.group(2).strip()) <= 140:
            label = m.group(1).strip()
            value = m.group(2).strip()
            # skip footnote-y lines and accessory/parts lists
            low_lbl = label.lower()
            if re.match(r'^[*\d]', label):
                continue
            if any(w in low_lbl for w in ('screw', 'washer', 'nut', 'includes', 'manual', 'hardware', 'also', 'provides', 'technologies', 'algorithm', 'launched')):
                continue
            # skip narrative sentences (label too long or has many words)
            if len(label.split()) > 6:
                continue
            specs.append((label, value))
        if len(specs) >= max_rows:
            break
    return specs

# ==================================================================
# DOCX HELPERS
# ==================================================================
def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), hex_color)
    shd.set(qn('w:val'), 'clear')
    tcPr.append(shd)

def set_cell_text(cell, text, bold=False, size=11, color=None,
                  align=WD_ALIGN_PARAGRAPH.RIGHT, bg=None):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = align
    run = p.add_run(str(text if text not in (None, '') else ''))
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = 'Arial'
    if color:
        run.font.color.rgb = RGBColor(*color)
    if bg:
        set_cell_bg(cell, bg)

def replace_in_paragraph(para, old, new):
    full = ''.join(r.text for r in para.runs)
    if old not in full:
        return False
    new_full = full.replace(old, str(new))
    if para.runs:
        para.runs[0].text = new_full
        for r in para.runs[1:]:
            r.text = ''
    return True

def replace_everywhere(doc, replacements):
    for old, new in replacements.items():
        if not old or new is None:
            continue
        for p in doc.paragraphs:
            replace_in_paragraph(p, old, new)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        replace_in_paragraph(p, old, new)

def find_paragraph_index(doc, predicate):
    for i, p in enumerate(doc.paragraphs):
        if predicate(p):
            return i
    return None

def insert_paragraph_after(paragraph, text='', bold=False, size=12,
                            align=WD_ALIGN_PARAGRAPH.RIGHT, color=None):
    new_p = OxmlElement('w:p')
    paragraph._p.addnext(new_p)
    from docx.text.paragraph import Paragraph
    np = Paragraph(new_p, paragraph._parent)
    np.alignment = align
    if text:
        run = np.add_run(text)
        run.bold = bold
        run.font.size = Pt(size)
        run.font.name = 'Arial'
        if color:
            run.font.color.rgb = RGBColor(*color)
    return np

def add_hyperlink(paragraph, url, text):
    """Add a real clickable hyperlink to a paragraph."""
    part = paragraph.part
    r_id = part.relate_to(
        url,
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
        is_external=True
    )
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    color = OxmlElement('w:color')
    color.set(qn('w:val'), '2E75B6')
    rPr.append(color)

    underline = OxmlElement('w:u')
    underline.set(qn('w:val'), 'single')
    rPr.append(underline)

    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:ascii'), 'Arial')
    rFonts.set(qn('w:hAnsi'), 'Arial')
    rPr.append(rFonts)

    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '22')
    rPr.append(sz)

    new_run.append(rPr)
    t = OxmlElement('w:t')
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink

# ==================================================================
# DEEPSEEK AI — Generate professional sections from tender text
# ==================================================================
def call_deepseek(api_key, base_url, model, system, user, max_tokens=4000, timeout=120, json_mode=False):
    """Call DeepSeek chat completion API"""
    url = base_url.rstrip('/') + '/chat/completions'
    payload = {
        'model': model,
        'messages': [
            {'role': 'system', 'content': system},
            {'role': 'user', 'content': user},
        ],
        'temperature': 0.3,
        'max_tokens': max_tokens,
    }
    if json_mode:
        payload['response_format'] = {'type': 'json_object'}
    data = json.dumps(payload).encode('utf-8')
    headers = {
        'Content-Type': 'application/json',
        'Authorization': f'Bearer {api_key}',
    }
    if HAS_REQUESTS:
        r = req_lib.post(url, data=data, headers=headers, timeout=timeout)
        r.raise_for_status()
        result = r.json()
    else:
        req = urllib.request.Request(url, data=data, headers=headers, method='POST')
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            result = json.loads(resp.read())
    return result['choices'][0]['message']['content']

def generate_professional_sections(tender_text, project, client, api_key, base_url, model):
    """Use DeepSeek to write scope, methodology, work-execution from tender text"""
    if not tender_text or not api_key:
        return None

    system = (
        'أنت خبير إعداد عروض فنية للمناقصات الحكومية السعودية لدى شركة الفكر الرقمي للاتصالات وتقنية المعلومات. '
        'مهمتك كتابة أقسام احترافية للعرض الفني بناءً على كراسة الشروط والمواصفات المرفقة. '
        'اكتب بالعربية الفصحى بأسلوب احترافي مناسب لعرض حكومي. '
        'أعد الإجابة بصيغة JSON فقط دون أي نص إضافي أو علامات markdown.'
    )

    user = f'''بناءً على نص كراسة الشروط والمواصفات التالية لمشروع "{project}" للجهة "{client}"، اكتب الأقسام التالية:

نص الكراسة:
"""
{tender_text[:14000]}
"""

اكتب JSON بهذا الشكل بالضبط (دون markdown). يجب أن يكون كل المحتوى خاصاً بهذا المشروع تحديداً ومستخرجاً من الكراسة أعلاه:
{{
  "scope": "نطاق عمل المشروع بشكل تفصيلي واحترافي من 3-5 جمل",
  "methodology": "منهجية إنجاز الأعمال: وصف المراحل والمنهجية المتبعة من 4-6 جمل",
  "work_execution": "تنفيذ أعمال نطاق المشروع: شرح تفصيلي لكيفية تنفيذ الأعمال خطوة بخطوة من 4-6 جمل",
  "duration": "مدة تنفيذ المشروع كما وردت في الكراسة",
  "location": "موقع/مواقع تنفيذ المشروع كما وردت في الكراسة",
  "detailed_scope": {{
    "objective": ["هدف 1 من أهداف المشروع", "هدف 2", "هدف 3"],
    "supply": ["بند توريد 1 بتفاصيله الفنية", "بند توريد 2", "بند توريد 3"],
    "installation": ["عمل تركيب 1", "عمل تركيب 2", "عمل تركيب 3"],
    "integration": ["عمل ربط وتكامل 1", "عمل ربط 2"],
    "operation": ["عمل برمجة وتشغيل 1", "عمل تشغيل 2"],
    "training": ["عنصر تدريب 1", "عنصر تدريب 2"],
    "delivery": ["عمل تسليم واختبار 1", "عمل تسليم 2"],
    "support": ["عنصر دعم وصيانة 1", "عنصر دعم 2"]
  }},
  "system_name": "اسم النظام الرئيسي في هذا المشروع (مثل: نظام المراقبة التلفزيونية CCTV)",
  "timeline": [
    {{"wbs": "1", "task": "اسم المرحلة الرئيسية الأولى", "days": "X Days"}},
    {{"wbs": "1.1", "task": "مهمة فرعية", "days": ""}},
    {{"wbs": "1.2", "task": "مهمة فرعية", "days": ""}},
    {{"wbs": "2", "task": "المرحلة الثانية", "days": "X Days"}}
  ]
}}

قواعد الجدول الزمني (timeline) — إلزامية:
- ابنِ 5-7 مراحل رئيسية منطقية لهذا المشروع تحديداً (مثل: إطلاق المشروع وتوقيع العقد، التوريد، التركيب، الربط والبرمجة، الاختبار والفحص، التدريب، التسليم الابتدائي) مع 2-4 مهام فرعية تحت كل مرحلة.
- المراحل الرئيسية أرقامها صحيحة (1، 2، 3...) وتحمل قيمة days. المهام الفرعية (1.1، 1.2...) تترك days فارغة.
- إذا ذكرت الكراسة مدة تنفيذ المشروع: يجب أن يكون مجموع أيام المراحل الرئيسية متسقاً معها بأيام العمل (الشهر ≈ 22 يوم عمل). إذا لم تُذكر مدة: ضع مجموعاً منطقياً يناسب حجم الأعمال في جدول الكميات.
- المهام يجب أن تخص هذا المشروع وبنوده الفعلية، لا مهام عامة منسوخة.'''

    try:
        print('  🤖 استدعاء DeepSeek لكتابة الأقسام الاحترافية...')
        response = call_deepseek(api_key, base_url, model, system, user, max_tokens=6000, json_mode=True)
        if not response or not response.strip():
            print('  ⚠ DeepSeek رجّع رداً فارغاً للأقسام')
            return None
        response = response.strip()
        response = re.sub(r'^```(?:json)?\s*', '', response)
        response = re.sub(r'\s*```$', '', response)
        try:
            sections = json.loads(response)
        except Exception:
            m = re.search(r'\{.*\}', response, re.DOTALL)
            sections = json.loads(m.group(0)) if m else None
        if sections is None:
            print('  ⚠ تعذّر قراءة JSON للأقسام')
            return None
        print('  ✅ تم توليد الأقسام الاحترافية')
        return sections
    except Exception as e:
        print(f'  ⚠ فشل توليد الأقسام: {str(e)[:80]}')
        return None

# ==================================================================
# EXTRACT ORIGINAL VALUES FROM TEMPLATE
# ==================================================================
def get_original_values(doc):
    vals = {
        'client': '', 'project': '', 'tender_num': '', 'tender_date': '',
        'location': '', 'duration': '', 'scope': '',
        'contact_name': 'مصعب يوسف المصري', 'contact_tel': '0509338810',
        'letter_date': '', 'letter_total': '', 'price_total': '', 'price_vat': '',
    }
    for p in doc.paragraphs:
        t = p.text.strip()
        m = re.search(r'بالشكر.*?لـ?(.+?)لإتاحة', t)
        if m and not vals['client']:
            vals['client'] = m.group(1).strip().rstrip('،, ')
        m = re.search(r'رقم الكراسة[:\s]+(.+)', t)
        if m and not vals['tender_num']:
            vals['tender_num'] = m.group(1).strip()
        m = re.search(r'تاريخ طرح الكراسة[:\s]+(.+)', t)
        if m and not vals['tender_date']:
            vals['tender_date'] = m.group(1).strip()
        if 'العرض الفني والمالي لمشروع' in t and p.alignment == WD_ALIGN_PARAGRAPH.CENTER and not vals['project']:
            vals['project'] = t.replace('العرض الفني والمالي لمشروع', '').strip()
        m = re.search(r'^التاريخ[:\s]+(.+)', t)
        if m and not vals['letter_date']:
            vals['letter_date'] = m.group(1).strip()
    return vals

# ==================================================================
# MAIN GENERATOR
# ==================================================================
def generate(data):
    if not os.path.exists(TEMPLATE_PATH):
        raise FileNotFoundError(
            f'ملف القالب غير موجود: {TEMPLATE_PATH}\n'
            'ضع نسخة من عرضك الفني السابق بجانب هذا الملف وسمّه: template.docx'
        )

    doc = Document(TEMPLATE_PATH)
    orig = get_original_values(doc)

    # ---- Input data (cleaned of markdown) ----
    def clean(s):
        if not s:
            return ''
        s = str(s)
        s = s.replace('**', '').replace('##', '').replace('`', '')
        s = re.sub(r'المستفيدة\s*:?\s*', '', s)
        s = re.sub(r'^\s*[:：\-]\s*', '', s)
        return s.strip()

    client   = clean(data.get('clientName', ''))
    project  = clean(data.get('projectName', ''))
    t_num    = clean(data.get('tenderNumber', ''))
    t_date   = clean(data.get('tenderDate', ''))
    location = clean(data.get('projectLocation', ''))
    duration = clean(data.get('contractDuration', ''))
    scope    = clean(data.get('projectScope', ''))
    c_name   = clean(data.get('contactName', ''))
    c_tel    = clean(data.get('contactPhone', ''))
    boq      = data.get('boqItems', [])
    products = data.get('productLibrary', [])
    auto_ds  = data.get('autoDatasheet', True)

    # ---- AI section generation inputs ----
    tender_text = data.get('tenderText', '')
    api_key     = data.get('apiKey', '')
    base_url    = data.get('baseUrl', 'https://api.deepseek.com/v1')
    ai_model    = data.get('model', 'deepseek-chat')

    # Skip rebuilding sections if value is a placeholder
    PLACEHOLDERS = ('غير محدد', 'غير مذكور', 'غير مذكور في الكراسة', '')
    def valid(v):
        return v and v not in PLACEHOLDERS

    # ==========================================================
    # 0) GENERATE PROFESSIONAL SECTIONS FROM TENDER TEXT (AI)
    #    scope, methodology, work_execution — written from the
    #    UPLOADED tender, NOT copied from the template.
    # ==========================================================
    ai_sections = None
    if valid(tender_text) and api_key:
        ai_sections = generate_professional_sections(
            tender_text, project, client, api_key, base_url, ai_model
        )
    if ai_sections:
        # Override with AI-written professional content
        if ai_sections.get('scope'):
            scope = clean(ai_sections['scope'])
        if ai_sections.get('location') and not valid(location):
            location = clean(ai_sections['location'])
        if ai_sections.get('duration') and not valid(duration):
            duration = clean(ai_sections['duration'])
    methodology    = clean(ai_sections.get('methodology', '')) if ai_sections else ''
    work_execution = clean(ai_sections.get('work_execution', '')) if ai_sections else ''


    # ==========================================================
    # 1) REBUILD SECTIONS 1 & 2 ENTIRELY (intro + project info)
    #    This avoids leftover old-template text mixing in.
    # ==========================================================
    company_full = COMPANY['nameAr']  # always use full company name

    # New intro text (section 1) — 3 paragraphs
    intro_p1 = (f'نتقدم نحن {company_full}، بالشكر والتقدير لـ{client} '
                f'لإتاحة الفرصة للمشاركة في المنافسة الخاصة في مشروع {project}.')
    intro_p2 = ('ونتمنى أن يكون هذا العطاء عند حسن ظنكم ويلبي تطلعاتكم وأن يساهم بفعالية '
                'في تحقيق أهدافكم المرجوة وان يكون بداية لطريق من التعاون المثمر بين الكيانين.')
    intro_p3 = (f'وقد أعددنا نحن {company_full} هذا العرض بناء على فهمنا لاحتياجات العميل '
                'وكذلك طبيعة الأعمال التي نقدمها والتي تحرص على الاستفادة منها لرفع مستوى الإنتاجية في العمل.')

    # New project info (section 2) — 2 paragraphs
    proj_p1 = f'ترغب {client} في تنفيذ مشروع {project}.'
    proj_p2 = (f'يسر {company_full}، أن تتقدم لكم بعرضنا هذا حيث لدينا القدرة الفنية والمالية '
               'لتنفيذ المشروع وفقاً للأصول المهنية المعتبرة وأفضل المنهجيات والممارسات ونرجو أن ينال عرضنا استحسانكم.')

    def set_para_text(p, text):
        if p.runs:
            p.runs[0].text = text
            for r in p.runs[1:]:
                r.text = ''
        else:
            p.add_run(text)

    # Walk paragraphs and rebuild content section-by-section
    paras = doc.paragraphs
    i = 0
    while i < len(paras):
        t = paras[i].text.strip()

        # ---- Cover title (lines with العرض الفني والمالي لمشروع) ----
        if 'العرض الفني والمالي لمشروع' in t and project:
            set_para_text(paras[i], f'العرض الفني والمالي لمشروع {project}')

        # ---- رقم الكراسة ----
        elif t.startswith('رقم الكراسة') and t_num:
            set_para_text(paras[i], f'رقم الكراسة: {t_num}')

        # ---- تاريخ طرح الكراسة ----
        elif t.startswith('تاريخ طرح الكراسة') and t_date:
            set_para_text(paras[i], f'تاريخ طرح الكراسة: {t_date}')

        # ---- تاريخ خطاب العطاء: هجري + ميلادي تلقائياً ----
        elif re.match(r'^التاريخ\s*[:：]', t):
            set_para_text(paras[i], f'التاريخ: {dual_date_string()}')

        # ---- Section 1: المقدمة (rebuild next 3 non-empty paragraphs) ----
        elif re.match(r'^1\s*-\s*المقدمة', t):
            texts = [intro_p1, intro_p2, intro_p3]
            k = 0
            j = i + 1
            while j < len(paras) and k < len(texts):
                if paras[j].text.strip():
                    set_para_text(paras[j], texts[k])
                    k += 1
                j += 1

        # ---- Section 2: معلومات المشروع (rebuild next 2 non-empty) ----
        elif re.match(r'^2\s*-\s*معلومات المشروع', t):
            texts = [proj_p1, proj_p2]
            k = 0
            j = i + 1
            while j < len(paras) and k < len(texts):
                if paras[j].text.strip():
                    set_para_text(paras[j], texts[k])
                    k += 1
                j += 1

        # ---- Section 3: نطاق عمل المشروع ----
        elif re.match(r'^3\s*-\s*نطاق عمل', t) and scope:
            j = i + 1
            while j < len(paras):
                if paras[j].text.strip():
                    set_para_text(paras[j], scope)
                    break
                j += 1

        # ---- Section 4: الموقع (any variant: موقع المشروع / موقع تنفيذ الأعمال) ----
        elif re.match(r'^4\s*-\s*موقع', t) and location:
            j = i + 1
            while j < len(paras):
                if paras[j].text.strip():
                    set_para_text(paras[j], location)
                    break
                j += 1

        # ---- Section 5: مدة العقد ----
        elif re.match(r'^5\s*-\s*مدة العقد', t) and duration:
            j = i + 1
            while j < len(paras):
                if paras[j].text.strip():
                    set_para_text(paras[j], duration)
                    break
                j += 1

        # ---- Section 6: الجهة المالكة ----
        elif re.match(r'^6\s*-\s*الجهة المالكة', t) and client:
            j = i + 1
            while j < len(paras):
                if paras[j].text.strip():
                    set_para_text(paras[j], client)
                    break
                j += 1

        # ---- Section 7: التواصل ----
        elif re.match(r'^7\s*-\s*معلومات التواصل', t):
            j = i + 1
            while j < len(paras) and j < i + 5:
                pt = paras[j].text.strip()
                if pt.startswith('الاسم') and c_name:
                    set_para_text(paras[j], f'الاسم: {c_name}')
                elif pt.startswith('الجوال') and c_tel:
                    set_para_text(paras[j], f'الجوال: {c_tel}')
                j += 1

        i += 1

    # Also replace company name everywhere (handles all 3 suffix variants in letter etc.)
    company_variants = [
        'شركة الفكر الرقمي للاتصالات وتقنية المعلومات',
        'شركة الفكر الرقمي للمقاولات',
    ]
    reps = {}
    for variant in company_variants:
        if variant != company_full:
            reps[variant] = company_full
    if reps:
        replace_everywhere(doc, reps)

    # ==========================================================
    # 2c) SMART TERM REPLACEMENT — replace old-project terms with
    #     current tender values everywhere (SLA, timeline, etc.)
    #     This cleans pollution like "حضور وانصراف", "BioTime",
    #     "الأمانة", "جامعة حفر الباطن", "ثلاث سنوات" dynamically.
    # ==========================================================
    system_name = ''
    if ai_sections and ai_sections.get('system_name'):
        system_name = clean(ai_sections['system_name'])
    if not system_name:
        system_name = project  # fallback to project name

    term_reps = {}
    # Old system name -> new system name
    for old_sys in ['نظام حضور وانصراف متكامل', 'أجهزة وأنظمة الحضور والانصراف',
                    'نظام الحضور والانصراف', 'الحضور والانصراف', 'حضور وانصراف',
                    'نظام BioTime', 'BioTime', 'بايو تايم']:
        term_reps[old_sys] = system_name
    # Old authorities -> current client
    if valid(client):
        for old_auth in ['الامانة العامة لمجلس المخاطر الوطنية',
                         'الأمانة العامة لمجلس المخاطر الوطنية',
                         'الأمانة العامة', 'جامعة حفر الباطن', 'الأمانة', 'الامانة']:
            term_reps[old_auth] = client
    # Old duration -> current duration
    if valid(duration):
        term_reps['ثلاث سنوات'] = duration
        term_reps['(3) أشهر'] = duration
        term_reps['ثلاثة أشهر'] = duration
    # Old device count phrasing
    term_reps['عدد (19) جهاز'] = ''
    term_reps['(19) جهاز'] = ''

    # Apply (longest keys first to avoid partial overlap)
    ordered = {k: term_reps[k] for k in sorted(term_reps, key=len, reverse=True) if k and term_reps[k] is not None}
    if ordered:
        replace_everywhere(doc, ordered)

    team_table = None
    for tbl in doc.tables:
        hdr = [c.text.strip() for c in tbl.rows[0].cells]
        if any('المسمى الوظيفي' in h for h in hdr):
            team_table = tbl
            break
    if team_table:
        # Keep header, clear data rows but keep 5 blank rows
        while len(team_table.rows) > 1:
            team_table._tbl.remove(team_table.rows[-1]._tr)
        for _ in range(5):
            row = team_table.add_row()
            for cell in row.cells:
                set_cell_text(cell, '', size=11)

    # ==========================================================
    # 4) FILL "جدول الكميات" TABLE from BOQ — fill the FIRST one,
    #    remove any DUPLICATE quantity tables (template has 2).
    # ==========================================================
    boq_tables = []
    for tbl in doc.tables:
        hdr = [c.text.strip() for c in tbl.rows[0].cells]
        if any('وصف البند' in h for h in hdr) and any('الكمية' in h for h in hdr):
            boq_tables.append(tbl)

    if boq and boq_tables:
        # Fill only the first quantity table
        tbl = boq_tables[0]
        hdr = [c.text.strip() for c in tbl.rows[0].cells]
        col = {}
        for i, h in enumerate(hdr):
            if h == '#' or h == 'م': col['num'] = i
            elif 'وصف' in h: col['desc'] = i
            elif 'كمية' in h: col['qty'] = i
            elif 'وحدة' in h or 'قياس' in h: col['unit'] = i
        # Clear data rows
        while len(tbl.rows) > 1:
            tbl._tbl.remove(tbl.rows[-1]._tr)
        for item in boq:
            row = tbl.add_row()
            vals = ['']*len(hdr)
            if 'num' in col:  vals[col['num']]  = str(item.get('num',''))
            if 'desc' in col: vals[col['desc']] = str(item.get('description',''))
            if 'qty' in col:  vals[col['qty']]  = str(item.get('qty',''))
            if 'unit' in col: vals[col['unit']] = str(item.get('unit',''))
            for c_idx, cell in enumerate(row.cells):
                set_cell_text(cell, vals[c_idx], size=10,
                              align=WD_ALIGN_PARAGRAPH.CENTER if c_idx in (col.get('num'), col.get('qty')) else WD_ALIGN_PARAGRAPH.RIGHT)
        # Widen columns to stop vertical text wrapping
        # # | وحدة القياس | وصف البند | الكمية  ->  give description the most room
        widths = {}
        for i, h in enumerate(hdr):
            if i == col.get('num'):   widths[i] = 0.5
            elif i == col.get('unit'): widths[i] = 1.2
            elif i == col.get('desc'): widths[i] = 3.8
            elif i == col.get('qty'):  widths[i] = 0.7
            else: widths[i] = 1.0
        for row in tbl.rows:
            for i, cell in enumerate(row.cells):
                if i in widths:
                    cell.width = Inches(widths[i])
        # set table to fixed layout so widths apply
        tbl.autofit = False
        try:
            tblPr = tbl._tbl.tblPr
            layout = OxmlElement('w:tblLayout')
            layout.set(qn('w:type'), 'fixed')
            tblPr.append(layout)
        except Exception:
            pass

        # Remove DUPLICATE quantity tables (keep only the first)
        for dup in boq_tables[1:]:
            dup._tbl.getparent().remove(dup._tbl)

    # ==========================================================
    # 4b) EMPTY THE FINANCIAL TABLE (Name Product / Qty / Price / Total)
    #     Keep the template format, fill rows = number of BOQ items,
    #     but leave Price/Total BLANK for manual entry.
    #     Also blank the Total / Vat+15% / Net total values.
    # ==========================================================
    for tbl in doc.tables:
        hdr = [c.text.strip() for c in tbl.rows[0].cells]
        is_financial = any('Name Product' in h for h in hdr) and any('Price' in h for h in hdr)
        if not is_financial:
            continue
        # Map columns
        fcol = {}
        for i, h in enumerate(hdr):
            if h == '#': fcol['num'] = i
            elif 'Name Product' in h: fcol['name'] = i
            elif h == 'Qty': fcol['qty'] = i
            elif h == 'Price': fcol['price'] = i
            elif h == 'Total': fcol['total'] = i
        # Clear data rows
        while len(tbl.rows) > 1:
            tbl._tbl.remove(tbl.rows[-1]._tr)
        # One row per BOQ item: fill #, Name, Qty — leave Price & Total blank
        for item in (boq or []):
            row = tbl.add_row()
            vals = ['']*len(hdr)
            if 'num' in fcol:  vals[fcol['num']]  = str(item.get('num',''))
            if 'name' in fcol: vals[fcol['name']] = str(item.get('description',''))
            if 'qty' in fcol:  vals[fcol['qty']]  = str(item.get('qty',''))
            # price & total intentionally blank
            for c_idx, cell in enumerate(row.cells):
                set_cell_text(cell, vals[c_idx], size=10,
                              align=WD_ALIGN_PARAGRAPH.CENTER if c_idx in (fcol.get('num'), fcol.get('qty')) else WD_ALIGN_PARAGRAPH.RIGHT)
        break

    # Blank the Total / Vat+15% / Net total values (keep labels)
    for tbl in doc.tables:
        if len(tbl.rows) >= 2 and len(tbl.columns) == 2:
            labels = [tbl.rows[r].cells[0].text.strip() for r in range(len(tbl.rows))]
            joined = ' '.join(labels)
            if 'Total' in joined and ('Vat' in joined or 'Net' in joined):
                for r in range(len(tbl.rows)):
                    # keep the label cell (index 0), blank the value cell (index 1)
                    set_cell_text(tbl.rows[r].cells[1], '', size=11,
                                  align=WD_ALIGN_PARAGRAPH.CENTER)
                break

    # ==========================================================
    # 4c) REMOVE STALE OLD DATASHEET SPEC TABLES from template
    #     (e.g. Capacity/Hardware/Compatibility from old project).
    #     New datasheet spec tables are added fresh in the technical
    #     section, so any pre-existing English spec tables are junk.
    # ==========================================================
    OLD_SPEC_MARKERS = ('Capacity', 'Hardware', 'Compatibility', 'Fingerprints',
                        'Faces', 'Transactions', 'Silked', 'Quad Core')
    for tbl in list(doc.tables):
        # gather all text in table
        all_txt = ' '.join(c.text.strip() for row in tbl.rows for c in row.cells)
        # only target English spec-like tables (avoid BOQ/financial/team tables)
        hdr = [c.text.strip() for c in tbl.rows[0].cells]
        is_protected = (any('وصف البند' in h for h in hdr) or
                        any('Name Product' in h for h in hdr) or
                        any('المسمى الوظيفي' in h for h in hdr) or
                        any('تنفيذ أعمال' in h for h in hdr) or
                        any('الجدول الزمني' in h for h in hdr) or
                        any('التصنيف' in h for h in hdr))
        if is_protected:
            continue
        hits = sum(1 for m in OLD_SPEC_MARKERS if m in all_txt)
        # Standalone stale tables survive the 2-marker rule (e.g. the 1-column
        # "Compatibility" table from the old BioTime project) — remove them
        # explicitly when their header IS the marker or they reference BioTime.
        first_cell = hdr[0] if hdr else ''
        is_stale_solo = (first_cell in ('Compatibility', 'Capacity', 'Hardware')
                         or 'BioTime' in all_txt or 'ZK Bio' in all_txt)
        if hits >= 2 or is_stale_solo:
            tbl._tbl.getparent().remove(tbl._tbl)

    # ==========================================================
    # 5) FILL "تنفيذ أعمال نطاق المشروع" TABLE (Table 5) with AI content
    # ==========================================================
    for tbl in doc.tables:
        hdr = [c.text.strip() for c in tbl.rows[0].cells]
        if any('تنفيذ أعمال نطاق' in h for h in hdr):
            while len(tbl.rows) > 1:
                tbl._tbl.remove(tbl.rows[-1]._tr)
            if valid(work_execution):
                # Split AI work-execution into sentences -> rows
                parts = [s.strip() for s in re.split(r'[.\n•]\s*', work_execution) if s.strip()]
                if not parts:
                    parts = [work_execution]
                for idx, part in enumerate(parts[:10], 1):
                    row = tbl.add_row()
                    cells = row.cells
                    if len(cells) >= 2:
                        set_cell_text(cells[-1], str(idx), size=11, align=WD_ALIGN_PARAGRAPH.CENTER)
                        set_cell_text(cells[-2], part, size=11)
                        for c in cells[:-2]:
                            set_cell_text(c, '', size=11)
                    else:
                        set_cell_text(cells[0], part, size=11)
            else:
                # No AI content -> leave blank rows for manual fill
                for _ in range(6):
                    row = tbl.add_row()
                    for cell in row.cells:
                        set_cell_text(cell, '', size=11)
            break

    # ==========================================================
    # 5b) REPLACE "منهجية إنجاز الأعمال" with AI methodology
    # ==========================================================
    if valid(methodology):
        paras2 = doc.paragraphs
        for i, p in enumerate(paras2):
            if p.text.strip() == 'منهجية إنجاز الأعمال' and p.runs and p.runs[0].bold:
                # Find the end of the methodology section (next major bold header
                # or a table). We replace sub-paragraphs until the next section.
                # Collect paragraphs to remove until we hit a non-methodology heading.
                j = i + 1
                end = j
                while end < len(paras2):
                    t = paras2[end].text.strip()
                    # Stop at known later section headers
                    if t in ('العرض الفني', 'العرض المالي', 'خطاب العطاء') or \
                       re.match(r'^\d+\s*-\s*', t) and 'إنجاز' not in t:
                        break
                    # Stop after ~40 paragraphs to be safe
                    if end - i > 45:
                        break
                    end += 1
                # Remove old sub-paragraphs (keep the header at i)
                for k in range(end - 1, i, -1):
                    el = paras2[k]._element
                    # don't remove if it's inside a table
                    if el.getparent() is not None and el.getparent().tag.endswith('}body'):
                        el.getparent().remove(el)
                # Insert AI methodology as paragraphs after header
                anchor_p = doc.paragraphs[i]
                meth_parts = [s.strip() for s in re.split(r'(?<=[.])\s+', methodology) if s.strip()]
                cursor_p = anchor_p
                for part in reversed(meth_parts):
                    cursor_p = insert_paragraph_after(anchor_p, part, bold=False, size=12,
                                                       align=WD_ALIGN_PARAGRAPH.RIGHT)
                break

    # ==========================================================
    # 5c) REBUILD DETAILED SCOPE SECTION ("نطاق العمل" header at top,
    #     with الهدف/التوريد/التركيب... subsections) from AI.
    #     This is the big polluted section (حضور وانصراف، BioTime...).
    # ==========================================================
    dscope = ai_sections.get('detailed_scope') if ai_sections else None
    if dscope and isinstance(dscope, dict):
        paras3 = doc.paragraphs
        # Find the "نطاق العمل" bold header that is followed by "أولاً: الهدف"
        scope_hdr_idx = None
        for i, p in enumerate(paras3):
            if p.text.strip() == 'نطاق العمل' and p.runs and p.runs[0].bold:
                # confirm it's the detailed one (followed by الهدف within 5 paras)
                for j in range(i+1, min(i+6, len(paras3))):
                    if 'الهدف من المشروع' in paras3[j].text:
                        scope_hdr_idx = i
                        break
            if scope_hdr_idx is not None:
                break

        if scope_hdr_idx is not None:
            # Find end: the "منهجية إنجاز الأعمال" header
            end_idx = None
            for j in range(scope_hdr_idx+1, len(paras3)):
                if paras3[j].text.strip() == 'منهجية إنجاز الأعمال':
                    end_idx = j
                    break
            if end_idx is None:
                end_idx = min(scope_hdr_idx + 130, len(paras3))

            # Remove old body paragraphs (keep header)
            for k in range(end_idx - 1, scope_hdr_idx, -1):
                el = paras3[k]._element
                if el.getparent() is not None and el.getparent().tag.endswith('}body'):
                    el.getparent().remove(el)

            # Rebuild from AI detailed_scope
            anchor = doc.paragraphs[scope_hdr_idx]
            blocks = [
                ('أولاً: الهدف من المشروع', dscope.get('objective', [])),
                ('ثانياً: أعمال التوريد', dscope.get('supply', [])),
                ('ثالثاً: أعمال التركيب والتنفيذ', dscope.get('installation', [])),
                ('رابعاً: أعمال الربط والتكامل', dscope.get('integration', [])),
                ('خامساً: البرمجة والتشغيل', dscope.get('operation', [])),
                ('سادساً: التدريب ونقل المعرفة', dscope.get('training', [])),
                ('سابعاً: التسليم والاختبارات', dscope.get('delivery', [])),
                ('ثامناً: الدعم الفني والصيانة', dscope.get('support', [])),
            ]
            # Build in reverse so each insert_after keeps order
            flat = []
            for title, items in blocks:
                flat.append(('h', title))
                for it in (items or []):
                    if it and str(it).strip():
                        flat.append(('b', clean(str(it))))
            for kind, text in reversed(flat):
                if kind == 'h':
                    insert_paragraph_after(anchor, text, bold=True, size=12,
                                           color=(0x1B,0x3A,0x5C))
                else:
                    insert_paragraph_after(anchor, f'•  {text}', bold=False, size=11)


    # ==========================================================
    # 5d) FILL "الجدول الزمني لتنفيذ الأعمال" from AI timeline
    #     (consistent with tender duration when stated, logical otherwise)
    # ==========================================================
    timeline = (ai_sections or {}).get('timeline') or []
    if timeline and isinstance(timeline, list):
        tl_tbl = None
        for tbl in doc.tables:
            hdr0 = tbl.rows[0].cells[0].text.strip() if tbl.rows else ''
            if 'الجدول الزمني' in hdr0:
                tl_tbl = tbl
                break
        if tl_tbl is not None and len(tl_tbl.rows) >= 2:
            # Keep row 0 (merged title) + row 1 (WBS | Task Name | Working Days)
            while len(tl_tbl.rows) > 2:
                tl_tbl._tbl.remove(tl_tbl.rows[-1]._tr)
            for entry in timeline[:40]:
                if not isinstance(entry, dict):
                    continue
                wbs  = clean(str(entry.get('wbs', '')))
                task = clean(str(entry.get('task', '')))
                days = clean(str(entry.get('days', '')))
                if not task:
                    continue
                is_phase = bool(re.fullmatch(r'\d+', wbs))  # main phase = integer WBS
                row = tl_tbl.add_row()
                cells = row.cells
                # Template column order (RTL display): [WBS, Task Name, Working Days]
                if len(cells) >= 3:
                    set_cell_text(cells[0], wbs, bold=is_phase, size=10,
                                  align=WD_ALIGN_PARAGRAPH.CENTER,
                                  bg='DCE6F1' if is_phase else None)
                    set_cell_text(cells[1], task, bold=is_phase, size=10,
                                  bg='DCE6F1' if is_phase else None)
                    set_cell_text(cells[2], days, bold=is_phase, size=10,
                                  align=WD_ALIGN_PARAGRAPH.CENTER,
                                  bg='DCE6F1' if is_phase else None)
            print(f'  ✅ تم بناء الجدول الزمني ({len(timeline)} صفاً)')

    # ==========================================================
    # 6) REBUILD "العرض الفني" SECTION (selected models + datasheet tables)
    # ==========================================================
    tech_idx = find_paragraph_index(
        doc, lambda p: p.text.strip() == 'العرض الفني' and p.runs and p.runs[0].bold
        and p.runs[0].font.size and p.runs[0].font.size.pt >= 18
    )
    fin_idx = find_paragraph_index(doc, lambda p: p.text.strip() == 'العرض المالي')

    if tech_idx is not None and fin_idx is not None and boq:
        # Remove all paragraphs between tech_idx+1 and fin_idx
        to_remove = []
        for i in range(tech_idx+1, fin_idx):
            to_remove.append(doc.paragraphs[i])
        for p in to_remove:
            p._element.getparent().remove(p._element)

        anchor = doc.paragraphs[tech_idx]
        cursor = anchor

        for item in boq:
            num   = item.get('num','')
            desc  = item.get('description','')
            brand = clean(item.get('brand',''))
            model = clean(item.get('model',''))
            pn    = clean(item.get('partNumber',''))
            ds    = item.get('datasheetUrl','')
            ds_file_b64 = item.get('datasheetFile', '')  # manual upload (base64 PDF)

            # Only auto-search if NO manual file was attached
            if not ds_file_b64 and auto_ds and (not ds or not ds.startswith('http')) and (brand or pn):
                found, _err = search_datasheet_url(brand, model, pn)
                if found:
                    ds = found
                    item['datasheetUrl'] = found

            # --- Item title (each product starts on a fresh page) ---
            cursor = insert_paragraph_after(cursor, f'{num}- {desc}', bold=True, size=14)
            try:
                cursor.paragraph_format.page_break_before = True
            except Exception:
                pass
            # --- Brand / Model line ---
            cursor = insert_paragraph_after(cursor, f'{brand}  {model}'.strip(), bold=True, size=12,
                                            align=WD_ALIGN_PARAGRAPH.LEFT, color=(0x1B,0x3A,0x5C))
            if pn:
                cursor = insert_paragraph_after(cursor, f'Part Number: {pn}', bold=True, size=11,
                                                align=WD_ALIGN_PARAGRAPH.LEFT)

            # --- Image placeholder (user adds manually) ---
            cursor = insert_paragraph_after(cursor, '[ مكان الصورة - أضف صورة المنتج هنا يدوياً ]',
                                            bold=False, size=10, align=WD_ALIGN_PARAGRAPH.CENTER,
                                            color=(0x99,0x99,0x99))

            # (تم حذف جدول البيان/التفاصيل الصغير بناءً على طلب المستخدم —
            #  العنوان وسطر البراند/الموديل وPart Number أعلاه تكفي)
            from docx.text.paragraph import Paragraph

            # --- Full specifications table from datasheet ---
            # Priority: manually-uploaded PDF, then auto-found URL
            ds_specs = []
            used_manual = False
            product_label = f'{brand} {model}'.strip()
            if ds_file_b64:
                try:
                    # Strip any data-URI prefix and whitespace/newlines
                    b64 = ds_file_b64
                    if ',' in b64[:80] and 'base64' in b64[:80]:
                        b64 = b64.split(',', 1)[1]
                    b64 = re.sub(r'\s+', '', b64)
                    pdf_bytes = base64.b64decode(b64)
                    # Validate it's actually a PDF (starts with %PDF)
                    if not pdf_bytes[:5].startswith(b'%PDF'):
                        # try to locate the %PDF header (some files have leading bytes)
                        idx = pdf_bytes.find(b'%PDF')
                        if idx > 0:
                            pdf_bytes = pdf_bytes[idx:]
                    if not pdf_bytes[:5].startswith(b'%PDF'):
                        print(f'    ⚠ الملف المرفق للبند {num} ليس PDF صالحاً — تخطّيه')
                    else:
                        ds_specs = extract_datasheet_specs(
                            pdf_bytes, is_bytes=True,
                            api_key=api_key, base_url=base_url, model=ai_model,
                            product_name=product_label)
                        used_manual = True
                        print(f'    📎 استخدام داتاشيت مرفق يدوياً للبند {num}')
                except Exception as e:
                    print(f'    ⚠ فشل قراءة الداتاشيت المرفق: {str(e)[:50]}')
            elif ds and ds.startswith('http'):
                ds_specs = extract_datasheet_specs(
                    ds, api_key=api_key, base_url=base_url, model=ai_model,
                    product_name=product_label)

            # Drop the Compatibility section (user request) before rendering
            ds_specs = filter_spec_sections(ds_specs)

            if ds_specs:
                cursor = insert_paragraph_after(cursor, 'المواصفات الفنية (من الداتاشيت):',
                                                bold=True, size=12, color=(0x1B,0x3A,0x5C))
                spec_tbl = doc.add_table(rows=0, cols=2)
                spec_tbl.style = 'Table Grid'
                spec_tbl.alignment = 1
                for label, value in ds_specs:
                    r = spec_tbl.add_row()
                    if label == '__SECTION__':
                        set_cell_text(r.cells[1], value, bold=True, size=10,
                                      color=(0xFF,0xFF,0xFF), bg='2E75B6',
                                      align=WD_ALIGN_PARAGRAPH.CENTER)
                        set_cell_text(r.cells[0], '', bg='2E75B6')
                    else:
                        set_cell_text(r.cells[1], label, bold=True, size=9, bg='F0F4FA',
                                      align=WD_ALIGN_PARAGRAPH.LEFT)
                        set_cell_text(r.cells[0], value, size=9,
                                      align=WD_ALIGN_PARAGRAPH.LEFT)
                for r in spec_tbl.rows:
                    r.cells[1].width = Inches(2.5)
                    r.cells[0].width = Inches(3.5)
                cursor._p.addnext(spec_tbl._tbl)
                sp2 = OxmlElement('w:p'); spec_tbl._tbl.addnext(sp2)
                cursor = Paragraph(sp2, anchor._parent)

            # --- Compliance Sheet: required ↔ offered ↔ status (from 3-way audit) ---
            comp = item.get('complianceResult') or {}
            comp_matched = comp.get('matched') or []
            comp_missing = comp.get('missing') or []
            if comp and (comp_matched or comp_missing):
                pct = comp.get('match_percent')
                status_ar = {'match': 'مطابق', 'partial': 'مطابقة جزئية',
                             'mismatch': 'غير مطابق'}.get(comp.get('status'), '')
                hdr_txt = 'جدول مطابقة المواصفات مع متطلبات الكراسة'
                if isinstance(pct, (int, float)):
                    hdr_txt += f' — نسبة التطابق {int(pct)}٪'
                    if status_ar:
                        hdr_txt += f' ({status_ar})'
                cursor = insert_paragraph_after(cursor, hdr_txt,
                                                bold=True, size=12, color=(0x1B,0x3A,0x5C))

                comp_tbl = doc.add_table(rows=1, cols=3)
                comp_tbl.style = 'Table Grid'
                comp_tbl.alignment = 1
                # RTL columns: rightmost cell = آخر فهرس
                set_cell_text(comp_tbl.rows[0].cells[2], 'المواصفة المطلوبة في الكراسة',
                              bold=True, size=10, color=(0xFF,0xFF,0xFF), bg='1B3A5C',
                              align=WD_ALIGN_PARAGRAPH.CENTER)
                set_cell_text(comp_tbl.rows[0].cells[1], 'المعروض (من الداتاشيت)',
                              bold=True, size=10, color=(0xFF,0xFF,0xFF), bg='1B3A5C',
                              align=WD_ALIGN_PARAGRAPH.CENTER)
                set_cell_text(comp_tbl.rows[0].cells[0], 'الحالة',
                              bold=True, size=10, color=(0xFF,0xFF,0xFF), bg='1B3A5C',
                              align=WD_ALIGN_PARAGRAPH.CENTER)

                def _split_spec(s):
                    """'48 منفذ PoE+: متوفر' -> ('48 منفذ PoE+', 'متوفر')"""
                    s = clean(s)
                    for sep in (':', '：', '–', '—'):
                        if sep in s:
                            a, b = s.split(sep, 1)
                            if a.strip() and b.strip():
                                return a.strip(), b.strip()
                    return s, ''

                for spec in comp_matched:
                    req, offered = _split_spec(spec)
                    r = comp_tbl.add_row()
                    set_cell_text(r.cells[2], req, size=9)
                    set_cell_text(r.cells[1], offered or 'متوفر', size=9)
                    set_cell_text(r.cells[0], '✓ مطابق', bold=True, size=9,
                                  color=(0x1E,0x7B,0x34), bg='E8F5E9',
                                  align=WD_ALIGN_PARAGRAPH.CENTER)
                for spec in comp_missing:
                    req, _ = _split_spec(spec)
                    r = comp_tbl.add_row()
                    set_cell_text(r.cells[2], req, size=9)
                    set_cell_text(r.cells[1], 'غير مؤكد في الداتاشيت', size=9,
                                  color=(0x8A,0x4B,0x00))
                    set_cell_text(r.cells[0], '✗ يحتاج تأكيداً', bold=True, size=9,
                                  color=(0xB3,0x26,0x1E), bg='FDECEA',
                                  align=WD_ALIGN_PARAGRAPH.CENTER)
                for r in comp_tbl.rows:
                    r.cells[2].width = Inches(2.6)
                    r.cells[1].width = Inches(2.2)
                    r.cells[0].width = Inches(1.2)
                cursor._p.addnext(comp_tbl._tbl)
                sp3 = OxmlElement('w:p'); comp_tbl._tbl.addnext(sp3)
                cursor = Paragraph(sp3, anchor._parent)

            # --- Datasheet hyperlink ONLY when auto-found (not manual upload) ---
            # When user uploads manually, they only want the specs table, no link.
            if not used_manual and ds and ds.startswith('http'):
                link_p = insert_paragraph_after(cursor, '', size=10, align=WD_ALIGN_PARAGRAPH.LEFT)
                add_hyperlink(link_p, ds, 'تحميل الداتاشيت الكامل (PDF)')
                cursor = link_p
                cursor = insert_paragraph_after(cursor, '')

    # ==========================================================
    # 7) SAVE
    # ==========================================================
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()

# ==================================================================
# STANDALONE DATASHEET DOC BUILDER
# ==================================================================
def build_datasheet_doc(products, title='المواصفات الفنية'):
    """Build a standalone Word doc with a spec table per product.
    products: [{name, brand, model, partNumber, specs:[{section?,label,value}]}]"""
    doc = Document()
    # Title
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = h.add_run(title)
    run.bold = True
    run.font.size = Pt(18)
    run.font.name = 'Arial'
    run.font.color.rgb = RGBColor(0x1B, 0x3A, 0x5C)

    for idx, prod in enumerate(products, 1):
        name = prod.get('name') or prod.get('model') or f'منتج {idx}'
        brand = prod.get('brand', '')
        model = prod.get('model', '')
        pn = prod.get('partNumber', '')
        specs = prod.get('specs', [])

        # Product heading
        ph = doc.add_paragraph()
        ph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        prun = ph.add_run(f'{idx}- {name}')
        prun.bold = True
        prun.font.size = Pt(14)
        prun.font.name = 'Arial'
        prun.font.color.rgb = RGBColor(0x1B, 0x3A, 0x5C)

        # Brand/model line
        if brand or model or pn:
            info = doc.add_paragraph()
            info.alignment = WD_ALIGN_PARAGRAPH.LEFT
            irun = info.add_run(f'{brand}  {model}  {("| " + pn) if pn else ""}'.strip())
            irun.bold = True
            irun.font.size = Pt(11)
            irun.font.name = 'Arial'

        # Image placeholder
        imgp = doc.add_paragraph()
        imgp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        irun2 = imgp.add_run('[ مكان الصورة - أضف صورة المنتج هنا يدوياً ]')
        irun2.font.size = Pt(10)
        irun2.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

        # Specs table
        if specs:
            sh = doc.add_paragraph()
            sh.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            shrun = sh.add_run('المواصفات الفنية (من الداتاشيت):')
            shrun.bold = True
            shrun.font.size = Pt(12)
            shrun.font.color.rgb = RGBColor(0x1B, 0x3A, 0x5C)

            tbl = doc.add_table(rows=1, cols=2)
            tbl.style = 'Table Grid'
            tbl.alignment = 1
            set_cell_text(tbl.rows[0].cells[1], 'البيان', bold=True, size=11,
                          color=(0xFF,0xFF,0xFF), bg='1B3A5C')
            set_cell_text(tbl.rows[0].cells[0], 'التفاصيل', bold=True, size=11,
                          color=(0xFF,0xFF,0xFF), bg='1B3A5C')
            for row in specs:
                sec = row.get('section')
                if sec:
                    r = tbl.add_row()
                    set_cell_text(r.cells[1], sec, bold=True, size=10,
                                  color=(0xFF,0xFF,0xFF), bg='2E75B6',
                                  align=WD_ALIGN_PARAGRAPH.CENTER)
                    set_cell_text(r.cells[0], '', bg='2E75B6')
                else:
                    label = row.get('label', '')
                    value = row.get('value', '')
                    if not (label and value):
                        continue
                    r = tbl.add_row()
                    set_cell_text(r.cells[1], label, bold=True, size=9, bg='F0F4FA',
                                  align=WD_ALIGN_PARAGRAPH.LEFT)
                    set_cell_text(r.cells[0], value, size=9,
                                  align=WD_ALIGN_PARAGRAPH.LEFT)
            for r in tbl.rows:
                r.cells[1].width = Inches(2.5)
                r.cells[0].width = Inches(3.5)

        doc.add_paragraph()  # spacer

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()

# ==================================================================
# HTTP SERVER
# ==================================================================
class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        print(f'  → {fmt % args}')

    def _cors(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'POST, GET, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')

    def do_OPTIONS(self):
        self._cors(); self.end_headers()

    def do_GET(self):
        if self.path == '/ping':
            self._cors()
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(json.dumps({
                'status': 'ok',
                'version': 'compliance-single-call-v2',
                'pdf_image': HAS_PDF_IMAGE,
                'pdf_text': HAS_PDFPLUMBER,
                'requests': HAS_REQUESTS,
                'template': os.path.exists(TEMPLATE_PATH),
            }).encode())
        else:
            self.send_response(404); self.end_headers()

    def do_POST(self):
        length = int(self.headers.get('Content-Length', 0))
        body = self.rfile.read(length)

        if self.path == '/search-datasheet':
            try:
                d = json.loads(body)
                url, err = search_datasheet_url(d.get('brand',''), d.get('model',''), d.get('partNumber',''))
                self._cors()
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                if url:
                    ok, code = verify_url(url)
                    self.wfile.write(json.dumps({'url': url, 'verified': ok}).encode())
                else:
                    self.wfile.write(json.dumps({'url': None, 'error': err}).encode())
            except Exception as e:
                self._err(str(e))

        elif self.path == '/check-compliance':
            # Compare uploaded datasheet vs tender requirements for one item.
            # Uses ONE DeepSeek call (reads raw datasheet text + compares) to be
            # faster and more reliable than two sequential calls.
            try:
                d = json.loads(body)
                pdf_b64 = d.get('pdfBase64', '')
                item_desc = d.get('itemDesc', '')
                tender_text = d.get('tenderText', '')
                api_key = d.get('apiKey', '')
                base_url = d.get('baseUrl', 'https://api.deepseek.com/v1')
                model = d.get('model', 'deepseek-chat')
                product = d.get('productName', '')
                part_number = d.get('partNumber', '')

                # Decode + validate PDF
                b64 = pdf_b64
                if ',' in b64[:80] and 'base64' in b64[:80]:
                    b64 = b64.split(',', 1)[1]
                b64 = re.sub(r'\s+', '', b64)
                pdf_bytes = base64.b64decode(b64)

                # Extract clean datasheet text (no AI — fast)
                ds_text = extract_datasheet_raw_text(pdf_bytes, is_bytes=True)
                if not ds_text:
                    self._cors()
                    self.send_header('Content-Type', 'application/json')
                    self.end_headers()
                    self.wfile.write(json.dumps({'status': 'error',
                        'summary': 'تعذّر قراءة الداتاشيت (قد يكون صورة ممسوحة)'}).encode())
                    return

                # Single DeepSeek call: identity check + datasheet vs tender comparison
                result = compliance_single_call(
                    tender_text, item_desc, ds_text, product,
                    api_key, base_url, model, part_number=part_number)

                self._cors()
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                self.wfile.write(json.dumps(result or {'status': 'error',
                    'summary': 'تعذّر التدقيق'}).encode())
                print(f'  ✅ تدقيق مطابقة: {(result or {}).get("status","?")}')
            except Exception as e:
                import traceback
                print(f'  ❌ check-compliance: {e}')
                self._err(str(e), traceback.format_exc())

        elif self.path == '/verify-model':
            # Verify a model actually exists via Serper
            try:
                d = json.loads(body)
                result = verify_model_serper(
                    d.get('brand', ''), d.get('model', ''),
                    d.get('partNumber', ''), d.get('serperKey', ''))
                self._cors()
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                self.wfile.write(json.dumps(result).encode())
            except Exception as e:
                import traceback
                self._err(str(e), traceback.format_exc())

        elif self.path == '/extract-specs':
            # Standalone datasheet tool: receive base64 PDF -> structured specs
            try:
                d = json.loads(body)
                pdf_b64 = d.get('pdfBase64', '')
                product = d.get('productName', '')
                api_key = d.get('apiKey', '')
                base_url = d.get('baseUrl', 'https://api.deepseek.com/v1')
                model = d.get('model', 'deepseek-chat')
                pdf_bytes = base64.b64decode(pdf_b64)
                specs = extract_datasheet_specs(
                    pdf_bytes, is_bytes=True,
                    api_key=api_key, base_url=base_url, model=model,
                    product_name=product)
                specs = filter_spec_sections(specs)
                self._cors()
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                # serialize as list of {section?,label,value}
                out = []
                for label, value in specs:
                    if label == '__SECTION__':
                        out.append({'section': value})
                    else:
                        out.append({'label': label, 'value': value})
                self.wfile.write(json.dumps({'specs': out}).encode())
                print(f'  ✅ استخرج {len(specs)} صف من داتاشيت {product[:30]}')
            except Exception as e:
                import traceback
                print(f'  ❌ extract-specs: {e}')
                self._err(str(e), traceback.format_exc())

        elif self.path == '/datasheet-doc':
            # Build a standalone Word doc with spec tables for multiple products
            try:
                d = json.loads(body)
                docx_bytes = build_datasheet_doc(d.get('products', []), d.get('title', 'المواصفات الفنية'))
                self._cors()
                self.send_header('Content-Type',
                    'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
                self.send_header('Content-Length', str(len(docx_bytes)))
                self.end_headers()
                self.wfile.write(docx_bytes)
                print(f'  ✅ مستند مواصفات ({len(docx_bytes)//1024} KB)')
            except Exception as e:
                import traceback
                print(f'  ❌ datasheet-doc: {e}')
                self._err(str(e), traceback.format_exc())

        elif self.path == '/generate':
            try:
                data = json.loads(body)
                print(f'\n📄 توليد عرض: {data.get("projectName","")[:50]}')
                docx_bytes = generate(data)
                self._cors()
                self.send_header('Content-Type',
                    'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
                self.send_header('Content-Length', str(len(docx_bytes)))
                self.end_headers()
                self.wfile.write(docx_bytes)
                print(f'  ✅ تم ({len(docx_bytes)//1024} KB)')
            except Exception as e:
                import traceback
                print(f'  ❌ {e}')
                self._err(str(e), traceback.format_exc())
        else:
            self.send_response(404); self.end_headers()

    def _err(self, msg, trace=''):
        self._cors()
        self.send_header('Content-Type', 'application/json')
        self.end_headers()
        self.wfile.write(json.dumps({'error': msg, 'trace': trace}).encode())

# ==================================================================
if __name__ == '__main__':
    print('=' * 56)
    print('  شركة الفكر الرقمي — مولّد العروض الفنية v3')
    print('  [نسخة محدّثة: تدقيق المطابقة باستدعاء واحد ⚖️]')
    print('=' * 56)
    print(f'\n✅ السيرفر يعمل على: http://localhost:{PORT}')
    print(f'📄 القالب: {TEMPLATE_PATH}')
    print(f'🖼  استخراج صور PDF: {"متاح ✅" if HAS_PDF_IMAGE else "غير متاح"}')
    print(f'📝 قراءة نصوص PDF: {"متاح ✅" if HAS_PDFPLUMBER else "غير متاح"}')
    print(f'🌐 البحث على الويب: {"متاح ✅" if HAS_REQUESTS else "غير متاح"}')
    if not os.path.exists(TEMPLATE_PATH):
        print('\n⚠️  ملف القالب غير موجود!')
        print('   ضع نسخة من عرضك الفني السابق وسمّه template.docx')
    print('\nاضغط Ctrl+C للإيقاف\n')
    try:
        ThreadingHTTPServer(('localhost', PORT), Handler).serve_forever()
    except KeyboardInterrupt:
        print('\n👋 تم الإيقاف')
