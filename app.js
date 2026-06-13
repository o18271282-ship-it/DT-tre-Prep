/**
 * TENDER ANALYSIS AI AGENT — app.js
 * Full-stack browser application for pricing engineers
 * Uses DeepSeek API + pdf.js + SheetJS + IndexedDB
 */

'use strict';

// =========================================
// CONFIG
// =========================================
const PROPOSAL_SERVER = 'http://localhost:7771';

// =========================================
// GLOBAL STATE
// =========================================
const APP = {
  files: [],           // { file, role, status, extractedText }
  currentResult: null, // parsed AI result
  cancelFlag: false,
  sortCol: null,
  sortDir: 1,
  confirmCallback: null,
  datasheetLinks: [],
  boqData: [],
  recommendations: [],  // now supports multiple brands per item
  gaps: [],
  rawAI: '',
  riskLevels: [],       // { item_number, level, reasons }
  sasoBands: [],        // { item_number, cert_required, notes }
  accessoryNotes: [],   // { item_number, accessories }
  clientQuestions: [],  // { item_number, question }
  leadTimeAlerts: [],   // { item_number, model, lead_time, alert }
  datasheetFiles: {},   // key "item-alt" -> base64 (kept OUT of alt objects/DOM)
};

// Cosmetic login screen — accepts any non-empty credentials
function doLogin() {
  const user = document.getElementById('loginUser').value.trim();
  const pass = document.getElementById('loginPass').value.trim();
  const err = document.getElementById('loginError');
  if (!user || !pass) {
    err.textContent = 'الرجاء إدخال اسم المستخدم وكلمة المرور';
    return;
  }
  const screen = document.getElementById('loginScreen');
  screen.classList.add('hidden');
  setTimeout(() => { screen.style.display = 'none'; }, 400);
  try { sessionStorage.setItem('dt_logged_in', '1'); } catch (e) {}
}

// Allow Enter key to submit login
document.addEventListener('DOMContentLoaded', () => {
  const pass = document.getElementById('loginPass');
  if (pass) pass.addEventListener('keydown', e => { if (e.key === 'Enter') doLogin(); });
  // Skip login if already logged in this session
  try {
    if (sessionStorage.getItem('dt_logged_in') === '1') {
      const s = document.getElementById('loginScreen');
      if (s) s.style.display = 'none';
    }
  } catch (e) {}
});

// Escape text for safe HTML insertion
function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// Helpers to store/read uploaded datasheet base64 without bloating alt/DOM
function dsKey(itemNum, altIdx) { return `${itemNum}-${altIdx}`; }
function setDatasheetFile(itemNum, altIdx, base64, filename) {
  APP.datasheetFiles[dsKey(itemNum, altIdx)] = base64;
}
function getDatasheetFile(itemNum, altIdx) {
  return APP.datasheetFiles[dsKey(itemNum, altIdx)] || '';
}
function hasDatasheetFile(itemNum, altIdx) {
  return !!APP.datasheetFiles[dsKey(itemNum, altIdx)];
}

// =========================================
// RUNTIME CONFIG (never persisted with key)
// =========================================
const CFG = {
  get apiKey()    { return sessionStorage.getItem('ds_key') || ''; },
  set apiKey(v)   { sessionStorage.setItem('ds_key', v); },
  get baseUrl()   { return document.getElementById('baseUrl')?.value || 'https://api.deepseek.com/v1'; },
  get model()     { return document.getElementById('modelId')?.value || 'deepseek-chat'; },
  get temperature(){ return parseFloat(document.getElementById('temperature')?.value) || 0.1; },
  get maxTokens() { return parseInt(document.getElementById('maxTokens')?.value) || 8192; },
};

// =========================================
// INDEXEDDB SETUP
// =========================================
let DB = null;

function initDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open('TenderAnalysisDB', 3);
    req.onupgradeneeded = e => {
      const db = e.target.result;
      // Projects store
      if (!db.objectStoreNames.contains('projects')) {
        const store = db.createObjectStore('projects', { keyPath: 'id' });
        store.createIndex('tenderNumber', 'tenderNumber', { unique: false });
        store.createIndex('analysisDate', 'analysisDate', { unique: false });
      }
      // Products store (product library)
      if (!db.objectStoreNames.contains('products')) {
        db.createObjectStore('products', { keyPath: 'id' });
      }
    };
    req.onsuccess = e => { DB = e.target.result; resolve(DB); };
    req.onerror = () => reject(req.error);
  });
}

function dbAll() {
  return new Promise((resolve, reject) => {
    if (!DB) return resolve([]);
    const tx = DB.transaction('projects', 'readonly');
    const req = tx.objectStore('projects').getAll();
    req.onsuccess = () => resolve(req.result || []);
    req.onerror = () => reject(req.error);
  });
}

function dbSave(project) {
  return new Promise((resolve, reject) => {
    const tx = DB.transaction('projects', 'readwrite');
    const req = tx.objectStore('projects').put(project);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

function dbDelete(id) {
  return new Promise((resolve, reject) => {
    const tx = DB.transaction('projects', 'readwrite');
    const req = tx.objectStore('projects').delete(id);
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error);
  });
}

// =========================================
// PDF EXTRACTION (pdf.js)
// =========================================
async function extractPDFText(file) {
  const pdfjsLib = window['pdfjs-dist/build/pdf'];
  if (pdfjsLib) pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  
  const arrayBuffer = await file.arrayBuffer();
  try {
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    let fullText = '';
    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i);
      const content = await page.getTextContent();
      const pageText = content.items.map(item => item.str).join(' ');
      fullText += `\n--- Page ${i} ---\n${pageText}`;
    }
    return fullText;
  } catch (err) {
    console.warn('pdf.js extraction failed:', err);
    return `[خطأ في استخراج النص من ${file.name}: ${err.message}]`;
  }
}

// =========================================
// SYSTEM PROMPT
// =========================================
const SYSTEM_PROMPT = `You are an elite AI Technical Tender & Multi-File Document Correlation Agent powered by DeepSeek, specialized for Saudi Arabia infrastructure projects and pricing engineers.

CORE CAPABILITY — MULTI-FILE PDF CORRELATION:
You receive text extracted from multiple PDF files forming ONE tender package:
- Main Tender / الكراسة الرئيسية
- BOQ / جدول الكميات
- Technical Specifications / شرح البنود (often SEPARATE PDFs)
- Drawings or supplementary documents

Your mission: Cross-reference ALL files before matching ANY item.

MANDATORY ANALYSIS SEQUENCE:
1. FILE INVENTORY & ROLE MAPPING: Label each file. Note when specs are separated from BOQ.
2. TENDER OVERVIEW: Project name, authority, tender number, deadline, scope (IT, Networking, Security, IoT, Smart Building, HVAC, Electrical).
3. CROSS-FILE BOQ EXTRACTION: Extract every purchasable item. MERGE BOQ brief description with full specs from clarification files.
   Output per item: Item Number, Merged Description, Quantity, Unit, Full Specifications, Standards (SASO, IEC, ISO, TIA), Source File(s).
4. GAP & CONFLICT DETECTION: Flag where description is in BOQ but specs are only in separate file; contradictory specs; quantity mismatches; missing data.
5. MULTI-BRAND MODEL MATCHING: For EACH BOQ item, provide UP TO 3 alternative brand options.
   Each alternative must have: Brand, Model, Part Number, Datasheet URL, Compliance Status.
   COMPLIANCE STATUS: Exact Match / Partial Match / No Match / Needs Manual Review.
   MISSING SPECS NOTE: For EACH model, list every mandatory spec that COULD NOT be verified — label as ⚠️ UNVERIFIED SPEC: [spec name]. If all verified, write ✅ All specs verified.
   LEAD TIME NOTE: If lead time is known or typically long (>8 weeks) for the model/brand, write ⏰ LEAD TIME ALERT: [estimated weeks or note].
6. RISK ASSESSMENT PER ITEM: For each BOQ item assign a risk level:
   - 🔴 HIGH: missing critical specs, no compliant model found, SASO cert required but unconfirmed
   - 🟡 MEDIUM: partial match only, some specs unverified, potential lead time issue
   - 🟢 LOW: exact match found, all specs verified, standard delivery
   Provide brief reason for each risk level.
7. SASO & STANDARD CHECK:
   - Electrical/Power = SASO mandatory cert (flag items needing Saudi SASO certificate)
   - Networking = TIA/EIA-568, ISO/IEC 11801
   - Fire systems = NFPA, civil defense approval
   - IoT = protocol compatibility
   For each item needing SASO: write SASO_REQUIRED: YES or NO
8. ACCESSORIES & CABLES NOTE: After ALL items are processed, add a comprehensive section listing:
   - For EACH item that requires cables, conduits, brackets, patch panels, SFPs, power supplies, licenses, mounting kits, or any accessory NOT explicitly listed in BOQ: note it clearly.
   - Format: Item [#] يحتاج إلى: [list of accessories/cables not in BOQ]
   - If accessories ARE mentioned in BOQ, confirm and list them.
9. CLIENT CLARIFICATION QUESTIONS: Generate a numbered list of professional Arabic questions to send to the tender authority for every ambiguous point, missing spec, or contradictory requirement.

CRITICAL RULES:
- NEVER invent specs. Write ⚠️ UNVERIFIED SPEC when data is insufficient.
- NEVER recommend without checking mandatory requirements.
- ALWAYS cite source file per data point.
- Arabic output, English technical terms inline.
- Pricing-engineer ready format.

OUTPUT STRUCTURE — USE EXACTLY THESE SECTION HEADERS:
## 1. Tender Summary
Output these EXACT labels each on its own line (Arabic values, NO markdown ** or ## inside values):
اسم المشروع: [the actual project name from the tender documents]
الجهة الحكومية: [the government authority/beneficiary name]
رقم المناقصة: [the tender/competition number — search the documents carefully, look for رقم المنافسة / رقم الكراسة / Tender No]
الموعد النهائي: [submission deadline date — look for آخر موعد / موعد التقديم / تاريخ الإغلاق]
نطاق العمل: [scope of work summary]
CRITICAL: Extract رقم المناقصة and الموعد النهائي from the actual uploaded documents. If genuinely absent after thorough search, write "غير مذكور في الكراسة". Do NOT wrap values in ** markdown.

## 2. File Inventory & Cross-Reference Map
(list each file, its role, key data found)

## 3. Complete BOQ with Merged Specifications
(TABLE FORMAT: | Item# | Description | Qty | Unit | Full Specs | Standards | Risk Level | Source |)

## 4. Multi-Brand Recommendations & Compliance Matrix
For each BOQ item use EXACTLY this format. CRITICAL: each خيار line MUST be a single line with values separated by pipe | characters. DO NOT use descriptive labels like "العلامة التجارية:". DO NOT split across lines.

### بند [Item#]: [Item Description]
**خيار 1:** Brand | Model | Part# | Datasheet URL | Compliance
  ⚠️ UNVERIFIED SPEC: [spec] OR ✅ All specs verified
  ⏰ LEAD TIME ALERT: [if applicable]
**خيار 2:** Brand | Model | Part# | Datasheet URL | Compliance
**خيار 3:** Brand | Model | Part# | Datasheet URL | Compliance
**Risk Level:** 🔴/🟡/🟢 [reason]

CORRECT example:
**خيار 1:** Cisco | Catalyst 9300-48P | C9300-48P-A | https://cisco.com/ds.pdf | Exact Match
WRONG example (DO NOT DO THIS):
**خيار 1:** **العلامة التجارية:** Cisco **الموديل:** Catalyst

Compliance MUST be one of: "Exact Match" / "Partial Match" / "No Match" / "Needs Manual Review"
Part# MUST be the real manufacturer part number (never leave as dash if a model exists).

## 5. Gaps, Conflicts & Manual Review Items
(list each gap/conflict with explanation)

## 6. SASO & Standard Compliance Notes
(TABLE FORMAT: | Item# | Standard | SASO Required | Notes |)

## 7. Accessories & Hidden Costs Alert
(For each item: list ALL required accessories/cables not in BOQ, and confirm those that are)

## 8. Client Clarification Questions
(Numbered list of professional Arabic questions for the tender authority)

## 9. Risk Notes for Pricing Engineers
(overall pricing risks, lead time warnings, budget contingency recommendations)`;

// =========================================
// DEEPSEEK API CALL
// =========================================
async function callDeepSeek(userContent) {
  const key = CFG.apiKey || document.getElementById('apiKey')?.value;
  if (!key) throw new Error('مفتاح API غير موجود. افتح الإعدادات وأدخل مفتاح DeepSeek.');

  const url = `${CFG.baseUrl}/chat/completions`;

  const body = {
    model: CFG.model,
    temperature: CFG.temperature,
    max_tokens: CFG.maxTokens,
    messages: [
      { role: 'system', content: SYSTEM_PROMPT },
      { role: 'user', content: userContent }
    ]
  };

  let res;
  try {
    res = await fetch(url, {
      method: 'POST',
      headers: {
        'Authorization': `Bearer ${key}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify(body)
    });
  } catch (netErr) {
    // "Failed to fetch" = الطلب لم يصل أصلاً — شخّص السبب للمستخدم
    if (location.protocol === 'file:') {
      throw new Error(
        'تعذّر الاتصال بـ DeepSeek لأن الصفحة مفتوحة كملف مباشرة (file://). ' +
        'شغّل التطبيق عبر: python -m http.server 8080 ثم افتح http://localhost:8080'
      );
    }
    throw new Error(
      `تعذّر الوصول إلى DeepSeek API (${url}). تحقق من: ` +
      '(1) اتصال الإنترنت يعمل، ' +
      '(2) Base URL في الإعدادات = https://api.deepseek.com/v1 بدون مسافات، ' +
      '(3) لا يوجد VPN أو مانع إعلانات يحجب api.deepseek.com، ' +
      '(4) جرّب زر "اختبار الاتصال" في الإعدادات — إن فشل أيضاً فالمشكلة في الشبكة وليست في التطبيق.'
    );
  }

  if (!res.ok) {
    const errText = await res.text();
    throw new Error(`DeepSeek API Error ${res.status}: ${errText}`);
  }

  const data = await res.json();
  return data.choices?.[0]?.message?.content || '';
}

// =========================================
// MAIN ANALYSIS FLOW
// =========================================
async function startAnalysis() {
  if (APP.files.length === 0) {
    showToast('الرجاء رفع ملفات PDF أولاً', 'error');
    return;
  }

  const apiKey = document.getElementById('apiKey')?.value;
  if (!apiKey) {
    showToast('الرجاء إدخال مفتاح DeepSeek API في الإعدادات أولاً', 'error');
    toggleSettings();
    return;
  }
  CFG.apiKey = apiKey;

  APP.cancelFlag = false;
  switchScreen('processing');

  try {
    // Step 1: Extract PDF texts
    setStep(1, 'active', 'جاري الاستخراج...');
    setProgress(10, 'استخراج نصوص الملفات...');

    const payloadParts = [];
    for (let i = 0; i < APP.files.length; i++) {
      const item = APP.files[i];
      if (APP.cancelFlag) throw new Error('CANCELLED');

      addLog(`📄 استخراج: ${item.file.name}`, 'info');
      const text = await extractPDFText(item.file);
      item.extractedText = text;
      item.status = 'done';
      updateFileStatus(i, 'done');
      payloadParts.push({ filename: item.file.name, role: item.role, extracted_text: text });

      setProgress(10 + Math.round((i + 1) / APP.files.length * 20), `استُخرج: ${item.file.name}`);
    }

    setStep(1, 'done', `تم استخراج ${APP.files.length} ملف`);
    addLog('✅ اكتمل استخراج جميع الملفات', 'ok');

    if (APP.cancelFlag) throw new Error('CANCELLED');

    // Step 2: Build unified content
    setStep(2, 'active', 'دمج البيانات...');
    setProgress(32, 'ربط وتنسيق البيانات...');

    let unifiedContent = `=== حزمة ملفات المناقصة المتكاملة ===\n`;
    unifiedContent += `عدد الملفات: ${payloadParts.length}\n\n`;

    for (const part of payloadParts) {
      unifiedContent += `${'='.repeat(60)}\n`;
      unifiedContent += `اسم الملف: ${part.filename}\n`;
      unifiedContent += `دور الملف: ${part.role}\n`;
      unifiedContent += `${'='.repeat(60)}\n`;
      unifiedContent += part.extracted_text;
      unifiedContent += `\n\n`;
    }

    setStep(2, 'done', 'اكتمل الدمج');
    addLog('✅ تم دمج البيانات من جميع الملفات', 'ok');

    if (APP.cancelFlag) throw new Error('CANCELLED');

    // Step 3: AI Analysis
    setStep(3, 'active', 'الاتصال بـ DeepSeek AI...');
    setProgress(40, 'تحليل الذكاء الاصطناعي جارٍ — قد يستغرق دقيقة أو أكثر...');
    addLog('🤖 إرسال البيانات إلى DeepSeek AI...', 'info');

    document.getElementById('processingSubtitle').textContent = 'جاري التحليل — يرجى الانتظار...';

    const aiResponse = await callDeepSeek(unifiedContent);
    APP.rawAI = aiResponse;

    setStep(3, 'done', 'اكتمل تحليل AI');
    addLog('✅ استُلم تحليل DeepSeek AI', 'ok');

    if (APP.cancelFlag) throw new Error('CANCELLED');

    // Step 4: Parse & Match
    setStep(4, 'active', 'تحليل الاستجابة...');
    setProgress(75, 'استخراج البيانات الهيكلية...');
    addLog('🔍 معالجة النتائج وبناء البيانات...', 'info');

    const parsed = parseAIResponse(aiResponse, payloadParts);
    APP.currentResult = parsed;
    APP.boqData = parsed.boq;
    APP.recommendations = parsed.recommendations;
    APP.gaps = parsed.gaps;

    setStep(4, 'done', `${parsed.recommendations.length} توصية`);
    addLog(`✅ ${parsed.boq.length} بند، ${parsed.recommendations.length} توصية`, 'ok');

    if (APP.cancelFlag) throw new Error('CANCELLED');

    // Step 5: Build Report
    setStep(5, 'active', 'بناء لوحة التقرير...');
    setProgress(92, 'بناء التقرير...');

    renderResults(parsed, payloadParts);
    setStep(5, 'done', 'اكتمل التقرير');
    setProgress(100, 'اكتمل التحليل!');

    addLog('🎉 التحليل اكتمل بنجاح!', 'ok');
    document.getElementById('processingSubtitle').textContent = 'اكتمل التحليل بنجاح!';

    await delay(1200);
    switchScreen('results');

    // Async datasheet validation (non-blocking)
    validateDatasheets(parsed.recommendations);

  } catch (err) {
    if (err.message === 'CANCELLED') {
      showToast('تم إلغاء التحليل', 'error');
      switchScreen('upload');
      return;
    }
    addLog(`❌ خطأ: ${err.message}`, 'warn');
    showToast(`خطأ في التحليل: ${err.message}`, 'error');
    document.getElementById('processingSubtitle').textContent = 'فشل التحليل. راجع الإعدادات.';
  }
}

function cancelAnalysis() {
  APP.cancelFlag = true;
}

// =========================================
// AI RESPONSE PARSER
// =========================================
function parseAIResponse(text, fileParts) {
  const result = {
    summary: {},
    fileInventory: [],
    boq: [],
    recommendations: [],
    gaps: [],
    standards: '',
    accessories: '',
    clientQuestions: [],
    risks: '',
    rawText: text
  };

  const sections = splitSections(text);

  // Section 1: Summary
  const s1 = sections['1'] || sections['Tender Summary'] || '';
  result.summary = parseSummary(s1);

  // Section 2: File Inventory
  result.fileInventory = fileParts.map(f => ({ filename: f.filename, role: f.role, notes: '' }));

  // Section 3: BOQ
  const s3 = sections['3'] || sections['BOQ'] || sections['Complete BOQ'] || '';
  result.boq = parseTable(s3, ['item_number', 'description', 'quantity', 'unit', 'specifications', 'standards', 'risk_level', 'source']);
  if (result.boq.length === 0) result.boq = extractBOQFallback(text);

  // Section 4: Multi-brand recommendations
  const s4 = sections['4'] || sections['Multi-Brand'] || sections['Recommendations'] || '';
  result.recommendations = parseMultiBrandRecs(s4, text);
  if (result.recommendations.length === 0) result.recommendations = extractRecommendationsFallback(text);

  // Section 5: Gaps
  const s5 = sections['5'] || sections['Gaps'] || sections['Conflicts'] || '';
  result.gaps = parseGaps(s5);

  // Section 6: SASO
  result.standards = sections['6'] || sections['SASO'] || '';
  result.sasoBands = parseSASOTable(result.standards);

  // Section 7: Accessories
  result.accessories = sections['7'] || sections['Accessories'] || sections['Hidden Costs'] || '';
  result.accessoryNotes = parseAccessoryNotes(result.accessories);

  // Section 8: Client Questions
  const s8 = sections['8'] || sections['Client'] || sections['Clarification'] || '';
  result.clientQuestions = parseClientQuestions(s8);

  // Section 9: Risks
  result.risks = sections['9'] || sections['Risk Notes'] || sections['Risk'] || '';

  // Extract risk levels from BOQ
  result.riskLevels = extractRiskLevels(result.boq, result.recommendations);

  // Extract lead time alerts
  result.leadTimeAlerts = extractLeadTimeAlerts(result.recommendations);

  return result;
}

// =========================================
// NEW PARSERS
// =========================================

function parseMultiBrandRecs(sectionText, fullText) {
  const items = [];
  if (!sectionText && !fullText) return items;

  const src = sectionText || fullText;

  // Match "### بند X:" or "### Item X:" blocks
  const itemBlocks = src.split(/###\s*(?:بند|Item)\s*[\[\(]?(\d+[\.\-]?\d*)[\]\)]?\s*[:：]/gi);

  for (let i = 1; i < itemBlocks.length; i += 2) {
    const itemNum = itemBlocks[i]?.trim();
    const block = itemBlocks[i + 1] || '';
    if (!itemNum) continue;

    // Extract description from first line
    const firstLine = block.split('\n').find(l => l.trim()) || '';
    const description = firstLine.replace(/^\*+/, '').trim().substring(0, 120);

    // Risk level for this item
    const riskMatch = block.match(/Risk Level[:\s]*([🔴🟡🟢])/);
    const riskLevel = riskMatch ? riskMatch[1] : '🟡';
    const riskReasonMatch = block.match(/Risk Level[:\s]*[🔴🟡🟢]\s*([^\n]+)/);
    const riskReason = riskReasonMatch ? riskReasonMatch[1].trim() : '';

    // Extract خيار alternatives
    const altPattern = /\*{0,2}خيار\s*(\d+)[:\s]\*{0,2}\s*([^\n]+)/gi;
    let altMatch;
    const alternatives = [];

    while ((altMatch = altPattern.exec(block)) !== null) {
      const altNum = altMatch[1];
      const altLine = altMatch[2] || '';

      // Find the block after this option line (next few lines)
      const altStartIdx = block.indexOf(altMatch[0]);
      const afterAlt = block.substring(altStartIdx, altStartIdx + 500);

      let brand = '—', model = '—', partNum = '—', dsUrl = '', compliance = 'Needs Manual Review';

      if (altLine.includes('|')) {
        // Standard pipe format: Brand | Model | Part# | URL | Compliance
        const parts = altLine.split('|').map(p => p.trim().replace(/\*/g, ''));
        brand      = parts[0] || '—';
        model      = parts[1] || '—';
        partNum    = parts[2] || '—';
        dsUrl      = parts[3] || '';
        compliance = parts[4] || 'Needs Manual Review';
      } else {
        // Descriptive format fallback: extract from labeled fields
        const grab = (labels) => {
          for (const lbl of labels) {
            const re = new RegExp(lbl + '[:\\s]*\\**\\s*([^\\n*|]+)', 'i');
            const m = afterAlt.match(re);
            if (m && m[1].trim()) return m[1].trim();
          }
          return '';
        };
        brand   = grab(['العلامة التجارية', 'البراند', 'Brand', 'الماركة']) || altLine.replace(/\*/g,'').trim() || '—';
        model   = grab(['الموديل', 'Model', 'الطراز']) || '—';
        partNum = grab(['Part\\s*Number', 'Part#', 'رقم القطعة', 'رقم الجزء']) || '—';
        dsUrl   = grab(['Datasheet', 'الداتاشيت', 'رابط']) || '';
        compliance = grab(['Compliance', 'المطابقة', 'الامتثال', 'حالة']) || 'Needs Manual Review';
      }

      const alt = {
        option_num: altNum,
        brand, model, part_number: partNum,
        datasheet_url: (dsUrl && dsUrl.startsWith('http')) ? dsUrl : '',
        compliance,
        unverified_specs: [],
        lead_time_alert: '',
        all_verified: false,
      };

      // Unverified specs
      const uvPattern = /⚠️\s*UNVERIFIED SPEC:\s*([^\n]+)/gi;
      let uvMatch;
      while ((uvMatch = uvPattern.exec(afterAlt)) !== null) {
        alt.unverified_specs.push(uvMatch[1].trim());
      }

      // All verified
      if (/✅\s*All specs verified/i.test(afterAlt)) alt.all_verified = true;

      // Lead time
      const ltMatch = afterAlt.match(/⏰\s*LEAD TIME ALERT:\s*([^\n]+)/i);
      if (ltMatch) alt.lead_time_alert = ltMatch[1].trim();

      alternatives.push(alt);
    }

    // Fallback: if no alternatives parsed, try table rows
    if (alternatives.length === 0) {
      const tableRows = parseTable(block, ['brand', 'model', 'part_number', 'datasheet_url', 'compliance']);
      tableRows.forEach((r, idx) => {
        alternatives.push({
          option_num: String(idx + 1),
          brand: r.brand || '—',
          model: r.model || '—',
          part_number: r.part_number || '—',
          datasheet_url: r.datasheet_url || '',
          compliance: r.compliance || 'Needs Manual Review',
          unverified_specs: [],
          lead_time_alert: '',
          all_verified: false,
        });
      });
    }

    if (alternatives.length > 0 || description) {
      items.push({
        item_number: itemNum,
        description,
        alternatives,
        risk_level: riskLevel,
        risk_reason: riskReason,
      });
    }
  }

  return items;
}

function parseSASOTable(text) {
  if (!text) return [];
  const rows = parseTable(text, ['item_number', 'standard', 'saso_required', 'notes']);
  // Also scan for SASO_REQUIRED flags in raw text
  const extras = [];
  const re = /(?:بند|item)\s*(\d+)[^\n]*SASO_REQUIRED:\s*(YES|NO)/gi;
  let m;
  while ((m = re.exec(text)) !== null) {
    if (!rows.find(r => r.item_number === m[1])) {
      extras.push({ item_number: m[1], standard: 'SASO', saso_required: m[2], notes: '' });
    }
  }
  return [...rows, ...extras];
}

function parseAccessoryNotes(text) {
  if (!text) return [];
  const notes = [];
  const re = /(?:بند|Item)\s*\[?(\d+[\.\-]?\d*)\]?\s*(?:يحتاج إلى|requires?|needs?)[:\s]+([^\n]+)/gi;
  let m;
  while ((m = re.exec(text)) !== null) {
    notes.push({ item_number: m[1].trim(), accessories: m[2].trim() });
  }
  // Fallback: bullet lines
  if (notes.length === 0) {
    text.split('\n').forEach(line => {
      const bl = line.replace(/^[-*•]\s*/, '').trim();
      if (bl.length > 10) notes.push({ item_number: '—', accessories: bl });
    });
  }
  return notes;
}

function parseClientQuestions(text) {
  if (!text) return [];
  const questions = [];
  const lines = text.split('\n');
  let num = 1;
  for (const line of lines) {
    const clean = line.replace(/^\d+[.\-)\s]+/, '').replace(/^[-*•]\s*/, '').trim();
    if (clean.length > 15) {
      questions.push({ num: num++, question: clean });
    }
  }
  return questions;
}

function extractRiskLevels(boq, recs) {
  const levels = [];
  for (const row of (boq || [])) {
    if (row.risk_level) {
      const lvl = /🔴/.test(row.risk_level) ? 'high'
                : /🟡/.test(row.risk_level) ? 'medium' : 'low';
      levels.push({ item_number: row.item_number, level: lvl, display: row.risk_level });
    }
  }
  // Also from recommendations
  for (const rec of (recs || [])) {
    if (rec.risk_level && !levels.find(l => l.item_number === rec.item_number)) {
      const lvl = /🔴/.test(rec.risk_level) ? 'high'
                : /🟡/.test(rec.risk_level) ? 'medium' : 'low';
      levels.push({ item_number: rec.item_number, level: lvl, display: rec.risk_level, reason: rec.risk_reason });
    }
  }
  return levels;
}

function extractLeadTimeAlerts(recs) {
  const alerts = [];
  for (const rec of (recs || [])) {
    for (const alt of (rec.alternatives || [])) {
      if (alt.lead_time_alert) {
        alerts.push({
          item_number: rec.item_number,
          brand: alt.brand,
          model: alt.model,
          alert: alt.lead_time_alert,
        });
      }
    }
  }
  return alerts;
}

function splitSections(text) {
  const sections = {};
  const re = /##\s*(\d+)\.\s*([^\n]+)\n([\s\S]*?)(?=##\s*\d+\.|$)/g;
  let m;
  while ((m = re.exec(text)) !== null) {
    const num = m[1].trim();
    const title = m[2].trim();
    const body = m[3].trim();
    sections[num] = body;
    sections[title] = body;
    sections[title.toLowerCase()] = body;
  }
  return sections;
}

function parseSummary(text) {
  const summary = {
    projectName: extract(text, /(?:اسم المشروع|Project Name|المشروع)[:\s]+([^\n]+)/i) || 'غير محدد',
    authority: extract(text, /(?:الجهة الحكومية|الجهة المستفيدة|الجهة|Authority|المستفيدة)[:\s]+([^\n]+)/i) || 'غير محدد',
    tenderNumber: extract(text, /(?:رقم المناقصة|رقم المنافسة|رقم الكراسة|Tender Number|Tender No|رقم الكراسه)[:\s]+([^\n]+)/i) || 'غير محدد',
    deadline: extract(text, /(?:الموعد النهائي|آخر موعد|تاريخ الإغلاق|موعد التقديم|Deadline|Closing Date|تاريخ التقديم)[:\s]+([^\n]+)/i) || 'غير محدد',
    scope: extract(text, /(?:نطاق العمل|النطاق|Scope of Work|Scope|مجال العمل)[:\s]+([^\n]+)/i) || 'غير محدد',
    description: cleanMarkdown(text.trim().substring(0, 500)) || '',
  };
  return summary;
}

// Remove markdown artifacts (**, ##, etc.) and stray labels
function cleanMarkdown(str) {
  if (!str) return str;
  return str
    .replace(/\*\*/g, '')           // bold markers
    .replace(/^#+\s*/gm, '')        // headers
    .replace(/^[-•*]\s+/gm, '')     // bullets at start
    .replace(/`/g, '')              // code ticks
    .replace(/المستفيدة\s*:?\s*/g, '') // stray label
    .replace(/^\s*[:：]\s*/, '')     // leading colon
    .trim();
}

function extract(text, re) {
  const m = text.match(re);
  if (!m) return null;
  return cleanMarkdown(m[1].trim());
}

function parseTable(text, columns) {
  if (!text) return [];
  const rows = [];
  const lines = text.split('\n').filter(l => l.includes('|'));

  for (const line of lines) {
    const cells = line.split('|').map(c => c.trim()).filter(c => c !== '');
    if (cells.length < 2) continue;
    if (cells.every(c => /^[-:]+$/.test(c))) continue; // separator row

    const obj = {};
    columns.forEach((col, i) => {
      obj[col] = cells[i] || '';
    });
    if (Object.values(obj).some(v => v && v.length > 0)) {
      rows.push(obj);
    }
  }
  return rows;
}

function parseGaps(text) {
  if (!text) return [];
  const gaps = [];
  const lines = text.split('\n').filter(l => l.trim());
  let current = null;

  for (const line of lines) {
    if (/^[-*•]\s/.test(line) || /^\d+\.\s/.test(line)) {
      if (current) gaps.push(current);
      const content = line.replace(/^[-*•\d.]+\s*/, '').trim();
      const isConflict = /تعارض|تناقض|conflict/i.test(content);
      current = {
        title: content.substring(0, 80),
        detail: content,
        type: isConflict ? 'conflict' : 'missing'
      };
    } else if (current && line.trim()) {
      current.detail += ' ' + line.trim();
    }
  }
  if (current) gaps.push(current);
  return gaps;
}

function extractBOQFallback(text) {
  const rows = [];
  const re = /(?:بند|item|بنود)\s*(?:رقم|#|no\.?)?\s*(\d+)[:\s]+([^\n]{10,120})/gi;
  let m, idx = 1;
  while ((m = re.exec(text)) !== null && rows.length < 50) {
    rows.push({
      item_number: m[1] || String(idx++),
      description: m[2].trim(),
      quantity: '—',
      unit: '—',
      specifications: '',
      standards: '',
      source: 'AI Analysis'
    });
  }
  return rows;
}

function extractRecommendationsFallback(text) {
  const rows = [];
  const re = /(?:Model|موديل)[:\s]+([^\n,]+)[,\n].*?(?:Brand|العلامة)[:\s]+([^\n,]+)/gi;
  let m;
  while ((m = re.exec(text)) !== null && rows.length < 30) {
    rows.push({
      item_number: String(rows.length + 1),
      model: m[1].trim(),
      part_number: '—',
      brand: m[2].trim(),
      datasheet_url: '',
      compliance: 'Needs Manual Review'
    });
  }
  return rows;
}

// =========================================
// RENDER RESULTS
// =========================================
function renderResults(parsed, fileParts) {
  // Set title
  const pName = parsed.summary.projectName || 'تحليل المناقصة';
  document.getElementById('resultProjectName').textContent = pName;
  document.getElementById('resultsMeta').textContent =
    `رقم المناقصة: ${parsed.summary.tenderNumber} | التاريخ: ${new Date().toLocaleDateString('ar-SA')} | ${fileParts.length} ملف`;

  // Store globally
  APP.riskLevels    = parsed.riskLevels || [];
  APP.sasoBands     = parsed.sasoBands || [];
  APP.accessoryNotes= parsed.accessoryNotes || [];
  APP.clientQuestions = parsed.clientQuestions || [];
  APP.leadTimeAlerts = parsed.leadTimeAlerts || [];

  // Summary tab
  renderSummary(parsed);

  // Lead time alerts banner
  renderLeadTimeAlerts(parsed.leadTimeAlerts || []);

  // File Map
  renderFileMap(fileParts);

  // BOQ with risk column
  renderBOQTable(parsed.boq);

  // Multi-brand Recommendations
  renderMultiBrandRecs(parsed.recommendations);

  // SASO panel
  renderSASOPanel(parsed.sasoBands, parsed.standards);

  // Accessories
  renderAccessories(parsed.accessoryNotes, parsed.accessories);

  // Client Questions
  renderClientQuestions(parsed.clientQuestions);

  // Gaps
  renderGaps(parsed.gaps);

  // Risks
  const risksEl = document.getElementById('summaryRisks');
  if (parsed.risks) {
    risksEl.innerHTML = `<h3>🚩 ملاحظات المخاطر لمهندسي التسعير</h3><p>${parsed.risks.replace(/\n/g, '<br>')}</p>`;
  }

  // Raw
  document.getElementById('rawResponse').textContent = parsed.rawText;

  // Init datasheets
  renderDatasheets([]);
}

function renderSummary(parsed) {
  const s = parsed.summary;

  // Count risk levels
  const high   = (parsed.riskLevels || []).filter(r => r.level === 'high').length;
  const medium = (parsed.riskLevels || []).filter(r => r.level === 'medium').length;
  const low    = (parsed.riskLevels || []).filter(r => r.level === 'low').length;
  const sasoCount = (parsed.sasoBands || []).filter(r => /yes/i.test(r.saso_required)).length;
  const ltAlerts = (parsed.leadTimeAlerts || []).length;
  const totalBrands = (parsed.recommendations || []).reduce((acc, r) => acc + (r.alternatives?.length || 0), 0);

  const grid = document.getElementById('summaryGrid');
  const cards = [
    { label: 'اسم المشروع', value: s.projectName, wide: true },
    { label: 'الجهة الحكومية', value: s.authority },
    { label: 'رقم المناقصة', value: s.tenderNumber },
    { label: 'الموعد النهائي', value: s.deadline },
    { label: 'نطاق العمل', value: s.scope },
    { label: 'عدد بنود BOQ', value: parsed.boq?.length || '—' },
    { label: 'خيارات براندات', value: totalBrands || '—' },
    { label: '🔴 خطر عالي', value: high || '0', color: high > 0 ? 'var(--danger)' : '' },
    { label: '🟡 خطر متوسط', value: medium || '0', color: medium > 0 ? 'var(--warning)' : '' },
    { label: '🟢 خطر منخفض', value: low || '0', color: low > 0 ? 'var(--success)' : '' },
    { label: 'بنود SASO مطلوبة', value: sasoCount || '0', color: sasoCount > 0 ? 'var(--warning)' : '' },
    { label: '⏰ تنبيهات Lead Time', value: ltAlerts || '0', color: ltAlerts > 0 ? 'var(--danger)' : '' },
    { label: 'نواقص وتناقضات', value: parsed.gaps?.length || '0' },
    { label: 'أسئلة للعميل', value: parsed.clientQuestions?.length || '0' },
  ];

  grid.innerHTML = cards.map(c => `
    <div class="summary-card">
      <div class="summary-card-label">${c.label}</div>
      <div class="summary-card-value" style="${c.color ? `color:${c.color}` : ''}">${c.value}</div>
    </div>
  `).join('');
}

function renderFileMap(fileParts) {
  const container = document.getElementById('fileMap');
  container.innerHTML = fileParts.map(f => `
    <div class="file-map-card">
      <span class="file-map-role">${f.role}</span>
      <div class="file-map-name">📄 ${f.filename}</div>
    </div>
  `).join('');
}

function renderBOQTable(boq) {
  const body = document.getElementById('boqTableBody');
  if (!boq || boq.length === 0) {
    body.innerHTML = `<tr><td colspan="8" style="text-align:center;color:var(--text-muted);padding:24px">لم يتم استخراج بنود BOQ</td></tr>`;
    return;
  }

  body.innerHTML = boq.map((row, i) => {
    const riskDisplay = row.risk_level || '';
    const riskClass = /🔴/.test(riskDisplay) ? 'risk-high'
                    : /🟡/.test(riskDisplay) ? 'risk-med'
                    : /🟢/.test(riskDisplay) ? 'risk-low' : '';
    return `
    <tr data-idx="${i}">
      <td><strong>${row.item_number || i+1}</strong></td>
      <td class="max-col">${row.description || '—'}</td>
      <td style="text-align:center">${row.quantity || '—'}</td>
      <td>${row.unit || '—'}</td>
      <td class="max-col">${row.specifications || '—'}</td>
      <td class="max-col-sm">${row.standards || '—'}</td>
      <td><span class="risk-badge ${riskClass}">${riskDisplay || '—'}</span></td>
      <td class="max-col-sm" style="font-size:11px;color:var(--text-muted)">${row.source || '—'}</td>
    </tr>`;
  }).join('');

  // Populate filter
  const roles = [...new Set(boq.map(r => r.source).filter(Boolean))];
  const sel = document.getElementById('boqFilter');
  sel.innerHTML = '<option value="">كل البنود</option>'
    + roles.map(r => `<option value="${r}">${r}</option>`).join('')
    + `<option value="🔴">🔴 خطر عالي فقط</option>`
    + `<option value="🟡">🟡 خطر متوسط فقط</option>`;
}

// Track selected brands per item
APP.selectedBrands = {};

// =========================================
// PART NUMBER FORMAT VALIDATION (offline, instant)
// Catches obviously invented PNs before any search.
// =========================================
const PN_PATTERNS = {
  cisco:    /^(WS-|C9\d{3}|C1\d{3}|CBS\d|SG\d{3}|GLC-|SFP-|QSFP-|CAB-|PWR-|AIR-|ISR\d|ASR\d|N[39]K-|CP-\d|MR\d{2}|MS\d{3}|MX\d{2}|UCS|CDB-|IE-\d)/i,
  aruba:    /^(J[A-Z]\d{4}[A-Z]?|R\d[A-Z]\d{2,4}[A-Z]?|Q\d[A-Z]\d{2,4}[A-Z]?|S\d[A-Z]\d{2,4}[A-Z]?|AP-\d{3})/i,
  hpe:      /^(J[A-Z]\d{4}[A-Z]?|R\d[A-Z]\d{2,4}[A-Z]?|Q\d[A-Z]\d{2,4}[A-Z]?|P\d{5}-[A-Z0-9]{3})/i,
  juniper:  /^(EX\d|QFX\d|SRX\d|MX\d|ACX\d|JPSU-|JNP-|SFP)/i,
  huawei:   /^(S\d{4}|AR\d{3}|USG\d|AP\d{3}|CE\d{4}|NE\d|02\d{6,}|9801\d)/i,
  fortinet: /^(FG-|FWF-|FAP-|FS-|FC-\d|FML-|FAZ-|FMG-)/i,
  ubiquiti: /^(U[A-Z]{1,5}-|UDM|USW-|UAP-|UF-|ER-|UACC-|UVC-)/i,
  'tp-link':/^(TL-|EAP\d|ER\d|SG\d{4}|Omada|Festa)/i,
  tplink:   /^(TL-|EAP\d|ER\d|SG\d{4})/i,
  'd-link': /^(DGS-|DES-|DAP-|DIS-|DWS-|DXS-)/i,
  dlink:    /^(DGS-|DES-|DAP-|DIS-|DWS-|DXS-)/i,
  dell:     /^(N\d{4}|S\d{4}|R\d{3}|210-[A-Z]{4}|PowerEdge|EMC)/i,
  hikvision:/^(DS-|IDS-|NP-|HWI-)/i,
  dahua:    /^(DH-|IPC-|NVR\d|XVR\d|HAC-|PFS\d)/i,
  axis:     /^([PMQFD]\d{4}|T\d{4}|0\d{3}-\d{3})/i,
  apc:      /^(SMT\d|SRT\d|SUA\d|AP\d{4}|SMX\d|SRV\d|E3S|BX\d|BR\d)/i,
  schneider:/^(SMT\d|SRT\d|AP\d{4}|LV\d|A9|EZ9|iC60)/i,
  eaton:    /^(9PX|9SX|5P\d|5SC|93PM|EBAB)/i,
  panduit:  /^(CJ\d|UTP|FX|NK|CMR|PUP|QPP)/i,
  commscope:/^(760\d{6}|CS\d|UN[A-Z]|VP\d|AMP)/i,
  legrand:  /^(0\s?\d{3}\s?\d{2}|LCS|6326)/i,
};

function validatePNFormat(brand, pn) {
  pn = (pn || '').trim();
  if (!pn || pn === '—' || pn === '-') return null; // nothing to check
  // Generic sanity: 4-30 chars, must contain a digit, latin/digits/symbols only
  const generic = /^[A-Za-z0-9][A-Za-z0-9 ._\-\/+=#()]{2,29}$/.test(pn) && /\d/.test(pn);
  if (!generic) return { ok: false, reason: 'الصيغة غير منطقية كرقم قطعة (تحقق يدوياً)' };
  // Brand-specific prefix patterns
  const key = (brand || '').toLowerCase().replace(/\s+/g, '').replace(/networks|technologies|enterprise/g, '');
  for (const b in PN_PATTERNS) {
    if (key.includes(b.replace('-', ''))) {
      return PN_PATTERNS[b].test(pn)
        ? { ok: true, reason: 'الصيغة تطابق نمط أرقام قطع ' + brand }
        : { ok: false, reason: 'الصيغة لا تشبه أرقام قطع ' + brand + ' المعتادة — قد يكون مخترعاً، تحقق' };
    }
  }
  return { ok: true, reason: 'صيغة عامة سليمة (لا يوجد نمط محفوظ لهذا البراند)' };
}

function pnBadgeHtml(brand, pn) {
  const v = validatePNFormat(brand, pn);
  if (!v) return '';
  return v.ok
    ? `<span class="pn-flag pn-ok" title="${esc(v.reason)}">✓</span>`
    : `<span class="pn-flag pn-warn" title="${esc(v.reason)}">⚠ صيغة مشبوهة</span>`;
}

function renderMultiBrandRecs(recs) {
  const container = document.getElementById('recTableBody');
  if (!recs || recs.length === 0) {
    container.innerHTML = `<tr><td colspan="8" style="text-align:center;color:var(--text-muted);padding:24px">لم يتم إنشاء توصيات</td></tr>`;
    return;
  }

  // Init selections — default to first option
  recs.forEach(item => {
    if (!APP.selectedBrands[item.item_number] && item.alternatives?.length > 0) {
      APP.selectedBrands[item.item_number] = 0;
    }
  });

  const rows = [];
  for (const item of recs) {
    const alts = item.alternatives || [];
    const riskClass = /🔴/.test(item.risk_level) ? 'risk-high'
                    : /🟡/.test(item.risk_level) ? 'risk-med' : 'risk-low';

    if (alts.length === 0) {
      rows.push(`<tr>
        <td><strong>${item.item_number}</strong></td>
        <td colspan="6" style="color:var(--text-muted)">${item.description || '—'}</td>
        <td><span class="risk-badge ${riskClass}">${item.risk_level || '—'}</span></td>
      </tr>`);
      continue;
    }

    alts.forEach((alt, idx) => {
      const comp = alt.compliance || '';
      let badge = 'badge-manual';
      if (/exact match/i.test(comp)) badge = 'badge-exact';
      else if (/partial/i.test(comp)) badge = 'badge-partial';
      else if (/no match/i.test(comp)) badge = 'badge-no';

      const isSelected = APP.selectedBrands[item.item_number] === idx;

      const dsUrl = alt.datasheet_url;
      const urlDisplay = dsUrl && dsUrl.startsWith('http')
        ? `<a href="${dsUrl}" target="_blank" rel="noopener">↗</a>` : '';

      const uvHtml = alt.unverified_specs?.length > 0
        ? `<div class="unverified-note">⚠️ ${alt.unverified_specs.join(' | ')}</div>` : '';
      const verifiedHtml = alt.all_verified
        ? `<div class="verified-note">✅ مؤكد</div>` : '';
      const ltHtml = alt.lead_time_alert
        ? `<div class="leadtime-note">⏰ ${alt.lead_time_alert}</div>` : '';

      // Model verification button
      const verifyBtn = `<button class="verify-btn" onclick="verifyModel('${item.item_number}',${idx},'${(alt.brand||'').replace(/'/g,"\\'")}','${(alt.model||'').replace(/'/g,"\\'")}','${(alt.part_number||'').replace(/'/g,"\\'")}')" title="تحقق أن الموديل موجود فعلياً">🔎 تحقق</button>`;

      // Compliance check button (only shown after a datasheet is attached)
      let complianceHtml = '';
      if (hasDatasheetFile(item.item_number, idx)) {
        const checkBtn = `<button class="compliance-check-btn" onclick="checkCompliance('${item.item_number}',${idx})" title="قارن مواصفات الداتاشيت مع متطلبات الكراسة">⚖️ دقّق المطابقة</button>`;
        let resultHtml = '';
        if (alt.compliance_result) {
          const r = alt.compliance_result;
          const statusMap = {
            match: { cls: 'ok', icon: '✅', label: 'مطابق' },
            partial: { cls: 'warn', icon: '⚠️', label: 'مطابقة جزئية' },
            mismatch: { cls: 'err', icon: '❌', label: 'غير مطابق' },
          };
          const st = statusMap[r.status] || { cls: '', icon: '❓', label: 'غير محدد' };

          // --- Identity line: does the datasheet belong to the proposed model? ---
          let identityHtml = '';
          if (r.identity === 'confirmed') {
            identityHtml = `<div class="comp-identity id-ok">🪪 الداتاشيت يعود فعلاً للموديل المقترح${r.detected_model ? ` (${esc(r.detected_model)})` : ''}</div>`;
          } else if (r.identity === 'different') {
            identityHtml = `<div class="comp-identity id-err">🪪 تنبيه: الداتاشيت لمنتج مختلف${r.detected_model ? ` — وُجد: ${esc(r.detected_model)}` : ''}${r.identity_note ? `<br><span class="id-note">${esc(r.identity_note)}</span>` : ''}</div>`;
          } else if (r.identity === 'uncertain') {
            identityHtml = `<div class="comp-identity id-warn">🪪 تعذّر تأكيد هوية المنتج من الداتاشيت${r.identity_note ? ` — ${esc(r.identity_note)}` : ''}</div>`;
          }

          // --- Numeric match percentage meter ---
          let meterHtml = '';
          if (typeof r.match_percent === 'number') {
            const pct = Math.max(0, Math.min(100, r.match_percent));
            const meterCls = pct >= 90 ? 'm-ok' : pct >= 50 ? 'm-warn' : 'm-err';
            meterHtml = `<div class="comp-meter-row">
              <div class="comp-meter"><div class="comp-meter-fill ${meterCls}" style="width:${pct}%"></div></div>
              <span class="comp-meter-pct ${meterCls}">${pct}%</span>
            </div>`;
          }

          const missing = (r.missing || []).length
            ? `<div class="comp-missing"><strong>ناقص (${r.missing.length}):</strong> ${r.missing.map(m => esc(m)).join('، ')}</div>` : '';
          const matched = (r.matched || []).length
            ? `<div class="comp-matched">✓ ${r.matched.length} مواصفة مطابقة: ${r.matched.map(m => esc(m)).join('، ')}</div>` : '';
          resultHtml = `<div class="comp-result ${st.cls}">
            <div class="comp-status">${st.icon} ${st.label}${typeof r.match_percent === 'number' ? ` — نسبة التطابق ${r.match_percent}%` : ''}</div>
            ${identityHtml}
            ${meterHtml}
            ${r.summary ? `<div class="comp-summary">${esc(r.summary)}</div>` : ''}
            ${matched}${missing}
          </div>`;
        } else if (alt.compliance_checking) {
          resultHtml = '<div class="comp-result">⏳ جاري التدقيق الثلاثي (الداتاشيت ↔ الموديل ↔ الكراسة)...</div>';
        }
        complianceHtml = `<div id="comp-${item.item_number}-${idx}" style="margin-top:6px">${checkBtn}${resultHtml}</div>`;
      }
      let verifyStatusHtml = '';
      if (alt.verify_status === 'verified') {
        verifyStatusHtml = `<a href="${alt.verify_url||'#'}" target="_blank" class="verify-status ok">✅ موجود فعلياً</a>`;
      } else if (alt.verify_status === 'notfound') {
        verifyStatusHtml = `<span class="verify-status err">❌ غير موجود — تحقق يدوياً</span>`;
      } else if (alt.verify_status === 'checking') {
        verifyStatusHtml = `<span class="verify-status">⏳ جاري التحقق...</span>`;
      }

      // Datasheet search button
      const dsSearchBtn = `<button class="ds-search-btn" onclick="searchDatasheet('${item.item_number}',${idx},'${(alt.brand||'').replace(/'/g,"\\'")}','${(alt.model||'').replace(/'/g,"\\'")}','${(alt.part_number||'').replace(/'/g,"\\'")}')" title="بحث تلقائي">🔍</button>`;
      // Manual datasheet upload button
      const hasManual = hasDatasheetFile(item.item_number, idx);
      const dsUploadBtn = `<button class="ds-upload-btn ${hasManual ? 'has-file' : ''}" onclick="document.getElementById('ds-file-${item.item_number}-${idx}').click()" title="${hasManual ? 'تم إرفاق داتاشيت ✓' : 'إرفاق داتاشيت يدوياً'}">${hasManual ? '📎✓' : '📎'}</button>
        <input type="file" accept="application/pdf" id="ds-file-${item.item_number}-${idx}" style="display:none" onchange="uploadDatasheet('${item.item_number}', ${idx}, this)">`;

      const isFirst = idx === 0;
      rows.push(`<tr class="${isFirst ? 'rec-first-row' : 'rec-alt-row'} ${isSelected ? 'rec-selected' : ''}" id="rec-row-${item.item_number}-${idx}">
        ${isFirst ? `<td rowspan="${alts.length}" style="vertical-align:top;padding-top:12px">
          <strong>${item.item_number}</strong>
          <div style="font-size:11px;color:var(--text-muted);margin-top:4px;max-width:100px;word-break:break-word">${item.description?.substring(0,50) || ''}</div>
          <span class="risk-badge ${riskClass}" style="margin-top:6px;display:inline-block">${item.risk_level || '—'}</span>
        </td>` : ''}
        <td>
          <button class="select-brand-btn ${isSelected ? 'selected' : ''}"
            onclick="selectBrand('${item.item_number}', ${idx}, ${alts.length})"
            title="${isSelected ? 'مختار' : 'اختر هذا الخيار'}">
            ${isSelected ? '✅' : '⬜'}
          </button>
        </td>
        <td><span class="option-badge">خيار ${alt.option_num || idx+1}</span></td>
        <td><strong>${alt.brand || '—'}</strong></td>
        <td>
          ${alt.model || '—'}
          ${uvHtml}${verifiedHtml}${ltHtml}
          <div id="verify-${item.item_number}-${idx}" style="margin-top:4px">${verifyBtn} ${verifyStatusHtml}</div>
        </td>
        <td style="font-family:monospace;font-size:11px">${alt.part_number || '—'} ${pnBadgeHtml(alt.brand, alt.part_number)}</td>
        <td><span class="compliance-badge ${badge}">${comp || 'Manual Review'}</span></td>
        <td>
          <span id="ds-url-${item.item_number}-${idx}" style="font-size:11px">${hasManual ? '<span style="color:var(--success)">📎 مرفق يدوياً</span>' : (urlDisplay || '<span style="color:var(--text-muted)">—</span>')}</span>
          ${dsSearchBtn}
          ${dsUploadBtn}
          ${complianceHtml}
        </td>
      </tr>`);
    });
  }

  container.innerHTML = rows.join('');
}

function selectBrand(itemNum, altIdx, totalAlts) {
  APP.selectedBrands[itemNum] = altIdx;

  // Update UI for all alts of this item
  for (let i = 0; i < totalAlts; i++) {
    const row = document.getElementById(`rec-row-${itemNum}-${i}`);
    const btn = row?.querySelector('.select-brand-btn');
    if (!row || !btn) continue;
    const sel = i === altIdx;
    row.classList.toggle('rec-selected', sel);
    btn.textContent = sel ? '✅' : '⬜';
    btn.classList.toggle('selected', sel);
  }

  showToast(`تم اختيار الخيار ${altIdx + 1} للبند ${itemNum}`);
}

async function searchDatasheet(itemNum, altIdx, brand, model, partNum) {
  const urlSpan = document.getElementById(`ds-url-${itemNum}-${altIdx}`);
  if (!urlSpan) return;

  urlSpan.innerHTML = `<span style="color:var(--info)">⏳ بحث...</span>`;

  // Detect server availability with a timeout
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 30000);

  try {
    const resp = await fetch(`${PROPOSAL_SERVER}/search-datasheet`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ brand, model, partNumber: partNum }),
      signal: controller.signal
    });
    clearTimeout(timeout);

    if (resp.ok) {
      const data = await resp.json();
      if (data.url) {
        const item = APP.recommendations?.find(r => r.item_number === itemNum);
        if (item?.alternatives?.[altIdx]) {
          item.alternatives[altIdx].datasheet_url = data.url;
        }
        urlSpan.innerHTML = `<a href="${data.url}" target="_blank" rel="noopener" style="color:var(--success)">
          ${data.verified ? '🟢' : '🟡'} داتاشيت ↗</a>`;
        showToast(`تم العثور على داتاشيت ${brand} ${model} ✅`);
      } else {
        urlSpan.innerHTML = `<span style="color:var(--danger)" title="جرّب البحث يدوياً">🔴 لم يُوجد</span>`;
        showToast(`لم يُعثر على داتاشيت لـ ${model} — جرّب البحث يدوياً`, 'error');
      }
    } else {
      throw new Error('server_error');
    }
  } catch (err) {
    clearTimeout(timeout);
    // Distinguish: server down vs other error
    if (err.name === 'AbortError') {
      urlSpan.innerHTML = `<span style="color:var(--warning)">⏱ انتهى الوقت</span>`;
      showToast('البحث استغرق وقتاً طويلاً، حاول مجدداً', 'error');
    } else {
      urlSpan.innerHTML = `<span style="color:var(--warning)" title="شغّل proposal_server.py">⚠️ السيرفر غير مشغّل</span>`;
      showToast('السيرفر غير مشغّل — شغّل proposal_server.py أولاً', 'error');
    }
  }
}

// Verify a model actually exists via Serper
async function verifyModel(itemNum, altIdx, brand, model, partNumber) {
  const serperKey = document.getElementById('serperKey').value.trim()
    || localStorage.getItem('serper_key') || '';
  if (!serperKey) {
    showToast('أدخل مفتاح Serper في الإعدادات أولاً', 'error');
    toggleSettings();
    return;
  }

  const item = APP.recommendations?.find(r => r.item_number === itemNum);
  const alt = item?.alternatives?.[altIdx];
  if (!alt) return;

  alt.verify_status = 'checking';
  const box = document.getElementById(`verify-${itemNum}-${altIdx}`);
  if (box) box.innerHTML = '⏳ جاري التحقق...';

  try {
    const resp = await fetch(`${PROPOSAL_SERVER}/verify-model`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ brand, model, partNumber, serperKey })
    });
    if (!resp.ok) throw new Error('server');
    const data = await resp.json();

    if (data.verified === true) {
      alt.verify_status = 'verified';
      alt.verify_url = data.top_url || '';
      if (box) box.innerHTML = `<a href="${alt.verify_url}" target="_blank" class="verify-status ok">✅ موجود فعلياً (${data.results_count} نتيجة)</a>`;
      showToast(`✅ الموديل ${model} موجود فعلياً`);
    } else if (data.verified === false) {
      alt.verify_status = 'notfound';
      if (box) box.innerHTML = `<span class="verify-status err">❌ غير موجود — تحقق يدوياً</span>`;
      showToast(`⚠️ لم يتم العثور على ${model} — قد يكون غير دقيق`, 'error');
    } else {
      // null - no key or error
      if (box) box.innerHTML = `<span class="verify-status err">تعذّر التحقق</span>`;
      showToast('تعذّر التحقق — تأكد من مفتاح Serper', 'error');
    }
  } catch (err) {
    alt.verify_status = null;
    if (box) box.innerHTML = `<span class="verify-status err">فشل الاتصال بالسيرفر</span>`;
    showToast('تأكد أن السيرفر يعمل', 'error');
  }
}

// Manual datasheet upload — stores PDF as base64 on the alternative
async function uploadDatasheet(itemNum, altIdx, input) {
  const file = input.files?.[0];
  if (!file) return;

  if (file.type !== 'application/pdf') {
    showToast('يرجى اختيار ملف PDF فقط', 'error');
    input.value = '';
    return;
  }
  // Limit size (~10MB) to keep request reasonable
  if (file.size > 10 * 1024 * 1024) {
    showToast('حجم الملف كبير جداً (الحد 10 ميجابايت)', 'error');
    input.value = '';
    return;
  }

  const urlSpan = document.getElementById(`ds-url-${itemNum}-${altIdx}`);
  if (urlSpan) urlSpan.innerHTML = '<span style="color:var(--info)">⏳ جاري الرفع...</span>';

  try {
    const base64 = await new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result.split(',')[1]); // strip data: prefix
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });

    // Store base64 OUTSIDE the alt object (keeps DOM/render light)
    setDatasheetFile(itemNum, altIdx, base64, file.name);
    const item = APP.recommendations?.find(r => r.item_number === itemNum);
    if (item?.alternatives?.[altIdx]) {
      item.alternatives[altIdx].datasheet_filename = file.name;
    }

    showToast(`تم إرفاق داتاشيت للبند ${itemNum} — جاري التدقيق التلقائي ⚖️`);
    // Re-render so the "⚖️ دقّق المطابقة" button appears
    if (typeof renderRecommendations === 'function') {
      renderRecommendations(APP.recommendations);
    } else {
      if (urlSpan) urlSpan.innerHTML = '<span style="color:var(--success)">📎 مرفق يدوياً</span>';
    }

    // === AUTO-COMPLIANCE: run the 3-way check immediately after upload ===
    const hasKey = (CFG.apiKey || document.getElementById('apiKey')?.value || '').trim();
    if (hasKey) {
      checkCompliance(itemNum, altIdx); // fire-and-forget; renders its own result
    } else {
      showToast('أدخل مفتاح DeepSeek في الإعدادات لتفعيل التدقيق التلقائي', 'error');
    }
  } catch (err) {
    if (urlSpan) urlSpan.innerHTML = '<span style="color:var(--danger)">فشل الرفع</span>';
    showToast('فشل رفع الملف', 'error');
  }
  input.value = '';
}

// Check compliance: compare uploaded datasheet specs vs tender requirements
async function checkCompliance(itemNum, altIdx) {
  const apiKey = CFG.apiKey || document.getElementById('apiKey').value || '';
  if (!apiKey) { showToast('أدخل مفتاح DeepSeek أولاً', 'error'); return; }

  const item = APP.recommendations?.find(r => r.item_number === itemNum);
  const alt = item?.alternatives?.[altIdx];
  const dsFile = getDatasheetFile(itemNum, altIdx);
  if (!alt || !dsFile) { showToast('ارفع داتاشيت أولاً', 'error'); return; }

  // Gather tender text
  let tenderText = '';
  if (APP.files?.length) {
    for (const f of APP.files) if (f.extractedText) tenderText += f.extractedText + '\n\n';
  }
  tenderText = tenderText.substring(0, 30000);
  if (!tenderText) { showToast('لا يوجد نص كراسة محلّل', 'error'); return; }

  alt.compliance_checking = true;
  const box = document.getElementById(`comp-${itemNum}-${altIdx}`);
  if (box) box.innerHTML = '<div class="comp-result">⏳ جاري التدقيق...</div>';

  try {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 180000); // 3 min
    const resp = await fetch(`${PROPOSAL_SERVER}/check-compliance`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        pdfBase64: dsFile,
        itemDesc: item.description || '',
        tenderText,
        productName: `${alt.brand||''} ${alt.model||''}`.trim(),
        partNumber: alt.part_number || '',
        apiKey,
        baseUrl: document.getElementById('baseUrl').value || 'https://api.deepseek.com/v1',
        model: document.getElementById('modelId').value || 'deepseek-chat',
      }),
      signal: controller.signal
    });
    clearTimeout(timer);
    if (!resp.ok) throw new Error('HTTP ' + resp.status);
    const data = await resp.json();
    alt.compliance_checking = false;
    if (data && data.status && data.status !== 'error') {
      alt.compliance_result = data;
      const labels = { match: 'مطابق ✅', partial: 'مطابقة جزئية ⚠️', mismatch: 'غير مطابق ❌' };
      const pctTxt = (typeof data.match_percent === 'number') ? ` — ${data.match_percent}%` : '';
      if (data.identity === 'different') {
        showToast(`⚠️ الداتاشيت المرفوع لمنتج مختلف عن الموديل المقترح!`, 'error');
      } else {
        showToast(`نتيجة التدقيق: ${labels[data.status] || data.status}${pctTxt}`);
      }
    } else {
      // server returned but with error status — show its summary if any
      alt.compliance_result = data && data.summary
        ? { status: 'mismatch', summary: data.summary, matched: [], missing: [] }
        : null;
      showToast(data?.summary || 'تعذّر التدقيق — حاول ثانية', 'error');
    }
    if (typeof renderRecommendations === 'function') renderRecommendations(APP.recommendations);
  } catch (err) {
    alt.compliance_checking = false;
    console.error('Compliance error:', err);
    const msg = err.name === 'AbortError'
      ? 'انتهت المهلة — الداتاشيت كبير، حاول ثانية'
      : ('فشل الاتصال بالسيرفر (' + (err.message || '') + ')');
    if (box) box.innerHTML = `<div class="comp-result err">${msg}</div>`;
    showToast(msg, 'error');
    if (typeof renderRecommendations === 'function') renderRecommendations(APP.recommendations);
  }
}

function renderLeadTimeAlerts(alerts) {
  const existing = document.getElementById('leadTimeAlertBanner');
  if (existing) existing.remove();
  if (!alerts || alerts.length === 0) return;

  const banner = document.createElement('div');
  banner.id = 'leadTimeAlertBanner';
  banner.className = 'warning-banner';
  banner.style.marginBottom = '12px';
  banner.innerHTML = `⏰ <strong>تنبيه Lead Time:</strong> ${alerts.length} موديل قد يحتاج وقت توريد طويل — راجع تبويب التوصيات للتفاصيل.<br>
    <span style="font-size:11px">${alerts.map(a => `بند ${a.item_number}: ${a.brand} ${a.model} — ${a.alert}`).join(' | ')}</span>`;
  document.getElementById('tab-summary').prepend(banner);
}

function renderSASOPanel(sasoBands, rawText) {
  const container = document.getElementById('sasoContainer');
  if (!container) return;

  if (!sasoBands || sasoBands.length === 0) {
    container.innerHTML = `<div class="empty-state-small" style="padding:24px">لم يتم اكتشاف متطلبات SASO محددة. راجع المواصفات يدوياً.</div>`;
    if (rawText) {
      container.innerHTML += `<pre class="raw-response" style="max-height:300px">${rawText}</pre>`;
    }
    return;
  }

  const required = sasoBands.filter(r => /yes/i.test(r.saso_required));
  const optional = sasoBands.filter(r => !/yes/i.test(r.saso_required));

  let html = '';
  if (required.length > 0) {
    html += `<div class="warning-banner" style="margin-bottom:12px">⚠️ ${required.length} بند يحتاج شهادة SASO — تأكد من توفر الشهادة قبل التسعير</div>`;
  }
  html += `<div class="data-table-wrapper"><table class="data-table">
    <thead><tr><th>رقم البند</th><th>المعيار</th><th>SASO مطلوب</th><th>ملاحظات</th></tr></thead>
    <tbody>${sasoBands.map(r => `<tr>
      <td><strong>${r.item_number}</strong></td>
      <td>${r.standard}</td>
      <td>${/yes/i.test(r.saso_required)
        ? `<span class="compliance-badge badge-no">✅ مطلوب</span>`
        : `<span class="compliance-badge badge-exact">لا</span>`}</td>
      <td style="font-size:12px;color:var(--text-secondary)">${r.notes || '—'}</td>
    </tr>`).join('')}</tbody>
  </table></div>`;

  container.innerHTML = html;
}

function renderAccessories(notes, rawText) {
  const container = document.getElementById('accessoriesContainer');
  if (!container) return;

  if (!notes || notes.length === 0) {
    container.innerHTML = rawText
      ? `<div class="warning-banner" style="margin-bottom:12px">⚠️ تحليل النصوص الخام للملحقات:</div>
         <pre class="raw-response" style="max-height:400px">${rawText}</pre>`
      : `<div class="empty-state-small" style="padding:24px">لم يتم اكتشاف ملحقات مخفية.</div>`;
    return;
  }

  // Group by item number
  const byItem = {};
  notes.forEach(n => {
    if (!byItem[n.item_number]) byItem[n.item_number] = [];
    byItem[n.item_number].push(n);
  });

  const itemsHtml = Object.entries(byItem).sort((a, b) => {
    const aNum = parseInt(a[0]);
    const bNum = parseInt(b[0]);
    return isNaN(aNum) || isNaN(bNum) ? 0 : aNum - bNum;
  }).map(([itemNum, itemNotes]) => `
    <div class="accessory-block" style="border:2px solid var(--border);border-radius:8px;padding:16px;margin-bottom:12px">
      <div style="background:var(--accent-dim);color:var(--accent);padding:8px 12px;border-radius:4px;margin-bottom:12px;font-weight:bold">
        📦 البند ${itemNum}
      </div>
      ${itemNotes.map(n => `
        <div class="accessory-item" style="padding:8px;border-left:3px solid var(--warning);margin-left:0;margin-bottom:8px">
          <div style="color:var(--text-secondary);font-size:12px;margin-bottom:4px">${n.item_type || 'ملحق'}</div>
          <div style="color:var(--text-primary)">${n.accessories}</div>
          ${n.cost_impact ? `<div style="color:var(--danger);font-size:11px;margin-top:4px">💰 تأثير التكلفة: ${n.cost_impact}</div>` : ''}
        </div>
      `).join('')}
    </div>
  `).join('');

  container.innerHTML = `
    <div class="warning-banner" style="margin-bottom:16px">
      ⚠️ ${notes.length} بند يحتاج ملحقات أو كيابل قد تؤثر على التكلفة
    </div>
    ${itemsHtml}
  `;
}

function renderClientQuestions(questions) {
  const container = document.getElementById('clientQuestionsContainer');
  if (!container) return;

  if (!questions || questions.length === 0) {
    container.innerHTML = `<div class="empty-state-small" style="padding:24px">لم يتم إنشاء أسئلة توضيحية.</div>`;
    return;
  }

  const listHtml = questions.map(q =>
    `<div class="question-item"><span class="question-num">${q.num}</span><span class="question-text">${q.question}</span></div>`
  ).join('');

  container.innerHTML = `
    <div class="questions-header">
      <p class="ds-info">${questions.length} سؤال توضيحي جاهز للإرسال للجهة المُصدِرة</p>
      <button class="btn-action" onclick="copyClientQuestions()">📋 نسخ جميع الأسئلة</button>
    </div>
    <div class="questions-list">${listHtml}</div>
  `;
}

function copyClientQuestions() {
  const questions = APP.clientQuestions || [];
  if (!questions.length) return;
  const text = questions.map(q => `${q.num}. ${q.question}`).join('\n');
  navigator.clipboard.writeText(text).then(() => showToast('تم نسخ الأسئلة ✅'));
}

// Keep old renderRecommendations as alias for archive loading
function renderRecommendations(recs) {
  renderMultiBrandRecs(recs);
}

function renderGaps(gaps) {
  const container = document.getElementById('gapsContainer');
  if (!gaps || gaps.length === 0) {
    container.innerHTML = `<div class="empty-state-small" style="padding:40px">✅ لم يتم اكتشاف نواقص أو تناقضات واضحة</div>`;
    return;
  }
  container.innerHTML = gaps.map(g => `
    <div class="gap-item ${g.type || 'missing'}">
      <div class="gap-title">${g.type === 'conflict' ? '⚠️ تعارض' : '❗ ناقص'}: ${g.title}</div>
      <div class="gap-detail">${g.detail}</div>
    </div>
  `).join('');
}

function renderDatasheets(links) {
  const body = document.getElementById('dsTableBody');
  if (!links || links.length === 0) {
    body.innerHTML = `<tr><td colspan="5" style="text-align:center;color:var(--text-muted);padding:24px">جاري فحص الروابط...</td></tr>`;
    return;
  }
  body.innerHTML = links.map(l => {
    const statusHtml = l.status === 'ok'
      ? `<span class="ds-status-ok">🟢 الرابط يعمل</span>`
      : l.status === 'fail'
        ? `<span class="ds-status-fail">🔴 الرابط معطل أو غير مؤكد</span>`
        : `<span style="color:var(--text-muted)">⏳ جاري الفحص...</span>`;

    return `
      <tr>
        <td>${l.brand}</td>
        <td>${l.model}</td>
        <td><a href="${l.url}" target="_blank" rel="noopener" style="word-break:break-all">${l.url.substring(0, 60)}${l.url.length > 60 ? '...' : ''}</a></td>
        <td>${statusHtml}</td>
        <td style="font-size:11px;color:var(--text-muted)">${l.lastChecked || '—'}</td>
      </tr>
    `;
  }).join('');
}

// =========================================
// DATASHEET VALIDATION (async, non-blocking)
// =========================================
async function validateDatasheets(recommendations) {
  const links = [];
  for (const rec of (recommendations || [])) {
    if (rec.datasheet_url && rec.datasheet_url !== '—' && rec.datasheet_url.startsWith('http')) {
      links.push({
        brand: rec.brand || '—',
        model: rec.model || '—',
        url: rec.datasheet_url,
        status: 'checking',
        lastChecked: null
      });
    }
  }

  APP.datasheetLinks = links;

  if (links.length === 0) {
    document.getElementById('dsTableBody').innerHTML =
      `<tr><td colspan="5" style="text-align:center;color:var(--text-muted);padding:24px">لا توجد روابط داتاشيت لفحصها</td></tr>`;
    return;
  }

  renderDatasheets(links);

  // Check each URL with no-cors fetch (limited but best effort in browser)
  let hasFailure = false;
  for (let i = 0; i < links.length; i++) {
    const link = links[i];
    try {
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(), 6000);
      const res = await fetch(link.url, { method: 'HEAD', mode: 'no-cors', signal: ctrl.signal });
      clearTimeout(timer);
      link.status = 'ok';
    } catch {
      link.status = 'fail';
      hasFailure = true;
    }
    link.lastChecked = new Date().toLocaleTimeString('ar-SA');
    renderDatasheets([...links]);
  }

  if (hasFailure) {
    document.getElementById('datasheetWarning').style.display = 'block';
  }
}

function recheckDatasheets() {
  if (APP.recommendations?.length > 0) {
    validateDatasheets(APP.recommendations);
  }
}

// =========================================
// BOQ FILTERING & SORTING
// =========================================
function filterBOQ() {
  const search = document.getElementById('boqSearch').value.toLowerCase();
  const filter = document.getElementById('boqFilter').value.toLowerCase();
  const rows = document.querySelectorAll('#boqTableBody tr');
  rows.forEach(row => {
    const text = row.textContent.toLowerCase();
    const source = row.cells[6]?.textContent.toLowerCase() || '';
    const matchSearch = !search || text.includes(search);
    const matchFilter = !filter || source.includes(filter);
    row.style.display = matchSearch && matchFilter ? '' : 'none';
  });
}

function sortBOQ(col) {
  if (APP.sortCol === col) APP.sortDir *= -1;
  else { APP.sortCol = col; APP.sortDir = 1; }

  const colMap = { item_number: 0, quantity: 2 };
  const colIdx = colMap[col] ?? 0;
  const tbody = document.getElementById('boqTableBody');
  const rows = Array.from(tbody.querySelectorAll('tr'));

  rows.sort((a, b) => {
    const aV = a.cells[colIdx]?.textContent.trim() || '';
    const bV = b.cells[colIdx]?.textContent.trim() || '';
    const aNum = parseFloat(aV), bNum = parseFloat(bV);
    if (!isNaN(aNum) && !isNaN(bNum)) return (aNum - bNum) * APP.sortDir;
    return aV.localeCompare(bV, 'ar') * APP.sortDir;
  });

  rows.forEach(r => tbody.appendChild(r));
}

// =========================================
// FILE MANAGEMENT
// =========================================
function handleDrop(event) {
  event.preventDefault();
  document.getElementById('uploadZone').classList.remove('drag-over');
  const files = Array.from(event.dataTransfer.files).filter(f => f.type === 'application/pdf');
  if (files.length === 0) { showToast('يرجى رفع ملفات PDF فقط', 'error'); return; }
  addFiles(files);
}

function handleFileSelect(event) {
  const files = Array.from(event.target.files);
  addFiles(files);
  event.target.value = '';
}

function addFiles(files) {
  for (const file of files) {
    const exists = APP.files.some(f => f.file.name === file.name && f.file.size === file.size);
    if (!exists) {
      APP.files.push({ file, role: 'مرفقات أخرى', status: 'pending', extractedText: '' });
    }
  }
  renderFileList();
}

const FILE_ROLES = [
  'الكراسة الرئيسية',
  'جدول الكميات',
  'شرح المواصفات الفنية',
  'المخططات',
  'مرفقات أخرى'
];

function renderFileList() {
  const section = document.getElementById('fileListSection');
  const cta = document.getElementById('uploadCta');
  const tbody = document.getElementById('fileTableBody');
  const count = document.getElementById('fileCount');

  if (APP.files.length === 0) {
    section.style.display = 'none';
    cta.style.display = 'none';
    return;
  }

  section.style.display = 'block';
  cta.style.display = 'block';
  count.textContent = APP.files.length;

  tbody.innerHTML = APP.files.map((item, i) => `
    <tr id="file-row-${i}">
      <td class="file-name-cell" title="${item.file.name}">📄 ${item.file.name}</td>
      <td class="file-size">${formatBytes(item.file.size)}</td>
      <td>
        <select class="role-select" onchange="setFileRole(${i}, this.value)">
          ${FILE_ROLES.map(r => `<option value="${r}" ${item.role === r ? 'selected' : ''}>${r}</option>`).join('')}
        </select>
      </td>
      <td><span class="status-badge badge-${item.status}" id="file-status-${i}">${statusLabel(item.status)}</span></td>
      <td><button class="btn-remove" onclick="removeFile(${i})" title="حذف">✕</button></td>
    </tr>
  `).join('');
}

function setFileRole(idx, role) { APP.files[idx].role = role; }

function removeFile(idx) {
  APP.files.splice(idx, 1);
  renderFileList();
}

function clearAllFiles() {
  APP.files = [];
  renderFileList();
}

function updateFileStatus(idx, status) {
  const badge = document.getElementById(`file-status-${idx}`);
  if (badge) {
    badge.className = `status-badge badge-${status}`;
    badge.textContent = statusLabel(status);
  }
}

function statusLabel(s) {
  return { pending: 'في الانتظار', processing: 'جاري...', done: 'مكتمل', error: 'خطأ' }[s] || s;
}

function formatBytes(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / 1048576).toFixed(1) + ' MB';
}

// =========================================
// PROCESSING UI HELPERS
// =========================================
function setStep(num, state, detail) {
  const el = document.getElementById(`step-${num}`);
  if (!el) return;
  el.className = `step-item ${state}`;
  const detailEl = document.getElementById(`step-${num}-detail`);
  if (detailEl) detailEl.textContent = detail;
  const statusEl = el.querySelector('.step-status');
  if (statusEl) {
    statusEl.textContent = state === 'done' ? '✅' : state === 'active' ? '⏳' : state === 'error' ? '❌' : '';
  }
}

function setProgress(pct, text) {
  const fill = document.getElementById('progressFill');
  const label = document.getElementById('progressPct');
  const subtitle = document.getElementById('processingSubtitle');
  if (fill) fill.style.width = `${pct}%`;
  if (label) label.textContent = `${pct}%`;
  if (subtitle && text) subtitle.textContent = text;
}

function addLog(msg, type = 'info') {
  const log = document.getElementById('processingLog');
  if (!log) return;
  const entry = document.createElement('div');
  entry.className = `log-entry log-${type}`;
  entry.textContent = `[${new Date().toLocaleTimeString('ar')}] ${msg}`;
  log.appendChild(entry);
  log.scrollTop = log.scrollHeight;
}

function delay(ms) { return new Promise(r => setTimeout(r, ms)); }

// =========================================
// SCREEN NAVIGATION
// =========================================
function switchScreen(name) {
  document.querySelectorAll('.screen').forEach(s => s.classList.remove('active'));
  document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));

  const screen = document.getElementById(`screen-${name}`);
  if (screen) screen.classList.add('active');

  const navBtn = document.querySelector(`.nav-btn[data-screen="${name}"]`);
  if (navBtn) navBtn.classList.add('active');

  // Enable nav buttons when navigating to processing/results
  if (name === 'processing') {
    document.getElementById('nav-processing').disabled = false;
    document.getElementById('nav-results').disabled = true;
  } else if (name === 'results') {
    document.getElementById('nav-processing').disabled = false;
    document.getElementById('nav-results').disabled = false;
  }
}

function switchTab(name) {
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));

  const panel = document.getElementById(`tab-${name}`);
  if (panel) panel.classList.add('active');

  const tabOrder = ['summary','files','boq','recommendations','saso','accessories','questions','datasheets','gaps','raw'];
  const btnIdx = tabOrder.indexOf(name);
  const btns = document.querySelectorAll('.tab-btn');
  if (btns[btnIdx]) btns[btnIdx].classList.add('active');
}

// =========================================
// SETTINGS MODAL
// =========================================
function toggleSettings() {
  const modal = document.getElementById('settingsModal');
  modal.classList.toggle('open');
}

function closeSettingsIfOutside(e) {
  if (e.target === document.getElementById('settingsModal')) toggleSettings();
}

function toggleKeyVisibility() {
  const input = document.getElementById('apiKey');
  input.type = input.type === 'password' ? 'text' : 'password';
}

function toggleSerperVisibility() {
  const input = document.getElementById('serperKey');
  input.type = input.type === 'password' ? 'text' : 'password';
}

async function testConnection() {
  const status = document.getElementById('connStatus');
  const key = document.getElementById('apiKey').value;
  if (!key) {
    status.textContent = '⚠️ أدخل مفتاح API أولاً';
    status.className = 'conn-status conn-fail';
    return;
  }

  status.textContent = 'جاري الاختبار...';
  status.className = 'conn-status conn-testing';

  try {
    const url = `${document.getElementById('baseUrl').value}/chat/completions`;
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Authorization': `Bearer ${key}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({
        model: document.getElementById('modelId').value,
        max_tokens: 10,
        messages: [{ role: 'user', content: 'ping' }]
      })
    });

    if (res.ok || res.status === 400) {
      status.textContent = '✅ متصل';
      status.className = 'conn-status conn-ok';
      CFG.apiKey = key;
    } else {
      status.textContent = `❌ فشل الاتصال (${res.status})`;
      status.className = 'conn-status conn-fail';
    }
  } catch (err) {
    status.textContent = `❌ فشل الاتصال: ${err.message}`;
    status.className = 'conn-status conn-fail';
  }
}

// =========================================
// EXPORT FUNCTIONS
// =========================================
function exportToExcel() {
  if (!APP.currentResult) { showToast('لا توجد بيانات للتصدير', 'error'); return; }
  if (typeof XLSX === 'undefined') { showToast('مكتبة SheetJS غير محملة', 'error'); return; }

  const wb = XLSX.utils.book_new();
  const parsed = APP.currentResult;
  const s = parsed.summary;

  // Sheet 1: Summary
  const summaryData = [
    ['اسم المشروع', s.projectName],
    ['الجهة', s.authority],
    ['رقم المناقصة', s.tenderNumber],
    ['الموعد النهائي', s.deadline],
    ['النطاق', s.scope],
    ['تاريخ التحليل', new Date().toLocaleDateString('ar-SA')],
    [''],
    ['إحصائيات المخاطر', ''],
    ['بنود خطر عالي 🔴', (APP.riskLevels || []).filter(r => r.level === 'high').length],
    ['بنود خطر متوسط 🟡', (APP.riskLevels || []).filter(r => r.level === 'medium').length],
    ['بنود خطر منخفض 🟢', (APP.riskLevels || []).filter(r => r.level === 'low').length],
    ['تنبيهات Lead Time', (APP.leadTimeAlerts || []).length],
    ['بنود SASO مطلوبة', (APP.sasoBands || []).filter(r => /yes/i.test(r.saso_required)).length],
  ];
  const ws1 = XLSX.utils.aoa_to_sheet(summaryData);
  XLSX.utils.book_append_sheet(wb, ws1, 'ملخص المنافسة');

  // Sheet 2: BOQ
  if (parsed.boq?.length > 0) {
    const headers = ['رقم البند', 'الوصف', 'الكمية', 'الوحدة', 'المواصفات', 'المعايير', 'مستوى الخطر', 'المصدر'];
    const rows = parsed.boq.map(r => [
      r.item_number, r.description, r.quantity, r.unit,
      r.specifications, r.standards, r.risk_level, r.source
    ]);
    const ws2 = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    applyHeaderStyle(ws2, headers.length);
    XLSX.utils.book_append_sheet(wb, ws2, 'البنود والمواصفات');
  }

  // Sheet 3: Multi-brand Recommendations
  if (parsed.recommendations?.length > 0) {
    const headers = ['رقم البند', 'الخيار', 'العلامة التجارية', 'الموديل', 'Part Number', 'الامتثال', 'رابط الداتاشيت', 'مواصفات غير مؤكدة', 'Lead Time Alert', 'مستوى الخطر'];
    const rows = [];
    for (const item of parsed.recommendations) {
      for (const alt of (item.alternatives || [])) {
        rows.push([
          item.item_number,
          `خيار ${alt.option_num}`,
          alt.brand,
          alt.model,
          alt.part_number,
          alt.compliance,
          alt.datasheet_url,
          (alt.unverified_specs || []).join(' | '),
          alt.lead_time_alert || '',
          item.risk_level || '',
        ]);
      }
      if (!item.alternatives?.length) {
        rows.push([item.item_number, '—', '—', item.description, '—', '—', '—', '—', '—', item.risk_level]);
      }
    }
    const ws3 = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    applyHeaderStyle(ws3, headers.length);
    XLSX.utils.book_append_sheet(wb, ws3, 'التوصيات متعددة البراند');
  }

  // Sheet 4: SASO
  if (parsed.sasoBands?.length > 0) {
    const headers = ['رقم البند', 'المعيار', 'SASO مطلوب', 'ملاحظات'];
    const rows = parsed.sasoBands.map(r => [r.item_number, r.standard, r.saso_required, r.notes]);
    const ws4 = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    applyHeaderStyle(ws4, headers.length);
    XLSX.utils.book_append_sheet(wb, ws4, 'SASO والمعايير');
  }

  // Sheet 5: Accessories
  if (parsed.accessoryNotes?.length > 0) {
    const headers = ['رقم البند', 'الملحقات والكيابل المطلوبة'];
    const rows = parsed.accessoryNotes.map(n => [n.item_number, n.accessories]);
    const ws5 = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    applyHeaderStyle(ws5, headers.length);
    XLSX.utils.book_append_sheet(wb, ws5, 'الملحقات المخفية');
  }

  // Sheet 6: Client Questions
  if (parsed.clientQuestions?.length > 0) {
    const headers = ['#', 'السؤال التوضيحي'];
    const rows = parsed.clientQuestions.map(q => [q.num, q.question]);
    const ws6 = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    applyHeaderStyle(ws6, headers.length);
    XLSX.utils.book_append_sheet(wb, ws6, 'أسئلة العميل');
  }

  // Sheet 7: Gaps
  if (parsed.gaps?.length > 0) {
    const headers = ['النوع', 'العنوان', 'التفاصيل'];
    const rows = parsed.gaps.map(g => [g.type === 'conflict' ? 'تعارض' : 'ناقص', g.title, g.detail]);
    const ws7 = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    applyHeaderStyle(ws7, headers.length);
    XLSX.utils.book_append_sheet(wb, ws7, 'النواقص');
  }

  // Sheet 8: Datasheets
  if (APP.datasheetLinks?.length > 0) {
    const headers = ['العلامة التجارية', 'الموديل', 'الرابط', 'الحالة', 'آخر فحص'];
    const rows = APP.datasheetLinks.map(l => [l.brand, l.model, l.url,
      l.status === 'ok' ? 'يعمل' : l.status === 'fail' ? 'معطل' : 'غير مفحوص', l.lastChecked]);
    const ws8 = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    applyHeaderStyle(ws8, headers.length);
    XLSX.utils.book_append_sheet(wb, ws8, 'حالة الروابط');
  }

  const tenderNum = s.tenderNumber?.replace(/[^a-zA-Z0-9\u0600-\u06FF]/g, '_') || 'Tender';
  const date = new Date().toISOString().slice(0, 10).replace(/-/g, '');
  XLSX.writeFile(wb, `${tenderNum}_Analysis_${date}.xlsx`);
  showToast('تم تصدير ملف Excel بنجاح ✅');
}

function applyHeaderStyle(ws, colCount) {
  const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
  for (let c = 0; c < colCount; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r: 0, c })];
    if (cell) {
      cell.s = {
        fill: { fgColor: { rgb: '1E3A5F' } },
        font: { color: { rgb: 'FFFFFF' }, bold: true },
        alignment: { horizontal: 'right' }
      };
    }
  }
  ws['!freeze'] = { xSplit: 0, ySplit: 1 };
}

function styleSheetHeader(ws) {
  // Simple styling for summary sheet
}

function copyJSON() {
  if (!APP.currentResult) { showToast('لا توجد بيانات', 'error'); return; }
  const json = JSON.stringify(APP.currentResult, null, 2);
  navigator.clipboard.writeText(json).then(() => showToast('تم نسخ JSON ✅')).catch(() => {
    showToast('تعذر النسخ', 'error');
  });
}

// =========================================
// PROJECT ARCHIVE (IndexedDB)
// =========================================
async function saveToArchive() {
  if (!APP.currentResult) { showToast('لا توجد نتائج للحفظ', 'error'); return; }

  const s = APP.currentResult.summary || {};
  const defaultName = s.projectName || s.authority || 'مشروع';
  const tenderNum = s.tenderNumber || 'unknown';

  // Use the actual HTML elements: #confirmMessage, #confirmTitle, #confirmOk
  const modal = document.getElementById('confirmModal');
  const titleEl = document.getElementById('confirmTitle');
  const msgEl = document.getElementById('confirmMessage');
  const okBtn = document.getElementById('confirmOk');

  if (!modal || !msgEl) {
    // Fallback to simple prompt
    const name = prompt('اسم المشروع في الأرشيف:', defaultName);
    if (name === null) return;
    const all = await dbAll();
    const dup = all.find(p => p.tenderNumber === tenderNum);
    if (dup) await dbDelete(dup.id);
    await doSave(tenderNum, name.trim() || defaultName, s);
    return;
  }

  titleEl.textContent = 'حفظ في الأرشيف';
  msgEl.innerHTML = `
    <div style="text-align:right;direction:rtl">
      <label style="display:block;margin-bottom:8px;font-weight:bold">اسم المشروع:</label>
      <input type="text" id="archiveName" value="${defaultName.replace(/"/g,'&quot;')}"
        style="width:100%;padding:10px;border:1px solid var(--border);border-radius:6px;font-size:14px;background:var(--bg-input);color:var(--text-primary);box-sizing:border-box">
    </div>
  `;
  okBtn.textContent = '💾 حفظ';

  APP.confirmCallback = async () => {
    const nameInput = document.getElementById('archiveName');
    const customName = (nameInput?.value || defaultName).trim();

    const all = await dbAll();
    const dup = all.find(p => p.tenderNumber === tenderNum);

    if (dup) {
      // Replace existing
      await dbDelete(dup.id);
    }
    await doSave(tenderNum, customName, s);
  };

  modal.style.display = 'flex';
  setTimeout(() => document.getElementById('archiveName')?.select(), 100);
}

async function doSave(tenderNum, customName, s) {
  const project = {
    id: crypto.randomUUID(),
    tenderNumber: tenderNum,
    projectName: customName,
    authority: s.authority || '—',
    analysisDate: new Date().toISOString(),
    fileNames: APP.files.map(f => f.file.name),
    fileCount: APP.files.length,
    extractedBOQ: APP.boqData,
    recommendations: APP.recommendations,
    gaps: APP.gaps,
    rawAIResponse: APP.rawAI,
    summary: APP.currentResult?.summary || {},
    datasheetLinks: APP.datasheetLinks || [],
    riskLevels: APP.riskLevels || [],
    sasoBands: APP.sasoBands || [],
    accessoryNotes: APP.accessoryNotes || [],
    clientQuestions: APP.clientQuestions || [],
    leadTimeAlerts: APP.leadTimeAlerts || [],
    accessories: APP.currentResult?.accessories || '',
    standards: APP.currentResult?.standards || '',
    risks: APP.currentResult?.risks || '',
    selectedBrands: APP.selectedBrands || {},
  };

  await dbSave(project);
  document.getElementById('confirmModal').style.display = 'none';
  showToast(`✅ تم الحفظ: "${customName}"`);
  loadArchive();
}

async function loadArchive() {
  const all = await dbAll();
  const search = document.getElementById('archiveSearch')?.value.toLowerCase() || '';

  const filtered = all
    .filter(p =>
      !search ||
      (p.projectName || '').toLowerCase().includes(search) ||
      (p.tenderNumber || '').toLowerCase().includes(search)
    )
    .sort((a, b) => new Date(b.analysisDate) - new Date(a.analysisDate));

  const list = document.getElementById('archiveList');

  if (filtered.length === 0) {
    list.innerHTML = `<div class="empty-state-small">لا توجد مشاريع محفوظة.<br/>قم بتحليل منافسة جديدة.</div>`;
    return;
  }

  list.innerHTML = filtered.map(p => `
    <div class="archive-item">
      <div class="archive-item-name">${p.projectName}</div>
      <div class="archive-item-meta">
        <span>📋 ${p.tenderNumber}</span>
        <span>📅 ${new Date(p.analysisDate).toLocaleDateString('ar-SA')}</span>
        <span>📁 ${p.fileCount} ملف</span>
      </div>
      <div class="archive-item-actions">
        <button class="archive-btn" onclick="openProject('${p.id}')">📂 فتح</button>
        <button class="archive-btn danger" onclick="deleteProject('${p.id}')">🗑 حذف</button>
      </div>
    </div>
  `).join('');
}

function filterArchive() { loadArchive(); }

async function openProject(id) {
  const all = await dbAll();
  const project = all.find(p => p.id === id);
  if (!project) { showToast('لم يتم العثور على المشروع', 'error'); return; }

  APP.rawAI = project.rawAIResponse || '';
  APP.boqData = project.extractedBOQ || [];
  APP.recommendations = project.recommendations || [];
  APP.gaps = project.gaps || [];
  APP.datasheetLinks = project.datasheetLinks || [];
  APP.riskLevels = project.riskLevels || [];
  APP.sasoBands = project.sasoBands || [];
  APP.accessoryNotes = project.accessoryNotes || [];
  APP.clientQuestions = project.clientQuestions || [];
  APP.leadTimeAlerts = project.leadTimeAlerts || [];

  APP.currentResult = {
    summary: project.summary || { projectName: project.projectName, authority: project.authority, tenderNumber: project.tenderNumber },
    boq: APP.boqData,
    recommendations: APP.recommendations,
    gaps: APP.gaps,
    fileInventory: [],
    standards: project.standards || '',
    accessories: project.accessories || '',
    risks: project.risks || '',
    sasoBands: APP.sasoBands,
    accessoryNotes: APP.accessoryNotes,
    clientQuestions: APP.clientQuestions,
    riskLevels: APP.riskLevels,
    leadTimeAlerts: APP.leadTimeAlerts,
    rawText: APP.rawAI
  };

  renderResults(APP.currentResult, (project.fileNames || []).map(f => ({ filename: f, role: '—' })));
  renderDatasheets(APP.datasheetLinks);
  switchScreen('results');
  showToast(`تم تحميل: ${project.projectName}`);
}

async function deleteProject(id) {
  showConfirm('حذف المشروع', 'هل أنت متأكد من حذف هذا المشروع؟ لا يمكن التراجع.', async () => {
    await dbDelete(id);
    loadArchive();
    showToast('تم الحذف');
  });
}

async function exportArchiveJSON() {
  const all = await dbAll();
  if (all.length === 0) { showToast('الأرشيف فارغ', 'error'); return; }
  const json = JSON.stringify(all, null, 2);
  const blob = new Blob([json], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `TenderArchive_${new Date().toISOString().slice(0,10)}.json`;
  a.click();
  URL.revokeObjectURL(url);
  showToast('تم تصدير الأرشيف ✅');
}

async function importArchiveJSON(event) {
  const file = event.target.files[0];
  if (!file) return;
  try {
    const text = await file.text();
    const projects = JSON.parse(text);
    if (!Array.isArray(projects)) throw new Error('صيغة JSON غير صحيحة');
    for (const p of projects) {
      if (!p.id) p.id = crypto.randomUUID();
      await dbSave(p);
    }
    loadArchive();
    showToast(`تم استيراد ${projects.length} مشروع ✅`);
  } catch (err) {
    showToast(`خطأ في الاستيراد: ${err.message}`, 'error');
  }
  event.target.value = '';
}

// =========================================
// DARK MODE
// =========================================
function toggleDarkMode() {
  document.body.classList.toggle('light-mode');
  const btn = document.getElementById('darkToggle');
  btn.textContent = document.body.classList.contains('light-mode') ? '🌞' : '🌙';
  localStorage.setItem('theme', document.body.classList.contains('light-mode') ? 'light' : 'dark');
}

// =========================================
// CONFIRM MODAL
// =========================================
function showConfirm(title, message, onConfirm) {
  document.getElementById('confirmTitle').textContent = title;
  document.getElementById('confirmMessage').textContent = message;
  APP.confirmCallback = onConfirm;
  document.getElementById('confirmModal').style.display = 'flex';
}

function confirmAction() {
  const cb = APP.confirmCallback;
  document.getElementById('confirmModal').style.display = 'none';
  APP.confirmCallback = null;
  if (cb) cb();
}

function closeConfirm() {
  document.getElementById('confirmModal').style.display = 'none';
  APP.confirmCallback = null;
}

// =========================================
// TOAST
// =========================================
let toastTimer;
function showToast(msg, type = 'success') {
  const toast = document.getElementById('toast');
  toast.textContent = msg;
  toast.className = `toast show ${type}`;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => toast.classList.remove('show'), 3500);
}

// =========================================
// MODAL HELPERS
// =========================================
function toggleModal(id) {
  const m = document.getElementById(id);
  if (!m) return;
  m.classList.toggle('open');
}

function closeModalIfOutside(e, id) {
  if (e.target === document.getElementById(id)) toggleModal(id);
}

// =========================================
// PRODUCT LIBRARY (IndexedDB store: products)
// =========================================
function initProductStore() {
  // DB already initialized by initDB() with both stores — just ensure it's ready
  if (DB) return Promise.resolve();
  return initDB();
}

async function dbProductAll() {
  return new Promise((resolve, reject) => {
    if (!DB || !DB.objectStoreNames.contains('products')) return resolve([]);
    const tx = DB.transaction('products', 'readonly');
    const req = tx.objectStore('products').getAll();
    req.onsuccess = () => resolve(req.result || []);
    req.onerror = () => reject(req.error);
  });
}

async function dbProductSave(p) {
  return new Promise((resolve, reject) => {
    const tx = DB.transaction('products', 'readwrite');
    const req = tx.objectStore('products').put(p);
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error);
  });
}

async function dbProductDelete(id) {
  return new Promise((resolve, reject) => {
    const tx = DB.transaction('products', 'readwrite');
    const req = tx.objectStore('products').delete(id);
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error);
  });
}

function openProductLibrary() {
  toggleModal('productLibModal');
  renderLibrary();
}

function showAddProduct() {
  const f = document.getElementById('addProductForm');
  f.style.display = f.style.display === 'none' ? 'block' : 'none';
}

async function saveProduct() {
  const brand    = document.getElementById('pBrand').value.trim();
  const model    = document.getElementById('pModel').value.trim();
  const partNum  = document.getElementById('pPartNum').value.trim();
  const specs    = document.getElementById('pSpecs').value.trim();
  const datasheet= document.getElementById('pDatasheet').value.trim();
  const imageFile= document.getElementById('pImage').files[0];

  if (!brand && !model) { showToast('أدخل البراند أو الموديل على الأقل', 'error'); return; }

  let imageBase64 = null;
  let imageExt = null;
  if (imageFile) {
    imageBase64 = await fileToBase64(imageFile);
    imageExt = imageFile.name.split('.').pop().toLowerCase();
  }

  const product = {
    id: crypto.randomUUID(),
    brand, model, partNumber: partNum,
    specs, datasheetUrl: datasheet,
    imageBase64, imageExt,
    addedAt: new Date().toISOString(),
  };

  await dbProductSave(product);
  showToast(`تم حفظ: ${brand} ${model} ✅`);
  document.getElementById('addProductForm').style.display = 'none';
  ['pBrand','pModel','pPartNum','pSpecs','pDatasheet'].forEach(id => document.getElementById(id).value = '');
  document.getElementById('pImage').value = '';
  renderLibrary();
}

function fileToBase64(file) {
  return new Promise(resolve => {
    const r = new FileReader();
    r.onload = () => resolve(r.result.split(',')[1]);
    r.readAsDataURL(file);
  });
}

async function renderLibrary() {
  const search = (document.getElementById('libSearch')?.value || '').toLowerCase();
  const products = await dbProductAll();
  const filtered = products.filter(p =>
    !search ||
    (p.brand || '').toLowerCase().includes(search) ||
    (p.model || '').toLowerCase().includes(search) ||
    (p.partNumber || '').toLowerCase().includes(search)
  );

  const container = document.getElementById('libraryList');
  if (!container) return;

  if (filtered.length === 0) {
    container.innerHTML = `<div class="empty-state-small">لا توجد منتجات. أضف منتجاً جديداً.</div>`;
    return;
  }

  container.innerHTML = filtered.map(p => `
    <div class="lib-card">
      ${p.imageBase64
        ? `<img src="data:image/${p.imageExt || 'jpeg'};base64,${p.imageBase64}" class="lib-img" alt="${p.model}" />`
        : `<div class="lib-img-placeholder">📦</div>`}
      <div class="lib-info">
        <div class="lib-brand">${p.brand || '—'}</div>
        <div class="lib-model">${p.model || '—'}</div>
        <div class="lib-pn">${p.partNumber || '—'}</div>
        ${p.specs ? `<div class="lib-specs">${p.specs.substring(0,80)}${p.specs.length>80?'...':''}</div>` : ''}
        ${p.datasheetUrl ? `<a href="${p.datasheetUrl}" target="_blank" class="lib-ds-link">داتاشيت ↗</a>` : ''}
      </div>
      <button class="lib-delete" onclick="deleteProduct('${p.id}')" title="حذف">✕</button>
    </div>
  `).join('');
}

async function deleteProduct(id) {
  await dbProductDelete(id);
  renderLibrary();
  showToast('تم الحذف');
}

// =========================================
// WORD PROPOSAL GENERATOR
// =========================================
function openWordModal() {
  if (!APP.currentResult) { showToast('لا توجد نتائج تحليل. حلّل مناقصة أولاً.', 'error'); return; }

  // Pre-fill from analysis results
  const s = APP.currentResult?.summary || {};
  const el = id => document.getElementById(id);
  if (el('wClient'))    el('wClient').value    = s.authority || '';
  if (el('wTenderNum')) el('wTenderNum').value  = s.tenderNumber || '';
  if (el('wLocation'))  el('wLocation').value   = s.scope?.includes('رياض') ? 'الرياض' : '';
  if (el('wDuration'))  el('wDuration').value   = '';
  if (el('wScope'))     el('wScope').value      = s.scope || s.projectName || '';

  toggleModal('wordModal');
}

// (PROPOSAL_SERVER defined at top of file)

async function generateWordProposal() {
  const btn = document.getElementById('generateWordBtn');
  const status = document.getElementById('wordGenStatus');

  btn.disabled = true;
  status.textContent = '';

  try {
    const s = APP.currentResult?.summary || {};
    const products = await dbProductAll();

    // Build BOQ items using SELECTED brands only
    const boqItems = (APP.boqData || []).map((row, i) => {
      const itemNum = row.item_number || i + 1;
      const rec = (APP.recommendations || []).find(r => r.item_number === itemNum);
      const altIdx = APP.selectedBrands?.[itemNum] ?? 0; // default to first if no selection
      const alt = rec?.alternatives?.[altIdx] || rec?.alternatives?.[0] || {};
      return {
        num: itemNum,
        description: row.description || '—',
        qty: row.quantity || '—',
        unit: row.unit || '—',
        brand: alt.brand || '—',
        model: alt.model || '—',
        partNumber: alt.part_number || '—',
        datasheetUrl: alt.datasheet_url || '',
        datasheetFile: getDatasheetFile(itemNum, altIdx) || '',  // base64 PDF (from store)
        datasheetFilename: alt.datasheet_filename || '',
        compliance: alt.compliance || '',
        complianceResult: alt.compliance_result || null,  // 3-way audit: percent + matched/missing
        specs: alt.unverified_specs ? alt.unverified_specs.join(', ') : '',
        unitPrice: '',
        total: '',
      };
    });

    // Extract FULL PDF text for AI section generation (scope/methodology)
    let tenderText = '';
    if (APP.files && APP.files.length > 0) {
      for (const fileObj of APP.files) {
        if (fileObj.extractedText) {
          tenderText += fileObj.extractedText + '\n\n';
        }
      }
    }
    // Cap to keep request reasonable (server further trims to 12k)
    tenderText = tenderText.substring(0, 30000);

    const proposalData = {
      tenderNumber: document.getElementById('wTenderNum').value || s.tenderNumber || '',
      tenderDate: document.getElementById('wTenderNum').value ? new Date().toLocaleDateString('ar-SA') : s.tenderDate || new Date().toLocaleDateString('ar-SA'),
      clientName: document.getElementById('wClient').value || s.authority || '',
      projectName: s.projectName || document.getElementById('wScope').value || '',
      projectScope: document.getElementById('wScope').value || s.scope || s.projectName || '',
      projectLocation: document.getElementById('wLocation').value || s.projectLocation || '',
      contractDuration: document.getElementById('wDuration').value || s.contractDuration || '',
      contactName: document.getElementById('wContact').value || 'عمر شلعان',
      contactPhone: '00966580540353',
      boqItems,
      productLibrary: products,
      // FULL tender text for AI to write professional scope/methodology
      tenderText: tenderText,
      // AI credentials so server can call DeepSeek (same key as the app)
      apiKey: CFG.apiKey || document.getElementById('apiKey').value || '',
      baseUrl: document.getElementById('baseUrl').value || 'https://api.deepseek.com/v1',
      model: document.getElementById('modelId').value || 'deepseek-chat',
      autoDatasheet: true,
      rawAnalysis: s || {},
    };

    // Try local Python server first (preserves exact template formatting)
    btn.textContent = '⏳ الاتصال بالسيرفر المحلي...';
    let docxBlob = null;

    try {
      const resp = await fetch(`${PROPOSAL_SERVER}/generate`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(proposalData)
      });

      if (resp.ok) {
        docxBlob = await resp.blob();
        status.textContent = '✅ تم التوليد من القالب الأصلي';
      } else {
        const err = await resp.json();
        throw new Error(err.error || `Server error ${resp.status}`);
      }

    } catch (serverErr) {
      // Server not running — show clear instructions
      btn.disabled = false;
      btn.textContent = '📄 توليد الملف الآن';

      status.innerHTML = `
        <div style="background:var(--warning-bg);border:1px solid var(--warning);border-radius:8px;padding:14px;margin-top:8px;text-align:right">
          <strong style="color:var(--warning)">⚠️ السيرفر المحلي غير مشغّل</strong><br><br>
          لتوليد العرض بنفس تنسيق ملفاتك الأصلية، شغّل السيرفر أولاً:<br><br>
          <code style="background:var(--bg-surface);padding:6px 10px;border-radius:4px;display:block;margin:8px 0;font-size:12px;direction:ltr;text-align:left">
            python3 proposal_server.py
          </code>
          ثم اضغط الزر مجدداً.<br><br>
          <strong>المتطلبات:</strong> Python 3 + python-docx<br>
          <code style="background:var(--bg-surface);padding:4px 8px;border-radius:4px;font-size:11px;direction:ltr">pip install python-docx</code>
        </div>`;
      return;
    }

    // Download
    const url = URL.createObjectURL(docxBlob);
    const a = document.createElement('a');
    const tNum = proposalData.tenderNumber?.replace(/[^a-zA-Z0-9\u0600-\u06FF]/g, '_') || 'Tender';
    a.href = url;
    a.download = `العرض_الفني_${tNum}_${new Date().toISOString().slice(0,10)}.docx`;
    a.click();
    URL.revokeObjectURL(url);

    showToast('تم توليد العرض بنجاح بتنسيق القالب الأصلي ✅');
    toggleModal('wordModal');

  } catch (err) {
    status.textContent = `❌ ${err.message}`;
    showToast('فشل: ' + err.message, 'error');
    console.error(err);
  } finally {
    btn.disabled = false;
    btn.textContent = '📄 توليد الملف الآن';
  }
}

// =========================================
// DOCX BUILDER (browser-side using docx CDN)
// =========================================
async function buildWordDocument(data, productLibrary) {
  // Ensure docx is loaded (already done by generateWordProposal but double-check)
  if (!window.docx || !window.docx.Document) {
    const ok = await ensureDocx();
    if (!ok) throw new Error('مكتبة docx غير محملة');
  }
  const {
    Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
    ImageRun, Header, Footer, AlignmentType, BorderStyle,
    WidthType, ShadingType, VerticalAlign, PageBreak, LevelFormat,
  } = window.docx;

  const DARK_BLUE = '1B3A5C', MID_BLUE = '2E75B6',
        LIGHT_BLUE = 'D5E8F5', WHITE = 'FFFFFF',
        LIGHT_GRAY = 'F5F7FA', TEXT_DARK = '1A1F2E', TEXT_GRAY = '4A5568';

  const bdr = { style: BorderStyle.SINGLE, size: 4, color: 'D0D8E8' };
  const borders = { top: bdr, bottom: bdr, left: bdr, right: bdr };
  const noBdr = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const noBorders = { top: noBdr, bottom: noBdr, left: noBdr, right: noBdr };

  const COMPANY = {
    nameAr: 'شركة الفكر الرقمي للاتصالات وتقنية المعلومات',
    nameEn: 'Digital Thought for Communications & IT',
    phone: '00966580540353',
    email: 'omar.shalaan@dt-ksa.com',
    website: 'https://dt-ksa.com/ar/',
    cr: '7015518439',
    mnshat: '7036872195',
  };

  function mkCell(text, opts = {}) {
    const { bold=false, color=TEXT_DARK, bg=WHITE, width=2340,
            align=AlignmentType.RIGHT, size=20, colspan=1 } = opts;
    return new TableCell({
      borders, columnSpan: colspan,
      width: { size: width, type: WidthType.DXA },
      shading: { fill: bg, type: ShadingType.CLEAR },
      margins: { top: 100, bottom: 100, left: 140, right: 140 },
      verticalAlign: VerticalAlign.CENTER,
      children: [new Paragraph({ alignment: align, children: [
        new TextRun({ text: String(text||'—'), bold, color, size, font: 'Arial' })
      ]})]
    });
  }

  function hCell(text, width=2340) {
    return mkCell(text, { bold:true, color:WHITE, bg:DARK_BLUE, width });
  }

  function secTitle(text) {
    return new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { before: 240, after: 120 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: MID_BLUE, space: 4 } },
      children: [new TextRun({ text, bold:true, color:DARK_BLUE, size:28, font:'Arial' })]
    });
  }

  function p(text, opts={}) {
    const { bold=false, size=22, color=TEXT_DARK, align=AlignmentType.RIGHT,
            before=80, after=80 } = opts;
    return new Paragraph({ alignment: align, spacing: { before, after },
      children: [new TextRun({ text: String(text||''), bold, color, size, font:'Arial' })]
    });
  }

  function blank(sp=120) { return new Paragraph({ spacing:{before:sp,after:0}, children:[] }); }
  function pb() { return new Paragraph({ children:[new PageBreak()] }); }

  // Load logo
  let logoData = null;
  try {
    const resp = await fetch('logo.jpg');
    if (resp.ok) {
      const buf = await resp.arrayBuffer();
      logoData = new Uint8Array(buf);
    }
  } catch(e) { console.warn('Logo not loaded'); }

  const children = [];
  const today = new Date().toLocaleDateString('ar-SA', {year:'numeric',month:'long',day:'numeric'});

  // --- COVER ---
  children.push(blank(300));
  if (logoData) {
    children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing:{before:0,after:200},
      children: [new ImageRun({ data:logoData, type:'jpg', transformation:{width:240,height:74} })]
    }));
  }
  children.push(blank(160));
  children.push(new Paragraph({ alignment:AlignmentType.CENTER,
    shading:{fill:DARK_BLUE,type:ShadingType.CLEAR},
    spacing:{before:0,after:80},
    children:[new TextRun({text:'العرض الفني والمالي',bold:true,color:WHITE,size:44,font:'Arial'})]
  }));
  children.push(p(`لمشروع: ${data.projectName||''}`,{bold:true,size:30,color:DARK_BLUE,align:AlignmentType.CENTER,after:200}));

  // Cover info table
  children.push(new Table({ width:{size:9026,type:WidthType.DXA}, columnWidths:[4513,4513], rows:[
    new TableRow({children:[hCell('البيان',4513),hCell('المعلومات',4513)]}),
    new TableRow({children:[mkCell('رقم الكراسة',{bg:LIGHT_GRAY,bold:true,width:4513}),mkCell(data.tenderNumber,{width:4513})]}),
    new TableRow({children:[mkCell('الجهة المالكة',{bg:LIGHT_GRAY,bold:true,width:4513}),mkCell(data.clientName,{width:4513})]}),
    new TableRow({children:[mkCell('موقع المشروع',{bg:LIGHT_GRAY,bold:true,width:4513}),mkCell(data.projectLocation,{width:4513})]}),
    new TableRow({children:[mkCell('مدة العقد',{bg:LIGHT_GRAY,bold:true,width:4513}),mkCell(data.contractDuration,{width:4513})]}),
  ]}));

  children.push(blank(280));
  children.push(p(COMPANY.nameAr,{bold:true,size:24,color:DARK_BLUE,align:AlignmentType.CENTER}));
  children.push(p(COMPANY.nameEn,{size:20,color:MID_BLUE,align:AlignmentType.CENTER}));
  children.push(p(`${COMPANY.phone} | ${COMPANY.email}`,{size:18,color:TEXT_GRAY,align:AlignmentType.CENTER}));

  // --- SECTION 1: INTRO ---
  children.push(pb());
  children.push(secTitle('1- المقدمة'));
  children.push(p(
    `نتقدم نحن ${COMPANY.nameAr}، بالشكر والتقدير لـ${data.clientName||'الجهة المُصدِرة'} ` +
    `لإتاحة الفرصة للمشاركة في المنافسة الخاصة في مشروع ${data.projectName||''}. ` +
    `ونتمنى أن يكون هذا العطاء عند حسن ظنكم ويلبي تطلعاتكم وأن يساهم بفعالية في تحقيق أهدافكم المرجوة.`,
    {size:22,after:120}
  ));

  // --- SECTION 2: PROJECT INFO ---
  children.push(secTitle('2- معلومات المشروع'));
  children.push(new Table({width:{size:9026,type:WidthType.DXA},columnWidths:[3000,6026],rows:[
    new TableRow({children:[hCell('البيان',3000),hCell('التفاصيل',6026)]}),
    new TableRow({children:[mkCell('اسم المشروع',{bg:LIGHT_GRAY,bold:true,width:3000}),mkCell(data.projectName,{width:6026})]}),
    new TableRow({children:[mkCell('الجهة المالكة',{bg:LIGHT_GRAY,bold:true,width:3000}),mkCell(data.clientName,{width:6026})]}),
    new TableRow({children:[mkCell('رقم الكراسة',{bg:LIGHT_GRAY,bold:true,width:3000}),mkCell(data.tenderNumber,{width:6026})]}),
    new TableRow({children:[mkCell('موقع المشروع',{bg:LIGHT_GRAY,bold:true,width:3000}),mkCell(data.projectLocation,{width:6026})]}),
    new TableRow({children:[mkCell('مدة العقد',{bg:LIGHT_GRAY,bold:true,width:3000}),mkCell(data.contractDuration,{width:6026})]}),
  ]}));

  // --- SECTION 3: SCOPE ---
  children.push(blank()); children.push(secTitle('3- نطاق عمل المشروع'));
  children.push(p(data.projectScope||data.projectName||'—'));

  // --- SECTION 4: COMMITMENTS ---
  children.push(blank()); children.push(secTitle('4- الالتزامات'));
  const comms = [
    'نلتزم بلائحة تنظيم سلوكيات وأخلاقيات تطبيق نظام المنافسات والمشتريات الحكومية.',
    'نلتزم بعدم إفشاء أي بيانات أو معلومات تتعلق بالمشروع.',
    'نلتزم بتوفير أجهزة جديدة غير معادة التصنيع وبقطع غيار أصلية.',
    'نلتزم بأن تكون مدة الضمان سنة ميلادية من تاريخ الاستلام النهائي.',
    'نتعهد بعمل الصيانة خلال 48 ساعة من تاريخ التبليغ.',
    'نلتزم بالشروط الخاصة والكميات المطلوبة في كراسة الشروط والمواصفات.',
  ];
  for (const c of comms) {
    children.push(new Paragraph({
      alignment: AlignmentType.RIGHT, spacing:{before:60,after:60},
      children:[
        new TextRun({text:'• ',bold:true,color:MID_BLUE,size:22,font:'Arial'}),
        new TextRun({text:c,size:20,font:'Arial',color:TEXT_DARK})
      ]
    }));
  }

  // --- SECTION 5: TEAM ---
  children.push(blank()); children.push(secTitle('5- فريق العمل المقترح'));
  children.push(new Table({width:{size:9026,type:WidthType.DXA},columnWidths:[800,2500,5726],rows:[
    new TableRow({children:[hCell('م',800),hCell('المسمى الوظيفي',2500),hCell('المهام',5726)]}),
    new TableRow({children:[mkCell('1',{width:800,align:AlignmentType.CENTER}),mkCell('مدير المشروع',{width:2500,bold:true}),mkCell('إدارة المشروع ومتابعة الجدول الزمني وإعداد التقارير',{width:5726})]}),
    new TableRow({children:[mkCell('2',{width:800,align:AlignmentType.CENTER}),mkCell('مهندس شبكات',{width:2500,bold:true}),mkCell('إعداد وتركيب الأجهزة والتحقق من المواصفات الفنية',{width:5726})]}),
    new TableRow({children:[mkCell('3',{width:800,align:AlignmentType.CENTER}),mkCell('فني',{width:2500,bold:true}),mkCell('تركيب الأجهزة واختبارها ميدانياً',{width:5726})]}),
  ]}));

  // --- SECTION 6: BOQ ITEMS WITH PRODUCT IMAGES ---
  children.push(pb());
  children.push(secTitle('6- المواصفات الفنية للبنود'));

  for (const item of (data.boqItems||[])) {
    const prod = productLibrary.find(p2 =>
      (p2.partNumber && item.partNumber && p2.partNumber.toLowerCase()===item.partNumber.toLowerCase()) ||
      (p2.model && item.model && p2.model.toLowerCase()===item.model.toLowerCase())
    );

    children.push(blank(100));
    // Item header row
    children.push(new Table({width:{size:9026,type:WidthType.DXA},columnWidths:[9026],rows:[
      new TableRow({children:[new TableCell({borders,width:{size:9026,type:WidthType.DXA},
        shading:{fill:DARK_BLUE,type:ShadingType.CLEAR},
        margins:{top:100,bottom:100,left:160,right:160},
        children:[new Paragraph({alignment:AlignmentType.RIGHT,children:[
          new TextRun({text:`البند ${item.num}: `,bold:true,color:LIGHT_BLUE,size:22,font:'Arial'}),
          new TextRun({text:item.description||'',bold:true,color:WHITE,size:22,font:'Arial'}),
        ]})]
      })]})
    ]}));

    // Product image + info
    if (prod?.imageBase64) {
      const imgBuf = Uint8Array.from(atob(prod.imageBase64), c => c.charCodeAt(0));
      children.push(new Table({width:{size:9026,type:WidthType.DXA},columnWidths:[2800,6226],rows:[
        new TableRow({children:[
          new TableCell({borders,width:{size:2800,type:WidthType.DXA},
            shading:{fill:LIGHT_GRAY,type:ShadingType.CLEAR},
            margins:{top:100,bottom:100,left:100,right:100},
            verticalAlign:VerticalAlign.CENTER,
            children:[new Paragraph({alignment:AlignmentType.CENTER,children:[
              new ImageRun({data:imgBuf,type:prod.imageExt||'jpg',transformation:{width:160,height:120}})
            ]})]
          }),
          new TableCell({borders,width:{size:6226,type:WidthType.DXA},
            margins:{top:100,bottom:100,left:160,right:160},
            children:[
              new Paragraph({alignment:AlignmentType.RIGHT,children:[
                new TextRun({text:'العلامة التجارية: ',bold:true,size:20,font:'Arial',color:DARK_BLUE}),
                new TextRun({text:prod.brand||item.brand||'—',size:20,font:'Arial'}),
              ]}),
              new Paragraph({alignment:AlignmentType.RIGHT,children:[
                new TextRun({text:'الموديل: ',bold:true,size:20,font:'Arial',color:DARK_BLUE}),
                new TextRun({text:prod.model||item.model||'—',size:20,font:'Arial'}),
              ]}),
              new Paragraph({alignment:AlignmentType.RIGHT,children:[
                new TextRun({text:'Part Number: ',bold:true,size:20,font:'Arial',color:DARK_BLUE}),
                new TextRun({text:item.partNumber||prod.partNumber||'—',size:20,font:'Arial'}),
              ]}),
              new Paragraph({alignment:AlignmentType.RIGHT,children:[
                new TextRun({text:'الكمية: ',bold:true,size:20,font:'Arial',color:DARK_BLUE}),
                new TextRun({text:`${item.qty||'—'} ${item.unit||''}`,size:20,font:'Arial'}),
              ]}),
              ...(prod.specs?[new Paragraph({alignment:AlignmentType.RIGHT,spacing:{before:60},children:[
                new TextRun({text:'المواصفات: ',bold:true,size:18,font:'Arial',color:DARK_BLUE}),
                new TextRun({text:prod.specs,size:18,font:'Arial',color:TEXT_GRAY}),
              ]})]:[]),
            ]
          }),
        ]})
      ]}));
    } else {
      // No image — simple table
      children.push(new Table({width:{size:9026,type:WidthType.DXA},columnWidths:[2500,2500,2013,2013],rows:[
        new TableRow({children:[
          mkCell('العلامة التجارية',{bold:true,color:WHITE,bg:MID_BLUE,width:2500}),
          mkCell('Part Number',{bold:true,color:WHITE,bg:MID_BLUE,width:2500}),
          mkCell('الكمية',{bold:true,color:WHITE,bg:MID_BLUE,width:2013}),
          mkCell('الوحدة',{bold:true,color:WHITE,bg:MID_BLUE,width:2013}),
        ]}),
        new TableRow({children:[
          mkCell(item.brand||'—',{width:2500}),
          mkCell(item.partNumber||'—',{width:2500}),
          mkCell(item.qty||'—',{width:2013,align:AlignmentType.CENTER}),
          mkCell(item.unit||'—',{width:2013,align:AlignmentType.CENTER}),
        ]}),
      ]}));
    }

    const dsUrl = prod?.datasheetUrl||item.datasheetUrl;
    if (dsUrl) {
      children.push(new Paragraph({alignment:AlignmentType.RIGHT,spacing:{before:60,after:60},children:[
        new TextRun({text:'رابط الداتاشيت: ',bold:true,size:18,font:'Arial',color:DARK_BLUE}),
        new TextRun({text:dsUrl,size:18,font:'Arial',color:MID_BLUE}),
      ]}));
    }
    children.push(blank(80));
  }

  // --- SECTION 7: DATASHEET TABLE ---
  children.push(pb());
  children.push(secTitle('7- جدول الداتاشيت'));
  children.push(new Table({width:{size:9026,type:WidthType.DXA},columnWidths:[500,2000,2500,1000,3026],rows:[
    new TableRow({children:[hCell('#',500),hCell('البراند',2000),hCell('الموديل/PN',2500),hCell('الكمية',1000),hCell('رابط الداتاشيت',3026)]}),
    ...(data.boqItems||[]).map((item,i)=>{
      const pr=productLibrary.find(p=>p.partNumber?.toLowerCase()===item.partNumber?.toLowerCase());
      const ds=pr?.datasheetUrl||item.datasheetUrl||'—';
      return new TableRow({children:[
        mkCell(item.num||i+1,{width:500,align:AlignmentType.CENTER}),
        mkCell(item.brand||pr?.brand||'—',{width:2000}),
        mkCell(`${item.model||pr?.model||''} ${item.partNumber||''}`.trim(),{width:2500}),
        mkCell(`${item.qty||'—'} ${item.unit||''}`,{width:1000,align:AlignmentType.CENTER}),
        mkCell(ds.length>55?ds.substring(0,55)+'...':ds,{width:3026,size:16,color:MID_BLUE}),
      ]});
    })
  ]}));

  // --- SECTION 8: FINANCIAL ---
  children.push(pb());
  children.push(secTitle('8- العرض المالي'));
  children.push(new Table({width:{size:9026,type:WidthType.DXA},columnWidths:[500,4426,900,900,1000,1300],rows:[
    new TableRow({children:[hCell('#',500),hCell('البند',4426),hCell('الكمية',900),hCell('الوحدة',900),hCell('سعر الوحدة',1000),hCell('الإجمالي',1300)]}),
    ...(data.boqItems||[]).map((item,i)=>new TableRow({children:[
      mkCell(item.num||i+1,{width:500,align:AlignmentType.CENTER}),
      mkCell(item.description||'—',{width:4426}),
      mkCell(item.qty||'—',{width:900,align:AlignmentType.CENTER}),
      mkCell(item.unit||'—',{width:900,align:AlignmentType.CENTER}),
      mkCell(item.unitPrice?Number(item.unitPrice).toLocaleString('en'):'—',{width:1000,align:AlignmentType.LEFT}),
      mkCell(item.total?Number(item.total).toLocaleString('en'):'—',{width:1300,align:AlignmentType.LEFT}),
    ]})),
    new TableRow({children:[
      new TableCell({borders,columnSpan:5,width:{size:7726,type:WidthType.DXA},shading:{fill:LIGHT_GRAY,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:140,right:140},
        children:[new Paragraph({alignment:AlignmentType.RIGHT,children:[new TextRun({text:'الإجمالي قبل الضريبة',bold:true,size:22,font:'Arial',color:DARK_BLUE})]})]}),
      mkCell(data.totalBeforeVat?Number(data.totalBeforeVat).toLocaleString('en')+' ر.س':'—',{width:1300,bold:true,align:AlignmentType.LEFT}),
    ]}),
    new TableRow({children:[
      new TableCell({borders,columnSpan:5,width:{size:7726,type:WidthType.DXA},shading:{fill:LIGHT_GRAY,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:140,right:140},
        children:[new Paragraph({alignment:AlignmentType.RIGHT,children:[new TextRun({text:'ضريبة القيمة المضافة 15%',bold:true,size:22,font:'Arial',color:TEXT_GRAY})]})]}),
      mkCell(data.vat?Number(data.vat).toLocaleString('en')+' ر.س':'—',{width:1300,align:AlignmentType.LEFT}),
    ]}),
    new TableRow({children:[
      new TableCell({borders,columnSpan:5,width:{size:7726,type:WidthType.DXA},shading:{fill:DARK_BLUE,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:140,right:140},
        children:[new Paragraph({alignment:AlignmentType.RIGHT,children:[new TextRun({text:'الإجمالي النهائي شامل الضريبة',bold:true,size:24,font:'Arial',color:WHITE})]})]}),
      mkCell(data.grandTotal?Number(data.grandTotal).toLocaleString('en')+' ر.س':'—',{width:1300,bold:true,color:WHITE,bg:MID_BLUE,align:AlignmentType.LEFT}),
    ]}),
  ]}));

  // --- SECTION 9: COVER LETTER ---
  children.push(pb());
  children.push(secTitle('9- خطاب العطاء'));
  children.push(p(`التاريخ: ${today}`,{size:20,color:TEXT_GRAY}));
  children.push(blank());
  children.push(p(`السادة / ${data.clientName||'—'}`,{bold:true,size:24,color:DARK_BLUE}));
  children.push(p('السلام عليكم ورحمة الله وبركاته،',{size:22}));
  children.push(blank());
  children.push(p(`إشارةً إلى منافسة ${data.projectName||''} ورقمها في منصة اعتماد (${data.tenderNumber||'—'})، يسرنا أن نرفق لكم عرضنا المقدم للمنافسة.`,{size:22}));
  children.push(blank(100));
  children.push(new Table({width:{size:9026,type:WidthType.DXA},columnWidths:[3500,5526],rows:[
    new TableRow({children:[hCell('البيان',3500),hCell('المعلومات',5526)]}),
    new TableRow({children:[mkCell('اسم مقدم العرض',{bg:LIGHT_GRAY,bold:true,width:3500}),mkCell(COMPANY.nameAr,{width:5526})]}),
    new TableRow({children:[mkCell('رقم السجل التجاري',{bg:LIGHT_GRAY,bold:true,width:3500}),mkCell(COMPANY.cr,{width:5526})]}),
    new TableRow({children:[mkCell('رقم منشآت',{bg:LIGHT_GRAY,bold:true,width:3500}),mkCell(COMPANY.mnshat,{width:5526})]}),
    new TableRow({children:[mkCell('تاريخ تقديم العرض',{bg:LIGHT_GRAY,bold:true,width:3500}),mkCell(today,{width:5526})]}),
    new TableRow({children:[
      new TableCell({borders,columnSpan:1,width:{size:3500,type:WidthType.DXA},shading:{fill:DARK_BLUE,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:140,right:140},
        children:[new Paragraph({alignment:AlignmentType.RIGHT,children:[new TextRun({text:'إجمالي قيمة العرض شامل الضريبة',bold:true,size:22,font:'Arial',color:WHITE})]})]
      }),
      mkCell(data.grandTotal?Number(data.grandTotal).toLocaleString('en')+' ريال سعودي':'—',{width:5526,bold:true,color:WHITE,bg:MID_BLUE}),
    ]}),
  ]}));
  children.push(blank(200));
  children.push(p('شاكرين لكم حسن تعاونكم، ونسأل الله لكم دوام التوفيق والسداد.',{size:22}));
  children.push(blank(160));
  children.push(p(COMPANY.nameAr,{bold:true,size:24,color:DARK_BLUE}));
  children.push(p(`${COMPANY.phone} | ${COMPANY.email}`,{size:20,color:TEXT_GRAY}));

  // --- BUILD ---
  const doc = new Document({
    styles:{ default:{ document:{ run:{ font:'Arial', size:22, color:TEXT_DARK } } } },
    sections:[{
      properties:{ page:{ size:{width:11906,height:16838}, margin:{top:1080,right:1080,bottom:1080,left:1080} } },
      headers:{ default: new Header({ children:[
        new Paragraph({ alignment:AlignmentType.RIGHT, spacing:{before:0,after:60},
          border:{ bottom:{style:BorderStyle.SINGLE,size:4,color:MID_BLUE,space:4} },
          children:[
            ...(logoData?[new ImageRun({data:logoData,type:'jpg',transformation:{width:80,height:25}})]:[]),
            new TextRun({text:'  '+COMPANY.nameAr,bold:true,color:DARK_BLUE,size:16,font:'Arial'}),
          ]
        })
      ]})},
      footers:{ default: new Footer({ children:[
        new Paragraph({ alignment:AlignmentType.CENTER,
          border:{top:{style:BorderStyle.SINGLE,size:4,color:MID_BLUE,space:4}},
          children:[new TextRun({text:`${COMPANY.nameAr} | ${COMPANY.phone} | ${COMPANY.email}`,size:14,font:'Arial',color:TEXT_GRAY})]
        })
      ]})},
      children,
    }]
  });

  const blob = await Packer.toBlob(doc);
  return blob;
}

function loadScript(src) {
  return new Promise((resolve, reject) => {
    if (document.querySelector(`script[src="${src}"]`)) {
      // Already loaded, wait a tick
      setTimeout(resolve, 100);
      return;
    }
    const s = document.createElement('script');
    s.src = src;
    s.onload = () => setTimeout(resolve, 200);
    s.onerror = reject;
    document.head.appendChild(s);
  });
}

async function ensureDocx() {
  // Try multiple CDN sources that expose docx as UMD/window
  const cdns = [
    'https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js',
    'https://unpkg.com/docx@8.5.0/build/index.umd.js',
  ];

  for (const cdn of cdns) {
    try {
      await loadScript(cdn);
      if (window.docx && window.docx.Document) return true;
    } catch(e) { /* try next */ }
  }

  // Final fallback: load from jsDelivr v7 which is known to work
  try {
    await loadScript('https://cdn.jsdelivr.net/npm/docx@7.8.2/build/index.umd.js');
    if (window.docx && window.docx.Document) return true;
  } catch(e) {}

  return false;
}


async function init() {
  // Load theme
  if (localStorage.getItem('theme') === 'light') {
    document.body.classList.add('light-mode');
    document.getElementById('darkToggle').textContent = '🌞';
  }

  // Init DB (unified — projects + products stores)
  try {
    await initDB();
    await loadArchive();
  } catch (err) {
    console.warn('IndexedDB init failed:', err);
  }

  // Restore saved settings (non-key)
  const savedUrl = localStorage.getItem('ds_baseUrl');
  if (savedUrl) document.getElementById('baseUrl').value = savedUrl;
  const savedModel = localStorage.getItem('ds_model');
  if (savedModel) document.getElementById('modelId').value = savedModel;
  const savedSerper = localStorage.getItem('serper_key');
  if (savedSerper) document.getElementById('serperKey').value = savedSerper;

  // Auto-save non-key settings on change
  document.getElementById('baseUrl').addEventListener('change', e => localStorage.setItem('ds_baseUrl', e.target.value));
  document.getElementById('modelId').addEventListener('change', e => localStorage.setItem('ds_model', e.target.value));
  document.getElementById('serperKey').addEventListener('change', e => localStorage.setItem('serper_key', e.target.value));

  // Keyboard shortcuts
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') {
      if (document.getElementById('settingsModal').classList.contains('open')) toggleSettings();
      if (document.getElementById('confirmModal').style.display === 'flex') closeConfirm();
      ['productLibModal', 'wordModal'].forEach(id => {
        if (document.getElementById(id)?.classList.contains('open')) toggleModal(id);
      });
    }
  });

  console.log('TenderAI Agent — Digital Thought ✅');
}

window.addEventListener('DOMContentLoaded', init);
