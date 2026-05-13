'use client';

import { useState, useCallback, useRef } from 'react';
import * as XLSX from 'xlsx';
import styles from './page.module.css';

interface RowData { [key: string]: string; }
interface FileState { name: string; size: string; rows: RowData[]; headers: string[]; }
interface CompSheet { id: string; file: FileState | null; col: string; }
interface Results {
  countRef: number;
  countCombined: number;
  countDupsRemoved: number;
  missing: RowData[];
  headers: string[];
  keyRef: string;
  country: string;
}

// ── i18n ────────────────────────────────────────────────────────────────────
type Lang = 'en' | 'ar';

const T = {
  en: {
    title: 'Order Lookup',
    subtitle: "Combine multiple sheets into one, deduplicate, then find what's missing from your reference.",
    step1: 'Upload Reference', step2: 'Add comparison sheets', step3: 'Pick columns', step4: 'Download results',
    countryHeader: 'Phone country — strips country code & leading zero before matching',
    noNorm: 'No normalization',
    stripping: 'Stripping',
    andLeading: 'and leading',
    comparingLast: 'comparing last',
    digits: 'digits',
    refLabel: 'Reference Sheet — the source of truth',
    compLabel: 'Comparison Sheets — combined & deduplicated',
    refSheet: 'REF',
    phoneCol: 'key column',
    colHeader: 'Key column — pick the column to match on in each sheet',
    uploadFirst: (s: string) => `Upload ${s} first`,
    comparing: 'Comparing',
    with: 'with',
    normalizedFor: 'normalized for',
    clickOrDrag: 'Click or drag file here',
    formats: '.xlsx · .xls · .csv',
    runBtn: 'Run comparison',
    comparing2: 'Comparing…',
    refRows: 'Reference rows',
    combinedRows: 'Combined rows',
    dupsRemoved: 'Duplicates removed',
    missingUnique: 'Missing & unique',
    phonesNormalized: 'Phones normalized for',
    stripped: '— stripped',
    andLeading2: '& leading',
    noMissing: 'No missing orders',
    missingOrders: 'Missing orders',
    allIn: 'All orders in the combined sheet are already in the Reference.',
    compared: 'Compared',
    showing: 'Showing',
    of: 'of',
    downloadHint: 'rows — download for the full list',
    downloadExcel: 'Download Excel',
    addSheet: '+ Add comparison sheet',
    removeSheet: 'Remove',
    sheet: 'Sheet',
    sheetNum: (n: number) => `Sheet ${n}`,
  },
  ar: {
    title: 'مطابقة الطلبات',
    subtitle: 'ادمج عدة ملفات في واحد، احذف التكرار، ثم اعثر على ما هو مفقود من المرجع.',
    step1: 'رفع المرجع', step2: 'أضف ملفات المقارنة', step3: 'اختر الأعمدة', step4: 'تحميل النتائج',
    countryHeader: 'دولة الأرقام — سيتم حذف مفتاح الدولة والصفر الأول قبل المطابقة',
    noNorm: 'بدون تطبيع',
    stripping: 'حذف',
    andLeading: 'والصفر الأول',
    comparingLast: 'مقارنة آخر',
    digits: 'أرقام',
    refLabel: 'الملف المرجعي — المصدر الأساسي',
    compLabel: 'ملفات المقارنة — مدمجة وغير مكررة',
    refSheet: 'مرجع',
    phoneCol: 'عمود المفتاح',
    colHeader: 'عمود المفتاح — اختر العمود الذي يُستخدم للمطابقة',
    uploadFirst: (s: string) => `ارفع ${s} أولاً`,
    comparing: 'مقارنة',
    with: 'مع',
    normalizedFor: 'مُطبَّع لـ',
    clickOrDrag: 'انقر أو اسحب الملف هنا',
    formats: '.xlsx · .xls · .csv',
    runBtn: 'تشغيل المقارنة',
    comparing2: 'جارٍ المقارنة…',
    refRows: 'صفوف المرجع',
    combinedRows: 'صفوف مدمجة',
    dupsRemoved: 'تكرارات محذوفة',
    missingUnique: 'مفقودة وفريدة',
    phonesNormalized: 'الأرقام مُطبَّعة لـ',
    stripped: '— تم حذف',
    andLeading2: 'والصفر الأول',
    noMissing: 'لا توجد طلبات مفقودة',
    missingOrders: 'الطلبات المفقودة',
    allIn: 'جميع طلبات الملفات المدمجة موجودة في المرجع.',
    compared: 'تمت مقارنة',
    showing: 'عرض',
    of: 'من أصل',
    downloadHint: 'سطر — حمّل الملف للحصول على القائمة الكاملة',
    downloadExcel: 'تحميل Excel',
    addSheet: '+ إضافة ملف مقارنة',
    removeSheet: 'حذف',
    sheet: 'ملف',
    sheetNum: (n: number) => `ملف ${n}`,
  }
};

// ── Country definitions ──────────────────────────────────────────────────────
interface Country { code: string; nameEn: string; nameAr: string; flag: string; dialCode: string; localLen: number; }

const COUNTRIES: Country[] = [
  { code: 'SA', nameEn: 'Saudi Arabia', nameAr: 'السعودية',   flag: '🇸🇦', dialCode: '966', localLen: 9 },
  { code: 'EG', nameEn: 'Egypt',        nameAr: 'مصر',        flag: '🇪🇬', dialCode: '20',  localLen: 10 },
  { code: 'AE', nameEn: 'UAE',          nameAr: 'الإمارات',   flag: '🇦🇪', dialCode: '971', localLen: 9 },
  { code: 'IQ', nameEn: 'Iraq',         nameAr: 'العراق',     flag: '🇮🇶', dialCode: '964', localLen: 10 },
  { code: 'OM', nameEn: 'Oman',         nameAr: 'عُمان',      flag: '🇴🇲', dialCode: '968', localLen: 8 },
  { code: 'KW', nameEn: 'Kuwait',       nameAr: 'الكويت',     flag: '🇰🇼', dialCode: '965', localLen: 8 },
  { code: 'BH', nameEn: 'Bahrain',      nameAr: 'البحرين',    flag: '🇧🇭', dialCode: '973', localLen: 8 },
  { code: 'QA', nameEn: 'Qatar',        nameAr: 'قطر',        flag: '🇶🇦', dialCode: '974', localLen: 8 },
  { code: 'JO', nameEn: 'Jordan',       nameAr: 'الأردن',     flag: '🇯🇴', dialCode: '962', localLen: 9 },
  { code: 'LB', nameEn: 'Lebanon',      nameAr: 'لبنان',      flag: '🇱🇧', dialCode: '961', localLen: 8 },
];

function normalizePhone(raw: string, country: Country | null): string {
  let digits = raw.replace(/\D/g, '');
  if (!country) return digits;
  if (digits.startsWith(country.dialCode)) digits = digits.slice(country.dialCode.length);
  if (digits.startsWith('0')) digits = digits.slice(1);
  return digits;
}

function formatSize(b: number) {
  return b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.round(b / 1024) + ' KB';
}

function parseFile(file: File): Promise<{ rows: RowData[]; headers: string[] }> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target?.result, { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const raw = XLSX.utils.sheet_to_json<(string | number)[]>(ws, { header: 1, defval: '' });
        if (raw.length < 2) throw new Error('File appears empty.');
        const headers = (raw[0] as (string | number)[]).map((h) => String(h).trim());
        const rows = (raw.slice(1) as (string | number)[][])
          .map((row) => {
            const obj: RowData = {};
            headers.forEach((h, i) => { obj[h] = row[i] !== undefined ? String(row[i]).trim() : ''; });
            return obj;
          })
          .filter((row) => Object.values(row).some((v) => v !== ''));
        resolve({ rows, headers });
      } catch (err) { reject(err); }
    };
    reader.onerror = () => reject(new Error('Could not read file.'));
    reader.readAsArrayBuffer(file);
  });
}

let _idCounter = 0;
function newId() { return `cs_${++_idCounter}`; }

// ── Language Toggle ──────────────────────────────────────────────────────────
function LangToggle({ lang, setLang }: { lang: Lang; setLang: (l: Lang) => void }) {
  return (
    <div className={styles.langToggle}>
      <button className={`${styles.langBtn} ${lang === 'en' ? styles.langBtnActive : ''}`} onClick={() => setLang('en')}>EN</button>
      <button className={`${styles.langBtn} ${lang === 'ar' ? styles.langBtnActive : ''}`} onClick={() => setLang('ar')}>عربي</button>
    </div>
  );
}

// ── Country Picker ───────────────────────────────────────────────────────────
function CountryPicker({ value, onChange, lang, t }: { value: string; onChange: (code: string) => void; lang: Lang; t: typeof T['en'] }) {
  const selected = COUNTRIES.find(c => c.code === value);
  return (
    <div className={styles.countrySection}>
      <div className={styles.countrySectionHeader}>
        <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" style={{ opacity: 0.5 }}>
          <path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07A19.5 19.5 0 0 1 4.69 12a19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 3.6 1.29h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L7.91 8a16 16 0 0 0 6 6l.92-.92a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 21.73 16z"/>
        </svg>
        {t.countryHeader}
      </div>
      <div className={styles.countryGrid}>
        {COUNTRIES.map((c) => (
          <button key={c.code} className={`${styles.countryBtn} ${value === c.code ? styles.countryBtnActive : ''}`} onClick={() => onChange(c.code)}>
            <span className={styles.countryFlag}>{c.flag}</span>
            <span className={styles.countryName}>{lang === 'ar' ? c.nameAr : c.nameEn}</span>
            <span className={styles.countryDial}>+{c.dialCode}</span>
          </button>
        ))}
        <button className={`${styles.countryBtn} ${value === '' ? styles.countryBtnActive : ''}`} onClick={() => onChange('')}>
          <span className={styles.countryFlag}>🌐</span>
          <span className={styles.countryName}>{t.noNorm}</span>
          <span className={styles.countryDial}>—</span>
        </button>
      </div>
      {selected && (
        <div className={styles.countryNote}>
          {t.stripping} <code>+{selected.dialCode}</code> / <code>{selected.dialCode}</code> {t.andLeading} <code>0</code> — {t.comparingLast} <strong>{selected.localLen}</strong> {t.digits}
        </div>
      )}
    </div>
  );
}

// ── Upload Zone ──────────────────────────────────────────────────────────────
function UploadZone({ variant, file, onFile, onRemove, t }: {
  variant: 'ref' | 'comp';
  file: FileState | null; onFile: (f: File) => void; onRemove: () => void;
  t: typeof T['en'];
}) {
  const [dragging, setDragging] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const handleDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault(); setDragging(false);
    const f = e.dataTransfer.files[0]; if (f) onFile(f);
  }, [onFile]);

  return (
    <div className={`${styles.uploadCard} ${file ? styles.hasFile : ''} ${dragging ? styles.dragging : ''} ${variant === 'ref' ? styles.uploadCardA : styles.uploadCardB}`}>
      <input ref={inputRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: 'none' }}
        onChange={(e) => { const f = e.target.files?.[0]; if (f) onFile(f); }} />
      {file ? (
        <div className={styles.filePreview}>
          <div className={`${styles.fileIcon} ${variant === 'ref' ? styles.fileIconA : styles.fileIconB}`}>
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5">
              <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
              <polyline points="14 2 14 8 20 8"/>
            </svg>
          </div>
          <div className={styles.fileInfo}>
            <div className={styles.fileName}>{file.name}</div>
            <div className={styles.fileMeta}>{file.rows.length.toLocaleString()} rows · {file.size}</div>
          </div>
          <button className={styles.removeBtn} onClick={onRemove} aria-label="Remove">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
              <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
            </svg>
          </button>
        </div>
      ) : (
        <div className={styles.dropZone} onClick={() => inputRef.current?.click()}
          onDrop={handleDrop} onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
          onDragLeave={() => setDragging(false)}>
          <svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2"
            style={{ marginBottom: 10, opacity: 0.3 }}>
            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
            <polyline points="14 2 14 8 20 8"/>
          </svg>
          <p>{t.clickOrDrag}</p>
          <small>{t.formats}</small>
        </div>
      )}
    </div>
  );
}

// ── Main Page ────────────────────────────────────────────────────────────────
export default function Home() {
  const [lang, setLang] = useState<Lang>('en');
  const [fileRef, setFileRef] = useState<FileState | null>(null);
  const [colRef, setColRef] = useState('');
  const [compSheets, setCompSheets] = useState<CompSheet[]>([{ id: newId(), file: null, col: '' }]);
  const [countryCode, setCountryCode] = useState('SA');
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);
  const [results, setResults] = useState<Results | null>(null);

  const t = T[lang];
  const dir = lang === 'ar' ? 'rtl' : 'ltr';
  const selectedCountry = COUNTRIES.find(c => c.code === countryCode) ?? null;

  const phoneHints = ['phone', 'mobile', 'tel', 'جوال', 'هاتف', 'موبايل', 'رقم'];
  const autoCol = (hdrs: string[]) =>
    hdrs.find(h => phoneHints.some(p => h.toLowerCase().includes(p))) || hdrs[0] || '';

  async function handleRefFile(file: File) {
    setError(''); setResults(null);
    try {
      const { rows, headers } = await parseFile(file);
      setFileRef({ name: file.name, size: formatSize(file.size), rows, headers });
      setColRef(autoCol(headers));
    } catch (e: unknown) { setError(e instanceof Error ? e.message : 'Could not read file.'); }
  }

  async function handleCompFile(id: string, file: File) {
    setError(''); setResults(null);
    try {
      const { rows, headers } = await parseFile(file);
      const fs: FileState = { name: file.name, size: formatSize(file.size), rows, headers };
      setCompSheets(prev => prev.map(s => s.id === id ? { ...s, file: fs, col: autoCol(headers) } : s));
    } catch (e: unknown) { setError(e instanceof Error ? e.message : 'Could not read file.'); }
  }

  function removeCompFile(id: string) {
    setResults(null);
    setCompSheets(prev => prev.map(s => s.id === id ? { ...s, file: null, col: '' } : s));
  }

  function addCompSheet() {
    setCompSheets(prev => [...prev, { id: newId(), file: null, col: '' }]);
  }

  function removeCompSheet(id: string) {
    setResults(null);
    setCompSheets(prev => {
      const next = prev.filter(s => s.id !== id);
      return next.length === 0 ? [{ id: newId(), file: null, col: '' }] : next;
    });
  }

  function setCompCol(id: string, col: string) {
    setCompSheets(prev => prev.map(s => s.id === id ? { ...s, col } : s));
  }

  function runComparison() {
    if (!fileRef || !colRef) return;
    const activeSheets = compSheets.filter(s => s.file && s.col);
    if (activeSheets.length === 0) { setError('Upload at least one comparison sheet with a key column selected.'); return; }

    setLoading(true); setError(''); setResults(null);
    setTimeout(() => {
      try {
        // Build reference set
        const refSet = new Set(
          fileRef.rows.map(r => normalizePhone(String(r[colRef] || ''), selectedCountry)).filter(Boolean)
        );

        // Merge all comp sheets — deduplicate by normalized key across all sheets
        const seenKeys = new Set<string>();
        const combinedRows: RowData[] = [];
        let totalRawRows = 0;
        // Use headers from first sheet with a file for output
        const outputHeaders = activeSheets[0].file!.headers;

        for (const sheet of activeSheets) {
          totalRawRows += sheet.file!.rows.length;
          for (const row of sheet.file!.rows) {
            const norm = normalizePhone(String(row[sheet.col] || ''), selectedCountry);
            if (!norm || seenKeys.has(norm)) continue;
            seenKeys.add(norm);
            combinedRows.push(row);
          }
        }

        const dupsRemoved = totalRawRows - combinedRows.length;

        // Find what's in combined but missing from ref
        // For each combined row, use the key col from whichever sheet it came from
        // Since rows were tagged by sheet, we re-derive by looking up the key
        // We use the first sheet's col as the canonical key col for the combined set
        // (all sheets were deduped into seenKeys via their own col, so we look up the value directly)
        const firstCol = activeSheets[0].col;
        const missing: RowData[] = [];
        for (const row of combinedRows) {
          // Try the first col; if empty, try all active cols to find the key value
          let norm = normalizePhone(String(row[firstCol] || ''), selectedCountry);
          if (!norm) {
            for (const sheet of activeSheets) {
              const v = normalizePhone(String(row[sheet.col] || ''), selectedCountry);
              if (v) { norm = v; break; }
            }
          }
          if (norm && !refSet.has(norm)) missing.push(row);
        }

        setResults({
          countRef: fileRef.rows.length,
          countCombined: combinedRows.length,
          countDupsRemoved: dupsRemoved,
          missing,
          headers: outputHeaders,
          keyRef: colRef,
          country: countryCode,
        });
      } catch (e: unknown) { setError(e instanceof Error ? e.message : 'Comparison failed.'); }
      finally { setLoading(false); }
    }, 50);
  }

  function downloadResult() {
    if (!results || results.missing.length === 0) return;
    const wsData = [results.headers, ...results.missing.map(r => results.headers.map(h => r[h] ?? ''))];
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Missing Orders');
    XLSX.writeFile(wb, `missing_orders_${new Date().toISOString().slice(0, 10)}.xlsx`);
  }

  const activeCompSheets = compSheets.filter(s => s.file && s.col);
  const canRun = !!fileRef && !!colRef && activeCompSheets.length > 0 && !loading;
  const previewCols = results?.headers.slice(0, 5) ?? [];
  const previewRows = results?.missing.slice(0, 100) ?? [];
  const resultCountry = results ? COUNTRIES.find(c => c.code === results.country) : null;
  const totalCompRaw = activeCompSheets.reduce((s, sh) => s + sh.file!.rows.length, 0);

  return (
    <main className={styles.main} dir={dir}>
      <div className={styles.container}>

        {/* Header */}
        <header className={styles.header}>
          <div className={styles.logoMark}>
            <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5">
              <rect x="3" y="3" width="18" height="18" rx="2"/>
              <path d="M3 9h18M3 15h18M9 3v18"/>
            </svg>
          </div>
          <div style={{ flex: 1 }}>
            <h1 className={styles.title}>{t.title}</h1>
            <p className={styles.subtitle}>{t.subtitle}</p>
          </div>
          <LangToggle lang={lang} setLang={setLang} />
        </header>

        {/* Steps */}
        <div className={styles.howItWorks}>
          {[t.step1, t.step2, t.step3, t.step4].map((s, i) => (
            <div key={i} className={styles.step}>
              <span className={styles.stepNum}>{i + 1}</span>
              <span className={styles.stepText}>{s}</span>
            </div>
          ))}
        </div>

        {/* Country Picker */}
        <CountryPicker value={countryCode} onChange={(code) => { setCountryCode(code); setResults(null); }} lang={lang} t={t} />

        {/* ── Reference Sheet ── */}
        <div className={styles.sectionBlock}>
          <div className={styles.sectionLabel}>
            <span className={`${styles.badge} ${styles.badgeA}`}>{t.refSheet}</span>
            {t.refLabel}
          </div>
          <UploadZone
            variant="ref" file={fileRef}
            onFile={handleRefFile}
            onRemove={() => { setFileRef(null); setColRef(''); setResults(null); }}
            t={t}
          />
          {fileRef && (
            <div className={styles.inlineColPicker}>
              <span className={styles.inlineColLabel}>{t.phoneCol}</span>
              <select className={styles.colSelect} value={colRef} onChange={(e) => { setColRef(e.target.value); setResults(null); }}>
                {fileRef.headers.map(h => <option key={h} value={h}>{h}</option>)}
              </select>
            </div>
          )}
        </div>

        {/* ── Comparison Sheets ── */}
        <div className={styles.sectionBlock}>
          <div className={styles.sectionLabel}>
            <span className={`${styles.badge} ${styles.badgeB}`}>{compSheets.length}</span>
            {t.compLabel}
          </div>

          <div className={styles.compSheetList}>
            {compSheets.map((sheet, idx) => (
              <div key={sheet.id} className={styles.compSheetRow}>
                <div className={styles.compSheetHeader}>
                  <span className={styles.compSheetNum}>{t.sheetNum(idx + 1)}</span>
                  {compSheets.length > 1 && (
                    <button className={styles.removeSheetBtn} onClick={() => removeCompSheet(sheet.id)}>
                      <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
                      </svg>
                      {t.removeSheet}
                    </button>
                  )}
                </div>
                <UploadZone
                  variant="comp" file={sheet.file}
                  onFile={(f) => handleCompFile(sheet.id, f)}
                  onRemove={() => removeCompFile(sheet.id)}
                  t={t}
                />
                {sheet.file && (
                  <div className={styles.inlineColPicker}>
                    <span className={styles.inlineColLabel}>{t.phoneCol}</span>
                    <select className={styles.colSelect} value={sheet.col} onChange={(e) => { setCompCol(sheet.id, e.target.value); setResults(null); }}>
                      {sheet.file.headers.map(h => <option key={h} value={h}>{h}</option>)}
                    </select>
                  </div>
                )}
              </div>
            ))}
          </div>

          <button className={styles.addSheetBtn} onClick={addCompSheet}>
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
              <line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/>
            </svg>
            {t.addSheet}
          </button>
        </div>

        {/* Merge preview — only show when 2+ sheets are loaded */}
        {activeCompSheets.length > 1 && (
          <div className={styles.mergePreview}>
            <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
              <polyline points="20 6 9 17 4 12"/>
            </svg>
            {activeCompSheets.length} sheets · {totalCompRaw.toLocaleString()} total rows → will be merged & deduplicated before comparison
          </div>
        )}

        {error && <div className={styles.errorBox}>{error}</div>}

        <button className={styles.runBtn} disabled={!canRun} onClick={runComparison}>
          {loading
            ? <><span className={styles.spinner} />{t.comparing2}</>
            : <><svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                <polygon points="5 3 19 12 5 21 5 3"/>
              </svg>{t.runBtn}</>}
        </button>

        {results && (
          <div className={styles.results}>
            <div className={styles.statsRow}>
              <div className={styles.statCard}>
                <div className={styles.statVal}>{results.countRef.toLocaleString()}</div>
                <div className={styles.statLabel}>{t.refRows}</div>
              </div>
              <div className={styles.statCard}>
                <div className={styles.statVal}>{results.countCombined.toLocaleString()}</div>
                <div className={styles.statLabel}>{t.combinedRows}</div>
              </div>
              {results.countDupsRemoved > 0 && (
                <div className={styles.statCard}>
                  <div className={`${styles.statVal} ${styles.statValDup}`}>{results.countDupsRemoved.toLocaleString()}</div>
                  <div className={styles.statLabel}>{t.dupsRemoved}</div>
                </div>
              )}
              <div className={`${styles.statCard} ${results.missing.length === 0 ? styles.statZero : styles.statHighlight}`}>
                <div className={styles.statVal}>{results.missing.length.toLocaleString()}</div>
                <div className={styles.statLabel}>{t.missingUnique}</div>
              </div>
            </div>

            {resultCountry && (
              <div className={styles.normalizationBadge}>
                <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
                  <polyline points="20 6 9 17 4 12"/>
                </svg>
                {t.phonesNormalized} {resultCountry.flag} {lang === 'ar' ? resultCountry.nameAr : resultCountry.nameEn}
                {t.stripped} <code>+{resultCountry.dialCode}</code> {t.andLeading2} <code>0</code>
              </div>
            )}

            <div className={styles.tableCard}>
              <div className={styles.tableHeader}>
                <h2 className={styles.tableTitle}>
                  {results.missing.length === 0 ? t.noMissing : t.missingOrders}
                  <span className={`${styles.tableCount} ${results.missing.length === 0 ? styles.tableCountZero : ''}`}>
                    {results.missing.length.toLocaleString()}
                  </span>
                </h2>
                {results.missing.length > 0 && (
                  <button className={styles.dlBtn} onClick={downloadResult}>
                    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                      <polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>
                    </svg>
                    {t.downloadExcel}
                  </button>
                )}
              </div>

              {results.missing.length === 0 ? (
                <div className={styles.emptyState}>
                  <svg width="30" height="30" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" style={{ opacity: 0.25, marginBottom: 12 }}>
                    <polyline points="20 6 9 17 4 12"/>
                  </svg>
                  <p>{t.allIn}</p>
                </div>
              ) : (
                <div className={styles.tableWrap}>
                  <table className={styles.table}>
                    <thead>
                      <tr>
                        <th className={styles.th} style={{ width: 40 }}>#</th>
                        {previewCols.map(h => <th key={h} className={styles.th}>{h}</th>)}
                        {results.headers.length > 5 && <th className={styles.th}>+{results.headers.length - 5}</th>}
                      </tr>
                    </thead>
                    <tbody>
                      {previewRows.map((row, i) => (
                        <tr key={i} className={styles.tr}>
                          <td className={styles.tdNum}>{i + 1}</td>
                          {previewCols.map(h => <td key={h} className={styles.td}>{row[h] ?? ''}</td>)}
                          {results.headers.length > 5 && <td className={styles.td} style={{ opacity: 0.3 }}>…</td>}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {results.missing.length > 100 && (
                    <div className={styles.moreRows}>
                      {t.showing} 100 {t.of} {results.missing.length.toLocaleString()} — {t.downloadHint}
                    </div>
                  )}
                </div>
              )}
            </div>
          </div>
        )}
      </div>
    </main>
  );
}
