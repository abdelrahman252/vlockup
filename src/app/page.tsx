'use client';

import { useState, useCallback, useRef } from 'react';
import * as XLSX from 'xlsx';
import styles from './page.module.css';

interface RowData { [key: string]: string; }
interface FileState { name: string; size: string; rows: RowData[]; headers: string[]; }
interface Results { countA: number; countB: number; missing: RowData[]; headers: string[]; keyA: string; keyB: string; country: string; }

// ── i18n ────────────────────────────────────────────────────────────────────
type Lang = 'en' | 'ar';

const T = {
  en: {
    title: 'Order Lookup',
    subtitle: "Find what's in Sheet B but missing from Sheet A — phone-smart matching, no duplicates.",
    step1: 'Upload Sheet A', step2: 'Upload Sheet B', step3: 'Pick country & columns', step4: 'Download results',
    countryHeader: 'Phone country — strips country code & leading zero before matching',
    noNorm: 'No normalization',
    stripping: 'Stripping',
    andLeading: 'and leading',
    comparingLast: 'comparing last',
    digits: 'digits',
    sheetALabel: 'System — your reference',
    sheetBLabel: 'SAP — the larger list',
    sheetA: 'Sheet A', sheetB: 'Sheet B',
    phoneCol: 'phone column',
    colHeader: 'Phone column — pick the column in each sheet that contains the phone number',
    uploadFirst: (s: string) => `Upload ${s} first`,
    comparing: 'Comparing',
    with: 'with',
    normalizedFor: 'normalized for',
    clickOrDrag: 'Click or drag file here',
    formats: '.xlsx · .xls · .csv',
    runBtn: 'Run comparison',
    comparing2: 'Comparing…',
    sheetARows: 'Sheet A rows', sheetBRows: 'Sheet B rows', missingUnique: 'Missing & unique',
    phonesNormalized: 'Phones normalized for',
    stripped: '— stripped',
    andLeading2: '& leading',
    noMissing: 'No missing orders',
    missingOrders: 'Missing orders',
    allIn: 'All orders in Sheet B are already in Sheet A.',
    compared: 'Compared',
    sheetBVs: '(Sheet B) vs',
    sheetAClose: '(Sheet A)',
    showing: 'Showing',
    of: 'of',
    downloadHint: 'rows — download for the full list',
    downloadExcel: 'Download Excel',
  },
  ar: {
    title: 'مطابقة الطلبات',
    subtitle: 'اعثر على ما في الملف B وغير موجود في الملف A — مطابقة ذكية للأرقام، بدون تكرار.',
    step1: 'رفع الملف A', step2: 'رفع الملف B', step3: 'اختر الدولة والأعمدة', step4: 'تحميل النتائج',
    countryHeader: 'دولة الأرقام — سيتم حذف مفتاح الدولة والصفر الأول قبل المطابقة',
    noNorm: 'بدون تطبيع',
    stripping: 'حذف',
    andLeading: 'والصفر الأول',
    comparingLast: 'مقارنة آخر',
    digits: 'أرقام',
    sheetALabel: 'النظام — المرجع الأساسي',
    sheetBLabel: 'SAP — القائمة الأكبر',
    sheetA: 'الملف A', sheetB: 'الملف B',
    phoneCol: 'عمود الجوال',
    colHeader: 'عمود الجوال — اختر العمود الذي يحتوي على رقم الهاتف في كل ملف',
    uploadFirst: (s: string) => `ارفع ${s} أولاً`,
    comparing: 'مقارنة',
    with: 'مع',
    normalizedFor: 'مُطبَّع لـ',
    clickOrDrag: 'انقر أو اسحب الملف هنا',
    formats: '.xlsx · .xls · .csv',
    runBtn: 'تشغيل المقارنة',
    comparing2: 'جارٍ المقارنة…',
    sheetARows: 'صفوف الملف A', sheetBRows: 'صفوف الملف B', missingUnique: 'مفقودة وفريدة',
    phonesNormalized: 'الأرقام مُطبَّعة لـ',
    stripped: '— تم حذف',
    andLeading2: 'والصفر الأول',
    noMissing: 'لا توجد طلبات مفقودة',
    missingOrders: 'الطلبات المفقودة',
    allIn: 'جميع طلبات الملف B موجودة في الملف A.',
    compared: 'تمت مقارنة',
    sheetBVs: '(الملف B) مقابل',
    sheetAClose: '(الملف A)',
    showing: 'عرض',
    of: 'من أصل',
    downloadHint: 'سطر — حمّل الملف للحصول على القائمة الكاملة',
    downloadExcel: 'تحميل Excel',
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
function UploadZone({ label, badge, variant, file, onFile, onRemove, t }: {
  label: string; badge: string; variant: 'a' | 'b';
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
    <div className={`${styles.uploadCard} ${file ? styles.hasFile : ''} ${dragging ? styles.dragging : ''} ${variant === 'a' ? styles.uploadCardA : styles.uploadCardB}`}>
      <div className={styles.cardLabel}>
        <span className={`${styles.badge} ${variant === 'a' ? styles.badgeA : styles.badgeB}`}>{badge}</span>
        {label}
      </div>
      <input ref={inputRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: 'none' }}
        onChange={(e) => { const f = e.target.files?.[0]; if (f) onFile(f); }} />
      {file ? (
        <div className={styles.filePreview}>
          <div className={`${styles.fileIcon} ${variant === 'a' ? styles.fileIconA : styles.fileIconB}`}>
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
  const [fileA, setFileA] = useState<FileState | null>(null);
  const [fileB, setFileB] = useState<FileState | null>(null);
  const [colA, setColA] = useState('');
  const [colB, setColB] = useState('');
  const [countryCode, setCountryCode] = useState('SA');
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);
  const [results, setResults] = useState<Results | null>(null);

  const t = T[lang];
  const dir = lang === 'ar' ? 'rtl' : 'ltr';
  const selectedCountry = COUNTRIES.find(c => c.code === countryCode) ?? null;

  async function handleFile(file: File, id: 'a' | 'b') {
    setError(''); setResults(null);
    try {
      const { rows, headers } = await parseFile(file);
      const state: FileState = { name: file.name, size: formatSize(file.size), rows, headers };
      const phoneHints = ['phone', 'mobile', 'tel', 'جوال', 'هاتف', 'موبايل', 'رقم'];
      const autoPhone = (hdrs: string[]) =>
        hdrs.find(h => phoneHints.some(p => h.toLowerCase().includes(p))) || hdrs[0] || '';
      if (id === 'a') {
        setFileA(state);
        const first = autoPhone(headers);
        setColA(first);
        if (fileB) {
          const match = fileB.headers.find(h => h.toLowerCase() === first.toLowerCase());
          setColB(match || autoPhone(fileB.headers));
        }
      } else {
        setFileB(state);
        const first = autoPhone(headers);
        setColB(first);
        if (fileA) {
          const match = headers.find(h => h.toLowerCase() === colA.toLowerCase());
          if (match) setColB(match);
        }
      }
    } catch (e: unknown) { setError(e instanceof Error ? e.message : 'Could not read file.'); }
  }

  function runComparison() {
    if (!fileA || !fileB || !colA || !colB) return;
    if (!fileA.headers.includes(colA)) { setError(`"${colA}" not found in Sheet A.`); return; }
    if (!fileB.headers.includes(colB)) { setError(`"${colB}" not found in Sheet B.`); return; }
    setLoading(true); setError(''); setResults(null);
    setTimeout(() => {
      try {
        const setA = new Set(fileA.rows.map(r => normalizePhone(String(r[colA] || ''), selectedCountry)).filter(Boolean));
        const seen = new Set<string>();
        const missing: RowData[] = [];
        for (const row of fileB.rows) {
          const norm = normalizePhone(String(row[colB] || ''), selectedCountry);
          if (!norm) continue;
          if (!setA.has(norm) && !seen.has(norm)) { seen.add(norm); missing.push(row); }
        }
        setResults({ countA: fileA.rows.length, countB: fileB.rows.length, missing, headers: fileB.headers, keyA: colA, keyB: colB, country: countryCode });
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

  const canRun = !!fileA && !!fileB && !!colA && !!colB && !loading;
  const previewCols = results?.headers.slice(0, 5) ?? [];
  const previewRows = results?.missing.slice(0, 100) ?? [];
  const resultCountry = results ? COUNTRIES.find(c => c.code === results.country) : null;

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

        {/* Upload */}
        <div className={styles.uploadGrid}>
          <UploadZone label={t.sheetALabel} badge={t.sheetA} variant="a" file={fileA}
            onFile={(f) => handleFile(f, 'a')} onRemove={() => { setFileA(null); setColA(''); setResults(null); }} t={t} />
          <UploadZone label={t.sheetBLabel} badge={t.sheetB} variant="b" file={fileB}
            onFile={(f) => handleFile(f, 'b')} onRemove={() => { setFileB(null); setColB(''); setResults(null); }} t={t} />
        </div>

        {/* Column Picker */}
        {(fileA || fileB) && (
          <div className={styles.colConfig}>
            <div className={styles.colConfigHeader}>
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" style={{ opacity: 0.5 }}>
                <line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/>
                <line x1="6" y1="20" x2="6" y2="14"/>
              </svg>
              {t.colHeader}
            </div>
            <div className={styles.colPickerRow}>
              <div className={styles.colPickerGroup}>
                <div className={styles.colPickerLabel}>
                  <span className={`${styles.badge} ${styles.badgeA}`}>{t.sheetA}</span>
                  {t.phoneCol}
                </div>
                {fileA ? (
                  <select className={styles.colSelect} value={colA} onChange={(e) => setColA(e.target.value)}>
                    {fileA.headers.map(h => <option key={h} value={h}>{h}</option>)}
                  </select>
                ) : <div className={styles.colPlaceholder}>{t.uploadFirst(t.sheetA)}</div>}
              </div>
              <div className={styles.colEqSign}>=</div>
              <div className={styles.colPickerGroup}>
                <div className={styles.colPickerLabel}>
                  <span className={`${styles.badge} ${styles.badgeB}`}>{t.sheetB}</span>
                  {t.phoneCol}
                </div>
                {fileB ? (
                  <select className={styles.colSelect} value={colB} onChange={(e) => setColB(e.target.value)}>
                    {fileB.headers.map(h => <option key={h} value={h}>{h}</option>)}
                  </select>
                ) : <div className={styles.colPlaceholder}>{t.uploadFirst(t.sheetB)}</div>}
              </div>
            </div>
            {fileA && fileB && colA && colB && (
              <div className={styles.colPreview}>
                {t.comparing} <code>{colA}</code> ({t.sheetA}) {t.with} <code>{colB}</code> ({t.sheetB})
                {selectedCountry && <> — {t.normalizedFor} {selectedCountry.flag} {lang === 'ar' ? selectedCountry.nameAr : selectedCountry.nameEn}</>}
              </div>
            )}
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
                <div className={styles.statVal}>{results.countA.toLocaleString()}</div>
                <div className={styles.statLabel}>{t.sheetARows}</div>
              </div>
              <div className={styles.statCard}>
                <div className={styles.statVal}>{results.countB.toLocaleString()}</div>
                <div className={styles.statLabel}>{t.sheetBRows}</div>
              </div>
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
                  <small>{t.compared} <strong>{results.keyB}</strong> {t.sheetBVs} <strong>{results.keyA}</strong> {t.sheetAClose}</small>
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
