import { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Archive,
  Calendar,
  CheckCircle2,
  Download,
  Eye,
  FileSpreadsheet,
  Info,
  Layers,
  Loader2,
  Printer,
  ShieldCheck,
  Sparkles,
  Trash2,
  Upload,
  XCircle,
} from 'lucide-react';
import {
  buildAllFactoriesZipArchive,
  buildSampleCombinedMasterPlanXlsx,
  formatIsoToDdMmmYyyy,
  inspectMasterPlanWorkbookDate,
  numberToColLetters,
  splitMasterPlanWorkbookExact,
} from './masterPlanSplitterEngine.ts';
import { SPLIT_FACTORY_TARGETS } from './masterPlanSplitterTypes.ts';
import type {
  FactorySplitResult,
  MasterPlanSplitBundle,
  SplitFactoryTarget,
  WorkbookDateInspectionResult,
} from './masterPlanSplitterTypes.ts';
import type { PoMatcherLang } from './poMatcherTypes.ts';

interface MasterPlanSplitterViewProps {
  lang: PoMatcherLang;
}

function triggerUint8Download(
  bytes: Uint8Array,
  fileName: string,
  mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
) {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 1500);
}

const VALIDATION_CHECK_LABELS: Array<{
  key: keyof FactorySplitResult['checks'];
  en: string;
  bn: string;
}> = [
  {
    key: 'remainingFactoryDataValid',
    en: 'Factory-specific workbook verified & unrelated blocks cleared',
    bn: 'নির্বাচিত ফ্যাক্টরির ডেটা সঠিক ও অন্যান্য ফ্যাক্টরি ব্লক বাদ দেওয়া হয়েছে',
  },
  {
    key: 'planningValuesUnaltered',
    en: 'Original planning values unaltered',
    bn: 'মূল প্ল্যানিং মান অপরিবর্তিত রয়েছে',
  },
  {
    key: 'layoutUnchanged',
    en: 'Original Plan Page layout, column widths & row heights unchanged',
    bn: 'মূল প্ল্যান পেজ লেআউট, কলাম প্রস্থ ও সারি উচ্চতা অপরিবর্তিত',
  },
  {
    key: 'zonesPreserved',
    en: 'All Zone structures intact at exact coordinates',
    bn: 'সব Zone কাঠামো সঠিক অবস্থানে সংরক্ষিত',
  },
  {
    key: 'planStartsAtA10',
    en: 'Factory planning block standardized to start cleanly at cell A10',
    bn: 'ফ্যাক্টরি প্ল্যানিং ব্লক সঠিকভাবে সেল A10 থেকে শুরু হয়েছে',
  },
  {
    key: 'noRowOrColShifted',
    en: 'Internal row/column relative positions preserved without distortion',
    bn: 'ভেতরের সারি ও কলামের আপেক্ষিক অবস্থান অপরিবর্তিত রয়েছে',
  },
  {
    key: 'formulasAndFormattingUnchanged',
    en: 'Formulas, styles, borders, fonts & merged cells unchanged',
    bn: 'ফর্মুলা, ফন্ট, রঙ, বর্ডার ও মার্জ সেল অপরিবর্তিত',
  },
  {
    key: 'printSetupConfigured',
    en: 'One-page Landscape A3 print scaling & horizontal centering active',
    bn: 'এক পৃষ্ঠা Landscape A3 প্রিন্ট স্কেলিং ও সেন্টারিং সক্রিয়',
  },
  {
    key: 'printAreaValid',
    en: 'Print Area covers all relevant factory planning content',
    bn: 'Print Area ফ্যাক্টরির সম্পূর্ণ প্ল্যানিং অংশ কভার করে',
  },
  {
    key: 'fileNameValid',
    en: 'Automatic filename matches DD-MMM-YYYY_Factory_Name_Updated_Planning_Summary.xlsx',
    bn: 'স্বয়ংক্রিয় ফাইলের নাম সঠিক ফরম্যাটে তৈরি হয়েছে',
  },
  {
    key: 'calcChainConsistent',
    en: 'Excel calculation chain & OOXML integrity verified',
    bn: 'Excel ক্যালকুলেশন চেইন ও OOXML কাঠামো সঠিক রয়েছে',
  },
];

export function MasterPlanSplitterView({ lang }: MasterPlanSplitterViewProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [sourceFile, setSourceFile] = useState<{
    buffer: ArrayBuffer;
    fileName: string;
  } | null>(null);
  const [dateInspection, setDateInspection] =
    useState<WorkbookDateInspectionResult | null>(null);
  const [manualDateIso, setManualDateIso] = useState<string>('');
  const [bundle, setBundle] = useState<MasterPlanSplitBundle | null>(null);
  const [processing, setProcessing] = useState(false);
  const [buildingZip, setBuildingZip] = useState(false);
  const [editingDate, setEditingDate] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [inspectedFactory, setInspectedFactory] =
    useState<SplitFactoryTarget>('ALEX 1');
  const [showOnlyPopulatedRows, setShowOnlyPopulatedRows] = useState(false);

  const isBn = lang === 'bn';

  const runSplitWithConfirmedDate = async (
    buffer: ArrayBuffer,
    fileName: string,
    confirmedDateIso: string,
    dateSourceHint?: string
  ) => {
    setProcessing(true);
    setErrorMsg(null);
    try {
      const nextBundle = await splitMasterPlanWorkbookExact(buffer, fileName, {
        confirmedDateIso,
        dateSourceHint,
        paperSizeMode: 'A3',
      });
      setBundle(nextBundle);
      setEditingDate(false);
      const firstValid = SPLIT_FACTORY_TARGETS.find(
        (f) => nextBundle.results[f]?.validationPassed
      );
      setInspectedFactory(firstValid || 'ALEX 1');
    } catch (err) {
      setBundle(null);
      setErrorMsg(
        err instanceof Error
          ? err.message
          : 'Failed to split Master Plan Excel workbook.'
      );
    } finally {
      setProcessing(false);
    }
  };

  const inspectAndPrepareWorkbook = async (
    buffer: ArrayBuffer,
    fileName: string
  ) => {
    setProcessing(true);
    setErrorMsg(null);
    setBundle(null);
    setEditingDate(false);
    setSourceFile({ buffer, fileName });

    try {
      const inspection = await inspectMasterPlanWorkbookDate(buffer, fileName);
      setDateInspection(inspection);

      if (inspection.status === 'detected' && inspection.detectedDateIso) {
        setManualDateIso(inspection.detectedDateIso);
        await runSplitWithConfirmedDate(
          buffer,
          fileName,
          inspection.detectedDateIso,
          inspection.sourceHint || undefined
        );
      } else {
        setManualDateIso('');
        setProcessing(false);
      }
    } catch (err) {
      setProcessing(false);
      setErrorMsg(
        err instanceof Error
          ? err.message
          : 'Failed to inspect Master Plan workbook.'
      );
    }
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    if (!/\.(xlsx|xlsm)$/i.test(file.name)) {
      setErrorMsg(
        'Exact Plan Page preservation requires an unencrypted .xlsx or .xlsm Excel workbook. Legacy .xls or .csv files cannot preserve original formatting, merged cells, and formulas.'
      );
      return;
    }
    const buffer = await file.arrayBuffer();
    await inspectAndPrepareWorkbook(buffer, file.name);
  };

  const handleLoadSampleWorkbook = async () => {
    setProcessing(true);
    setErrorMsg(null);
    try {
      const sample = await buildSampleCombinedMasterPlanXlsx();
      await inspectAndPrepareWorkbook(sample.buffer, sample.fileName);
    } catch (err) {
      setProcessing(false);
      setErrorMsg(
        err instanceof Error ? err.message : 'Failed to build sample workbook.'
      );
    }
  };

  const handleConfirmManualDate = async () => {
    if (!sourceFile) return;
    const formatted = formatIsoToDdMmmYyyy(manualDateIso);
    if (!formatted) {
      setErrorMsg('Please select a valid Plan Updated Date before generating files.');
      return;
    }
    await runSplitWithConfirmedDate(
      sourceFile.buffer,
      sourceFile.fileName,
      manualDateIso,
      `User-confirmed date: ${formatted}`
    );
  };

  const verifiedFactories = useMemo(() => {
    if (!bundle) return [] as SplitFactoryTarget[];
    return SPLIT_FACTORY_TARGETS.filter(
      (f) => bundle.results[f]?.validationPassed
    );
  }, [bundle]);

  const handleDownloadAllZip = async () => {
    if (!bundle || verifiedFactories.length === 0) return;
    setBuildingZip(true);
    setErrorMsg(null);
    try {
      const zipArchive = await buildAllFactoriesZipArchive(bundle);
      triggerUint8Download(
        zipArchive.buffer,
        zipArchive.fileName,
        'application/zip'
      );
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'Failed to create ZIP archive.'
      );
    } finally {
      setBuildingZip(false);
    }
  };

  const inspectedResult: FactorySplitResult | null = bundle
    ? bundle.results[inspectedFactory] || null
    : null;

  const previewRowsToDisplay = useMemo(() => {
    if (!inspectedResult) return [];
    if (!showOnlyPopulatedRows) return inspectedResult.previewRows;
    return inspectedResult.previewRows.filter(
      (r) => Object.keys(r.cells).length > 0
    );
  }, [inspectedResult, showOnlyPopulatedRows]);

  const previewMaxCol = useMemo(() => {
    if (!inspectedResult || inspectedResult.previewRows.length === 0) return 12;
    return Math.max(
      10,
      Math.min(22, ...inspectedResult.previewRows.map((r) => r.maxCol))
    );
  }, [inspectedResult]);

  const manualDateFormatted = formatIsoToDdMmmYyyy(manualDateIso);
  const needsDatePrompt =
    sourceFile !== null &&
    dateInspection !== null &&
    ((dateInspection.status === 'needs_confirmation' && !bundle) || editingDate);

  return (
    <div className="space-y-5">
      {/* Header & Strict Preservation Principle Card */}
      <section className="ct-surface rounded-2xl p-4 sm:p-6 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div className="space-y-1.5 max-w-3xl">
            <div className="inline-flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-cyan-800">
              <ShieldCheck className="w-4 h-4 text-cyan-700 shrink-0" />
              <span>
                {isBn
                  ? 'নেটিভ OOXML প্রিজারভেশন · এক পৃষ্ঠা প্রিন্ট সেটআপ'
                  : 'Exact Plan Page Preservation · One-Page Print & Auto Naming'}
              </span>
            </div>
            <h2 className="font-display text-lg sm:text-xl font-bold text-slate-950">
              {isBn
                ? 'মাস্টার প্ল্যান স্প্লিটার (ALEX 1 · ALEX 3 · ALEX 5 · ALEX 12)'
                : 'Master Plan Splitter — Factory-Wise Separation'}
            </h2>
            <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
              {isBn
                ? 'মূল Plan Page-এর ফন্ট, রঙ, বর্ডার, মার্জ সেল, ফর্মুলা, কলাম প্রস্থ, সারি উচ্চতা এবং ৩টি Zone হুবহু রেখে ৪টি ফ্যাক্টরির ফাইল তৈরি হয় — সাথে Landscape A3 এক পৃষ্ঠা প্রিন্ট সেটআপ এবং স্বয়ংক্রিয় তারিখযুক্ত নামকরণ।'
                : 'Splits your combined Master Plan (.xlsx / .xlsm) at the native OOXML package level into ALEX 1, ALEX 3, ALEX 5, and ALEX 12 workbooks with all layout, styles, widths, heights, merges, formulas, and 3 Zones preserved untouched — configured to fit on one Landscape A3 page and named automatically from the Plan Updated Date.'}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
              onChange={handleFileChange}
              className="hidden"
            />
            <button
              type="button"
              disabled={processing}
              onClick={() => fileInputRef.current?.click()}
              className="min-h-[44px] px-4 rounded-xl bg-gradient-to-r from-[#0a1633] via-[#102652] to-[#0891b2] hover:from-[#0f214a] hover:to-[#06b6d4] disabled:opacity-50 text-white text-xs sm:text-sm font-semibold inline-flex items-center gap-2 shadow-sm cursor-pointer transition-all"
            >
              {processing ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <Upload className="w-4 h-4" />
              )}
              <span>
                {isBn
                  ? 'মাস্টার প্ল্যান (.xlsx) আপলোড করুন'
                  : 'Upload Combined Master Plan (.xlsx)'}
              </span>
            </button>

            <button
              type="button"
              disabled={processing}
              onClick={handleLoadSampleWorkbook}
              className="min-h-[44px] px-3.5 rounded-xl border border-emerald-300 bg-emerald-50/80 hover:bg-emerald-100/80 disabled:opacity-50 text-emerald-900 text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer transition-colors"
            >
              <Sparkles className="w-3.5 h-3.5 text-emerald-700 shrink-0" />
              <span>
                {isBn
                  ? 'স্যাম্পল প্ল্যান .xlsx চালান'
                  : 'Try Sample Combined Plan (.xlsx)'}
              </span>
            </button>

            {(bundle || sourceFile) && (
              <button
                type="button"
                onClick={() => {
                  setSourceFile(null);
                  setDateInspection(null);
                  setManualDateIso('');
                  setEditingDate(false);
                  setBundle(null);
                  setErrorMsg(null);
                }}
                className="min-h-[44px] px-3 rounded-xl border border-slate-300 bg-white hover:bg-rose-50 hover:border-rose-300 text-slate-700 hover:text-rose-700 text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer transition-colors"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>{isBn ? 'মুছুন' : 'Clear'}</span>
              </button>
            )}
          </div>
        </div>

        {/* Strict Rules Strip */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 pt-2 border-t border-slate-200/80 text-xs">
          <div className="rounded-xl border border-slate-200 bg-slate-50/75 px-3 py-2">
            <div className="font-semibold text-slate-900">
              Standardized A10 Position
            </div>
            <div className="text-slate-600 mt-0.5">
              Every factory Plan Page starts rigidly at cell A10 while preserving widths, heights &amp; zones.
            </div>
          </div>
          <div className="rounded-xl border border-slate-200 bg-slate-50/75 px-3 py-2">
            <div className="font-semibold text-slate-900">
              Fit Sheet on One Page
            </div>
            <div className="text-slate-600 mt-0.5">
              Landscape · A3 · Fit 1×1 · Horizontal Centered · Contiguous Print Area.
            </div>
          </div>
          <div className="rounded-xl border border-slate-200 bg-slate-50/75 px-3 py-2">
            <div className="font-semibold text-slate-900">
              Automatic File Naming
            </div>
            <div className="text-slate-600 mt-0.5">
              DD-MMM-YYYY_Alex_X_Updated_Planning_Summary.xlsx from confirmed plan date.
            </div>
          </div>
          <div className="rounded-xl border border-slate-200 bg-slate-50/75 px-3 py-2">
            <div className="font-semibold text-slate-900">
              Pre-Download Audit Gate
            </div>
            <div className="text-slate-600 mt-0.5">
              Re-opens every output .xlsx to verify layout, print XML &amp; filenames.
            </div>
          </div>
        </div>
      </section>

      {errorMsg && (
        <div
          role="alert"
          className="rounded-2xl border border-red-200 bg-red-50 px-4 py-3 text-xs sm:text-sm text-red-900 flex items-start gap-2.5"
        >
          <AlertTriangle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
          <div>{errorMsg}</div>
        </div>
      )}

      {/* Reliable Date Confirmation Gate (Shown when no unambiguous updated date is found OR when editing date) */}
      {needsDatePrompt && sourceFile && (
        <section className="ct-surface rounded-2xl border-2 border-amber-300 bg-amber-50/40 p-4 sm:p-5 space-y-4">
          <div className="flex items-start justify-between gap-3">
            <div className="flex items-start gap-2.5">
              <Calendar className="w-5 h-5 text-amber-700 shrink-0 mt-0.5" />
              <div className="space-y-1">
                <h3 className="font-display text-sm sm:text-base font-bold text-slate-950">
                  {editingDate
                    ? 'Change Plan Updated Date'
                    : 'Confirm Master Plan Updated Date'}
                </h3>
                <p className="text-xs text-slate-700">
                  File: <span className="font-mono font-semibold">{sourceFile.fileName}</span>.{' '}
                  {editingDate
                    ? 'Select a new date to regenerate all 4 filenames and the ZIP bundle.'
                    : dateInspection.reason}
                </p>
              </div>
            </div>
            {editingDate && bundle && (
              <button
                type="button"
                onClick={() => setEditingDate(false)}
                className="text-xs font-semibold text-slate-600 hover:text-slate-900 px-2.5 py-1 rounded-lg border border-slate-300 bg-white cursor-pointer"
              >
                Cancel
              </button>
            )}
          </div>

          {dateInspection.candidateDates.length > 0 && (
            <div className="space-y-1.5">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-600">
                Candidate Dates Found in Workbook / Filename
              </div>
              <div className="flex flex-wrap gap-2">
                {dateInspection.candidateDates.map((cand) => (
                  <button
                    key={cand.dateIso}
                    type="button"
                    onClick={() => setManualDateIso(cand.dateIso)}
                    className={`px-3 py-1.5 rounded-xl border text-xs font-medium cursor-pointer transition-colors ${
                      manualDateIso === cand.dateIso
                        ? 'border-cyan-700 bg-cyan-50 text-cyan-950 font-semibold'
                        : 'border-slate-300 bg-white hover:bg-slate-50 text-slate-800'
                    }`}
                  >
                    <span className="font-mono font-bold">{cand.formatted}</span>{' '}
                    <span className="text-slate-500">({cand.sourceRef})</span>
                  </button>
                ))}
              </div>
            </div>
          )}

          <div className="flex flex-col sm:flex-row sm:items-end gap-3">
            <label className="space-y-1 text-xs">
              <span className="block font-semibold text-slate-800">
                Updated Plan Date (YYYY-MM-DD)
              </span>
              <input
                type="date"
                value={manualDateIso}
                onChange={(e) => setManualDateIso(e.target.value)}
                className="min-h-[42px] px-3 rounded-xl border border-slate-300 bg-white text-sm font-mono text-slate-900 focus:outline-none focus:ring-2 focus:ring-cyan-600"
              />
            </label>

            <button
              type="button"
              disabled={!manualDateFormatted || processing}
              onClick={handleConfirmManualDate}
              className="min-h-[42px] px-4 rounded-xl bg-gradient-to-r from-[#0a1633] via-[#102652] to-[#0891b2] hover:from-[#0f214a] hover:to-[#06b6d4] disabled:opacity-45 disabled:pointer-events-none text-white text-xs sm:text-sm font-semibold inline-flex items-center gap-2 cursor-pointer transition-all"
            >
              {processing ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <CheckCircle2 className="w-4 h-4" />
              )}
              <span>Confirm Date &amp; Generate 4 Factory Files</span>
            </button>
          </div>

          {manualDateFormatted && (
            <div className="rounded-xl border border-slate-200 bg-white px-3 py-2 text-[11px] text-slate-700 space-y-0.5">
              <div className="font-semibold text-slate-900">
                Output Filename Preview ({manualDateFormatted}):
              </div>
              <div className="font-mono text-slate-600 grid grid-cols-1 sm:grid-cols-2 gap-x-4">
                <span>{manualDateFormatted}_Alex_1_Updated_Planning_Summary.xlsx</span>
                <span>{manualDateFormatted}_Alex_3_Updated_Planning_Summary.xlsx</span>
                <span>{manualDateFormatted}_Alex_5_Updated_Planning_Summary.xlsx</span>
                <span>{manualDateFormatted}_Alex_12_Updated_Planning_Summary.xlsx</span>
              </div>
            </div>
          )}
        </section>
      )}

      {bundle && (
        <>
          {/* Source Workbook Inspection Summary & Download All ZIP */}
          <section className="ct-surface rounded-2xl p-4 sm:p-5 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 min-w-0">
                <FileSpreadsheet className="w-5 h-5 text-cyan-700 shrink-0" />
                <div className="min-w-0">
                  <div className="font-display text-sm font-bold text-slate-950 truncate">
                    {bundle.sourceFileName}
                  </div>
                  <div className="text-xs text-slate-600 flex flex-wrap items-center gap-x-2 gap-y-0.5">
                    <span>{(bundle.sourceByteLength / 1024).toFixed(1)} KB</span>
                    <span>·</span>
                    <span>
                      {bundle.planSheets.length} Plan Sheet(s) · {bundle.otherSheets.length} Supporting Sheet(s)
                    </span>
                    <span>·</span>
                    <span className="font-semibold text-cyan-900">
                      Plan Date: {bundle.planDateFormatted}
                    </span>
                    <span className="text-slate-500">({bundle.dateSourceHint})</span>
                    <button
                      type="button"
                      onClick={() => {
                        setManualDateIso(bundle.planDateIso);
                        setEditingDate(true);
                      }}
                      className="text-cyan-800 hover:text-cyan-950 underline font-semibold cursor-pointer"
                    >
                      Change Date
                    </button>
                  </div>
                </div>
              </div>

              <button
                type="button"
                disabled={verifiedFactories.length === 0 || buildingZip}
                onClick={handleDownloadAllZip}
                className="min-h-[42px] px-4 rounded-xl bg-gradient-to-r from-emerald-700 to-teal-600 hover:from-emerald-800 hover:to-teal-700 disabled:opacity-45 disabled:pointer-events-none text-white text-xs font-semibold inline-flex items-center gap-2 shadow-xs cursor-pointer transition-all"
              >
                {buildingZip ? (
                  <Loader2 className="w-4 h-4 animate-spin shrink-0" />
                ) : (
                  <Archive className="w-4 h-4 shrink-0" />
                )}
                <span>
                  {isBn
                    ? `সবগুলো ফ্যাক্টরি ZIP ডাউনলোড (${verifiedFactories.length} .xlsx)`
                    : `Download All Factories (.zip · ${verifiedFactories.length} Files)`}
                </span>
              </button>
            </div>

            {bundle.planSheets.map((ps) => (
              <div
                key={ps.sheetPath}
                className="rounded-xl border border-slate-200 bg-slate-50/70 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs"
              >
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-semibold text-slate-900">
                    Sheet: &ldquo;{ps.sheetName}&rdquo;
                  </span>
                  <span className="font-mono text-slate-500">
                    {ps.rowCount} rows × {ps.colCount} cols · {ps.mergeCount} merges ·{' '}
                    {ps.formulaCount} formulas
                  </span>
                </div>
                <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                  {SPLIT_FACTORY_TARGETS.map((fac) => {
                    const zones = ps.zonesByFactory[fac] || [];
                    const found = ps.factoriesFound.includes(fac);
                    return (
                      <span
                        key={fac}
                        className={`px-2 py-0.5 rounded border font-medium ${
                          found
                            ? 'bg-cyan-50 border-cyan-200 text-cyan-900'
                            : 'bg-slate-100 border-slate-200 text-slate-500'
                        }`}
                      >
                        {fac}
                        {zones.length > 0 ? ` (${zones.join(', ')})` : ''}
                      </span>
                    );
                  })}
                </div>
              </div>
            ))}

            {bundle.otherSheets.length > 0 && (
              <div className="text-xs text-slate-600 flex items-center gap-1.5">
                <Layers className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                <span>
                  Preserved supporting worksheets (byte-for-byte unchanged):{' '}
                  <strong className="text-slate-800">{bundle.otherSheets.join(', ')}</strong>
                </span>
              </div>
            )}

            {bundle.globalLimitations.length > 0 && (
              <div className="rounded-xl border border-amber-200 bg-amber-50 px-3.5 py-2.5 space-y-1 text-xs text-amber-950">
                <div className="font-semibold flex items-center gap-1.5">
                  <Info className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                  <span>Workbook Preservation Notices</span>
                </div>
                {bundle.globalLimitations.map((lim, idx) => (
                  <p key={idx} className="text-amber-900 pl-5">
                    {lim}
                  </p>
                ))}
              </div>
            )}
          </section>

          {/* 4 Factory Output Cards with 10-Point Validation Gate */}
          <section className="grid grid-cols-1 md:grid-cols-2 gap-4">
            {SPLIT_FACTORY_TARGETS.map((fac) => {
              const res = bundle.results[fac];
              if (!res) return null;
              const isInspected = inspectedFactory === fac;
              const firstPrint = res.printSetup[0] || null;

              return (
                <div
                  key={fac}
                  className={`ct-surface rounded-2xl p-4 sm:p-5 flex flex-col justify-between gap-4 border transition-all ${
                    res.validationPassed
                      ? isInspected
                        ? 'border-cyan-500 ring-1 ring-cyan-500/30'
                        : 'border-slate-200'
                      : 'border-red-300 bg-red-50/20'
                  }`}
                >
                  <div className="space-y-3">
                    <div className="flex items-start justify-between gap-3">
                      <div className="min-w-0">
                        <div className="flex items-center gap-2">
                          <h3 className="font-display text-base font-bold text-slate-950">
                            {fac}
                          </h3>
                          {res.validationPassed ? (
                            <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-emerald-700">
                              <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                              <span>Verified</span>
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-red-700">
                              <XCircle className="w-3.5 h-3.5 shrink-0" />
                              <span>Blocked</span>
                            </span>
                          )}
                        </div>
                        <div
                          title={res.fileName}
                          className="font-mono text-[11px] text-slate-700 font-medium break-all mt-0.5"
                        >
                          {res.fileName}
                        </div>
                      </div>

                      <div className="text-right font-mono text-[11px] text-slate-600 shrink-0">
                        <div>{(res.buffer.byteLength / 1024).toFixed(1)} KB</div>
                        {res.factoryRowRange && (
                          <div className="text-cyan-800 font-semibold">
                            Starts {res.relocatedStartCell} · Rows {res.factoryRowRange.startRow}–{res.factoryRowRange.endRow}
                            {res.originalRowRange && res.originalRowRange.startRow !== res.factoryRowRange.startRow
                              ? ` (from ${res.originalRowRange.startRow}–${res.originalRowRange.endRow})`
                              : ''}
                          </div>
                        )}
                      </div>
                    </div>

                    {/* Metrics */}
                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs">
                      <div className="rounded-lg bg-slate-50 border border-slate-200/80 px-2.5 py-1.5">
                        <div className="text-[10px] text-slate-500">Preserved Cells</div>
                        <div className="font-mono font-bold text-slate-900">
                          {res.preservedCellsCount}
                        </div>
                      </div>
                      <div className="rounded-lg bg-slate-50 border border-slate-200/80 px-2.5 py-1.5">
                        <div className="text-[10px] text-slate-500">Cleared Unrelated</div>
                        <div className="font-mono font-bold text-slate-700">
                          {res.clearedCellsCount}
                        </div>
                      </div>
                      <div className="rounded-lg bg-slate-50 border border-slate-200/80 px-2.5 py-1.5">
                        <div className="text-[10px] text-slate-500">Merges Kept</div>
                        <div className="font-mono font-bold text-slate-900">
                          {res.preservedMergesCount}
                        </div>
                      </div>
                      <div className="rounded-lg bg-slate-50 border border-slate-200/80 px-2.5 py-1.5">
                        <div className="text-[10px] text-slate-500">Zones Preserved</div>
                        <div className="font-mono font-bold text-teal-800 truncate">
                          {res.detectedZones.length > 0 ? res.detectedZones.join(', ') : 'Main'}
                        </div>
                      </div>
                    </div>

                    {/* Print Setup Details */}
                    {firstPrint && (
                      <div className="rounded-xl border border-cyan-200/80 bg-cyan-50/45 px-3 py-2 text-[11px] text-slate-800 space-y-1">
                        <div className="flex items-center gap-1.5 font-semibold text-cyan-950">
                          <Printer className="w-3.5 h-3.5 text-cyan-700 shrink-0" />
                          <span>
                            Page Setup: {firstPrint.orientation === 'landscape' ? 'Landscape' : firstPrint.orientation} ·{' '}
                            {firstPrint.paperSizeLabel} · Fit {firstPrint.fitToWidth}×{firstPrint.fitToHeight} Page ·{' '}
                            {firstPrint.horizontalCentered ? 'Centered Horizontally' : 'Uncentered'}
                          </span>
                        </div>
                        <div className="font-mono text-[11px] text-slate-600 pl-5 break-all">
                          Print Area: {firstPrint.printArea}
                          {firstPrint.printTitles ? ` · Print Titles: ${firstPrint.printTitles}` : ''}
                        </div>
                      </div>
                    )}

                    {/* 10-Point Mandatory Pre-Download Validation Checklist */}
                    <div className="rounded-xl border border-slate-200/90 bg-white/80 p-2.5 space-y-1">
                      {VALIDATION_CHECK_LABELS.map((item) => {
                        const ok = res.checks[item.key];
                        return (
                          <div
                            key={item.key}
                            className="flex items-center gap-2 text-[11px]"
                          >
                            {ok ? (
                              <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                            ) : (
                              <XCircle className="w-3.5 h-3.5 text-red-600 shrink-0" />
                            )}
                            <span
                              className={
                                ok ? 'text-slate-700' : 'text-red-800 font-semibold'
                              }
                            >
                              {isBn ? item.bn : item.en}
                            </span>
                          </div>
                        );
                      })}
                    </div>

                    {res.errors.length > 0 && (
                      <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-[11px] text-red-900 space-y-0.5">
                        {res.errors.map((err, i) => (
                          <div key={i}>• {err}</div>
                        ))}
                      </div>
                    )}

                    {res.limitations.length > 0 && (
                      <div className="rounded-lg border border-amber-200 bg-amber-50/90 px-3 py-2 text-[11px] text-amber-900 space-y-0.5">
                        {res.limitations.map((lim, i) => (
                          <div key={i}>• {lim}</div>
                        ))}
                      </div>
                    )}
                  </div>

                  <div className="flex flex-wrap items-center gap-2 pt-2 border-t border-slate-200/80">
                    <button
                      type="button"
                      disabled={!res.validationPassed}
                      onClick={() => triggerUint8Download(res.buffer, res.fileName)}
                      className="flex-1 min-h-[40px] px-3.5 rounded-xl bg-gradient-to-r from-cyan-700 to-teal-600 hover:from-cyan-800 hover:to-teal-700 disabled:opacity-40 disabled:pointer-events-none text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 cursor-pointer transition-all"
                    >
                      <Download className="w-3.5 h-3.5 shrink-0" />
                      <span>
                        {res.validationPassed
                          ? `Download ${fac} (.xlsx)`
                          : 'Download Blocked (Validation Failed)'}
                      </span>
                    </button>

                    <button
                      type="button"
                      onClick={() => setInspectedFactory(fac)}
                      className={`min-h-[40px] px-3 rounded-xl border text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer transition-colors ${
                        isInspected
                          ? 'border-cyan-600 bg-cyan-50 text-cyan-900'
                          : 'border-slate-300 bg-white hover:bg-slate-50 text-slate-700'
                      }`}
                    >
                      <Eye className="w-3.5 h-3.5 shrink-0" />
                      <span>Inspect Coordinates</span>
                    </button>
                  </div>
                </div>
              );
            })}
          </section>

          {/* Exact Coordinate & Layout Preservation Inspector */}
          {inspectedResult && (
            <section className="ct-surface rounded-2xl p-4 sm:p-5 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2.5">
                <div>
                  <h3 className="font-display text-sm sm:text-base font-bold text-slate-950">
                    Preserved Sheet Coordinate Map — {inspectedResult.factory}
                  </h3>
                  <p className="text-xs text-slate-600">
                    Shows the exact Excel row numbers and column letters inside{' '}
                    <span className="font-mono">{inspectedResult.fileName}</span>. Cleared unrelated blocks stay blank at their original row positions so nothing shifts.
                  </p>
                </div>

                <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={showOnlyPopulatedRows}
                    onChange={(e) => setShowOnlyPopulatedRows(e.target.checked)}
                    className="rounded border-slate-300 text-cyan-700 focus:ring-cyan-600"
                  />
                  <span>Hide cleared blank rows in preview</span>
                </label>
              </div>

              <div className="overflow-x-auto border border-slate-200 rounded-xl bg-white max-h-[460px] overflow-y-auto">
                <table className="w-full text-left border-collapse text-[11px]">
                  <thead className="sticky top-0 z-10 bg-slate-900 text-white font-mono">
                    <tr>
                      <th className="py-1.5 px-2 border-r border-slate-700 text-center w-12">
                        Row
                      </th>
                      {Array.from({ length: previewMaxCol }, (_, i) => i + 1).map(
                        (colIdx) => (
                          <th
                            key={colIdx}
                            className="py-1.5 px-2 border-r border-slate-700 text-center min-w-[90px]"
                          >
                            {numberToColLetters(colIdx)}
                          </th>
                        )
                      )}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {previewRowsToDisplay.map((row) => {
                      const isBlankRow = Object.keys(row.cells).length === 0;
                      return (
                        <tr
                          key={row.rowNumber}
                          className={
                            isBlankRow
                              ? 'bg-slate-50/50 text-slate-400'
                              : 'hover:bg-cyan-50/30'
                          }
                        >
                          <td className="py-1 px-2 border-r border-slate-200 bg-slate-100/80 font-mono text-center text-slate-600 font-semibold">
                            {row.rowNumber}
                          </td>
                          {Array.from(
                            { length: previewMaxCol },
                            (_, i) => i + 1
                          ).map((colIdx) => {
                            const cell = row.cells[colIdx];
                            if (!cell) {
                              return (
                                <td
                                  key={colIdx}
                                  className="py-1 px-2 border-r border-slate-100 text-slate-300"
                                >
                                  &nbsp;
                                </td>
                              );
                            }
                            return (
                              <td
                                key={colIdx}
                                title={`${cell.ref}: ${cell.text}`}
                                className={`py-1 px-2 border-r border-slate-200 max-w-[200px] truncate ${
                                  cell.isFactoryBanner
                                    ? 'bg-cyan-900 text-white font-bold'
                                    : cell.isZoneHeader
                                      ? 'bg-teal-100 text-teal-950 font-bold'
                                      : cell.isFormula
                                        ? 'bg-amber-50 text-slate-900 font-mono'
                                        : 'text-slate-800'
                                }`}
                              >
                                {cell.text || (cell.isFormula ? 'fx' : '')}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </section>
          )}
        </>
      )}
    </div>
  );
}
