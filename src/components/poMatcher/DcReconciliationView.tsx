import { Fragment, useCallback, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  Camera,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  CopyCheck,
  Download,
  Eye,
  FileSpreadsheet,
  Filter,
  GitCompare,
  Image as ImageIcon,
  Info,
  Loader2,
  Play,
  Plus,
  RefreshCw,
  RotateCw,
  Search,
  Sparkles,
  Trash2,
  Upload,
  X,
  XCircle,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { apiUrl } from '../../lib/apiBase.ts';
import type { PoMatcherLang } from './poMatcherTypes.ts';
import { normalizePgKey } from './poMatcherEngine.ts';
import {
  createSampleDcReconciliationBundle,
  filterDcReconciliationRows,
  normalizeDcKey,
  normalizeFactoryKey,
  normalizeReconcileDate,
  parseFactoryDcSummaryWorkbookBufferAsync,
  parseSourceDcWorkbookBufferAsync,
  runDcSizeReconciliation,
  suggestSizeMappings,
  toExcelColName,
} from './dcReconcileEngine.ts';
import { downloadDcReconciliationWorkbook } from './dcReconcileExport.ts';
import { DC_RECONCILE_COPY } from './dcReconcileTypes.ts';
import type {
  DcExportScope,
  DcFilterTab,
  DcReconciliationResult,
  DcReconciliationRow,
  FactoryDcWorkbook,
  OcrConfidence,
  ReconcileRowStatus,
  SizeMappingEntry,
  SourceDcImageFile,
  SourceDcRecord,
} from './dcReconcileTypes.ts';

interface DcReconciliationViewProps {
  lang: PoMatcherLang;
}

interface ExtractedDcImageApiPayload {
  ok?: boolean;
  error?: string;
  extraction?: {
    factoryName?: string;
    pgNumber?: string;
    yearHint?: string;
    sizeHeadings?: string[];
    rows?: Array<{
      factoryName?: string;
      pgNumber?: string;
      date?: string;
      dcNumber?: string;
      cells?: Array<{ size?: string; qty?: number }>;
      confidence?: OcrConfidence;
      needsReview?: boolean;
      uncertainReason?: string;
    }>;
  };
}

const IMAGE_MIME_BY_EXT: Record<string, string> = {
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  png: 'image/png',
  webp: 'image/webp',
};

function isSpreadsheetFileName(name: string): boolean {
  return /\.(xlsx|xls|xlsm|csv)$/i.test(name.trim());
}

function isImageFile(file: File): boolean {
  if (file.type.startsWith('image/')) return true;
  return /\.(jpe?g|png|webp)$/i.test(file.name.trim());
}

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(new Error(`Failed to read ${file.name}`));
    reader.readAsDataURL(file);
  });
}

async function prepareImageDataUrlForOcr(
  file: File
): Promise<{ dataUrl: string; mimeType: string }> {
  const extMatch = file.name.toLowerCase().match(/\.([a-z0-9]+)$/);
  const ext = extMatch?.[1] || '';
  const rawMime =
    file.type === 'image/jpeg' || file.type === 'image/png' || file.type === 'image/webp'
      ? file.type
      : IMAGE_MIME_BY_EXT[ext] || 'image/jpeg';

  const originalDataUrl = await readFileAsDataUrl(file);
  const needsCompression =
    file.size > 3.5 * 1024 * 1024 ||
    (rawMime !== 'image/jpeg' && rawMime !== 'image/png' && rawMime !== 'image/webp');

  if (!needsCompression || typeof document === 'undefined') {
    return { dataUrl: originalDataUrl, mimeType: rawMime };
  }

  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const maxDim = 2200;
      const scale = Math.min(1, maxDim / Math.max(img.width || 1, img.height || 1));
      const w = Math.max(1, Math.round((img.width || 1) * scale));
      const h = Math.max(1, Math.round((img.height || 1) * scale));
      const canvas = document.createElement('canvas');
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        resolve({ dataUrl: originalDataUrl, mimeType: rawMime });
        return;
      }
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(img, 0, 0, w, h);
      resolve({
        dataUrl: canvas.toDataURL('image/jpeg', 0.88),
        mimeType: 'image/jpeg',
      });
    };
    img.onerror = () => resolve({ dataUrl: originalDataUrl, mimeType: rawMime });
    img.src = originalDataUrl;
  });
}

async function renderRotatedImageForOcr(
  dataUrl: string,
  mimeType: string,
  rotationDeg: number
): Promise<{ base64: string; mimeType: string }> {
  const normalizedRot = ((rotationDeg % 360) + 360) % 360;
  if (normalizedRot === 0 || typeof document === 'undefined') {
    const commaIdx = dataUrl.indexOf(',');
    return {
      base64: commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : dataUrl,
      mimeType,
    };
  }

  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const swap = normalizedRot === 90 || normalizedRot === 270;
      const canvas = document.createElement('canvas');
      canvas.width = swap ? img.height : img.width;
      canvas.height = swap ? img.width : img.height;
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        const commaIdx = dataUrl.indexOf(',');
        resolve({
          base64: commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : dataUrl,
          mimeType,
        });
        return;
      }
      ctx.translate(canvas.width / 2, canvas.height / 2);
      ctx.rotate((normalizedRot * Math.PI) / 180);
      ctx.drawImage(img, -img.width / 2, -img.height / 2);
      const outUrl = canvas.toDataURL('image/jpeg', 0.9);
      const commaIdx = outUrl.indexOf(',');
      resolve({
        base64: commaIdx >= 0 ? outUrl.slice(commaIdx + 1) : outUrl,
        mimeType: 'image/jpeg',
      });
    };
    img.onerror = () => {
      const commaIdx = dataUrl.indexOf(',');
      resolve({
        base64: commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : dataUrl,
        mimeType,
      });
    };
    img.src = dataUrl;
  });
}

function getStatusBadgeMeta(status: ReconcileRowStatus): {
  label: string;
  classes: string;
  rowTint: string;
} {
  switch (status) {
    case 'MATCHED':
      return {
        label: 'Matched',
        classes: 'bg-emerald-100 text-emerald-900 border border-emerald-200',
        rowTint: 'hover:bg-emerald-50/60',
      };
    case 'MISMATCHED':
      return {
        label: 'Qty Mismatch',
        classes: 'bg-rose-100 text-rose-900 border border-rose-200',
        rowTint: 'bg-rose-50/40 hover:bg-rose-50/70',
      };
    case 'MISSING':
      return {
        label: 'Missing DC#',
        classes: 'bg-amber-100 text-amber-900 border border-amber-300',
        rowTint: 'bg-amber-50/40 hover:bg-amber-50/70',
      };
    case 'DATE_MISMATCH':
      return {
        label: 'Date Mismatch',
        classes: 'bg-amber-100 text-amber-900 border border-amber-300',
        rowTint: 'bg-amber-50/35 hover:bg-amber-50/70',
      };
    case 'DUPLICATE_DC':
      return {
        label: 'Duplicate DC#',
        classes: 'bg-orange-100 text-orange-900 border border-orange-300',
        rowTint: 'bg-orange-50/40 hover:bg-orange-50/70',
      };
    case 'NEEDS_REVIEW':
    default:
      return {
        label: 'Needs Review',
        classes: 'bg-slate-200 text-slate-800 border border-slate-300',
        rowTint: 'bg-slate-50/70 hover:bg-slate-100/70',
      };
  }
}

export function DcReconciliationView({ lang }: DcReconciliationViewProps) {
  const copy = DC_RECONCILE_COPY[lang];

  // Inputs
  const [workbooks, setWorkbooks] = useState<FactoryDcWorkbook[]>([]);
  const [selectedBlockIds, setSelectedBlockIds] = useState<string[]>([]);
  const [sourceImages, setSourceImages] = useState<SourceDcImageFile[]>([]);
  const [sourceRecords, setSourceRecords] = useState<SourceDcRecord[]>([]);
  const [customSourceSizes, setCustomSourceSizes] = useState<string[]>([]);
  const [newSizeInput, setNewSizeInput] = useState('');
  const [sizeMappings, setSizeMappings] = useState<SizeMappingEntry[]>([]);

  // Results & UI State
  const [result, setResult] = useState<DcReconciliationResult | null>(null);
  const [dirtySinceRun, setDirtySinceRun] = useState(false);
  const [busyFactoryParse, setBusyFactoryParse] = useState(false);
  const [busyReconcile, setBusyReconcile] = useState(false);
  const [busyExport, setBusyExport] = useState(false);
  const [exportMenuOpen, setExportMenuOpen] = useState(false);
  const [notice, setNotice] = useState<{ type: 'info' | 'error' | 'success'; text: string } | null>(
    null
  );

  // Filters & Inspection
  const [filterTab, setFilterTab] = useState<DcFilterTab>('ALL');
  const [searchQuery, setSearchQuery] = useState('');
  const [factoryFilter, setFactoryFilter] = useState('ALL');
  const [pgFilter, setPgFilter] = useState('ALL');
  const [expandedRowIds, setExpandedRowIds] = useState<Record<string, boolean>>({});
  const [inspectedRow, setInspectedRow] = useState<DcReconciliationRow | null>(null);

  // Workbook grid viewer
  const [viewerFileId, setViewerFileId] = useState('');
  const [viewerSheetName, setViewerSheetName] = useState('');
  const [viewerHighlightRow, setViewerHighlightRow] = useState<number | null>(null);

  // Drag states
  const [factoryDragOver, setFactoryDragOver] = useState(false);
  const [sourceDragOver, setSourceDragOver] = useState(false);

  const factoryInputRef = useRef<HTMLInputElement | null>(null);
  const sourcePhotoInputRef = useRef<HTMLInputElement | null>(null);
  const sourceExcelInputRef = useRef<HTMLInputElement | null>(null);
  const resultsRef = useRef<HTMLElement | null>(null);
  const viewerRef = useRef<HTMLElement | null>(null);

  // Derived sections & sizes
  const allDetectedSections = useMemo(
    () => workbooks.flatMap((wb) => wb.sections),
    [workbooks]
  );

  const factorySizeColumns = useMemo(() => {
    const scope =
      selectedBlockIds.length > 0 ? new Set(selectedBlockIds) : null;
    const set = new Set<string>();
    for (const sec of allDetectedSections) {
      if (scope && !scope.has(sec.blockId)) continue;
      for (const s of sec.sizeColumns) set.add(s);
    }
    return Array.from(set);
  }, [allDetectedSections, selectedBlockIds]);

  const sourceSizeColumns = useMemo(() => {
    const set = new Set<string>(customSourceSizes);
    for (const r of sourceRecords) {
      for (const s of Object.keys(r.sizeQtys)) set.add(s);
    }
    return Array.from(set);
  }, [sourceRecords, customSourceSizes]);

  const effectiveSizeMappings = useMemo(
    () => suggestSizeMappings(factorySizeColumns, sourceSizeColumns, sizeMappings),
    [factorySizeColumns, sourceSizeColumns, sizeMappings]
  );

  const hasUnconfirmedSizeMappings = useMemo(
    () =>
      factorySizeColumns.length > 0 &&
      effectiveSizeMappings.some((m) => !m.confirmed),
    [factorySizeColumns.length, effectiveSizeMappings]
  );

  const activeViewerFile = useMemo(
    () => workbooks.find((w) => w.id === viewerFileId) || workbooks[0] || null,
    [workbooks, viewerFileId]
  );

  const activeViewerSheet = useMemo(() => {
    if (!activeViewerFile) return null;
    return (
      activeViewerFile.sheets.find((s) => s.sheetName === viewerSheetName) ||
      activeViewerFile.sheets[0] ||
      null
    );
  }, [activeViewerFile, viewerSheetName]);

  const filteredRows = useMemo(() => {
    if (!result) return [];
    return filterDcReconciliationRows(result.rows, {
      tab: filterTab,
      search: searchQuery,
      factoryFilter,
      pgFilter,
    });
  }, [result, filterTab, searchQuery, factoryFilter, pgFilter]);

  const distinctFactories = useMemo(
    () => Array.from(new Set(result?.rows.map((r) => r.factoryName) || [])),
    [result]
  );

  const distinctPgs = useMemo(
    () => Array.from(new Set(result?.rows.map((r) => r.pgNumber) || [])),
    [result]
  );

  // Sync section defaults when uploading or toggling sections
  const handleFactoryFilesSelected = useCallback(async (fileList: FileList | File[]) => {
    const files = Array.from(fileList).filter((f) => isSpreadsheetFileName(f.name));
    if (files.length === 0) {
      setNotice({
        type: 'error',
        text: 'Please upload valid .xlsx, .xls, .xlsm, or .csv Factory Summary workbooks.',
      });
      return;
    }

    setBusyFactoryParse(true);
    setNotice(null);
    try {
      const parsedList: FactoryDcWorkbook[] = [];
      for (const file of files) {
        const ab = await file.arrayBuffer();
        const id = `dc-wb-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
        const wb = await parseFactoryDcSummaryWorkbookBufferAsync(ab, file.name, id);
        parsedList.push(wb);
      }

      setWorkbooks((prev) => [...prev, ...parsedList]);
      const firstWb = parsedList[0];
      if (firstWb) {
        setViewerFileId((cur) => cur || firstWb.id);
        setViewerSheetName((cur) => cur || firstWb.sheets[0]?.sheetName || '');
      }
      setDirtySinceRun(true);
      const totalRows = parsedList.reduce((s, w) => s + w.totalRows, 0);
      const totalSecs = parsedList.reduce((s, w) => s + w.sections.length, 0);
      setNotice({
        type: 'success',
        text: `Loaded ${parsedList.length} Factory Summary workbook(s): detected ${totalSecs} Factory/PG# section(s) and ${totalRows.toLocaleString()} DC# rows.`,
      });
    } catch (err) {
      setNotice({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to parse Factory Summary workbook.',
      });
    } finally {
      setBusyFactoryParse(false);
    }
  }, []);

  const runOcrForDcImage = useCallback(
    async (imageItem: SourceDcImageFile) => {
      setSourceImages((prev) =>
        prev.map((img) =>
          img.id === imageItem.id ? { ...img, status: 'scanning', errorMessage: undefined } : img
        )
      );

      try {
        const prepared = await renderRotatedImageForOcr(
          imageItem.dataUrl,
          imageItem.mimeType,
          imageItem.rotationDeg
        );

        const res = await fetch(apiUrl('/api/po-matcher/extract-dc-image'), {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            imageBase64: prepared.base64,
            mimeType: prepared.mimeType,
          }),
        });

        const data = (await res.json()) as ExtractedDcImageApiPayload;
        if (!res.ok || !data.ok || !data.extraction) {
          throw new Error(data.error || 'AI Vision failed to extract DC# rows from screenshot.');
        }

        const ext = data.extraction;
        const yearHint = ext.yearHint || workbooks[0]?.yearHint || '';
        const newHeadings = Array.isArray(ext.sizeHeadings) ? ext.sizeHeadings : [];

        const newRows: SourceDcRecord[] = (ext.rows || []).map((row, idx) => {
          const factoryName = (row.factoryName || ext.factoryName || '').trim();
          const pgNumber = (row.pgNumber || ext.pgNumber || '').trim();
          const dcNumber = (row.dcNumber || '').trim();
          const dateInfo = normalizeReconcileDate(row.date || '', yearHint);
          const sizeQtys: Record<string, number> = {};
          for (const cell of row.cells || []) {
            if (!cell.size) continue;
            sizeQtys[cell.size.trim().toUpperCase()] = Math.max(0, Math.round(Number(cell.qty) || 0));
          }
          const computedTotal = Object.values(sizeQtys).reduce((s, v) => s + v, 0);
          return {
            id: `${imageItem.id}::ocr_${idx}_${Date.now()}`,
            sourceType: 'image',
            sourceLabel: `${imageItem.fileName} (OCR Row ${idx + 1})`,
            imageId: imageItem.id,
            factoryName,
            factoryNormalized: normalizeFactoryKey(factoryName),
            pgNumber,
            pgNormalized: normalizePgKey(pgNumber),
            dcNumber,
            dcNormalized: normalizeDcKey(dcNumber),
            rawDate: dateInfo.rawDate || row.date || '',
            dateIso: dateInfo.dateIso,
            monthDayKey: dateInfo.monthDayKey,
            dateDisplay: dateInfo.dateDisplay || row.date || '',
            dateAmbiguous: dateInfo.dateAmbiguous,
            sizeQtys,
            computedTotal,
            confidence: row.confidence || 'medium',
            needsReview: Boolean(row.needsReview) || row.confidence === 'low' || !dcNumber,
            uncertainReason: row.uncertainReason || '',
          };
        });

        if (newHeadings.length > 0) {
          setCustomSourceSizes((prev) => Array.from(new Set([...prev, ...newHeadings])));
        }

        setSourceRecords((prev) => [
          ...prev.filter((r) => r.imageId !== imageItem.id),
          ...newRows,
        ]);

        setSourceImages((prev) =>
          prev.map((img) =>
            img.id === imageItem.id
              ? {
                  ...img,
                  status: 'done',
                  detectedFactory: ext.factoryName || '',
                  detectedPg: ext.pgNumber || '',
                  detectedYearHint: ext.yearHint || '',
                  detectedSizeHeadings: newHeadings,
                  extractedCount: newRows.length,
                }
              : img
          )
        );
        setDirtySinceRun(true);

        const reviewCount = newRows.filter((r) => r.needsReview).length;
        setNotice({
          type: reviewCount > 0 ? 'info' : 'success',
          text:
            newRows.length > 0
              ? `Extracted ${newRows.length} DC# row(s) from ${imageItem.fileName}${
                  reviewCount > 0 ? ` (${reviewCount} flagged NEEDS REVIEW).` : '.'
                }`
              : `No structured DC# rows were detected in ${imageItem.fileName}. Try rotating or cropping.`,
        });
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'OCR error';
        setSourceImages((prev) =>
          prev.map((img) =>
            img.id === imageItem.id ? { ...img, status: 'error', errorMessage: msg } : img
          )
        );
        setNotice({ type: 'error', text: `${imageItem.fileName}: ${msg}` });
      }
    },
    [workbooks]
  );

  const handleSourceFilesSelected = useCallback(
    async (fileList: FileList | File[]) => {
      const files = Array.from(fileList);
      const excelFiles = files.filter((f) => isSpreadsheetFileName(f.name));
      const imageFiles = files.filter((f) => isImageFile(f));

      if (excelFiles.length === 0 && imageFiles.length === 0) {
        setNotice({
          type: 'error',
          text: 'Please upload Source Excel (.xlsx/.xls/.csv) or JPG/PNG/WebP screenshots.',
        });
        return;
      }

      if (excelFiles.length > 0) {
        try {
          const allParsed: SourceDcRecord[] = [];
          const sizeSet = new Set<string>();
          for (const file of excelFiles) {
            const ab = await file.arrayBuffer();
            const id = `dc-src-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
            const parsed = await parseSourceDcWorkbookBufferAsync(ab, file.name, id);
            allParsed.push(...parsed.records);
            for (const s of parsed.sizeColumns) sizeSet.add(s);
          }
          setCustomSourceSizes((prev) => Array.from(new Set([...prev, ...sizeSet])));
          setSourceRecords((prev) => [...prev, ...allParsed]);
          setDirtySinceRun(true);
          setNotice({
            type: 'success',
            text: `Loaded ${allParsed.length} Source DC# row(s) from ${excelFiles.length} Excel file(s).`,
          });
        } catch (err) {
          setNotice({
            type: 'error',
            text: err instanceof Error ? err.message : 'Failed to parse Source Excel file.',
          });
        }
      }

      for (const file of imageFiles) {
        try {
          const { dataUrl, mimeType } = await prepareImageDataUrlForOcr(file);
          const item: SourceDcImageFile = {
            id: `dc-img-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
            fileName: file.name,
            mimeType,
            dataUrl,
            rotationDeg: 0,
            zoom: 1,
            status: 'pending',
            detectedFactory: '',
            detectedPg: '',
            detectedYearHint: '',
            detectedSizeHeadings: [],
            extractedCount: 0,
          };
          setSourceImages((prev) => [...prev, item]);
          void runOcrForDcImage(item);
        } catch (err) {
          setNotice({
            type: 'error',
            text: err instanceof Error ? err.message : `Failed to read ${file.name}.`,
          });
        }
      }
    },
    [runOcrForDcImage]
  );

  const handleAddManualSourceRow = () => {
    const defaultSizes =
      sourceSizeColumns.length > 0
        ? sourceSizeColumns
        : factorySizeColumns.length > 0
          ? factorySizeColumns
          : ['XS-S', 'M-L', 'XL-XXL'];

    if (sourceSizeColumns.length === 0) {
      setCustomSourceSizes(defaultSizes);
    }

    const sizeQtys: Record<string, number> = {};
    for (const s of defaultSizes) sizeQtys[s] = 0;

    const firstSec = allDetectedSections[0];
    const row: SourceDcRecord = {
      id: `manual-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      sourceType: 'manual',
      sourceLabel: 'Manual Entry',
      factoryName: firstSec?.factoryName || '',
      factoryNormalized: firstSec?.factoryNormalized || '',
      pgNumber: firstSec?.pgNumber === 'Unspecified PG#' ? '' : firstSec?.pgNumber || '',
      pgNormalized: firstSec?.pgNormalized || '',
      dcNumber: '',
      dcNormalized: '',
      rawDate: '',
      dateIso: '',
      monthDayKey: '',
      dateDisplay: '',
      dateAmbiguous: false,
      sizeQtys,
      computedTotal: 0,
      confidence: 'high',
      needsReview: false,
    };
    setSourceRecords((prev) => [...prev, row]);
    setDirtySinceRun(true);
  };

  const handleUpdateSourceCell = (
    rowId: string,
    patch: Partial<SourceDcRecord>
  ) => {
    setSourceRecords((prev) =>
      prev.map((row) => {
        if (row.id !== rowId) return row;
        const next = { ...row, ...patch };
        if (patch.factoryName !== undefined) {
          next.factoryNormalized = normalizeFactoryKey(patch.factoryName);
        }
        if (patch.pgNumber !== undefined) {
          next.pgNormalized = normalizePgKey(patch.pgNumber);
        }
        if (patch.dcNumber !== undefined) {
          next.dcNormalized = normalizeDcKey(patch.dcNumber);
        }
        if (patch.rawDate !== undefined) {
          const d = normalizeReconcileDate(patch.rawDate, workbooks[0]?.yearHint || '');
          next.dateIso = d.dateIso;
          next.monthDayKey = d.monthDayKey;
          next.dateDisplay = d.dateDisplay || patch.rawDate;
          next.dateAmbiguous = d.dateAmbiguous;
        }
        next.computedTotal = Object.values(next.sizeQtys).reduce((s, v) => s + v, 0);
        return next;
      })
    );
    setDirtySinceRun(true);
  };

  const handleUpdateSourceSizeQty = (rowId: string, sizeKey: string, val: number) => {
    setSourceRecords((prev) =>
      prev.map((row) => {
        if (row.id !== rowId) return row;
        const sizeQtys = {
          ...row.sizeQtys,
          [sizeKey]: Math.max(0, Math.round(Number.isFinite(val) ? val : 0)),
        };
        const computedTotal = Object.values(sizeQtys).reduce((s, v) => s + v, 0);
        return { ...row, sizeQtys, computedTotal };
      })
    );
    setDirtySinceRun(true);
  };

  const handleLoadSample = () => {
    const sample = createSampleDcReconciliationBundle();
    setWorkbooks([sample.factoryWorkbook]);
    setSelectedBlockIds([]);
    setSourceImages([]);
    setSourceRecords(sample.sourceRecords);
    setCustomSourceSizes(['XS-S', 'M-L', 'XL-XXL']);
    setSizeMappings([]);
    setViewerFileId(sample.factoryWorkbook.id);
    setViewerSheetName(sample.factoryWorkbook.sheets[0]?.sheetName || '');
    setViewerHighlightRow(null);
    setFilterTab('ALL');
    setSearchQuery('');
    setFactoryFilter('ALL');
    setPgFilter('ALL');

    const res = runDcSizeReconciliation([sample.factoryWorkbook], sample.sourceRecords);
    setResult(res);
    setDirtySinceRun(false);
    setNotice({
      type: 'success',
      text: `Loaded sample multi-factory reconciliation (ALEX 9 PG#36635 & ALEX 3 PG#36640): ${res.summary.matchedCount} matched, ${res.summary.mismatchedCount} mismatched, ${res.summary.missingCount} missing, ${res.summary.duplicateDcCount} duplicate DC#.`,
    });
  };

  const handleClearAll = () => {
    setWorkbooks([]);
    setSelectedBlockIds([]);
    setSourceImages([]);
    setSourceRecords([]);
    setCustomSourceSizes([]);
    setSizeMappings([]);
    setResult(null);
    setDirtySinceRun(false);
    setExpandedRowIds({});
    setInspectedRow(null);
    setViewerFileId('');
    setViewerSheetName('');
    setViewerHighlightRow(null);
    setNotice({ type: 'info', text: 'Cleared DC# reconciliation workspace.' });
  };

  const handleRunReconciliation = () => {
    if (workbooks.length === 0) {
      setNotice({ type: 'error', text: 'Upload at least one Factory Summary Workbook first.' });
      return;
    }
    if (sourceRecords.length === 0) {
      setNotice({
        type: 'error',
        text: 'Add at least one Source Excel sheet, screenshot, or manual DC# row first.',
      });
      return;
    }

    setBusyReconcile(true);
    try {
      const res = runDcSizeReconciliation(workbooks, sourceRecords, {
        selectedBlockIds,
        sizeMappings: effectiveSizeMappings,
      });
      setResult(res);
      setSizeMappings(res.sizeMappings);
      setDirtySinceRun(false);
      setFilterTab('ALL');
      setNotice({
        type: res.summary.mismatchedCount > 0 || res.summary.missingCount > 0 ? 'info' : 'success',
        text: `Reconciliation complete: ${res.summary.matchedCount} matched, ${res.summary.mismatchedCount} mismatched, ${res.summary.missingCount} missing, net diff ${
          res.summary.grandTotalDiff > 0
            ? `+${res.summary.grandTotalDiff}`
            : res.summary.grandTotalDiff
        } pcs.`,
      });
      resultsRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    } finally {
      setBusyReconcile(false);
    }
  };

  const handleExport = async (scope: DcExportScope) => {
    if (!result) return;
    setExportMenuOpen(false);
    setBusyExport(true);
    try {
      await downloadDcReconciliationWorkbook(result, {
        scope,
        factoryFilter,
        pgFilter,
        dcFilter: searchQuery,
      });
      setNotice({ type: 'success', text: 'Excel reconciliation report downloaded.' });
    } catch (err) {
      setNotice({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to export Excel report.',
      });
    } finally {
      setBusyExport(false);
    }
  };

  const jumpToFactoryCell = (fileId: string, sheetName: string, rowNumber: number) => {
    setViewerFileId(fileId);
    setViewerSheetName(sheetName);
    setViewerHighlightRow(rowNumber - 1);
    setInspectedRow(null);
    window.setTimeout(() => {
      viewerRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 60);
  };

  const workflowStep = useMemo(() => {
    if (result && !dirtySinceRun) return 5;
    if (workbooks.length > 0 && sourceRecords.length > 0) return 4;
    if (workbooks.length > 0) return 2;
    return 1;
  }, [workbooks.length, sourceRecords.length, result, dirtySinceRun]);

  return (
    <div className="space-y-5 sm:space-y-6">
      {/* Feature Header & Primary Actions */}
      <section className="ct-surface rounded-2xl p-4 sm:p-5 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="space-y-1">
            <h2 className="font-display text-lg sm:text-xl font-bold text-slate-950 flex items-center gap-2">
              <GitCompare className="w-5 h-5 text-emerald-700 shrink-0" />
              <span>{copy.title}</span>
            </h2>
            <p className="text-xs sm:text-sm text-slate-600">{copy.subtitle}</p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleLoadSample}
              className="min-h-[42px] px-3.5 rounded-xl border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
            >
              <Sparkles className="w-3.5 h-3.5 text-emerald-700" />
              <span>{copy.loadSampleBtn}</span>
            </button>

            {(workbooks.length > 0 || sourceRecords.length > 0 || sourceImages.length > 0) && (
              <button
                type="button"
                onClick={handleClearAll}
                className="min-h-[42px] px-3 rounded-xl border border-slate-300 bg-white hover:bg-rose-50 hover:border-rose-300 text-slate-700 hover:text-rose-700 text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>Clear All</span>
              </button>
            )}

            {/* 6-Mode Export Dropdown */}
            <div className="relative">
              <button
                type="button"
                disabled={!result || busyExport}
                onClick={() => setExportMenuOpen((v) => !v)}
                className="min-h-[42px] px-3.5 rounded-xl bg-slate-900 hover:bg-slate-800 disabled:opacity-45 disabled:pointer-events-none text-white text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
              >
                {busyExport ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <Download className="w-4 h-4" />
                )}
                <span>{copy.exportMenuLabel}</span>
                <ChevronDown className="w-3.5 h-3.5 opacity-80" />
              </button>

              {exportMenuOpen && result && (
                <div
                  role="menu"
                  className="absolute right-0 mt-1.5 w-64 rounded-xl border border-slate-200 bg-white shadow-xl z-40 py-1.5 text-xs"
                >
                  {(
                    [
                      ['full', copy.exportFull],
                      ['mismatched', copy.exportMismatched],
                      ['matched', copy.exportMatched],
                      ['factory', copy.exportFactory],
                      ['pg', copy.exportPg],
                      ['dc_detailed', copy.exportDcDetailed],
                    ] as Array<[DcExportScope, string]>
                  ).map(([scope, label]) => (
                    <button
                      key={scope}
                      type="button"
                      onClick={() => void handleExport(scope)}
                      className="w-full text-left px-3.5 py-2.5 hover:bg-emerald-50 text-slate-800 font-medium flex items-center justify-between gap-2 cursor-pointer"
                    >
                      <span>{label}</span>
                      <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700 shrink-0" />
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>

        {/* Guided Workflow Step Indicator */}
        <div className="grid grid-cols-2 sm:grid-cols-5 gap-2 pt-2 border-t border-slate-200/80 text-[11px]">
          {[
            { num: 1, label: 'Upload Factory Summary' },
            { num: 2, label: 'Upload Source Excel / Photo' },
            { num: 3, label: 'Confirm Size Mapping' },
            { num: 4, label: 'Run Reconciliation' },
            { num: 5, label: 'Inspect & Export Excel' },
          ].map((step) => {
            const active = workflowStep >= step.num;
            return (
              <div
                key={step.num}
                className={`rounded-lg px-2.5 py-1.5 border font-semibold flex items-center gap-1.5 ${
                  active
                    ? 'border-emerald-200 bg-emerald-50/70 text-emerald-900'
                    : 'border-slate-200 bg-slate-50 text-slate-500'
                }`}
              >
                <span className="font-mono text-[10px] font-bold">{step.num}.</span>
                <span className="truncate">{step.label}</span>
              </div>
            );
          })}
        </div>
      </section>

      {/* Feedback Banner */}
      {notice && (
        <div
          role="status"
          className={`rounded-xl border px-4 py-3 text-xs sm:text-sm flex items-start justify-between gap-3 ${
            notice.type === 'error'
              ? 'border-rose-300 bg-rose-50 text-rose-900'
              : notice.type === 'success'
                ? 'border-emerald-300 bg-emerald-50 text-emerald-950'
                : 'border-cyan-200 bg-cyan-50/80 text-cyan-950'
          }`}
        >
          <div className="flex items-start gap-2.5">
            {notice.type === 'error' ? (
              <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
            ) : notice.type === 'success' ? (
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
            ) : (
              <Info className="w-4 h-4 text-cyan-700 shrink-0 mt-0.5" />
            )}
            <span>{notice.text}</span>
          </div>
          <button
            type="button"
            onClick={() => setNotice(null)}
            aria-label="Dismiss"
            className="p-1 rounded-lg hover:bg-black/5 cursor-pointer shrink-0"
          >
            <XCircle className="w-4 h-4 opacity-60" />
          </button>
        </div>
      )}

      {/* Dual Upload Grid */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-5 items-start">
        {/* STEP 1: FACTORY SUMMARY WORKBOOK */}
        <section className="ct-surface rounded-2xl p-4 sm:p-5 space-y-4">
          <div className="flex items-start justify-between gap-2">
            <div>
              <h3 className="font-display text-base sm:text-lg font-bold text-slate-950">
                {copy.stepFactoryTitle}
              </h3>
              <p className="text-xs text-slate-600 mt-0.5 leading-relaxed">{copy.stepFactoryHint}</p>
            </div>
            <span className="font-mono text-xs font-semibold text-emerald-800 tabular-nums whitespace-nowrap">
              {workbooks.length} file(s)
            </span>
          </div>

          <div
            onDragOver={(e) => {
              e.preventDefault();
              setFactoryDragOver(true);
            }}
            onDragLeave={() => setFactoryDragOver(false)}
            onDrop={(e) => {
              e.preventDefault();
              setFactoryDragOver(false);
              if (e.dataTransfer.files?.length) {
                void handleFactoryFilesSelected(e.dataTransfer.files);
              }
            }}
            className={`rounded-xl border-2 border-dashed p-4 text-center transition-colors ${
              factoryDragOver
                ? 'border-emerald-500 bg-emerald-50/70'
                : 'border-slate-300 bg-slate-50/60 hover:border-emerald-400'
            }`}
          >
            <FileSpreadsheet className="w-7 h-7 text-emerald-700 mx-auto mb-1.5" />
            <p className="text-xs sm:text-sm font-medium text-slate-700">{copy.stepFactoryDrop}</p>
            <p className="text-[11px] text-slate-500 mt-0.5">
              .xlsx · .xls · .xlsm · .csv · multi-factory &amp; merged headers supported
            </p>
            <input
              ref={factoryInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.xlsm,.csv"
              className="hidden"
              onChange={(e) => {
                if (e.target.files?.length) void handleFactoryFilesSelected(e.target.files);
                e.target.value = '';
              }}
            />
            <button
              type="button"
              disabled={busyFactoryParse}
              onClick={() => factoryInputRef.current?.click()}
              className="mt-3 min-h-[42px] px-4 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold inline-flex items-center gap-2 cursor-pointer"
            >
              {busyFactoryParse ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <Upload className="w-4 h-4" />
              )}
              <span>{copy.stepFactoryBtn}</span>
            </button>
          </div>

          {/* Uploaded Workbooks + Detected Factory/PG# Sections */}
          {workbooks.length > 0 && (
            <div className="space-y-3">
              <div className="space-y-2">
                {workbooks.map((wb) => (
                  <div
                    key={wb.id}
                    className="rounded-xl border border-slate-200 bg-white px-3 py-2.5 flex items-center justify-between gap-2"
                  >
                    <div className="min-w-0">
                      <div className="text-xs font-bold text-slate-900 truncate">{wb.fileName}</div>
                      <div className="text-[11px] font-mono text-slate-500 tabular-nums">
                        {wb.sections.length} section(s) · {wb.totalRows.toLocaleString()} DC# rows ·{' '}
                        {wb.totalQty.toLocaleString()} pcs · Sizes:{' '}
                        {wb.sizeColumns.join(', ') || 'Auto'}
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        title="Inspect Workbook Grid"
                        onClick={() => {
                          setViewerFileId(wb.id);
                          setViewerSheetName(wb.sheets[0]?.sheetName || '');
                          setViewerHighlightRow(null);
                          viewerRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
                        }}
                        className="min-h-[38px] min-w-[38px] rounded-lg border border-slate-200 bg-slate-50 hover:bg-emerald-50 text-slate-700 hover:text-emerald-800 inline-flex items-center justify-center cursor-pointer"
                      >
                        <Eye className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        title="Remove workbook"
                        onClick={() => {
                          setWorkbooks((prev) => prev.filter((item) => item.id !== wb.id));
                          setSelectedBlockIds((prev) =>
                            prev.filter((id) => !wb.sections.some((s) => s.blockId === id))
                          );
                          setDirtySinceRun(true);
                        }}
                        className="min-h-[38px] min-w-[38px] rounded-lg border border-slate-200 bg-white hover:bg-rose-50 text-slate-500 hover:text-rose-700 inline-flex items-center justify-center cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>

              {/* Factory & PG# Section Selector */}
              {allDetectedSections.length > 0 && (
                <div className="space-y-1.5">
                  <div className="flex items-center justify-between text-[11px] font-bold uppercase tracking-wider text-slate-600">
                    <span>{copy.sectionsDetectedTitle}</span>
                    {selectedBlockIds.length > 0 && (
                      <button
                        type="button"
                        onClick={() => {
                          setSelectedBlockIds([]);
                          setDirtySinceRun(true);
                        }}
                        className="text-emerald-700 hover:underline cursor-pointer normal-case font-semibold"
                      >
                        {copy.allSectionsOpt}
                      </button>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    {allDetectedSections.map((sec) => {
                      const active =
                        selectedBlockIds.length === 0 ||
                        selectedBlockIds.includes(sec.blockId);
                      return (
                        <button
                          key={sec.blockId}
                          type="button"
                          onClick={() => {
                            setSelectedBlockIds((prev) => {
                              if (prev.length === 0) return [sec.blockId];
                              if (prev.includes(sec.blockId)) {
                                return prev.filter((id) => id !== sec.blockId);
                              }
                              return [...prev, sec.blockId];
                            });
                            setDirtySinceRun(true);
                          }}
                          className={`rounded-lg border px-2.5 py-1.5 text-[11px] font-medium text-left cursor-pointer transition-colors ${
                            active
                              ? 'border-emerald-500 bg-emerald-50/90 text-emerald-950'
                              : 'border-slate-200 bg-slate-50 text-slate-500 hover:bg-white'
                          }`}
                        >
                          <span className="font-bold">{sec.factoryName}</span> ·{' '}
                          <span className="font-mono">{sec.pgNumber}</span> ·{' '}
                          <span className="font-mono tabular-nums">
                            {sec.rowCount} DCs ({sec.totalQty.toLocaleString()} pcs)
                          </span>
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>
          )}
        </section>

        {/* STEP 2: SOURCE DATA (EXCEL OR SCREENSHOTS) */}
        <section className="ct-surface rounded-2xl p-4 sm:p-5 space-y-4">
          <div className="flex items-start justify-between gap-2">
            <div>
              <h3 className="font-display text-base sm:text-lg font-bold text-slate-950">
                {copy.stepSourceTitle}
              </h3>
              <p className="text-xs text-slate-600 mt-0.5 leading-relaxed">{copy.stepSourceHint}</p>
            </div>
            <span className="font-mono text-xs font-semibold text-emerald-800 tabular-nums whitespace-nowrap">
              {sourceRecords.length} DC row(s)
            </span>
          </div>

          <div
            onDragOver={(e) => {
              e.preventDefault();
              setSourceDragOver(true);
            }}
            onDragLeave={() => setSourceDragOver(false)}
            onDrop={(e) => {
              e.preventDefault();
              setSourceDragOver(false);
              if (e.dataTransfer.files?.length) {
                void handleSourceFilesSelected(e.dataTransfer.files);
              }
            }}
            className={`rounded-xl border-2 border-dashed p-4 text-center transition-colors ${
              sourceDragOver
                ? 'border-cyan-500 bg-cyan-50/70'
                : 'border-slate-300 bg-slate-50/60 hover:border-cyan-400'
            }`}
          >
            <div className="flex items-center justify-center gap-2 mb-1.5">
              <Camera className="w-6 h-6 text-cyan-700" />
              <FileSpreadsheet className="w-6 h-6 text-emerald-700" />
            </div>
            <p className="text-xs sm:text-sm font-medium text-slate-700">{copy.stepSourceDrop}</p>
            <p className="text-[11px] text-slate-500 mt-0.5">
              AI Vision OCR extracts Factory, PG#, Date, DC#, and size-wise quantities with confidence flags
            </p>

            <input
              ref={sourcePhotoInputRef}
              type="file"
              multiple
              accept="image/jpeg,image/png,image/webp,.jpg,.jpeg,.png,.webp"
              className="hidden"
              onChange={(e) => {
                if (e.target.files?.length) void handleSourceFilesSelected(e.target.files);
                e.target.value = '';
              }}
            />
            <input
              ref={sourceExcelInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.xlsm,.csv"
              className="hidden"
              onChange={(e) => {
                if (e.target.files?.length) void handleSourceFilesSelected(e.target.files);
                e.target.value = '';
              }}
            />

            <div className="mt-3 flex flex-wrap items-center justify-center gap-2">
              <button
                type="button"
                onClick={() => sourcePhotoInputRef.current?.click()}
                className="min-h-[42px] px-3.5 rounded-xl bg-cyan-700 hover:bg-cyan-800 text-white text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer"
              >
                <ImageIcon className="w-4 h-4" />
                <span>{copy.stepSourcePhotoBtn}</span>
              </button>
              <button
                type="button"
                onClick={() => sourceExcelInputRef.current?.click()}
                className="min-h-[42px] px-3.5 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer"
              >
                <FileSpreadsheet className="w-4 h-4" />
                <span>{copy.stepSourceExcelBtn}</span>
              </button>
              <button
                type="button"
                onClick={handleAddManualSourceRow}
                className="min-h-[42px] px-3 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer"
              >
                <Plus className="w-4 h-4" />
                <span>{copy.addManualRowBtn}</span>
              </button>
            </div>
          </div>

          {/* Uploaded Source Screenshots Preview + Zoom/Rotate/Re-scan */}
          {sourceImages.length > 0 && (
            <div className="space-y-2.5">
              {sourceImages.map((img) => (
                <div
                  key={img.id}
                  className="rounded-xl border border-slate-200 bg-white p-3 space-y-2.5"
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="min-w-0">
                      <div className="text-xs font-bold text-slate-900 truncate">{img.fileName}</div>
                      <div className="text-[11px] font-mono text-slate-500">
                        {img.status === 'scanning'
                          ? 'Scanning with AI Vision...'
                          : img.status === 'done'
                            ? `${img.extractedCount} DC# rows · ${
                                img.detectedFactory || 'Auto Factory'
                              } · ${img.detectedPg || 'Auto PG#'}`
                            : img.status === 'error'
                              ? img.errorMessage || 'OCR failed'
                              : 'Queued'}
                      </div>
                    </div>

                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        title="Zoom Out"
                        onClick={() =>
                          setSourceImages((prev) =>
                            prev.map((i) =>
                              i.id === img.id ? { ...i, zoom: Math.max(0.75, i.zoom - 0.25) } : i
                            )
                          )
                        }
                        className="min-h-[34px] min-w-[34px] rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 inline-flex items-center justify-center cursor-pointer"
                      >
                        <ZoomOut className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        title="Zoom In"
                        onClick={() =>
                          setSourceImages((prev) =>
                            prev.map((i) =>
                              i.id === img.id ? { ...i, zoom: Math.min(2.5, i.zoom + 0.25) } : i
                            )
                          )
                        }
                        className="min-h-[34px] min-w-[34px] rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 inline-flex items-center justify-center cursor-pointer"
                      >
                        <ZoomIn className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        title="Rotate 90°"
                        onClick={() =>
                          setSourceImages((prev) =>
                            prev.map((i) =>
                              i.id === img.id ? { ...i, rotationDeg: (i.rotationDeg + 90) % 360 } : i
                            )
                          )
                        }
                        className="min-h-[34px] min-w-[34px] rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 inline-flex items-center justify-center cursor-pointer"
                      >
                        <RotateCw className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        disabled={img.status === 'scanning'}
                        onClick={() => void runOcrForDcImage(img)}
                        className="min-h-[34px] px-2.5 rounded-lg border border-cyan-300 bg-cyan-50 hover:bg-cyan-100 text-cyan-900 text-[11px] font-semibold inline-flex items-center gap-1 cursor-pointer"
                      >
                        <RefreshCw
                          className={`w-3.5 h-3.5 ${img.status === 'scanning' ? 'animate-spin' : ''}`}
                        />
                        <span>Re-scan</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setSourceImages((prev) => prev.filter((i) => i.id !== img.id));
                          setSourceRecords((prev) => prev.filter((r) => r.imageId !== img.id));
                          setDirtySinceRun(true);
                        }}
                        className="min-h-[34px] min-w-[34px] rounded-lg border border-slate-200 hover:bg-rose-50 text-slate-500 hover:text-rose-700 inline-flex items-center justify-center cursor-pointer"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>

                  <div className="max-h-52 overflow-auto rounded-lg border border-slate-200 bg-slate-900/5 p-2 flex items-center justify-center">
                    <img
                      src={img.dataUrl}
                      alt={img.fileName}
                      style={{
                        transform: `scale(${img.zoom}) rotate(${img.rotationDeg}deg)`,
                        transformOrigin: 'center center',
                      }}
                      className="max-h-44 w-auto object-contain transition-transform"
                    />
                  </div>
                </div>
              ))}
            </div>
          )}
        </section>
      </div>

      {/* Editable Source Records Review Table (ensures OCR/Excel review before reconciling) */}
      {sourceRecords.length > 0 && (
        <section className="ct-surface rounded-2xl p-4 sm:p-5 space-y-3">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <h3 className="font-display text-sm sm:text-base font-bold text-slate-950">
                Extracted &amp; Editable Source DC# Records ({sourceRecords.length})
              </h3>
              <p className="text-xs text-slate-600">
                Verify DC#, Date, Factory, PG#, and size quantities. Rows marked{' '}
                <span className="font-semibold text-amber-800">{copy.needsReviewBadge}</span> can be
                corrected inline before reconciling.
              </p>
            </div>
            <div className="flex items-center gap-1.5">
              <input
                type="text"
                value={newSizeInput}
                onChange={(e) => setNewSizeInput(e.target.value)}
                placeholder="Add size col (e.g. XL)"
                className="min-h-[36px] w-36 px-2.5 rounded-lg border border-slate-300 bg-white text-xs font-mono uppercase"
              />
              <button
                type="button"
                onClick={() => {
                  const sz = newSizeInput.trim().toUpperCase();
                  if (!sz) return;
                  setCustomSourceSizes((prev) => Array.from(new Set([...prev, sz])));
                  setNewSizeInput('');
                  setDirtySinceRun(true);
                }}
                className="min-h-[36px] px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-xs font-semibold cursor-pointer"
              >
                + Size
              </button>
            </div>
          </div>

          <div className="border border-slate-200 rounded-xl overflow-x-auto bg-white max-h-[340px]">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-900 text-white sticky top-0 z-10">
                <tr>
                  <th className="py-2.5 px-2.5 font-semibold">Factory</th>
                  <th className="py-2.5 px-2.5 font-semibold">PG#</th>
                  <th className="py-2.5 px-2.5 font-semibold">Date</th>
                  <th className="py-2.5 px-2.5 font-semibold">DC#</th>
                  {sourceSizeColumns.map((sz) => (
                    <th key={sz} className="py-2.5 px-2 font-semibold text-right font-mono">
                      {sz}
                    </th>
                  ))}
                  <th className="py-2.5 px-2.5 font-semibold text-right">Total</th>
                  <th className="py-2.5 px-2.5 font-semibold">Review</th>
                  <th className="py-2.5 px-2 font-semibold text-center">Del</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {sourceRecords.map((row) => (
                  <tr
                    key={row.id}
                    className={row.needsReview ? 'bg-amber-50/50' : 'hover:bg-slate-50'}
                  >
                    <td className="p-1.5">
                      <input
                        type="text"
                        value={row.factoryName}
                        placeholder="Auto"
                        onChange={(e) =>
                          handleUpdateSourceCell(row.id, { factoryName: e.target.value })
                        }
                        className="w-24 px-2 py-1 rounded border border-slate-200 bg-white text-xs font-semibold"
                      />
                    </td>
                    <td className="p-1.5">
                      <input
                        type="text"
                        value={row.pgNumber}
                        placeholder="Auto"
                        onChange={(e) =>
                          handleUpdateSourceCell(row.id, { pgNumber: e.target.value })
                        }
                        className="w-24 px-2 py-1 rounded border border-slate-200 bg-white text-xs font-mono"
                      />
                    </td>
                    <td className="p-1.5">
                      <input
                        type="text"
                        value={row.dateDisplay || row.rawDate}
                        placeholder="20-Oct-2026"
                        onChange={(e) =>
                          handleUpdateSourceCell(row.id, { rawDate: e.target.value })
                        }
                        className="w-28 px-2 py-1 rounded border border-slate-200 bg-white text-xs font-mono"
                      />
                    </td>
                    <td className="p-1.5">
                      <input
                        type="text"
                        value={row.dcNumber}
                        placeholder="#0031"
                        onChange={(e) =>
                          handleUpdateSourceCell(row.id, { dcNumber: e.target.value })
                        }
                        className="w-24 px-2 py-1 rounded border border-slate-200 bg-white text-xs font-mono font-bold"
                      />
                    </td>
                    {sourceSizeColumns.map((sz) => (
                      <td key={sz} className="p-1.5 text-right">
                        <input
                          type="number"
                          min={0}
                          value={row.sizeQtys[sz] ?? 0}
                          onChange={(e) =>
                            handleUpdateSourceSizeQty(row.id, sz, Number(e.target.value))
                          }
                          className="w-16 px-1.5 py-1 rounded border border-slate-200 bg-white text-xs font-mono text-right tabular-nums"
                        />
                      </td>
                    ))}
                    <td className="px-2.5 py-1.5 text-right font-mono font-bold tabular-nums text-slate-900">
                      {row.computedTotal.toLocaleString()}
                    </td>
                    <td className="px-2 py-1.5">
                      <button
                        type="button"
                        title={row.uncertainReason || 'Toggle review flag'}
                        onClick={() =>
                          handleUpdateSourceCell(row.id, {
                            needsReview: !row.needsReview,
                            confidence: !row.needsReview ? 'low' : 'high',
                          })
                        }
                        className={`px-2 py-1 rounded text-[11px] font-semibold whitespace-nowrap cursor-pointer ${
                          row.needsReview
                            ? 'bg-amber-100 text-amber-900 border border-amber-300'
                            : 'bg-emerald-50 text-emerald-800 border border-emerald-200'
                        }`}
                      >
                        {row.needsReview ? copy.needsReviewBadge : `Verified (${row.confidence})`}
                      </button>
                    </td>
                    <td className="px-2 py-1.5 text-center">
                      <button
                        type="button"
                        onClick={() => {
                          setSourceRecords((prev) => prev.filter((r) => r.id !== row.id));
                          setDirtySinceRun(true);
                        }}
                        className="p-1 rounded hover:bg-rose-50 text-slate-400 hover:text-rose-700 cursor-pointer"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {/* STEP 3: SIZE COLUMN ALIGNMENT & RUN RECONCILIATION */}
      {(factorySizeColumns.length > 0 || sourceSizeColumns.length > 0) && (
        <section className="ct-surface rounded-2xl p-4 sm:p-5 space-y-4">
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-3">
            <div>
              <h3 className="font-display text-sm sm:text-base font-bold text-slate-950">
                {copy.sizeMappingTitle}
              </h3>
              <p className="text-xs text-slate-600 mt-0.5">{copy.sizeMappingHint}</p>
            </div>

            <button
              type="button"
              disabled={busyReconcile}
              onClick={handleRunReconciliation}
              className="min-h-[46px] px-6 rounded-xl bg-gradient-to-r from-emerald-700 to-teal-600 hover:from-emerald-800 hover:to-teal-700 text-white text-xs sm:text-sm font-bold tracking-wide inline-flex items-center justify-center gap-2 shadow-sm cursor-pointer whitespace-nowrap"
            >
              {busyReconcile ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <Play className="w-4 h-4 fill-current" />
              )}
              <span>{result ? copy.rerunReconcileBtn : copy.runReconcileBtn}</span>
            </button>
          </div>

          {hasUnconfirmedSizeMappings && (
            <div className="rounded-xl border border-orange-300 bg-orange-50 px-3.5 py-2.5 text-xs text-orange-950 flex items-center gap-2">
              <AlertTriangle className="w-4 h-4 text-orange-700 shrink-0" />
              <span className="font-semibold">{copy.sizeMappingWarning}</span>
            </div>
          )}

          {effectiveSizeMappings.length > 0 && factorySizeColumns.length > 0 && (
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5">
              {effectiveSizeMappings.map((mapping) => (
                <div
                  key={mapping.sourceSize}
                  className={`rounded-xl border p-2.5 flex items-center justify-between gap-2 text-xs ${
                    mapping.confirmed
                      ? 'border-emerald-200 bg-emerald-50/50'
                      : 'border-orange-300 bg-orange-50/60'
                  }`}
                >
                  <div className="min-w-0">
                    <div className="text-[10px] uppercase tracking-wider text-slate-500 font-semibold">
                      Source Size
                    </div>
                    <div className="font-mono font-bold text-slate-900">{mapping.sourceSize}</div>
                  </div>
                  <span className="text-slate-400 font-mono">→</span>
                  <div className="flex items-center gap-1.5">
                    <select
                      value={mapping.factorySize || ''}
                      onChange={(e) => {
                        const target = e.target.value || null;
                        setSizeMappings((prev) => {
                          const next = prev.filter((p) => p.sourceSize !== mapping.sourceSize);
                          next.push({
                            sourceSize: mapping.sourceSize,
                            factorySize: target,
                            autoMatched: false,
                            confirmed: target !== null,
                            matchKind: target ? 'manual' : 'unmapped',
                          });
                          return next;
                        });
                        setDirtySinceRun(true);
                      }}
                      className="min-h-[34px] px-2 rounded-lg border border-slate-300 bg-white text-xs font-mono font-semibold"
                    >
                      <option value="">Keep Unmapped</option>
                      {factorySizeColumns.map((fs) => (
                        <option key={fs} value={fs}>
                          {fs}
                        </option>
                      ))}
                    </select>
                    {!mapping.confirmed && mapping.factorySize && (
                      <button
                        type="button"
                        onClick={() => {
                          setSizeMappings((prev) => {
                            const next = prev.filter((p) => p.sourceSize !== mapping.sourceSize);
                            next.push({
                              ...mapping,
                              confirmed: true,
                              matchKind: 'manual',
                            });
                            return next;
                          });
                          setDirtySinceRun(true);
                        }}
                        className="min-h-[34px] px-2 rounded-lg bg-emerald-700 text-white text-[11px] font-semibold cursor-pointer"
                      >
                        Confirm
                      </button>
                    )}
                  </div>
                </div>
              ))}
            </div>
          )}
        </section>
      )}

      {/* RECONCILIATION RESULTS DASHBOARD */}
      <section ref={resultsRef} className="ct-surface rounded-2xl p-4 sm:p-6 space-y-5">
        {!result ? (
          <div className="rounded-xl border border-dashed border-slate-300 bg-slate-50/70 p-8 text-center space-y-2">
            <GitCompare className="w-8 h-8 text-emerald-700 mx-auto" />
            <h3 className="font-display text-base font-bold text-slate-900">{copy.emptyTitle}</h3>
            <p className="text-xs sm:text-sm text-slate-600 max-w-xl mx-auto">{copy.emptyDesc}</p>
          </div>
        ) : (
          <>
            {/* 5 Top Summary KPI Cards */}
            <div className="grid grid-cols-2 md:grid-cols-5 gap-3">
              <div className="rounded-xl border border-slate-200 bg-white p-3.5">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  {copy.kpiTotalDcs}
                </div>
                <div className="font-mono text-2xl font-bold text-slate-950 tabular-nums mt-1">
                  {result.summary.totalDcRecords}
                </div>
              </div>
              <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 p-3.5">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-emerald-800">
                  {copy.kpiMatchedDcs}
                </div>
                <div className="font-mono text-2xl font-bold text-emerald-900 tabular-nums mt-1">
                  {result.summary.matchedCount}
                </div>
              </div>
              <div className="rounded-xl border border-rose-200 bg-rose-50/70 p-3.5">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-rose-800">
                  {copy.kpiMismatchedDcs}
                </div>
                <div className="font-mono text-2xl font-bold text-rose-900 tabular-nums mt-1">
                  {result.summary.mismatchedCount}
                </div>
              </div>
              <div className="rounded-xl border border-amber-300 bg-amber-50/70 p-3.5">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-amber-900">
                  {copy.kpiMissingDcs}
                </div>
                <div className="font-mono text-2xl font-bold text-amber-950 tabular-nums mt-1">
                  {result.summary.missingCount}
                </div>
              </div>
              <div
                className={`rounded-xl border p-3.5 col-span-2 md:col-span-1 ${
                  result.summary.grandTotalDiff === 0
                    ? 'border-emerald-200 bg-emerald-50/60'
                    : 'border-rose-300 bg-rose-50/70'
                }`}
              >
                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-700">
                  {copy.kpiTotalDiff}
                </div>
                <div
                  className={`font-mono text-2xl font-bold tabular-nums mt-1 ${
                    result.summary.grandTotalDiff === 0 ? 'text-emerald-900' : 'text-rose-900'
                  }`}
                >
                  {result.summary.grandTotalDiff > 0
                    ? `+${result.summary.grandTotalDiff.toLocaleString()}`
                    : result.summary.grandTotalDiff.toLocaleString()}
                </div>
              </div>
            </div>

            {/* Grand Totals Proof Strip */}
            <div className="rounded-xl border border-slate-200 bg-slate-50/90 px-4 py-3 flex flex-wrap items-center justify-between gap-3 text-xs">
              <div className="flex flex-wrap items-center gap-4 font-mono tabular-nums">
                <span>
                  Factory Grand Total:{' '}
                  <strong className="text-slate-950">
                    {result.summary.grandFactoryTotal.toLocaleString()} pcs
                  </strong>
                </span>
                <span>
                  Source Grand Total:{' '}
                  <strong className="text-slate-950">
                    {result.summary.grandSourceTotal.toLocaleString()} pcs
                  </strong>
                </span>
                <span>
                  Date Mismatches:{' '}
                  <strong className="text-amber-900">{result.summary.dateMismatchCount}</strong>
                </span>
                <span>
                  Duplicate DCs:{' '}
                  <strong className="text-orange-900">{result.summary.duplicateDcCount}</strong>
                </span>
              </div>

              <div className="inline-flex items-center gap-1.5 font-semibold text-emerald-800">
                <CopyCheck className="w-4 h-4" />
                <span>
                  {result.summary.totalsMathValid
                    ? 'Grand Totals Verified Against Row Sums'
                    : 'Check Total Variance'}
                </span>
              </div>
            </div>

            {/* Search & Filter Controls */}
            <div className="space-y-3">
              <div className="flex flex-col md:flex-row gap-2.5 items-stretch md:items-center justify-between">
                <div className="relative flex-1">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder={copy.searchPlaceholder}
                    className="min-h-[42px] w-full pl-9 pr-3 rounded-xl border border-slate-300 bg-white focus:border-emerald-500 focus:outline-none text-xs sm:text-sm"
                  />
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <Filter className="w-4 h-4 text-slate-400 hidden sm:block" />
                  <select
                    value={factoryFilter}
                    aria-label="Filter by factory"
                    onChange={(e) => setFactoryFilter(e.target.value)}
                    className="min-h-[42px] px-3 rounded-xl border border-slate-300 bg-white text-xs font-semibold text-slate-800"
                  >
                    <option value="ALL">All Factories</option>
                    {distinctFactories.map((fac) => (
                      <option key={fac} value={fac}>
                        {fac}
                      </option>
                    ))}
                  </select>

                  <select
                    value={pgFilter}
                    aria-label="Filter by PG#"
                    onChange={(e) => setPgFilter(e.target.value)}
                    className="min-h-[42px] px-3 rounded-xl border border-slate-300 bg-white text-xs font-semibold text-slate-800 font-mono"
                  >
                    <option value="ALL">All PG#s</option>
                    {distinctPgs.map((pg) => (
                      <option key={pg} value={pg}>
                        {pg}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              {/* Filter Tabs */}
              <div className="flex items-center gap-1.5 overflow-x-auto pb-1">
                {(
                  [
                    ['ALL', copy.filterAll, result.rows.length],
                    ['MATCHED', copy.filterMatched, result.summary.matchedCount],
                    ['MISMATCHED', copy.filterMismatched, result.summary.mismatchedCount],
                    ['MISSING', copy.filterMissing, result.summary.missingCount],
                    ['DATE_MISMATCH', copy.filterDateMismatch, result.summary.dateMismatchCount],
                    ['DUPLICATE_DC', copy.filterDuplicateDc, result.summary.duplicateDcCount],
                  ] as Array<[DcFilterTab, string, number]>
                ).map(([tab, label, count]) => (
                  <button
                    key={tab}
                    type="button"
                    onClick={() => setFilterTab(tab)}
                    className={`min-h-[38px] px-3 rounded-xl border text-xs font-semibold whitespace-nowrap shrink-0 inline-flex items-center gap-1.5 cursor-pointer transition-colors ${
                      filterTab === tab
                        ? 'border-emerald-600 bg-emerald-700 text-white'
                        : 'border-slate-200 bg-white text-slate-700 hover:border-emerald-400'
                    }`}
                  >
                    <span>{label}</span>
                    <span className="font-mono tabular-nums opacity-85">({count})</span>
                  </button>
                ))}
              </div>
            </div>

            {/* Expandable DC# Comparison Table */}
            <div className="border border-slate-200 rounded-xl overflow-hidden bg-white">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-900 text-white">
                    <tr>
                      <th className="py-3 px-2.5 w-9" aria-label="Expand" />
                      <th className="py-3 px-3 font-semibold">Factory &amp; PG#</th>
                      <th className="py-3 px-3 font-semibold">DC#</th>
                      <th className="py-3 px-3 font-semibold">Date (Fac / Src)</th>
                      {result.activeSizeColumns.map((sz) => (
                        <th key={sz} className="py-3 px-2.5 font-semibold text-right font-mono">
                          {sz}
                        </th>
                      ))}
                      <th className="py-3 px-3 font-semibold text-right">Factory / Source</th>
                      <th className="py-3 px-3 font-semibold text-right">Diff</th>
                      <th className="py-3 px-3 font-semibold">Status</th>
                      <th className="py-3 px-3 font-semibold text-right">Evidence</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {filteredRows.length === 0 ? (
                      <tr>
                        <td
                          colSpan={8 + result.activeSizeColumns.length}
                          className="py-8 text-center text-slate-500"
                        >
                          No DC# records match the current search or filter.
                        </td>
                      </tr>
                    ) : (
                      filteredRows.map((row) => {
                        const expanded = Boolean(expandedRowIds[row.id]);
                        const meta = getStatusBadgeMeta(row.overallStatus);
                        return (
                          <Fragment key={row.id}>
                            <tr className={`transition-colors ${meta.rowTint}`}>
                              <td className="py-2.5 px-2.5 align-top">
                                <button
                                  type="button"
                                  onClick={() =>
                                    setExpandedRowIds((prev) => ({
                                      ...prev,
                                      [row.id]: !prev[row.id],
                                    }))
                                  }
                                  aria-label={expanded ? 'Collapse row' : 'Expand size breakdown'}
                                  className="p-1 rounded hover:bg-black/5 cursor-pointer"
                                >
                                  {expanded ? (
                                    <ChevronDown className="w-4 h-4 text-slate-700" />
                                  ) : (
                                    <ChevronRight className="w-4 h-4 text-slate-500" />
                                  )}
                                </button>
                              </td>
                              <td className="py-2.5 px-3 align-top">
                                <div className="font-display font-bold text-slate-950">
                                  {row.factoryName}
                                </div>
                                <div className="font-mono text-[11px] text-slate-600">
                                  {row.pgNumber}
                                </div>
                              </td>
                              <td className="py-2.5 px-3 align-top font-mono font-bold text-slate-950">
                                <div>{row.dcNumber}</div>
                                {row.duplicateCountFactory > 1 && (
                                  <div className="text-[10px] font-semibold text-orange-800">
                                    {row.duplicateCountFactory}× in Factory
                                  </div>
                                )}
                              </td>
                              <td className="py-2.5 px-3 align-top font-mono tabular-nums">
                                <div className="text-slate-900">
                                  {row.factoryDateDisplay || '—'}
                                </div>
                                {(!row.dateMatch || row.missingSide === 'factory') && (
                                  <div className="text-[11px] text-amber-800 font-semibold">
                                    Src: {row.sourceDateDisplay || '—'}
                                  </div>
                                )}
                              </td>
                              {result.activeSizeColumns.map((sz) => {
                                const cmp = row.sizeComparisons.find((c) => c.sizeKey === sz);
                                const isBad = cmp?.status === 'MISMATCHED';
                                return (
                                  <td
                                    key={sz}
                                    onClick={() => isBad && setInspectedRow(row)}
                                    className={`py-2.5 px-2.5 align-top text-right font-mono tabular-nums ${
                                      isBad
                                        ? 'bg-rose-100/90 text-rose-950 font-bold cursor-pointer'
                                        : 'text-slate-700'
                                    }`}
                                  >
                                    <div>
                                      {cmp?.factoryQty ?? '—'}/{cmp?.sourceQty ?? '—'}
                                    </div>
                                    {cmp && cmp.diff !== null && cmp.diff !== 0 && (
                                      <div className="text-[10px] font-bold">
                                        ({cmp.diff > 0 ? `+${cmp.diff}` : cmp.diff})
                                      </div>
                                    )}
                                  </td>
                                );
                              })}
                              <td className="py-2.5 px-3 align-top text-right font-mono tabular-nums">
                                <div className="font-bold text-slate-950">
                                  {row.factoryTotal.toLocaleString()}
                                </div>
                                <div className="text-[11px] text-slate-500">
                                  Src: {row.sourceTotal.toLocaleString()}
                                </div>
                              </td>
                              <td
                                className={`py-2.5 px-3 align-top text-right font-mono font-bold tabular-nums ${
                                  row.totalDiff === 0 ? 'text-emerald-800' : 'text-rose-800'
                                }`}
                              >
                                {row.totalDiff > 0 ? `+${row.totalDiff}` : row.totalDiff}
                              </td>
                              <td className="py-2.5 px-3 align-top whitespace-nowrap">
                                <button
                                  type="button"
                                  onClick={() => setInspectedRow(row)}
                                  className={`inline-flex items-center gap-1 rounded-md px-2 py-1 text-[11px] font-semibold cursor-pointer ${meta.classes}`}
                                >
                                  {row.overallStatus === 'MATCHED' ? (
                                    <CheckCircle2 className="w-3.5 h-3.5" />
                                  ) : row.overallStatus === 'MISMATCHED' ? (
                                    <AlertCircle className="w-3.5 h-3.5" />
                                  ) : (
                                    <AlertTriangle className="w-3.5 h-3.5" />
                                  )}
                                  <span>{meta.label}</span>
                                </button>
                                {row.discrepancyTypes
                                  .filter((t) => t !== 'SIZE_QTY_MISMATCH')
                                  .map((t) => (
                                    <div
                                      key={t}
                                      className="text-[10px] font-mono text-slate-600 mt-0.5"
                                    >
                                      {t}
                                    </div>
                                  ))}
                              </td>
                              <td className="py-2.5 px-3 align-top text-right">
                                <button
                                  type="button"
                                  onClick={() => setInspectedRow(row)}
                                  className="min-h-[34px] px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-emerald-50 hover:border-emerald-400 text-[11px] font-semibold text-slate-800 inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
                                >
                                  <Eye className="w-3.5 h-3.5 text-emerald-700" />
                                  <span>Inspect</span>
                                </button>
                              </td>
                            </tr>

                            {/* Expandable Size-by-Size Detail Matrix */}
                            {expanded && (
                              <tr className="bg-slate-50/90">
                                <td colSpan={8 + result.activeSizeColumns.length} className="p-3.5">
                                  <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2.5">
                                    <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                                      <span className="font-bold text-slate-900">
                                        Size-Wise Breakdown · {row.factoryName} · {row.pgNumber} ·{' '}
                                        {row.dcNumber}
                                      </span>
                                      <button
                                        type="button"
                                        onClick={() => setInspectedRow(row)}
                                        className="text-emerald-700 font-semibold hover:underline cursor-pointer"
                                      >
                                        Open Cell &amp; Image Evidence →
                                      </button>
                                    </div>

                                    <div className="overflow-x-auto">
                                      <table className="w-full text-left border-collapse text-xs">
                                        <thead>
                                          <tr className="border-b border-slate-200 text-slate-600">
                                            <th className="py-1.5 px-2">Size</th>
                                            <th className="py-1.5 px-2 text-right">Factory Qty</th>
                                            <th className="py-1.5 px-2 text-right">Source Qty</th>
                                            <th className="py-1.5 px-2 text-right">Diff</th>
                                            <th className="py-1.5 px-2">Status</th>
                                            <th className="py-1.5 px-2">Factory Cell</th>
                                            <th className="py-1.5 px-2">Source Ref</th>
                                          </tr>
                                        </thead>
                                        <tbody className="divide-y divide-slate-100 font-mono tabular-nums">
                                          {row.sizeComparisons.map((cmp) => (
                                            <tr
                                              key={cmp.sizeKey}
                                              className={
                                                cmp.status === 'MISMATCHED' ? 'bg-rose-50/70' : ''
                                              }
                                            >
                                              <td className="py-1.5 px-2 font-bold">
                                                {cmp.sizeKey}
                                              </td>
                                              <td className="py-1.5 px-2 text-right">
                                                {cmp.factoryQty ?? '—'}
                                              </td>
                                              <td className="py-1.5 px-2 text-right">
                                                {cmp.sourceQty ?? '—'}
                                              </td>
                                              <td
                                                className={`py-1.5 px-2 text-right font-bold ${
                                                  cmp.diff === 0
                                                    ? 'text-emerald-800'
                                                    : 'text-rose-800'
                                                }`}
                                              >
                                                {cmp.diff === null
                                                  ? '—'
                                                  : cmp.diff > 0
                                                    ? `+${cmp.diff}`
                                                    : cmp.diff}
                                              </td>
                                              <td className="py-1.5 px-2">{cmp.status}</td>
                                              <td className="py-1.5 px-2 text-slate-600">
                                                {cmp.factoryCellRef || '—'}
                                              </td>
                                              <td className="py-1.5 px-2 text-slate-600">
                                                {cmp.sourceCellRef || '—'}
                                              </td>
                                            </tr>
                                          ))}
                                        </tbody>
                                      </table>
                                    </div>
                                  </div>
                                </td>
                              </tr>
                            )}
                          </Fragment>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </>
        )}
      </section>

      {/* WORKBOOK CELL VIEWER */}
      <section ref={viewerRef} className="ct-surface rounded-2xl p-4 sm:p-6 space-y-4">
        <div>
          <h3 className="font-display text-base sm:text-lg font-bold text-slate-950">
            Factory Summary Workbook Cell Viewer
          </h3>
          <p className="text-xs text-slate-600">
            Inspect raw Excel coordinates (Column letter + Row number) to verify exact DC# and size
            cells.
          </p>
        </div>

        {workbooks.length === 0 ? (
          <div className="rounded-xl border border-dashed border-slate-300 bg-slate-50/70 p-6 text-center text-xs text-slate-500">
            Upload a Factory Summary Workbook above to inspect its raw grid and cell references.
          </div>
        ) : (
          <div className="space-y-3">
            <div className="flex items-center gap-2 overflow-x-auto pb-1">
              {workbooks.map((wb) => (
                <button
                  key={wb.id}
                  type="button"
                  onClick={() => {
                    setViewerFileId(wb.id);
                    setViewerSheetName(wb.sheets[0]?.sheetName || '');
                    setViewerHighlightRow(null);
                  }}
                  className={`min-h-[38px] px-3 rounded-xl border text-xs font-semibold whitespace-nowrap cursor-pointer ${
                    activeViewerFile?.id === wb.id
                      ? 'border-emerald-600 bg-emerald-700 text-white'
                      : 'border-slate-200 bg-white text-slate-700 hover:border-emerald-400'
                  }`}
                >
                  {wb.fileName}
                </button>
              ))}
            </div>

            {activeViewerFile && (
              <div className="flex items-center gap-1.5 overflow-x-auto pb-1">
                {activeViewerFile.sheets.map((s) => (
                  <button
                    key={s.sheetName}
                    type="button"
                    onClick={() => {
                      setViewerSheetName(s.sheetName);
                      setViewerHighlightRow(null);
                    }}
                    className={`min-h-[36px] px-3 rounded-lg border text-xs font-mono font-semibold whitespace-nowrap cursor-pointer ${
                      activeViewerSheet?.sheetName === s.sheetName
                        ? 'border-cyan-600 bg-cyan-50 text-cyan-950'
                        : 'border-slate-200 bg-slate-50 text-slate-600'
                    }`}
                  >
                    {s.sheetName} ({s.rows.length})
                  </button>
                ))}
              </div>
            )}

            {activeViewerSheet && (
              <div className="border border-slate-200 rounded-xl overflow-auto max-h-[380px] bg-white">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-900 text-white sticky top-0 z-10 font-mono">
                    <tr>
                      <th className="py-2 px-2.5 w-10">#</th>
                      {(activeViewerSheet.rawRows[0] || []).map((_, cIdx) => (
                        <th key={cIdx} className="py-2 px-3">
                          {toExcelColName(cIdx)}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {activeViewerSheet.rawRows.map((cells, rIdx) => {
                      const isHl = viewerHighlightRow === rIdx;
                      return (
                        <tr
                          key={rIdx}
                          className={
                            isHl
                              ? 'bg-emerald-100 ring-2 ring-inset ring-emerald-600 font-semibold text-emerald-950'
                              : 'border-t border-slate-100 hover:bg-slate-50'
                          }
                        >
                          <td className="py-1.5 px-2.5 font-mono text-[11px] text-slate-400 bg-slate-50">
                            {rIdx + 1}
                          </td>
                          {cells.map((cell, cIdx) => (
                            <td
                              key={cIdx}
                              className="py-1.5 px-3 whitespace-nowrap font-mono tabular-nums"
                            >
                              {cell || '—'}
                            </td>
                          ))}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </section>

      {/* DRILL-DOWN EVIDENCE MODAL */}
      {inspectedRow && (
        <div
          role="dialog"
          aria-modal="true"
          className="fixed inset-0 z-50 bg-slate-950/50 backdrop-blur-xs flex items-center justify-center p-3 sm:p-6"
        >
          <div className="bg-white rounded-2xl border border-slate-200 shadow-2xl max-w-3xl w-full max-h-[88vh] overflow-y-auto p-5 space-y-4">
            <div className="flex items-start justify-between gap-3 border-b border-slate-200 pb-3">
              <div>
                <h4 className="font-display text-lg font-bold text-slate-950">
                  Discrepancy &amp; Evidence · {inspectedRow.factoryName} · {inspectedRow.pgNumber} ·{' '}
                  <span className="font-mono">{inspectedRow.dcNumber}</span>
                </h4>
                <p className="text-xs text-slate-600 mt-0.5">
                  Factory Date: {inspectedRow.factoryDateDisplay || '—'} · Source Date:{' '}
                  {inspectedRow.sourceDateDisplay || '—'} · Total Diff:{' '}
                  <strong className="font-mono">
                    {inspectedRow.totalDiff > 0
                      ? `+${inspectedRow.totalDiff}`
                      : inspectedRow.totalDiff}
                  </strong>
                </p>
              </div>
              <button
                type="button"
                onClick={() => setInspectedRow(null)}
                className="min-h-[38px] min-w-[38px] rounded-lg border border-slate-200 hover:bg-slate-100 inline-flex items-center justify-center cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {inspectedRow.discrepancies.length > 0 && (
              <div className="space-y-2">
                <div className="text-xs font-bold uppercase tracking-wider text-slate-600">
                  Identified Discrepancies
                </div>
                {inspectedRow.discrepancies.map((d) => (
                  <div
                    key={d.id}
                    className={`rounded-xl border p-3 text-xs ${
                      d.severity === 'error'
                        ? 'border-rose-200 bg-rose-50 text-rose-950'
                        : d.severity === 'warning'
                          ? 'border-amber-200 bg-amber-50 text-amber-950'
                          : 'border-slate-200 bg-slate-50 text-slate-900'
                    }`}
                  >
                    <div className="font-mono font-bold text-[11px]">{d.type}</div>
                    <div className="mt-0.5">{d.message}</div>
                  </div>
                ))}
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
              <div className="rounded-xl border border-slate-200 p-3 space-y-2">
                <div className="font-bold text-slate-900">Factory Summary Evidence</div>
                {inspectedRow.factoryMatchedRows.length === 0 ? (
                  <div className="text-amber-800">Not found in Factory Summary Workbook.</div>
                ) : (
                  inspectedRow.factoryMatchedRows.map((fr) => (
                    <div
                      key={fr.id}
                      className="rounded-lg bg-slate-50 p-2 space-y-1 font-mono text-[11px]"
                    >
                      <div className="font-semibold text-slate-900">
                        {fr.fileName} · {fr.sheetName} (Row {fr.rowNumber})
                      </div>
                      <div>
                        DC Cell: {fr.dcCellRef} · Date Cell: {fr.dateCellRef || '—'} · Total:{' '}
                        {fr.computedTotal}
                      </div>
                      <button
                        type="button"
                        onClick={() => jumpToFactoryCell(fr.fileId, fr.sheetName, fr.rowNumber)}
                        className="text-emerald-700 font-sans font-semibold hover:underline cursor-pointer"
                      >
                        Jump to Sheet Cell Row {fr.rowNumber} →
                      </button>
                    </div>
                  ))
                )}
              </div>

              <div className="rounded-xl border border-slate-200 p-3 space-y-2">
                <div className="font-bold text-slate-900">Source Evidence</div>
                {inspectedRow.sourceMatchedRows.length === 0 ? (
                  <div className="text-amber-800">Not found in Source Excel/Screenshot.</div>
                ) : (
                  inspectedRow.sourceMatchedRows.map((sr) => {
                    const img = sr.imageId
                      ? sourceImages.find((i) => i.id === sr.imageId)
                      : null;
                    return (
                      <div key={sr.id} className="rounded-lg bg-slate-50 p-2 space-y-1.5 text-[11px]">
                        <div className="font-mono font-semibold text-slate-900">
                          {sr.sourceLabel}
                        </div>
                        <div className="font-mono">
                          Total: {sr.computedTotal} · Confidence: {sr.confidence}
                        </div>
                        {img && (
                          <img
                            src={img.dataUrl}
                            alt={img.fileName}
                            className="max-h-40 w-auto rounded border border-slate-200 object-contain"
                          />
                        )}
                      </div>
                    );
                  })
                )}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
