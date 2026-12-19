import { useMemo, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  ClipboardList,
  Clock,
  FileSpreadsheet,
  Lock,
  PackageCheck,
  PackageX,
  Pencil,
  RefreshCw,
  RotateCcw,
  Search,
  Send,
  Trash2,
  X,
} from 'lucide-react';
import { ALLOWED_FACTORIES, formatDisplayDate, type FactoryName } from '../shared/plannerTypes.ts';
import {
  FO_FOLLOWUP_CATEGORIES,
  FO_FOLLOWUP_MATERIAL_STATUSES,
  FO_FOLLOWUP_RELEASE_STATUSES,
  combineFoFollowupRemarks,
  computeFoFollowupSummaryStats,
  type FoFollowupCategory,
  type FoFollowupMaterialStatus,
  type FoFollowupRecord,
  type FoFollowupReleaseStatus,
  type FoFollowupUpdateInput,
} from '../shared/foFollowupTypes.ts';
import {
  createFoFollowupWorkbookBlob,
  triggerXlsxBlobDownload,
} from '../lib/clientXlsxDownload.ts';

interface FoFollowupViewProps {
  items: FoFollowupRecord[];
  loading: boolean;
  error: string | null;
  referenceDateIso: string;
  selectedFactoryScope?: FactoryName | 'ALL';
  readOnly?: boolean;
  onRefresh: () => void;
  onUpdateItem: (
    id: string,
    patch: FoFollowupUpdateInput
  ) => Promise<{ ok: boolean; error?: string }>;
  onDeleteItem: (id: string) => Promise<{ ok: boolean; error?: string }>;
}

function getMaterialSelectClasses(status: FoFollowupMaterialStatus): string {
  if (status === 'Fully Received') {
    return 'bg-emerald-50 text-emerald-800 border-emerald-300 focus:border-emerald-500';
  }
  if (status === 'Partially Received') {
    return 'bg-amber-50 text-amber-800 border-amber-300 focus:border-amber-500';
  }
  return 'bg-red-50 text-red-700 border-red-300 focus:border-red-500';
}

function getReleaseSelectClasses(status: FoFollowupReleaseStatus): string {
  if (status === 'Fully Released') {
    return 'bg-emerald-50 text-emerald-800 border-emerald-300 focus:border-emerald-500';
  }
  if (status === 'Partially Released') {
    return 'bg-amber-50 text-amber-800 border-amber-300 focus:border-amber-500';
  }
  return 'bg-red-50 text-red-700 border-red-300 focus:border-red-500';
}

function formatUpdatedDateTime(iso: string | null | undefined): string {
  if (!iso) return '—';
  const datePart = iso.slice(0, 10);
  const timePart = iso.length >= 16 ? iso.slice(11, 16) : '';
  return timePart ? `${formatDisplayDate(datePart)} ${timePart}` : formatDisplayDate(datePart);
}

export function FoFollowupView({
  items,
  loading,
  error,
  referenceDateIso,
  selectedFactoryScope = 'ALL',
  readOnly = false,
  onRefresh,
  onUpdateItem,
  onDeleteItem,
}: FoFollowupViewProps) {
  const [factoryFilter, setFactoryFilter] = useState<string>(selectedFactoryScope || 'ALL');
  const [categoryFilter, setCategoryFilter] = useState<string>('ALL');
  const [lineFilter, setLineFilter] = useState<string>('ALL');
  const [pgFilter, setPgFilter] = useState('');
  const [styleFilter, setStyleFilter] = useState('');
  const [materialStatusFilter, setMaterialStatusFilter] = useState<string>('ALL');
  const [releaseStatusFilter, setReleaseStatusFilter] = useState<string>('ALL');
  const [searchQuery, setSearchQuery] = useState('');

  const [busyId, setBusyId] = useState<string | null>(null);
  const [feedback, setFeedback] = useState<{ ok: boolean; text: string } | null>(null);
  const [exportingXlsx, setExportingXlsx] = useState(false);

  // Edit modal state
  const [editingItem, setEditingItem] = useState<FoFollowupRecord | null>(null);
  const [draftCategory, setDraftCategory] = useState<FoFollowupCategory>(
    'Production Trims / Accessories'
  );
  const [draftMaterialStatus, setDraftMaterialStatus] =
    useState<FoFollowupMaterialStatus>('Not Received');
  const [draftMaterialDate, setDraftMaterialDate] = useState('');
  const [draftMaterialRemarks, setDraftMaterialRemarks] = useState('');
  const [draftReleaseStatus, setDraftReleaseStatus] =
    useState<FoFollowupReleaseStatus>('Not Released');
  const [draftReleaseDate, setDraftReleaseDate] = useState('');
  const [draftMerchandiserRemarks, setDraftMerchandiserRemarks] = useState('');
  const [draftGeneralRemarks, setDraftGeneralRemarks] = useState('');
  const [savingEdit, setSavingEdit] = useState(false);
  const [editError, setEditError] = useState<string | null>(null);

  // Inline delete confirmation modal state
  const [confirmDeleteItem, setConfirmDeleteItem] = useState<FoFollowupRecord | null>(null);
  const [deleting, setDeleting] = useState(false);

  const availableLines = useMemo(() => {
    const set = new Set<string>();
    for (const item of items) {
      if (factoryFilter !== 'ALL' && item.factory !== factoryFilter) continue;
      if (item.line) set.add(item.line);
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  }, [items, factoryFilter]);

  const filteredItems = useMemo(() => {
    const pgNeedle = pgFilter.trim().toLowerCase();
    const styleNeedle = styleFilter.trim().toLowerCase();
    const q = searchQuery.trim().toLowerCase();

    return items.filter((item) => {
      if (factoryFilter !== 'ALL' && item.factory !== factoryFilter) return false;
      if (categoryFilter !== 'ALL' && item.category !== categoryFilter) return false;
      if (lineFilter !== 'ALL' && item.line !== lineFilter) return false;
      if (materialStatusFilter !== 'ALL' && item.materialStatus !== materialStatusFilter) {
        return false;
      }
      if (releaseStatusFilter !== 'ALL' && item.foReleaseStatus !== releaseStatusFilter) {
        return false;
      }
      if (pgNeedle && !item.pgNumber.toLowerCase().includes(pgNeedle)) return false;
      if (styleNeedle && !item.style.toLowerCase().includes(styleNeedle)) return false;
      if (q) {
        const hay = [
          item.factory,
          item.line,
          item.pgNumber,
          item.style,
          item.category,
          item.orderStage,
          item.materialStatus,
          item.foReleaseStatus,
          item.materialRemarks,
          item.merchandiserRemarks,
          item.generalRemarks,
        ]
          .join(' ')
          .toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [
    items,
    factoryFilter,
    categoryFilter,
    lineFilter,
    materialStatusFilter,
    releaseStatusFilter,
    pgFilter,
    styleFilter,
    searchQuery,
  ]);

  const stats = useMemo(() => computeFoFollowupSummaryStats(filteredItems), [filteredItems]);
  const totalIssueQty = useMemo(
    () =>
      filteredItems.reduce(
        (sum, r) => sum + (typeof r.issueQty === 'number' ? r.issueQty : 0),
        0
      ),
    [filteredItems]
  );

  const hasActiveFilters =
    factoryFilter !== 'ALL' ||
    categoryFilter !== 'ALL' ||
    lineFilter !== 'ALL' ||
    materialStatusFilter !== 'ALL' ||
    releaseStatusFilter !== 'ALL' ||
    Boolean(pgFilter.trim()) ||
    Boolean(styleFilter.trim()) ||
    Boolean(searchQuery.trim());

  const handleResetFilters = () => {
    setFactoryFilter('ALL');
    setCategoryFilter('ALL');
    setLineFilter('ALL');
    setPgFilter('');
    setStyleFilter('');
    setMaterialStatusFilter('ALL');
    setReleaseStatusFilter('ALL');
    setSearchQuery('');
  };

  const openEditModal = (item: FoFollowupRecord) => {
    setEditingItem(item);
    setDraftCategory(item.category);
    setDraftMaterialStatus(item.materialStatus);
    setDraftMaterialDate(item.materialReceivedDate || '');
    setDraftMaterialRemarks(item.materialRemarks || '');
    setDraftReleaseStatus(item.foReleaseStatus);
    setDraftReleaseDate(item.foReleaseDate || '');
    setDraftMerchandiserRemarks(item.merchandiserRemarks || '');
    setDraftGeneralRemarks(item.generalRemarks || '');
    setEditError(null);
  };

  const handleInlinePatch = async (
    item: FoFollowupRecord,
    patch: FoFollowupUpdateInput,
    label: string
  ) => {
    if (readOnly) return;
    setBusyId(item.id);
    setFeedback(null);
    const res = await onUpdateItem(item.id, patch);
    setBusyId(null);
    if (res.ok) {
      setFeedback({ ok: true, text: `Updated ${label} for PG ${item.pgNumber} (${item.factory}).` });
    } else {
      setFeedback({ ok: false, text: res.error || 'Failed to update followup item.' });
    }
  };

  const handleSaveEditModal = async () => {
    if (!editingItem || readOnly) return;
    setSavingEdit(true);
    setEditError(null);
    const res = await onUpdateItem(editingItem.id, {
      category: draftCategory,
      materialStatus: draftMaterialStatus,
      materialReceivedDate: draftMaterialDate.trim() || null,
      materialRemarks: draftMaterialRemarks.trim(),
      foReleaseStatus: draftReleaseStatus,
      foReleaseDate: draftReleaseDate.trim() || null,
      merchandiserRemarks: draftMerchandiserRemarks.trim(),
      generalRemarks: draftGeneralRemarks.trim(),
    });
    setSavingEdit(false);
    if (!res.ok) {
      setEditError(res.error || 'Failed to save followup changes.');
      return;
    }
    setFeedback({
      ok: true,
      text: `Saved followup details for PG ${editingItem.pgNumber} (${editingItem.factory}).`,
    });
    setEditingItem(null);
  };

  const handleConfirmDelete = async () => {
    if (!confirmDeleteItem || readOnly) return;
    setDeleting(true);
    const res = await onDeleteItem(confirmDeleteItem.id);
    setDeleting(false);
    if (!res.ok) {
      setFeedback({ ok: false, text: res.error || 'Failed to remove followup item.' });
    } else {
      setFeedback({
        ok: true,
        text: `Removed PG ${confirmDeleteItem.pgNumber} (${confirmDeleteItem.factory}) from FO Followup. Original Master Plan & Checklist record was not changed.`,
      });
    }
    setConfirmDeleteItem(null);
  };

  const handleExportExcel = async () => {
    setExportingXlsx(true);
    setFeedback(null);
    try {
      const parts: string[] = [];
      if (factoryFilter !== 'ALL') parts.push(`Factory: ${factoryFilter}`);
      if (categoryFilter !== 'ALL') parts.push(`Category: ${categoryFilter}`);
      if (lineFilter !== 'ALL') parts.push(`Line: ${lineFilter}`);
      if (materialStatusFilter !== 'ALL') parts.push(`Material: ${materialStatusFilter}`);
      if (releaseStatusFilter !== 'ALL') parts.push(`FO Release: ${releaseStatusFilter}`);
      if (pgFilter.trim()) parts.push(`PG: ${pgFilter.trim()}`);
      if (styleFilter.trim()) parts.push(`Style: ${styleFilter.trim()}`);
      if (searchQuery.trim()) parts.push(`Search: "${searchQuery.trim()}"`);

      const blob = await createFoFollowupWorkbookBlob({
        items: filteredItems,
        referenceDateIso,
        activeFilterLabel: parts.length > 0 ? parts.join(' | ') : 'All Followup Items',
      });
      const safeFac = factoryFilter === 'ALL' ? 'All_Factories' : factoryFilter.replace(/\s+/g, '_');
      triggerXlsxBlobDownload(blob, `${referenceDateIso}_FO_Followup_${safeFac}.xlsx`);
      setFeedback({
        ok: true,
        text: `Exported ${filteredItems.length} filtered FO Followup record${filteredItems.length === 1 ? '' : 's'} to Excel.`,
      });
    } catch (err) {
      setFeedback({
        ok: false,
        text: err instanceof Error ? err.message : 'Failed to generate Excel export.',
      });
    } finally {
      setExportingXlsx(false);
    }
  };

  const summaryCards = [
    {
      label: 'Total Followup Items',
      value: stats.total,
      tone: 'border-slate-200 bg-white',
      valueClass: 'text-slate-900',
      icon: ClipboardList,
      iconClass: 'text-cyan-700 bg-cyan-50',
    },
    {
      label: 'Production Trims / Accessories',
      value: stats.productionTrims,
      tone: 'border-indigo-200/80 bg-indigo-50/40',
      valueClass: 'text-indigo-900',
      icon: PackageCheck,
      iconClass: 'text-indigo-700 bg-indigo-100',
    },
    {
      label: 'Packing Trims',
      value: stats.packingTrims,
      tone: 'border-sky-200/80 bg-sky-50/40',
      valueClass: 'text-sky-900',
      icon: PackageCheck,
      iconClass: 'text-sky-700 bg-sky-100',
    },
    {
      label: 'Materials Not Received',
      value: stats.materialsNotReceived,
      tone: 'border-red-200/80 bg-red-50/40',
      valueClass: 'text-red-700',
      icon: PackageX,
      iconClass: 'text-red-700 bg-red-100',
    },
    {
      label: 'Materials Partially Received',
      value: stats.materialsPartiallyReceived,
      tone: 'border-amber-200/80 bg-amber-50/40',
      valueClass: 'text-amber-800',
      icon: Clock,
      iconClass: 'text-amber-700 bg-amber-100',
    },
    {
      label: 'FO Not Released',
      value: stats.foNotReleased,
      tone: 'border-red-200/80 bg-red-50/35',
      valueClass: 'text-red-700',
      icon: AlertCircle,
      iconClass: 'text-red-700 bg-red-100',
    },
    {
      label: 'FO Partially Released',
      value: stats.foPartiallyReleased,
      tone: 'border-orange-200/80 bg-orange-50/40',
      valueClass: 'text-orange-800',
      icon: Send,
      iconClass: 'text-orange-700 bg-orange-100',
    },
    {
      label: 'Fully Completed',
      value: stats.fullyCompleted,
      tone: 'border-emerald-200/80 bg-emerald-50/45',
      valueClass: 'text-emerald-800',
      icon: CheckCircle2,
      iconClass: 'text-emerald-700 bg-emerald-100',
    },
  ];

  return (
    <div className="space-y-5">
      {/* Header Banner */}
      <section className="rounded-2xl bg-[#0F172A] text-white px-5 py-4 sm:px-6 sm:py-5 border border-cyan-500/20 shadow-sm">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div className="min-w-0 space-y-1">
            <div className="flex flex-wrap items-center gap-2.5">
              <h2 className="font-display text-lg sm:text-xl font-bold tracking-tight text-white">
                FO Followup — Trims &amp; Accessories Tracking
              </h2>
              {readOnly && (
                <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-amber-500/20 text-amber-200 border border-amber-400/30">
                  <Lock className="w-3 h-3" />
                  Read-Only View
                </span>
              )}
            </div>
            <p className="text-xs sm:text-sm text-cyan-100/80 max-w-3xl">
              Independent tracking board for Production Trims / Accessories and Packing Trims
              manually transferred from the FO Needed Checklist. Track factory receiving status
              and merchandiser FO release separately from Master Plan records.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onRefresh}
              disabled={loading}
              className="h-9 px-3 rounded-lg bg-slate-800 hover:bg-slate-700 border border-slate-600/80 text-slate-100 text-xs font-semibold inline-flex items-center gap-1.5 transition-colors cursor-pointer disabled:opacity-60"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${loading ? 'animate-spin' : ''}`} />
              <span>Refresh</span>
            </button>
            <button
              type="button"
              onClick={handleExportExcel}
              disabled={exportingXlsx || filteredItems.length === 0}
              className="h-9 px-3.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 disabled:cursor-not-allowed text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm border border-emerald-500/80 transition-colors cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>
                {exportingXlsx
                  ? 'Exporting...'
                  : `Export Excel (${filteredItems.length})`}
              </span>
            </button>
          </div>
        </div>
      </section>

      {/* Feedback Banner */}
      {feedback && (
        <div
          className={`rounded-xl px-4 py-2.5 text-xs font-medium flex items-center justify-between gap-3 border ${
            feedback.ok
              ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
              : 'bg-red-50 border-red-200 text-red-800'
          }`}
        >
          <span>{feedback.text}</span>
          <button
            type="button"
            onClick={() => setFeedback(null)}
            className="text-current opacity-70 hover:opacity-100 cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {error && (
        <div className="rounded-xl px-4 py-3 bg-red-50 border border-red-200 text-xs text-red-800 flex items-center justify-between gap-3">
          <span>{error}</span>
          <button
            type="button"
            onClick={onRefresh}
            className="font-semibold underline cursor-pointer"
          >
            Retry
          </button>
        </div>
      )}

      {/* 8 Dynamic Summary Cards */}
      <section aria-label="FO Followup Summary Cards" className="grid grid-cols-2 sm:grid-cols-4 gap-3">
        {summaryCards.map((card) => {
          const Icon = card.icon;
          return (
            <div
              key={card.label}
              className={`rounded-xl border p-3.5 shadow-2xs flex items-start justify-between gap-2 ${card.tone}`}
            >
              <div className="min-w-0">
                <div className="text-[11px] font-semibold text-slate-600 leading-tight">
                  {card.label}
                </div>
                <div
                  className={`mt-1.5 font-mono text-2xl font-bold tabular-nums leading-none ${card.valueClass}`}
                >
                  {card.value}
                </div>
              </div>
              <div className={`p-2 rounded-lg shrink-0 ${card.iconClass}`}>
                <Icon className="w-4 h-4" />
              </div>
            </div>
          );
        })}
      </section>

      {/* Filters & Search Toolbar */}
      <section className="ct-surface rounded-2xl p-4 space-y-3 border border-slate-200">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="text-xs font-bold uppercase tracking-wider text-slate-700">
            Filter &amp; Search Followup Records
          </div>
          <div className="flex items-center gap-3 text-xs text-slate-600">
            <span>
              Showing{' '}
              <span className="font-mono font-bold text-slate-900 tabular-nums">
                {filteredItems.length}
              </span>{' '}
              of{' '}
              <span className="font-mono font-bold text-slate-900 tabular-nums">
                {items.length}
              </span>{' '}
              items
            </span>
            {hasActiveFilters && (
              <button
                type="button"
                onClick={handleResetFilters}
                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 font-semibold cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                Reset Filters
              </button>
            )}
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              Factory
            </label>
            <select
              value={factoryFilter}
              onChange={(e) => {
                setFactoryFilter(e.target.value);
                setLineFilter('ALL');
              }}
              className="w-full h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-800 focus:outline-none focus:border-cyan-600"
            >
              <option value="ALL">All Factories</option>
              {ALLOWED_FACTORIES.map((fac) => (
                <option key={fac} value={fac}>
                  {fac}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              Category
            </label>
            <select
              value={categoryFilter}
              onChange={(e) => setCategoryFilter(e.target.value)}
              className="w-full h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-800 focus:outline-none focus:border-cyan-600"
            >
              <option value="ALL">All Categories</option>
              {FO_FOLLOWUP_CATEGORIES.map((cat) => (
                <option key={cat} value={cat}>
                  {cat}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              Material Receiving Status
            </label>
            <select
              value={materialStatusFilter}
              onChange={(e) => setMaterialStatusFilter(e.target.value)}
              className="w-full h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-800 focus:outline-none focus:border-cyan-600"
            >
              <option value="ALL">All Material Statuses</option>
              {FO_FOLLOWUP_MATERIAL_STATUSES.map((st) => (
                <option key={st} value={st}>
                  {st}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              Merchandiser FO Release Status
            </label>
            <select
              value={releaseStatusFilter}
              onChange={(e) => setReleaseStatusFilter(e.target.value)}
              className="w-full h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-800 focus:outline-none focus:border-cyan-600"
            >
              <option value="ALL">All FO Release Statuses</option>
              {FO_FOLLOWUP_RELEASE_STATUSES.map((st) => (
                <option key={st} value={st}>
                  {st}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              Production Line
            </label>
            <select
              value={lineFilter}
              onChange={(e) => setLineFilter(e.target.value)}
              className="w-full h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-800 focus:outline-none focus:border-cyan-600"
            >
              <option value="ALL">All Lines</option>
              {availableLines.map((ln) => (
                <option key={ln} value={ln}>
                  {ln}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              PG Number
            </label>
            <input
              type="text"
              value={pgFilter}
              onChange={(e) => setPgFilter(e.target.value)}
              placeholder="e.g. 36635"
              className="w-full h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-800 focus:outline-none focus:border-cyan-600"
            />
          </div>

          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              Style
            </label>
            <input
              type="text"
              value={styleFilter}
              onChange={(e) => setStyleFilter(e.target.value)}
              placeholder="Filter by style..."
              className="w-full h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-800 focus:outline-none focus:border-cyan-600"
            />
          </div>

          <div>
            <label className="block text-[11px] font-semibold text-slate-600 mb-1">
              General Search
            </label>
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search any field or remark..."
                className="w-full h-9 pl-8 pr-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-800 focus:outline-none focus:border-cyan-600"
              />
            </div>
          </div>
        </div>
      </section>

      {/* Followup Tracking Table */}
      <section className="bg-white border border-slate-300 rounded-xl shadow-sm overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full min-w-[1380px] text-xs border-collapse">
            <thead>
              <tr className="bg-[#0F172A] text-white text-[11px] uppercase tracking-wider border-b border-slate-700">
                <th className="py-2.5 px-2.5 text-center font-semibold border-r border-slate-700/80 w-10">
                  SL
                </th>
                <th className="py-2.5 px-3 text-left font-semibold border-r border-slate-700/80 whitespace-nowrap">
                  Factory
                </th>
                <th className="py-2.5 px-2.5 text-left font-semibold border-r border-slate-700/80 whitespace-nowrap">
                  Line
                </th>
                <th className="py-2.5 px-3 text-left font-semibold border-r border-slate-700/80 whitespace-nowrap">
                  PG Number
                </th>
                <th className="py-2.5 px-3 text-left font-semibold border-r border-slate-700/80 min-w-[190px]">
                  Style / Description
                </th>
                <th className="py-2.5 px-3 text-right font-semibold border-r border-slate-700/80 whitespace-nowrap">
                  Issue Qty
                </th>
                <th className="py-2.5 px-2.5 text-left font-semibold border-r border-slate-700/80 whitespace-nowrap min-w-[185px]">
                  Category
                </th>
                <th className="py-2.5 px-2.5 text-center font-semibold border-r border-slate-700/80 whitespace-nowrap min-w-[155px]">
                  Material Receiving Status
                </th>
                <th className="py-2.5 px-2.5 text-center font-semibold border-r border-slate-700/80 whitespace-nowrap">
                  Received Date
                </th>
                <th className="py-2.5 px-2.5 text-center font-semibold border-r border-slate-700/80 whitespace-nowrap min-w-[155px]">
                  FO Release Status
                </th>
                <th className="py-2.5 px-2.5 text-center font-semibold border-r border-slate-700/80 whitespace-nowrap">
                  FO Release Date
                </th>
                <th className="py-2.5 px-3 text-left font-semibold border-r border-slate-700/80 min-w-[180px]">
                  Remarks
                </th>
                <th className="py-2.5 px-2.5 text-center font-semibold border-r border-slate-700/80 whitespace-nowrap">
                  Last Updated
                </th>
                <th className="py-2.5 px-3 text-center font-semibold whitespace-nowrap w-24">
                  Actions
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200 bg-white">
              {loading && items.length === 0 ? (
                <tr>
                  <td colSpan={14} className="py-10 px-4 text-center text-slate-500">
                    Loading FO Followup records...
                  </td>
                </tr>
              ) : filteredItems.length === 0 ? (
                <tr>
                  <td colSpan={14} className="py-10 px-4 text-center text-slate-500">
                    {items.length === 0 ? (
                      <div className="space-y-1.5">
                        <div className="text-sm font-semibold text-slate-700">
                          No items in FO Followup yet
                        </div>
                        <div className="text-xs text-slate-500">
                          Go to <span className="font-semibold text-slate-700">KPI Dashboard</span>{' '}
                          &rarr;{' '}
                          <span className="font-semibold text-slate-700">
                            Selected FO Needed Checklist (Running + Upcoming)
                          </span>
                          , tick the rows you want to track, and click{' '}
                          <span className="font-semibold text-cyan-800">
                            Add Selected to FO Followup
                          </span>
                          .
                        </div>
                      </div>
                    ) : (
                      'No FO Followup records match your active filters.'
                    )}
                  </td>
                </tr>
              ) : (
                filteredItems.map((item, idx) => {
                  const combinedRemarks = combineFoFollowupRemarks(item);
                  const isBusy = busyId === item.id;
                  return (
                    <tr
                      key={item.id}
                      className={`hover:bg-slate-50/90 transition-colors ${
                        isBusy ? 'opacity-65' : ''
                      }`}
                    >
                      <td className="py-2 px-2.5 text-center font-mono tabular-nums text-slate-600 border-r border-slate-200">
                        {idx + 1}
                      </td>
                      <td className="py-2 px-3 font-semibold text-slate-900 border-r border-slate-200 whitespace-nowrap">
                        <div>{item.factory}</div>
                        <span
                          className={`inline-block mt-0.5 text-[10px] font-semibold px-1.5 py-0.2 rounded border ${
                            item.orderStage === 'Running'
                              ? 'bg-indigo-50 text-indigo-800 border-indigo-200'
                              : 'bg-sky-50 text-sky-800 border-sky-200'
                          }`}
                        >
                          {item.orderStage}
                        </span>
                      </td>
                      <td className="py-2 px-2.5 text-slate-700 border-r border-slate-200 whitespace-nowrap">
                        {item.line || '—'}
                      </td>
                      <td className="py-2 px-3 font-mono font-bold text-slate-900 border-r border-slate-200 whitespace-nowrap">
                        <div>{item.pgNumber}</div>
                        {item.foDateNeededIso && (
                          <div className="text-[10px] font-normal text-slate-500">
                            FO: {formatDisplayDate(item.foDateNeededIso)}
                          </div>
                        )}
                      </td>
                      <td
                        className="py-2 px-3 text-slate-800 border-r border-slate-200 max-w-[230px]"
                        title={item.style}
                      >
                        <div className="line-clamp-2">{item.style}</div>
                      </td>
                      <td className="py-2 px-3 text-right font-mono font-semibold tabular-nums text-slate-900 border-r border-slate-200 whitespace-nowrap">
                        {item.issueQty !== null ? (
                          item.issueQty.toLocaleString()
                        ) : (
                          <span className="text-amber-700 font-normal">Pending</span>
                        )}
                      </td>
                      <td className="py-2 px-2 border-r border-slate-200">
                        {readOnly ? (
                          <span className="inline-flex items-center px-2 py-0.5 rounded border text-[11px] font-semibold bg-slate-50 text-slate-700 border-slate-200">
                            {item.category}
                          </span>
                        ) : (
                          <select
                            value={item.category}
                            disabled={isBusy}
                            onChange={(e) =>
                              void handleInlinePatch(
                                item,
                                { category: e.target.value as FoFollowupCategory },
                                'category'
                              )
                            }
                            aria-label={`Category for PG ${item.pgNumber}`}
                            className="w-full h-8 px-2 rounded-md border border-slate-300 bg-white text-[11px] font-semibold text-slate-800 focus:outline-none focus:border-cyan-600 cursor-pointer"
                          >
                            {FO_FOLLOWUP_CATEGORIES.map((cat) => (
                              <option key={cat} value={cat}>
                                {cat}
                              </option>
                            ))}
                          </select>
                        )}
                      </td>
                      <td className="py-2 px-2 border-r border-slate-200 text-center">
                        {readOnly ? (
                          <span
                            className={`inline-flex items-center px-2 py-0.5 rounded border text-[11px] font-semibold ${getMaterialSelectClasses(
                              item.materialStatus
                            )}`}
                          >
                            {item.materialStatus}
                          </span>
                        ) : (
                          <select
                            value={item.materialStatus}
                            disabled={isBusy}
                            onChange={(e) => {
                              const nextStatus = e.target.value as FoFollowupMaterialStatus;
                              const patch: FoFollowupUpdateInput = { materialStatus: nextStatus };
                              if (
                                nextStatus === 'Fully Received' &&
                                !item.materialReceivedDate
                              ) {
                                patch.materialReceivedDate = referenceDateIso;
                              }
                              void handleInlinePatch(item, patch, 'material status');
                            }}
                            aria-label={`Material status for PG ${item.pgNumber}`}
                            className={`w-full h-8 px-2 rounded-md border text-[11px] font-semibold focus:outline-none cursor-pointer ${getMaterialSelectClasses(
                              item.materialStatus
                            )}`}
                          >
                            {FO_FOLLOWUP_MATERIAL_STATUSES.map((st) => (
                              <option key={st} value={st}>
                                {st}
                              </option>
                            ))}
                          </select>
                        )}
                      </td>
                      <td className="py-2 px-2.5 text-center font-mono tabular-nums text-slate-700 border-r border-slate-200 whitespace-nowrap">
                        {item.materialReceivedDate
                          ? formatDisplayDate(item.materialReceivedDate)
                          : '—'}
                      </td>
                      <td className="py-2 px-2 border-r border-slate-200 text-center">
                        {readOnly ? (
                          <span
                            className={`inline-flex items-center px-2 py-0.5 rounded border text-[11px] font-semibold ${getReleaseSelectClasses(
                              item.foReleaseStatus
                            )}`}
                          >
                            {item.foReleaseStatus}
                          </span>
                        ) : (
                          <select
                            value={item.foReleaseStatus}
                            disabled={isBusy}
                            onChange={(e) => {
                              const nextStatus = e.target.value as FoFollowupReleaseStatus;
                              const patch: FoFollowupUpdateInput = { foReleaseStatus: nextStatus };
                              if (nextStatus === 'Fully Released' && !item.foReleaseDate) {
                                patch.foReleaseDate = referenceDateIso;
                              }
                              void handleInlinePatch(item, patch, 'FO release status');
                            }}
                            aria-label={`FO release status for PG ${item.pgNumber}`}
                            className={`w-full h-8 px-2 rounded-md border text-[11px] font-semibold focus:outline-none cursor-pointer ${getReleaseSelectClasses(
                              item.foReleaseStatus
                            )}`}
                          >
                            {FO_FOLLOWUP_RELEASE_STATUSES.map((st) => (
                              <option key={st} value={st}>
                                {st}
                              </option>
                            ))}
                          </select>
                        )}
                      </td>
                      <td className="py-2 px-2.5 text-center font-mono tabular-nums text-slate-700 border-r border-slate-200 whitespace-nowrap">
                        {item.foReleaseDate ? formatDisplayDate(item.foReleaseDate) : '—'}
                      </td>
                      <td
                        className="py-2 px-3 text-slate-700 border-r border-slate-200 max-w-[230px]"
                        title={combinedRemarks || undefined}
                      >
                        <div className="line-clamp-2 text-[11px]">
                          {combinedRemarks || <span className="text-slate-400">—</span>}
                        </div>
                      </td>
                      <td className="py-2 px-2.5 text-center font-mono tabular-nums text-[11px] text-slate-600 border-r border-slate-200 whitespace-nowrap">
                        {formatUpdatedDateTime(item.updatedAtIso)}
                      </td>
                      <td className="py-2 px-2.5 text-center whitespace-nowrap">
                        {readOnly ? (
                          <span className="text-[11px] text-slate-400">View only</span>
                        ) : (
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => openEditModal(item)}
                              title="Edit followup dates, status & remarks"
                              className="p-1.5 rounded-md border border-slate-300 bg-white hover:bg-cyan-50 hover:border-cyan-400 hover:text-cyan-800 text-slate-700 cursor-pointer"
                            >
                              <Pencil className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteItem(item)}
                              title="Remove from FO Followup"
                              className="p-1.5 rounded-md border border-slate-300 bg-white hover:bg-red-50 hover:border-red-300 hover:text-red-700 text-slate-700 cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        )}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
            {filteredItems.length > 0 && (
              <tfoot>
                <tr className="bg-slate-100 border-t-2 border-slate-300 text-slate-900 font-bold text-xs">
                  <td colSpan={4} className="py-2.5 px-3 border-r border-slate-200">
                    TOTAL: {filteredItems.length} Followup Item
                    {filteredItems.length === 1 ? '' : 's'}
                  </td>
                  <td className="py-2.5 px-3 text-right border-r border-slate-200">
                    Total Issue Qty
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono tabular-nums border-r border-slate-200 whitespace-nowrap">
                    {totalIssueQty.toLocaleString()} Pcs
                  </td>
                  <td colSpan={8} className="py-2.5 px-3 text-right text-[11px] font-medium text-slate-600">
                    Prod Trims: <span className="font-bold text-slate-900">{stats.productionTrims}</span> ·{' '}
                    Packing Trims: <span className="font-bold text-slate-900">{stats.packingTrims}</span> ·{' '}
                    Fully Completed: <span className="font-bold text-emerald-700">{stats.fullyCompleted}</span>
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </section>

      {/* Edit Followup Record Modal */}
      {editingItem && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Edit FO Followup Record"
          className="fixed inset-0 z-[70] flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-[1px]"
        >
          <div className="bg-white rounded-2xl border border-slate-300 shadow-2xl w-full max-w-2xl max-h-[90vh] overflow-y-auto">
            <div className="bg-[#0F172A] text-white px-5 py-3.5 flex items-center justify-between rounded-t-2xl">
              <div>
                <h3 className="font-display text-sm font-bold">
                  Edit Followup — PG {editingItem.pgNumber} ({editingItem.factory}
                  {editingItem.line ? ` · ${editingItem.line}` : ''})
                </h3>
                <p className="text-[11px] text-cyan-200/80 mt-0.5 truncate max-w-md">
                  {editingItem.style}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditingItem(null)}
                className="p-1.5 rounded-lg text-slate-300 hover:text-white hover:bg-white/10 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 space-y-4">
              {editError && (
                <div className="rounded-lg bg-red-50 border border-red-200 px-3 py-2 text-xs text-red-800">
                  {editError}
                </div>
              )}

              {/* Original Planning Snapshot */}
              <div className="rounded-xl bg-slate-50 border border-slate-200 p-3 grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs">
                <div>
                  <div className="text-[10px] font-semibold uppercase text-slate-500">Factory</div>
                  <div className="font-semibold text-slate-900">{editingItem.factory}</div>
                </div>
                <div>
                  <div className="text-[10px] font-semibold uppercase text-slate-500">Line</div>
                  <div className="font-semibold text-slate-900">{editingItem.line || '—'}</div>
                </div>
                <div>
                  <div className="text-[10px] font-semibold uppercase text-slate-500">
                    Issue Qty
                  </div>
                  <div className="font-mono font-semibold text-slate-900">
                    {editingItem.issueQty !== null
                      ? `${editingItem.issueQty.toLocaleString()} Pcs`
                      : 'Pending'}
                  </div>
                </div>
                <div>
                  <div className="text-[10px] font-semibold uppercase text-slate-500">
                    FO Date Needed
                  </div>
                  <div className="font-mono font-semibold text-slate-900">
                    {editingItem.foDateNeededIso
                      ? formatDisplayDate(editingItem.foDateNeededIso)
                      : '—'}
                  </div>
                </div>
              </div>

              {/* Category */}
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Followup Category
                </label>
                <select
                  value={draftCategory}
                  onChange={(e) => setDraftCategory(e.target.value as FoFollowupCategory)}
                  className="w-full h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-900 focus:outline-none focus:border-cyan-600"
                >
                  {FO_FOLLOWUP_CATEGORIES.map((cat) => (
                    <option key={cat} value={cat}>
                      {cat}
                    </option>
                  ))}
                </select>
              </div>

              {/* Trims / Accessories Receiving Status */}
              <div className="rounded-xl border border-slate-200 p-3.5 space-y-3">
                <div className="text-xs font-bold text-slate-800 uppercase tracking-wider">
                  Trims / Accessories Receiving Status
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Material Receiving Status
                    </label>
                    <select
                      value={draftMaterialStatus}
                      onChange={(e) =>
                        setDraftMaterialStatus(e.target.value as FoFollowupMaterialStatus)
                      }
                      className={`w-full h-9 px-2.5 rounded-lg border text-xs font-semibold focus:outline-none ${getMaterialSelectClasses(
                        draftMaterialStatus
                      )}`}
                    >
                      {FO_FOLLOWUP_MATERIAL_STATUSES.map((st) => (
                        <option key={st} value={st}>
                          {st}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Material Received Date
                    </label>
                    <input
                      type="date"
                      value={draftMaterialDate}
                      onChange={(e) => setDraftMaterialDate(e.target.value)}
                      className="w-full h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-900 focus:outline-none focus:border-cyan-600"
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Material Remarks
                  </label>
                  <textarea
                    rows={2}
                    value={draftMaterialRemarks}
                    onChange={(e) => setDraftMaterialRemarks(e.target.value)}
                    placeholder="e.g. Buttons & zipper received; waiting for main label..."
                    className="w-full px-3 py-2 rounded-lg border border-slate-300 bg-white text-xs text-slate-900 focus:outline-none focus:border-cyan-600"
                  />
                </div>
              </div>

              {/* Merchandiser FO Release Status */}
              <div className="rounded-xl border border-slate-200 p-3.5 space-y-3">
                <div className="text-xs font-bold text-slate-800 uppercase tracking-wider">
                  Merchandiser FO Release Status
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      FO Release Status
                    </label>
                    <select
                      value={draftReleaseStatus}
                      onChange={(e) =>
                        setDraftReleaseStatus(e.target.value as FoFollowupReleaseStatus)
                      }
                      className={`w-full h-9 px-2.5 rounded-lg border text-xs font-semibold focus:outline-none ${getReleaseSelectClasses(
                        draftReleaseStatus
                      )}`}
                    >
                      {FO_FOLLOWUP_RELEASE_STATUSES.map((st) => (
                        <option key={st} value={st}>
                          {st}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      FO Release Date
                    </label>
                    <input
                      type="date"
                      value={draftReleaseDate}
                      onChange={(e) => setDraftReleaseDate(e.target.value)}
                      className="w-full h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-xs text-slate-900 focus:outline-none focus:border-cyan-600"
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Merchandiser Remarks
                  </label>
                  <textarea
                    rows={2}
                    value={draftMerchandiserRemarks}
                    onChange={(e) => setDraftMerchandiserRemarks(e.target.value)}
                    placeholder="e.g. Merchandiser confirmed release pending color approval..."
                    className="w-full px-3 py-2 rounded-lg border border-slate-300 bg-white text-xs text-slate-900 focus:outline-none focus:border-cyan-600"
                  />
                </div>
              </div>

              {/* General Remarks */}
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  General Remarks
                </label>
                <textarea
                  rows={2}
                  value={draftGeneralRemarks}
                  onChange={(e) => setDraftGeneralRemarks(e.target.value)}
                  placeholder="Optional coordination notes..."
                  className="w-full px-3 py-2 rounded-lg border border-slate-300 bg-white text-xs text-slate-900 focus:outline-none focus:border-cyan-600"
                />
              </div>

              <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-200">
                <button
                  type="button"
                  onClick={() => setEditingItem(null)}
                  className="px-4 py-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={handleSaveEditModal}
                  disabled={savingEdit}
                  className="px-4 py-2 rounded-lg bg-gradient-to-r from-cyan-700 to-teal-700 hover:from-cyan-800 hover:to-teal-600 text-white text-xs font-semibold disabled:opacity-60 cursor-pointer"
                >
                  {savingEdit ? 'Saving...' : 'Save Changes'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Delete Confirmation Modal */}
      {confirmDeleteItem && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Confirm Remove from FO Followup"
          className="fixed inset-0 z-[70] flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-[1px]"
        >
          <div className="bg-white rounded-2xl border border-slate-300 shadow-2xl w-full max-w-md overflow-hidden">
            <div className="px-5 py-4 border-b border-slate-200 flex items-center gap-2.5">
              <div className="p-2 rounded-lg bg-red-100 text-red-700">
                <Trash2 className="w-4 h-4" />
              </div>
              <h3 className="font-display text-sm font-bold text-slate-900">
                Remove from FO Followup?
              </h3>
            </div>
            <div className="p-5 space-y-3 text-xs text-slate-700">
              <p>
                Are you sure you want to remove{' '}
                <span className="font-bold text-slate-900">
                  PG {confirmDeleteItem.pgNumber} ({confirmDeleteItem.factory}
                  {confirmDeleteItem.line ? ` · ${confirmDeleteItem.line}` : ''})
                </span>{' '}
                from FO Followup?
              </p>
              <p className="rounded-lg bg-slate-50 border border-slate-200 px-3 py-2 text-[11px] text-slate-600">
                This will only remove the tracking row from FO Followup. The original record inside
                the FO Needed Checklist and Master Plan will remain completely untouched.
              </p>
            </div>
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setConfirmDeleteItem(null)}
                disabled={deleting}
                className="px-3.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 text-xs font-semibold cursor-pointer"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={handleConfirmDelete}
                disabled={deleting}
                className="px-3.5 py-1.5 rounded-lg bg-red-600 hover:bg-red-700 text-white text-xs font-semibold disabled:opacity-60 cursor-pointer"
              >
                {deleting ? 'Removing...' : 'Remove Item'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
