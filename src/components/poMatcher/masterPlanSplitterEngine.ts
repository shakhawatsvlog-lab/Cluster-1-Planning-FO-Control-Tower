import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { DEFAULT_MASTER_PLAN_CSV, } from '../../shared/defaultMasterPlanCsv.ts';
import { parseCsvRows } from '../../shared/plannerTypes.ts';
import { SPLIT_FACTORY_TARGETS } from './masterPlanSplitterTypes.ts';
import type {
  FactorySplitResult,
  MasterPlanSplitBundle,
  PreviewCellItem,
  SplitFactoryTarget,
  SplitterSheetAnalysis,
  SplitValidationChecks,
} from './masterPlanSplitterTypes.ts';

// ---------------------------------------------------------------------------
// A1 Coordinate & Formula Helpers
// ---------------------------------------------------------------------------

export function colLettersToNumber(letters: string): number {
  let n = 0;
  const up = letters.toUpperCase();
  for (let i = 0; i < up.length; i++) {
    const code = up.charCodeAt(i);
    if (code < 65 || code > 90) return 0;
    n = n * 26 + (code - 64);
  }
  return n;
}

export function numberToColLetters(colNum1: number): string {
  let n = colNum1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

export function parseCellRef(ref: string): { row: number; col: number } | null {
  const m = /^([A-Za-z]{1,3})(\d{1,7})$/.exec((ref || '').trim());
  if (!m) return null;
  const col = colLettersToNumber(m[1]);
  const row = Number(m[2]);
  if (!col || !Number.isFinite(row) || row <= 0) return null;
  return { row, col };
}

export function parseRangeRef(
  ref: string
): { sr: number; sc: number; er: number; ec: number } | null {
  const parts = (ref || '').trim().split(':');
  if (parts.length === 1) {
    const p = parseCellRef(parts[0]);
    return p ? { sr: p.row, sc: p.col, er: p.row, ec: p.col } : null;
  }
  if (parts.length !== 2) return null;
  const a = parseCellRef(parts[0]);
  const b = parseCellRef(parts[1]);
  if (!a || !b) return null;
  return {
    sr: Math.min(a.row, b.row),
    sc: Math.min(a.col, b.col),
    er: Math.max(a.row, b.row),
    ec: Math.max(a.col, b.col),
  };
}

function shiftExcelFormula(formula: string, dRow: number, dCol: number): string {
  if (!formula || (dRow === 0 && dCol === 0)) return formula;
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    // Skip double-quoted string literals
    if (ch === '"') {
      const start = i;
      i++;
      while (i < formula.length) {
        if (formula[i] === '"' && formula[i + 1] === '"') {
          i += 2;
          continue;
        }
        if (formula[i] === '"') {
          i++;
          break;
        }
        i++;
      }
      out += formula.slice(start, i);
      continue;
    }
    // Skip single-quoted sheet names like 'Sheet 1'!
    if (ch === "'") {
      const start = i;
      i++;
      while (i < formula.length) {
        if (formula[i] === "'" && formula[i + 1] === "'") {
          i += 2;
          continue;
        }
        if (formula[i] === "'") {
          i++;
          break;
        }
        i++;
      }
      out += formula.slice(start, i);
      continue;
    }

    // Match cell reference outside identifier prefixes
    const prev = i > 0 ? formula[i - 1] : '';
    const isBoundaryBefore = !prev || !/[A-Za-z0-9_.]/.test(prev);
    if (isBoundaryBefore) {
      const slice = formula.slice(i);
      const m = /^(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(])/.exec(slice);
      if (m) {
        const colAbs = m[1] === '$';
        const colLetters = m[2];
        const rowAbs = m[3] === '$';
        const rowNum = Number(m[4]);
        const colNum = colLettersToNumber(colLetters);
        if (colNum >= 1 && colNum <= 16384 && rowNum >= 1 && rowNum <= 1048576) {
          const nextCol = colAbs ? colNum : Math.max(1, Math.min(16384, colNum + dCol));
          const nextRow = rowAbs ? rowNum : Math.max(1, Math.min(1048576, rowNum + dRow));
          out += `${colAbs ? '$' : ''}${numberToColLetters(nextCol)}${rowAbs ? '$' : ''}${nextRow}`;
          i += m[0].length;
          continue;
        }
      }
    }

    out += ch;
    i++;
  }
  return out;
}

function extractLocalFormulaCellRefs(formula: string): Array<{ sr: number; sc: number; er: number; ec: number }> {
  const refs: Array<{ sr: number; sc: number; er: number; ec: number }> = [];
  if (!formula) return refs;
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      i++;
      while (i < formula.length) {
        if (formula[i] === '"' && formula[i + 1] === '"') {
          i += 2;
          continue;
        }
        if (formula[i] === '"') {
          i++;
          break;
        }
        i++;
      }
      continue;
    }
    if (ch === "'") {
      i++;
      while (i < formula.length) {
        if (formula[i] === "'" && formula[i + 1] === "'") {
          i += 2;
          continue;
        }
        if (formula[i] === "'") {
          i++;
          break;
        }
        i++;
      }
      if (formula[i] === '!') {
        i++;
        // Skip cell ref belonging to external sheet
        const mExt = /^\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?/.exec(formula.slice(i));
        if (mExt) i += mExt[0].length;
      }
      continue;
    }

    const prev = i > 0 ? formula[i - 1] : '';
    if (!prev || !/[A-Za-z0-9_!.]/.test(prev)) {
      const m = /^(\$?[A-Z]{1,3}\$?\d{1,7})(?::(\$?[A-Z]{1,3}\$?\d{1,7}))?(?![A-Za-z0-9_(])/.exec(
        formula.slice(i)
      );
      if (m) {
        const cleanRange = (m[2] ? `${m[1]}:${m[2]}` : m[1]).replace(/\$/g, '');
        const parsed = parseRangeRef(cleanRange);
        if (parsed) refs.push(parsed);
        i += m[0].length;
        continue;
      }
    }
    i++;
  }
  return refs;
}

// ---------------------------------------------------------------------------
// Deterministic OOXML Tag Scanner (Quote-Aware & Safe in Browser + Node)
// ---------------------------------------------------------------------------

function decodeXmlEntities(raw: string): string {
  if (!raw || !raw.includes('&')) return raw;
  return raw
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : '';
    })
    .replace(/&#(\d+);/g, (_, dec) => {
      const cp = parseInt(dec, 10);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : '';
    })
    .replace(/&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');
}

function escapeXmlText(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

interface XmlElementSlice {
  start: number;
  end: number;
  openTagEnd: number;
  closeTagStart: number;
  selfClosing: boolean;
  attrsRaw: string;
  innerXml: string;
  rawXml: string;
}

function findTagEnd(xml: string, openStart: number): { gtIndex: number; selfClosing: boolean } {
  let quote: string | null = null;
  for (let i = openStart + 1; i < xml.length; i++) {
    const ch = xml[i];
    if (quote) {
      if (ch === quote) quote = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
      continue;
    }
    if (ch === '>') {
      const selfClosing = i > openStart + 1 && xml[i - 1] === '/';
      return { gtIndex: i, selfClosing };
    }
  }
  return { gtIndex: -1, selfClosing: false };
}

function findNextElement(xml: string, tagName: string, fromIndex = 0): XmlElementSlice | null {
  let cursor = fromIndex;
  const openPrefix = `<${tagName}`;
  const closeToken = `</${tagName}>`;

  while (cursor < xml.length) {
    const idx = xml.indexOf(openPrefix, cursor);
    if (idx < 0) return null;
    const afterName = xml[idx + openPrefix.length];
    if (afterName !== ' ' && afterName !== '\t' && afterName !== '\r' && afterName !== '\n' && afterName !== '>' && afterName !== '/') {
      cursor = idx + openPrefix.length;
      continue;
    }
    const { gtIndex, selfClosing } = findTagEnd(xml, idx);
    if (gtIndex < 0) return null;

    const attrsRaw = xml
      .slice(idx + openPrefix.length, selfClosing ? gtIndex - 1 : gtIndex)
      .trim();

    if (selfClosing) {
      return {
        start: idx,
        end: gtIndex + 1,
        openTagEnd: gtIndex + 1,
        closeTagStart: gtIndex + 1,
        selfClosing: true,
        attrsRaw,
        innerXml: '',
        rawXml: xml.slice(idx, gtIndex + 1),
      };
    }

    // Walk inner content tracking nested same-tag depth
    let depth = 1;
    let scan = gtIndex + 1;
    let closeStart = -1;
    while (scan < xml.length && depth > 0) {
      const nextOpen = xml.indexOf(openPrefix, scan);
      const nextClose = xml.indexOf(closeToken, scan);
      if (nextClose < 0) break;
      if (nextOpen >= 0 && nextOpen < nextClose) {
        const chAfter = xml[nextOpen + openPrefix.length];
        if (chAfter === ' ' || chAfter === '\t' || chAfter === '\r' || chAfter === '\n' || chAfter === '>' || chAfter === '/') {
          const innerTag = findTagEnd(xml, nextOpen);
          if (innerTag.gtIndex >= 0) {
            if (!innerTag.selfClosing) depth++;
            scan = innerTag.gtIndex + 1;
            continue;
          }
        }
        scan = nextOpen + openPrefix.length;
        continue;
      }
      depth--;
      if (depth === 0) {
        closeStart = nextClose;
        break;
      }
      scan = nextClose + closeToken.length;
    }

    if (closeStart < 0) return null;
    const end = closeStart + closeToken.length;
    return {
      start: idx,
      end,
      openTagEnd: gtIndex + 1,
      closeTagStart: closeStart,
      selfClosing: false,
      attrsRaw,
      innerXml: xml.slice(gtIndex + 1, closeStart),
      rawXml: xml.slice(idx, end),
    };
  }
  return null;
}

function findAllElements(xml: string, tagName: string): XmlElementSlice[] {
  const results: XmlElementSlice[] = [];
  let cursor = 0;
  while (cursor < xml.length) {
    const el = findNextElement(xml, tagName, cursor);
    if (!el) break;
    results.push(el);
    cursor = el.end;
  }
  return results;
}

function parseXmlAttrs(attrsRaw: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  if (!attrsRaw) return attrs;
  const re = /([A-Za-z0-9_:\-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(attrsRaw)) !== null) {
    attrs[m[1]] = decodeXmlEntities(m[2] ?? m[3] ?? '');
  }
  return attrs;
}

function stripRowStyleAttrs(attrsRaw: string): string {
  // Keep row height, position, hidden, outlineLevel, etc.; strip row-level s="..." and customFormat="..."
  return attrsRaw
    .replace(/\s+s\s*=\s*(?:"[^"]*"|'[^']*')/g, '')
    .replace(/\s+customFormat\s*=\s*(?:"[^"]*"|'[^']*')/g, '')
    .trim();
}

function extractSharedStrings(sstXml: string | null): string[] {
  if (!sstXml) return [];
  const sis = findAllElements(sstXml, 'si');
  return sis.map((si) => {
    // Strip phonetic runs <rPh>...</rPh> before collecting <t> elements
    let cleanInner = si.innerXml;
    while (true) {
      const ph = findNextElement(cleanInner, 'rPh', 0);
      if (!ph) break;
      cleanInner = cleanInner.slice(0, ph.start) + cleanInner.slice(ph.end);
    }
    const ts = findAllElements(cleanInner, 't');
    return ts.map((t) => decodeXmlEntities(t.innerXml)).join('');
  });
}

function extractInlineStringText(isInnerXml: string): string {
  let clean = isInnerXml;
  while (true) {
    const ph = findNextElement(clean, 'rPh', 0);
    if (!ph) break;
    clean = clean.slice(0, ph.start) + clean.slice(ph.end);
  }
  const ts = findAllElements(clean, 't');
  return ts.map((t) => decodeXmlEntities(t.innerXml)).join('');
}

interface ParsedXmlCell {
  row: number;
  col: number;
  ref: string;
  sAttr: string;
  tAttr: string;
  hasFormula: boolean;
  formulaAttrsRaw: string;
  formulaText: string;
  valueText: string;
  resolvedText: string;
  rawXml: string;
  startInRow: number;
  endInRow: number;
}

interface ParsedXmlRow {
  rowNumber: number;
  attrsRaw: string;
  rawXml: string;
  innerXml: string;
  selfClosing: boolean;
  startInSheetData: number;
  endInSheetData: number;
  cells: ParsedXmlCell[];
}

interface ParsedWorksheetModel {
  rawXml: string;
  sheetDataSlice: XmlElementSlice | null;
  mergeCellsSlice: XmlElementSlice | null;
  hyperlinksSlice: XmlElementSlice | null;
  colsRaw: string;
  sheetViewsRaw: string;
  sheetFormatPrRaw: string;
  pageMarginsRaw: string;
  pageSetupRaw: string;
  dimensionRaw: string;
  hasDrawings: boolean;
  hasPivotTables: boolean;
  hasConditionalFormatting: boolean;
  merges: Array<{ ref: string; rawXml: string; sr: number; sc: number; er: number; ec: number }>;
  rows: ParsedXmlRow[];
  cellMap: Map<string, ParsedXmlCell>; // `${row}:${col}`
  maxRow: number;
  maxCol: number;
}

function parseWorksheetXmlModel(
  sheetXml: string,
  sharedStrings: string[]
): ParsedWorksheetModel {
  const sheetDataSlice = findNextElement(sheetXml, 'sheetData', 0);
  const mergeCellsSlice = findNextElement(sheetXml, 'mergeCells', 0);
  const hyperlinksSlice = findNextElement(sheetXml, 'hyperlinks', 0);

  const colsSlice = findNextElement(sheetXml, 'cols', 0);
  const sheetViewsSlice = findNextElement(sheetXml, 'sheetViews', 0);
  const sheetFormatPrSlice = findNextElement(sheetXml, 'sheetFormatPr', 0);
  const pageMarginsSlice = findNextElement(sheetXml, 'pageMargins', 0);
  const pageSetupSlice = findNextElement(sheetXml, 'pageSetup', 0);
  const dimensionSlice = findNextElement(sheetXml, 'dimension', 0);

  const hasDrawings =
    findNextElement(sheetXml, 'drawing', 0) !== null ||
    findNextElement(sheetXml, 'legacyDrawing', 0) !== null;
  const hasConditionalFormatting = findNextElement(sheetXml, 'conditionalFormatting', 0) !== null;

  const merges: ParsedWorksheetModel['merges'] = [];
  if (mergeCellsSlice && !mergeCellsSlice.selfClosing) {
    const mergeEls = findAllElements(mergeCellsSlice.innerXml, 'mergeCell');
    for (const m of mergeEls) {
      const attrs = parseXmlAttrs(m.attrsRaw);
      const parsed = parseRangeRef(attrs.ref || '');
      if (parsed) {
        merges.push({
          ref: attrs.ref,
          rawXml: m.rawXml,
          ...parsed,
        });
      }
    }
  }

  const rows: ParsedXmlRow[] = [];
  const cellMap = new Map<string, ParsedXmlCell>();
  let maxRow = 0;
  let maxCol = 0;

  if (sheetDataSlice && !sheetDataSlice.selfClosing) {
    const rowEls = findAllElements(sheetDataSlice.innerXml, 'row');
    let implicitRow = 0;
    for (const rEl of rowEls) {
      const rAttrs = parseXmlAttrs(rEl.attrsRaw);
      const rowNum = rAttrs.r ? Number(rAttrs.r) : implicitRow + 1;
      implicitRow = rowNum;
      if (rowNum > maxRow) maxRow = rowNum;

      const cells: ParsedXmlCell[] = [];
      if (!rEl.selfClosing) {
        const cEls = findAllElements(rEl.innerXml, 'c');
        let implicitCol = 0;
        for (const cEl of cEls) {
          const cAttrs = parseXmlAttrs(cEl.attrsRaw);
          let row = rowNum;
          let col = implicitCol + 1;
          let ref = cAttrs.r || '';
          if (ref) {
            const parsedRef = parseCellRef(ref);
            if (parsedRef) {
              row = parsedRef.row;
              col = parsedRef.col;
            }
          } else {
            ref = `${numberToColLetters(col)}${row}`;
          }
          implicitCol = col;
          if (row > maxRow) maxRow = row;
          if (col > maxCol) maxCol = col;

          const fEl = !cEl.selfClosing ? findNextElement(cEl.innerXml, 'f', 0) : null;
          const vEl = !cEl.selfClosing ? findNextElement(cEl.innerXml, 'v', 0) : null;
          const isEl = !cEl.selfClosing ? findNextElement(cEl.innerXml, 'is', 0) : null;

          const tAttr = cAttrs.t || '';
          const sAttr = cAttrs.s || '';
          const hasFormula = fEl !== null;
          const formulaAttrsRaw = fEl?.attrsRaw || '';
          const formulaText = fEl && !fEl.selfClosing ? decodeXmlEntities(fEl.innerXml) : '';
          const valueText = vEl && !vEl.selfClosing ? decodeXmlEntities(vEl.innerXml) : '';

          let resolvedText = '';
          if (tAttr === 's') {
            const idx = Number(valueText);
            resolvedText = Number.isInteger(idx) && idx >= 0 && idx < sharedStrings.length ? sharedStrings[idx] : '';
          } else if (tAttr === 'inlineStr') {
            resolvedText = isEl ? extractInlineStringText(isEl.innerXml) : '';
          } else if (tAttr === 'b') {
            resolvedText = valueText === '1' ? 'TRUE' : 'FALSE';
          } else {
            resolvedText = valueText;
          }

          const cellObj: ParsedXmlCell = {
            row,
            col,
            ref,
            sAttr,
            tAttr,
            hasFormula,
            formulaAttrsRaw,
            formulaText,
            valueText,
            resolvedText: resolvedText.replace(/\r?\n/g, ' ').trim(),
            rawXml: cEl.rawXml,
            startInRow: cEl.start,
            endInRow: cEl.end,
          };
          cells.push(cellObj);
          cellMap.set(`${row}:${col}`, cellObj);
        }
      }

      rows.push({
        rowNumber: rowNum,
        attrsRaw: rEl.attrsRaw,
        rawXml: rEl.rawXml,
        innerXml: rEl.innerXml,
        selfClosing: rEl.selfClosing,
        startInSheetData: rEl.start,
        endInSheetData: rEl.end,
        cells,
      });
    }
  }

  return {
    rawXml: sheetXml,
    sheetDataSlice,
    mergeCellsSlice,
    hyperlinksSlice,
    colsRaw: colsSlice?.rawXml || '',
    sheetViewsRaw: sheetViewsSlice?.rawXml || '',
    sheetFormatPrRaw: sheetFormatPrSlice?.rawXml || '',
    pageMarginsRaw: pageMarginsSlice?.rawXml || '',
    pageSetupRaw: pageSetupSlice?.rawXml || '',
    dimensionRaw: dimensionSlice?.rawXml || '',
    hasDrawings,
    hasPivotTables: false,
    hasConditionalFormatting,
    merges,
    rows,
    cellMap,
    maxRow,
    maxCol,
  };
}

// ---------------------------------------------------------------------------
// Factory, Zone & Global Header Classification (Row + Column 2D Ownership)
// ---------------------------------------------------------------------------

type BlockOwner = 'GLOBAL' | SplitFactoryTarget | 'UNRELATED';

function detectTargetFactoryInText(raw: string): SplitFactoryTarget | null {
  const norm = (raw || '').trim().toUpperCase().replace(/\s+/g, ' ');
  if (!norm) return null;
  if (/\bALEX[\s\-_]*12\b/.test(norm)) return 'ALEX 12';
  if (/\bALEX[\s\-_]*1\b(?!\d)/.test(norm)) return 'ALEX 1';
  if (/\bALEX[\s\-_]*3\b(?!\d)/.test(norm)) return 'ALEX 3';
  if (/\bALEX[\s\-_]*5\b(?!\d)/.test(norm)) return 'ALEX 5';
  return null;
}

function detectUnrelatedSectionBannerText(raw: string): boolean {
  const norm = (raw || '').trim().toUpperCase().replace(/\s+/g, ' ');
  if (!norm) return false;
  // Other ALEX factories (ALEX 2, ALEX 4, ALEX 6, ALEX 7, ALEX 8, ALEX 9, ALEX 10, ALEX 11, etc.)
  const alexNumMatch = /\bALEX[\s\-_]*(\d+)\b/.exec(norm);
  if (alexNumMatch?.[1]) {
    const num = Number(alexNumMatch[1]);
    if (num !== 1 && num !== 3 && num !== 5 && num !== 12) return true;
  }
  // Subcontractors / non-target planning blocks
  return (
    /^ANM\b/.test(norm) ||
    /^GMG\b/.test(norm) ||
    /^MAY\s*TEX\b/.test(norm) ||
    /^FABULOUS\b/.test(norm) ||
    /^TSA\b/.test(norm) ||
    /^BC\s*1\b/.test(norm) ||
    /^SUB[\s\-]*CON(?:TRACT(?:OR)?)?\b/.test(norm) ||
    /^SANMAR\s*-\s*NOV/.test(norm)
  );
}

function detectZoneLabel(raw: string): string | null {
  const m = /\bZONE\s*(\d+|[A-Z])\b/i.exec((raw || '').trim());
  if (!m?.[1]) return null;
  return `Zone ${m[1].toUpperCase()}`;
}

function isSummaryFooterRowForFactory(
  rowCellsText: (c: number) => string,
  maxCol: number,
  colIdx: number,
  bannerFactory: SplitFactoryTarget | null,
  bannerUnrelated: boolean
): boolean {
  if (!bannerFactory && !bannerUnrelated) return false;
  const cellText = rowCellsText(colIdx).trim();
  // Summary footer rows in Master Plan look like: Col A = "Alex 1" or "ANM" or "TSA" or "Fab", followed by style names & dates to the right
  const looksLikeShortFooterTag =
    colIdx <= 2 &&
    (/^(?:ALEX\s*(?:1|3|5|12)|ANM|FAB|TSA|GMG)$/i.test(cellText) ||
      !/\b(?:MC|ZONE|\d{2,})\b/i.test(cellText));
  if (!looksLikeShortFooterTag) return false;

  let populatedRight = 0;
  let hasDateLikeRight = false;
  for (let c = colIdx + 1; c <= Math.min(maxCol, colIdx + 12); c++) {
    const t = rowCellsText(c).trim();
    if (!t) continue;
    populatedRight++;
    if (/^\d{1,2}-[A-Za-z]{3}-\d{2,4}$/.test(t) || /^\d{5}$/.test(t)) {
      hasDateLikeRight = true;
    }
  }
  return populatedRight >= 2 && hasDateLikeRight;
}

interface SheetOwnershipClassification {
  isPlanSheet: boolean;
  factoriesFound: SplitFactoryTarget[];
  zonesByFactory: Record<SplitFactoryTarget, string[]>;
  globalHeaderRows: number[];
  factoryRowBounds: Record<SplitFactoryTarget, { startRow: number; endRow: number } | null>;
  getOwner: (row: number, col: number) => BlockOwner;
  analysisText: (row: number, col: number) => string;
}

function classifyWorksheetBlocks(model: ParsedWorksheetModel): SheetOwnershipClassification {
  const effectiveMaxCol = Math.max(1, model.maxCol);
  const effectiveMaxRow = Math.max(1, model.maxRow);

  // Build merge lookup so merged banner text at top-left is only evaluated once at top-left
  const mergeTopLeftByCoord = new Map<string, { sr: number; sc: number; er: number; ec: number }>();
  for (const m of model.merges) {
    for (let r = m.sr; r <= m.er; r++) {
      for (let c = m.sc; c <= m.ec; c++) {
        mergeTopLeftByCoord.set(`${r}:${c}`, m);
      }
    }
  }

  const getDirectText = (r: number, c: number): string =>
    model.cellMap.get(`${r}:${c}`)?.resolvedText || '';

  const analysisText = (r: number, c: number): string => {
    const direct = getDirectText(r, c);
    if (direct) return direct;
    const m = mergeTopLeftByCoord.get(`${r}:${c}`);
    if (m) return getDirectText(m.sr, m.sc);
    return '';
  };

  // Detect all section banners row by row
  interface RowBanner {
    col: number;
    owner: SplitFactoryTarget | 'UNRELATED';
  }

  const rowBanners = new Map<number, RowBanner[]>();
  const factoriesFoundSet = new Set<SplitFactoryTarget>();

  // Check if a cell is strictly a global title cell (e.g. "Alpine Egypt - Cluster 1 Prod Plan" or single cell mentioning 2+ factories like "ALEX 1 + ALEX 3")
  const isGlobalTitleCell = (r: number, cellText: string): boolean => {
    if (r > 5) return false;
    const up = (cellText || '').toUpperCase().trim();
    if (!up) return false;
    const mentionedAlex = new Set<string>();
    const alexMatches = up.matchAll(/\bALEX[\s\-_]*(12|[1-9]\d?)\b/g);
    for (const m of alexMatches) {
      if (m[1]) mentionedAlex.add(m[1]);
    }
    if (mentionedAlex.size >= 2) return true;
    return (
      (/CLUSTER|MASTER\s*PLAN|PROD(?:UCTION)?\s*PLAN|AS\s+OF/.test(up) &&
        !/^ALEX\s*(1|3|5|12)\b/.test(up)) ||
      (up.includes('2045') && up.includes('3475'))
    );
  };

  for (let r = 1; r <= effectiveMaxRow; r++) {
    const banners: RowBanner[] = [];
    for (let c = 1; c <= effectiveMaxCol; c++) {
      // Skip non-origin columns of a merge on the same row so merged banners aren't duplicated
      const m = mergeTopLeftByCoord.get(`${r}:${c}`);
      if (m && c > m.sc) continue;

      const txt = getDirectText(r, c);
      if (!txt) continue;
      if (isGlobalTitleCell(r, txt)) continue;

      const facTarget = detectTargetFactoryInText(txt);
      const isUnrelatedBanner = !facTarget && detectUnrelatedSectionBannerText(txt);
      if (!facTarget && !isUnrelatedBanner) continue;

      // Verify this is not a summary footer row at the bottom of a factory block
      if (isSummaryFooterRowForFactory((cc) => getDirectText(r, cc), effectiveMaxCol, c, facTarget, isUnrelatedBanner)) {
        continue;
      }

      // Also skip if it looks like a garment style description containing "ALEX" inside a numbered slot row
      const col1Txt = getDirectText(r, 1);
      if (c > 1 && /^\d+$/.test(col1Txt) && Number(col1Txt) >= 1 && Number(col1Txt) <= 20) {
        continue;
      }

      if (facTarget) {
        factoriesFoundSet.add(facTarget);
        banners.push({ col: c, owner: facTarget });
      } else if (isUnrelatedBanner) {
        banners.push({ col: c, owner: 'UNRELATED' });
      }
    }

    if (banners.length > 0) {
      rowBanners.set(r, banners);
    }
  }

  // Build 2D ownership table per row (sparse by col segment runs)
  const sortedBannerRows = Array.from(rowBanners.keys()).sort((a, b) => a - b);
  const firstBannerRow = sortedBannerRows[0] ?? Number.MAX_SAFE_INTEGER;
  const globalHeaderRows: number[] = [];
  for (let r = 1; r < Math.min(firstBannerRow, effectiveMaxRow + 1); r++) {
    globalHeaderRows.push(r);
  }

  type ColSpanOwner = { colStart: number; colEnd: number; owner: BlockOwner };
  const rowOwnership = new Array<ColSpanOwner[]>(effectiveMaxRow + 1);

  let currentRowSpans: ColSpanOwner[] = [
    { colStart: 1, colEnd: effectiveMaxCol, owner: 'GLOBAL' },
  ];

  for (let r = 1; r <= effectiveMaxRow; r++) {
    const banners = rowBanners.get(r);
    if (banners && banners.length > 0) {
      if (banners.length === 1) {
        currentRowSpans = [
          { colStart: 1, colEnd: effectiveMaxCol, owner: banners[0].owner },
        ];
      } else {
        // Side-by-side blocks on row r
        const spans: ColSpanOwner[] = [];
        for (let b = 0; b < banners.length; b++) {
          const startCol = b === 0 ? 1 : Math.max(1, banners[b].col);
          const endCol =
            b + 1 < banners.length ? Math.max(startCol, banners[b + 1].col - 1) : effectiveMaxCol;
          spans.push({
            colStart: startCol,
            colEnd: endCol,
            owner: banners[b].owner,
          });
        }
        currentRowSpans = spans;
      }
    }
    rowOwnership[r] = currentRowSpans;
  }

  const getOwner = (row: number, col: number): BlockOwner => {
    if (row < 1 || row > effectiveMaxRow) return 'GLOBAL';
    const spans = rowOwnership[row];
    if (!spans) return 'GLOBAL';
    for (const sp of spans) {
      if (col >= sp.colStart && col <= sp.colEnd) return sp.owner;
    }
    return spans[spans.length - 1]?.owner || 'GLOBAL';
  };

  // Detect zones & row bounds per factory
  const zonesSetByFactory: Record<SplitFactoryTarget, Set<string>> = {
    'ALEX 1': new Set(),
    'ALEX 3': new Set(),
    'ALEX 5': new Set(),
    'ALEX 12': new Set(),
  };
  const factoryRowBounds: Record<SplitFactoryTarget, { startRow: number; endRow: number } | null> = {
    'ALEX 1': null,
    'ALEX 3': null,
    'ALEX 5': null,
    'ALEX 12': null,
  };

  for (let r = 1; r <= effectiveMaxRow; r++) {
    for (let c = 1; c <= effectiveMaxCol; c++) {
      const owner = getOwner(r, c);
      if (owner === 'GLOBAL' || owner === 'UNRELATED') continue;

      const hasCell = model.cellMap.has(`${r}:${c}`);
      if (hasCell) {
        const cur = factoryRowBounds[owner];
        if (!cur) {
          factoryRowBounds[owner] = { startRow: r, endRow: r };
        } else {
          cur.startRow = Math.min(cur.startRow, r);
          cur.endRow = Math.max(cur.endRow, r);
        }
      }

      const txt = getDirectText(r, c);
      if (txt) {
        const z = detectZoneLabel(txt);
        if (z) zonesSetByFactory[owner].add(z);
      }
    }
  }

  const zonesByFactory: Record<SplitFactoryTarget, string[]> = {
    'ALEX 1': Array.from(zonesSetByFactory['ALEX 1']),
    'ALEX 3': Array.from(zonesSetByFactory['ALEX 3']),
    'ALEX 5': Array.from(zonesSetByFactory['ALEX 5']),
    'ALEX 12': Array.from(zonesSetByFactory['ALEX 12']),
  };

  const factoriesFound = Array.from(factoriesFoundSet);
  const isPlanSheet =
    factoriesFound.length >= 2 ||
    (factoriesFound.length === 1 && sortedBannerRows.length >= 2);

  return {
    isPlanSheet,
    factoriesFound,
    zonesByFactory,
    globalHeaderRows,
    factoryRowBounds,
    getOwner,
    analysisText,
  };
}

// ---------------------------------------------------------------------------
// Native OOXML Worksheet & CalcChain Surgical Separation
// ---------------------------------------------------------------------------

interface SharedFormulaMasterInfo {
  si: string;
  masterRow: number;
  masterCol: number;
  masterFormula: string;
}

function collectSharedFormulaMasters(model: ParsedWorksheetModel): Map<string, SharedFormulaMasterInfo> {
  const map = new Map<string, SharedFormulaMasterInfo>();
  for (const row of model.rows) {
    for (const cell of row.cells) {
      if (!cell.hasFormula) continue;
      const fAttrs = parseXmlAttrs(cell.formulaAttrsRaw);
      if (fAttrs.t === 'shared' && fAttrs.si !== undefined && cell.formulaText) {
        if (!map.has(fAttrs.si)) {
          map.set(fAttrs.si, {
            si: fAttrs.si,
            masterRow: cell.row,
            masterCol: cell.col,
            masterFormula: cell.formulaText,
          });
        }
      }
    }
  }
  return map;
}

function replaceFormulaElementInCellXml(cellRawXml: string, newFormulaText: string): string {
  const fSlice = findNextElement(cellRawXml, 'f', 0);
  if (!fSlice) return cellRawXml;
  const escaped = escapeXmlText(newFormulaText);
  return (
    cellRawXml.slice(0, fSlice.start) +
    `<f>${escaped}</f>` +
    cellRawXml.slice(fSlice.end)
  );
}

interface SheetRewriteOutcome {
  rewrittenXml: string;
  clearedCellRefs: Set<string>;
  preservedCellsCount: number;
  clearedCellsCount: number;
  preservedMergesCount: number;
  preservedFormulasCount: number;
  materializedSharedFormulasCount: number;
  crossFactoryFormulaRefs: Array<{ cellRef: string; referencedRef: string }>;
}

function rewriteWorksheetForFactory(
  model: ParsedWorksheetModel,
  classification: SheetOwnershipClassification,
  targetFactory: SplitFactoryTarget
): SheetRewriteOutcome {
  const keepCell = (r: number, c: number): boolean => {
    const owner = classification.getOwner(r, c);
    return owner === 'GLOBAL' || owner === targetFactory;
  };

  const sharedMasters = collectSharedFormulaMasters(model);
  // Check which shared formula groups span across a cleared cell (so kept cells must stay valid)
  const siHasClearedCell = new Set<string>();
  for (const row of model.rows) {
    for (const cell of row.cells) {
      if (!cell.hasFormula) continue;
      const fAttrs = parseXmlAttrs(cell.formulaAttrsRaw);
      if (fAttrs.t === 'shared' && fAttrs.si !== undefined) {
        if (!keepCell(cell.row, cell.col)) {
          siHasClearedCell.add(fAttrs.si);
        }
      }
    }
  }

  const clearedCellRefs = new Set<string>();
  let preservedCellsCount = 0;
  let clearedCellsCount = 0;
  let preservedFormulasCount = 0;
  let materializedSharedFormulasCount = 0;
  const crossFactoryFormulaRefs: Array<{ cellRef: string; referencedRef: string }> = [];

  // 1. Rebuild <sheetData> cleanly keeping exact row numbers, heights, and preserved cell XML verbatim
  let newSheetDataXml = model.sheetDataSlice?.rawXml || '<sheetData/>';
  if (model.sheetDataSlice && !model.sheetDataSlice.selfClosing) {
    const inner = model.sheetDataSlice.innerXml;
    const rowParts: string[] = [];
    let prevRowCursor = 0;

    for (const row of model.rows) {
      rowParts.push(inner.slice(prevRowCursor, row.startInSheetData));

      if (row.selfClosing) {
        rowParts.push(row.rawXml);
        prevRowCursor = row.endInSheetData;
        continue;
      }

      let rowHasKeptCells = false;
      const cellParts: string[] = [];
      let prevCellCursor = 0;

      for (const cell of row.cells) {
        const keep = keepCell(cell.row, cell.col);
        if (keep) {
          rowHasKeptCells = true;
          preservedCellsCount++;

          let outCellXml = cell.rawXml;
          let effectiveFormula = cell.formulaText;

          if (cell.hasFormula) {
            preservedFormulasCount++;
            const fAttrs = parseXmlAttrs(cell.formulaAttrsRaw);
            if (fAttrs.t === 'shared' && fAttrs.si !== undefined && siHasClearedCell.has(fAttrs.si)) {
              const master = sharedMasters.get(fAttrs.si);
              if (master) {
                const shifted = shiftExcelFormula(
                  master.masterFormula,
                  cell.row - master.masterRow,
                  cell.col - master.masterCol
                );
                effectiveFormula = shifted;
                outCellXml = replaceFormulaElementInCellXml(cell.rawXml, shifted);
                materializedSharedFormulasCount++;
              }
            }

            if (effectiveFormula) {
              const refs = extractLocalFormulaCellRefs(effectiveFormula);
              for (const rr of refs) {
                // Only check bounded refs (not giant whole-column 1048576 scans)
                const erClamped = Math.min(rr.er, model.maxRow);
                const ecClamped = Math.min(rr.ec, model.maxCol);
                let hitCleared = false;
                for (let rScan = rr.sr; rScan <= erClamped && !hitCleared; rScan++) {
                  for (let cScan = rr.sc; cScan <= ecClamped; cScan++) {
                    if (!keepCell(rScan, cScan)) {
                      hitCleared = true;
                      crossFactoryFormulaRefs.push({
                        cellRef: cell.ref,
                        referencedRef: `${numberToColLetters(cScan)}${rScan}`,
                      });
                      break;
                    }
                  }
                }
              }
            }
          }

          cellParts.push(row.innerXml.slice(prevCellCursor, cell.startInRow));
          cellParts.push(outCellXml);
          prevCellCursor = cell.endInRow;
        } else {
          clearedCellsCount++;
          clearedCellRefs.add(cell.ref);
          // Skip emitting unrelated cell XML -> clean blank cell at exact row/col position
          cellParts.push(row.innerXml.slice(prevCellCursor, cell.startInRow));
          prevCellCursor = cell.endInRow;
        }
      }

      cellParts.push(row.innerXml.slice(prevCellCursor));
      const newRowInner = cellParts.join('');

      if (rowHasKeptCells) {
        // Keep <row ...> attributes verbatim
        const openTagEnd = row.rawXml.indexOf('>') + 1;
        rowParts.push(row.rawXml.slice(0, openTagEnd) + newRowInner + '</row>');
      } else {
        // Keep exact row number, height, hidden, outlineLevel; strip row-level customFormat/style so cleared rows are clean blank space
        const cleanedAttrs = stripRowStyleAttrs(row.attrsRaw);
        rowParts.push(`<row${cleanedAttrs ? ' ' + cleanedAttrs : ''}/>`);
      }

      prevRowCursor = row.endInSheetData;
    }

    rowParts.push(inner.slice(prevRowCursor));
    const openSheetDataEnd = model.sheetDataSlice.rawXml.indexOf('>') + 1;
    newSheetDataXml =
      model.sheetDataSlice.rawXml.slice(0, openSheetDataEnd) +
      rowParts.join('') +
      '</sheetData>';
  }

  // 2. Filter <mergeCells> keeping every merge touching any kept cell or global header
  let preservedMergesCount = 0;
  let newMergeCellsXml: string | null = null;
  if (model.mergeCellsSlice) {
    const keptMerges = model.merges.filter((m) => {
      for (let r = m.sr; r <= m.er; r++) {
        for (let c = m.sc; c <= m.ec; c++) {
          if (keepCell(r, c)) return true;
        }
      }
      return false;
    });
    preservedMergesCount = keptMerges.length;
    if (keptMerges.length > 0) {
      newMergeCellsXml = `<mergeCells count="${keptMerges.length}">${keptMerges
        .map((m) => m.rawXml)
        .join('')}</mergeCells>`;
    } else {
      newMergeCellsXml = '';
    }
  }

  // 3. Filter <hyperlinks> only if hyperlink belongs to a cleared cell
  let newHyperlinksXml: string | null = null;
  if (model.hyperlinksSlice && !model.hyperlinksSlice.selfClosing) {
    const linkEls = findAllElements(model.hyperlinksSlice.innerXml, 'hyperlink');
    const keptLinks = linkEls.filter((el) => {
      const ref = parseXmlAttrs(el.attrsRaw).ref || '';
      return !clearedCellRefs.has(ref);
    });
    if (keptLinks.length === 0) {
      newHyperlinksXml = '';
    } else if (keptLinks.length !== linkEls.length) {
      newHyperlinksXml = `<hyperlinks>${keptLinks.map((l) => l.rawXml).join('')}</hyperlinks>`;
    }
  }

  // Splice only modified sections into sheetXml while keeping every other XML tag byte-for-byte intact
  const replacements: Array<{ start: number; end: number; value: string }> = [];
  if (model.sheetDataSlice) {
    replacements.push({
      start: model.sheetDataSlice.start,
      end: model.sheetDataSlice.end,
      value: newSheetDataXml,
    });
  }
  if (model.mergeCellsSlice && newMergeCellsXml !== null) {
    replacements.push({
      start: model.mergeCellsSlice.start,
      end: model.mergeCellsSlice.end,
      value: newMergeCellsXml,
    });
  }
  if (model.hyperlinksSlice && newHyperlinksXml !== null) {
    replacements.push({
      start: model.hyperlinksSlice.start,
      end: model.hyperlinksSlice.end,
      value: newHyperlinksXml,
    });
  }

  replacements.sort((a, b) => a.start - b.start);
  const outParts: string[] = [];
  let cursor = 0;
  for (const rep of replacements) {
    outParts.push(model.rawXml.slice(cursor, rep.start));
    outParts.push(rep.value);
    cursor = rep.end;
  }
  outParts.push(model.rawXml.slice(cursor));

  return {
    rewrittenXml: outParts.join(''),
    clearedCellRefs,
    preservedCellsCount,
    clearedCellsCount,
    preservedMergesCount,
    preservedFormulasCount,
    materializedSharedFormulasCount,
    crossFactoryFormulaRefs,
  };
}

function pruneCalcChainXml(
  calcChainXml: string,
  clearedBySheetId: Map<string, Set<string>>
): string {
  const rootSlice = findNextElement(calcChainXml, 'calcChain', 0);
  if (!rootSlice || rootSlice.selfClosing) return calcChainXml;

  const entries = findAllElements(rootSlice.innerXml, 'c');
  if (entries.length === 0) return calcChainXml;

  let currentSheetId = '';
  let prevWasDroppedWithI = false;
  const keptXmlParts: string[] = [];

  for (const entry of entries) {
    const attrs = parseXmlAttrs(entry.attrsRaw);
    const explicitSheetId = attrs.i || '';
    if (explicitSheetId) {
      currentSheetId = explicitSheetId;
    }

    const clearedSet = clearedBySheetId.get(currentSheetId);
    const isCleared = Boolean(clearedSet && attrs.r && clearedSet.has(attrs.r));

    if (isCleared) {
      if (explicitSheetId) {
        prevWasDroppedWithI = true;
      }
      continue;
    }

    let entryXml = entry.rawXml;
    if (prevWasDroppedWithI && !explicitSheetId && currentSheetId) {
      // Carry forward omitted sheet index i="..." to next surviving node on the same sheet
      entryXml = entryXml.replace('<c ', `<c i="${currentSheetId}" `);
      prevWasDroppedWithI = false;
    } else if (explicitSheetId) {
      prevWasDroppedWithI = false;
    }

    keptXmlParts.push(entryXml);
  }

  const openEnd = rootSlice.rawXml.indexOf('>') + 1;
  const newRoot =
    keptXmlParts.length > 0
      ? rootSlice.rawXml.slice(0, openEnd) + keptXmlParts.join('') + '</calcChain>'
      : `<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`;

  return (
    calcChainXml.slice(0, rootSlice.start) +
    newRoot +
    calcChainXml.slice(rootSlice.end)
  );
}

// ---------------------------------------------------------------------------
// Workbook Sheet & Relationship Discovery
// ---------------------------------------------------------------------------

interface WorkbookSheetEntry {
  name: string;
  sheetId: string;
  rId: string;
  targetPath: string; // e.g. 'xl/worksheets/sheet1.xml'
}

function resolveWorkbookSheets(workbookXml: string, relsXml: string): WorkbookSheetEntry[] {
  const relMap = new Map<string, string>();
  const relEls = findAllElements(relsXml, 'Relationship');
  for (const r of relEls) {
    const attrs = parseXmlAttrs(r.attrsRaw);
    if (attrs.Id && attrs.Target) {
      const normalized = attrs.Target.startsWith('/')
        ? attrs.Target.slice(1)
        : attrs.Target.startsWith('xl/')
          ? attrs.Target
          : `xl/${attrs.Target.replace(/^\.\//, '')}`;
      relMap.set(attrs.Id, normalized);
    }
  }

  const sheetEls = findAllElements(workbookXml, 'sheet');
  const entries: WorkbookSheetEntry[] = [];
  for (const s of sheetEls) {
    const attrs = parseXmlAttrs(s.attrsRaw);
    const rId = attrs['r:id'] || '';
    const targetPath = relMap.get(rId) || '';
    if (attrs.name && targetPath) {
      entries.push({
        name: attrs.name,
        sheetId: attrs.sheetId || '',
        rId,
        targetPath,
      });
    }
  }
  return entries;
}

// ---------------------------------------------------------------------------
// Mandatory Pre-Download OOXML Verification Engine
// ---------------------------------------------------------------------------

async function validateSplitWorkbookPreservation(params: {
  targetFactory: SplitFactoryTarget;
  sourceZip: JSZip;
  outputBuffer: Uint8Array;
  sharedStrings: string[];
  sheetEntries: WorkbookSheetEntry[];
  sourceModels: Map<string, { model: ParsedWorksheetModel; cls: SheetOwnershipClassification }>;
  rewriteStatsByPath: Map<string, SheetRewriteOutcome>;
}): Promise<{
  passed: boolean;
  checks: SplitValidationChecks;
  detectedZones: string[];
  previewRows: FactorySplitResult['previewRows'];
  errors: string[];
  limitations: string[];
}> {
  const errors: string[] = [];
  const limitations: string[] = [];

  const outZip = await JSZip.loadAsync(params.outputBuffer);
  const outWorkbookXml = await outZip.file('xl/workbook.xml')?.async('string');
  const outRelsXml = await outZip.file('xl/_rels/workbook.xml.rels')?.async('string');

  if (!outWorkbookXml || !outRelsXml) {
    return {
      passed: false,
      checks: {
        layoutUnchanged: false,
        remainingFactoryDataValid: false,
        zonesPreserved: false,
        planningValuesUnaltered: false,
        noRowOrColShifted: false,
        formulasAndFormattingUnchanged: false,
        calcChainConsistent: false,
      },
      detectedZones: [],
      previewRows: [],
      errors: ['Output workbook is missing core xl/workbook.xml or relationships.'],
      limitations: [],
    };
  }

  const outSheets = resolveWorkbookSheets(outWorkbookXml, outRelsXml);
  let layoutUnchanged = outSheets.length === params.sheetEntries.length;
  let remainingFactoryDataValid = false;
  let zonesPreserved = true;
  let planningValuesUnaltered = true;
  let noRowOrColShifted = true;
  let formulasAndFormattingUnchanged = true;
  let calcChainConsistent = true;

  if (!layoutUnchanged) {
    errors.push(`Worksheet count changed (expected ${params.sheetEntries.length}, got ${outSheets.length}).`);
  }

  const detectedZonesSet = new Set<string>();
  const previewRows: FactorySplitResult['previewRows'] = [];
  const clearedRefsBySheetId = new Map<string, Set<string>>();

  for (let idx = 0; idx < params.sheetEntries.length; idx++) {
    const srcSheet = params.sheetEntries[idx];
    const outSheet = outSheets[idx];
    if (!outSheet || outSheet.name !== srcSheet.name) {
      layoutUnchanged = false;
      errors.push(`Worksheet name mismatch at index ${idx}: expected "${srcSheet.name}".`);
      continue;
    }

    const srcInfo = params.sourceModels.get(srcSheet.targetPath);
    const outXml = await outZip.file(outSheet.targetPath)?.async('string');
    if (!srcInfo || !outXml) {
      layoutUnchanged = false;
      errors.push(`Missing worksheet XML for "${srcSheet.name}".`);
      continue;
    }

    const { model: srcModel, cls: srcCls } = srcInfo;
    if (!srcCls.isPlanSheet) {
      // Untouched supporting sheet must match byte-for-byte
      if (outXml !== srcModel.rawXml) {
        layoutUnchanged = false;
        errors.push(`Supporting worksheet "${srcSheet.name}" was unexpectedly modified.`);
      }
      continue;
    }

    const rewriteOutcome = params.rewriteStatsByPath.get(srcSheet.targetPath);
    if (rewriteOutcome) {
      clearedRefsBySheetId.set(srcSheet.sheetId, rewriteOutcome.clearedCellRefs);
      if (rewriteOutcome.materializedSharedFormulasCount > 0) {
        limitations.push(
          `On "${srcSheet.name}", ${rewriteOutcome.materializedSharedFormulasCount} shared formula cell(s) spanning cleared rows were converted into explicit cell formulas to keep calculations intact.`
        );
      }
      if (rewriteOutcome.crossFactoryFormulaRefs.length > 0) {
        const sampleRefs = rewriteOutcome.crossFactoryFormulaRefs
          .slice(0, 3)
          .map((x) => `${x.cellRef}->${x.referencedRef}`)
          .join(', ');
        limitations.push(
          `On "${srcSheet.name}", preserved formula(s) (${sampleRefs}${rewriteOutcome.crossFactoryFormulaRefs.length > 3 ? '...' : ''}) reference cleared cells outside ${params.targetFactory}; formulas were kept unchanged without altering original definitions.`
        );
      }
    }

    const outModel = parseWorksheetXmlModel(outXml, params.sharedStrings);

    // 1. Structural layout tags must be verbatim identical
    if (
      outModel.colsRaw !== srcModel.colsRaw ||
      outModel.sheetViewsRaw !== srcModel.sheetViewsRaw ||
      outModel.sheetFormatPrRaw !== srcModel.sheetFormatPrRaw ||
      outModel.pageMarginsRaw !== srcModel.pageMarginsRaw ||
      outModel.pageSetupRaw !== srcModel.pageSetupRaw ||
      outModel.dimensionRaw !== srcModel.dimensionRaw
    ) {
      layoutUnchanged = false;
      errors.push(
        `Layout metadata (column widths, sheetViews, page setup, or dimension) differed on "${srcSheet.name}".`
      );
    }

    // 2. Row numbers & heights must not shift
    const outRowsByNum = new Map(outModel.rows.map((r) => [r.rowNumber, r]));
    for (const srcRow of srcModel.rows) {
      const outRow = outRowsByNum.get(srcRow.rowNumber);
      if (!outRow) {
        noRowOrColShifted = false;
        errors.push(`Row ${srcRow.rowNumber} missing in output "${srcSheet.name}".`);
        break;
      }
      const srcHt = parseXmlAttrs(srcRow.attrsRaw).ht || '';
      const outHt = parseXmlAttrs(outRow.attrsRaw).ht || '';
      if (srcHt !== outHt) {
        layoutUnchanged = false;
        errors.push(`Row ${srcRow.rowNumber} height changed on "${srcSheet.name}".`);
        break;
      }
    }

    // 3. Every preserved cell (GLOBAL + targetFactory) must exist at EXACT same coordinates with exact value, style & formula
    let targetFactoryCellHits = 0;
    for (const [coordKey, srcCell] of srcModel.cellMap.entries()) {
      const owner = srcCls.getOwner(srcCell.row, srcCell.col);
      const shouldKeep = owner === 'GLOBAL' || owner === params.targetFactory;
      const outCell = outModel.cellMap.get(coordKey);

      if (shouldKeep) {
        if (owner === params.targetFactory) targetFactoryCellHits++;
        if (!outCell) {
          noRowOrColShifted = false;
          planningValuesUnaltered = false;
          errors.push(`Expected cell ${srcCell.ref} missing in output "${srcSheet.name}".`);
          continue;
        }
        if (outCell.row !== srcCell.row || outCell.col !== srcCell.col || outCell.ref !== srcCell.ref) {
          noRowOrColShifted = false;
          errors.push(`Cell coordinate shifted at ${srcCell.ref}.`);
        }
        if (outCell.resolvedText !== srcCell.resolvedText || outCell.valueText !== srcCell.valueText) {
          planningValuesUnaltered = false;
          errors.push(`Cell value altered at ${srcCell.ref} on "${srcSheet.name}".`);
        }
        if (outCell.sAttr !== srcCell.sAttr) {
          formulasAndFormattingUnchanged = false;
          errors.push(`Cell formatting style index altered at ${srcCell.ref}.`);
        }
        const srcIsSharedMember =
          srcCell.hasFormula && parseXmlAttrs(srcCell.formulaAttrsRaw).t === 'shared';
        if (!srcIsSharedMember && outCell.formulaText !== srcCell.formulaText) {
          formulasAndFormattingUnchanged = false;
          errors.push(`Formula altered at ${srcCell.ref}.`);
        }
      } else {
        if (outCell) {
          remainingFactoryDataValid = false;
          errors.push(`Unrelated cell ${srcCell.ref} was not cleared on "${srcSheet.name}".`);
        }
      }
    }

    // 4. Verify all preserved merges exist at exact original positions
    const outMergeSet = new Set(outModel.merges.map((m) => m.ref));
    for (const m of srcModel.merges) {
      let touchesKept = false;
      for (let r = m.sr; r <= m.er && !touchesKept; r++) {
        for (let c = m.sc; c <= m.ec; c++) {
          const own = srcCls.getOwner(r, c);
          if (own === 'GLOBAL' || own === params.targetFactory) {
            touchesKept = true;
            break;
          }
        }
      }
      if (touchesKept && !outMergeSet.has(m.ref)) {
        layoutUnchanged = false;
        formulasAndFormattingUnchanged = false;
        errors.push(`Merged cell range ${m.ref} was lost on "${srcSheet.name}".`);
      }
    }

    // 5. Verify no unrelated ALEX factory banners remain & all target Zones are intact
    const outZonesFound = new Set<string>();
    for (const outCell of outModel.cellMap.values()) {
      const otherFac = detectTargetFactoryInText(outCell.resolvedText);
      const ownerAtCoord = srcCls.getOwner(outCell.row, outCell.col);
      if (ownerAtCoord !== 'GLOBAL' && otherFac && otherFac !== params.targetFactory) {
        remainingFactoryDataValid = false;
        errors.push(
          `Unrelated factory token "${otherFac}" found at ${outCell.ref} in ${params.targetFactory} output.`
        );
      }
      if (ownerAtCoord === params.targetFactory) {
        const z = detectZoneLabel(outCell.resolvedText);
        if (z) {
          outZonesFound.add(z);
          detectedZonesSet.add(z);
        }
      }
    }

    const expectedZones = srcCls.zonesByFactory[params.targetFactory] || [];
    for (const ez of expectedZones) {
      if (!outZonesFound.has(ez)) {
        zonesPreserved = false;
        errors.push(`${ez} missing in ${params.targetFactory} output on "${srcSheet.name}".`);
      }
    }

    if (targetFactoryCellHits > 0) {
      remainingFactoryDataValid = true;
    }

    // Build compact layout preview rows for the first Plan sheet (keeping exact row numbers while skipping trailing blank padding beyond last content)
    if (previewRows.length === 0) {
      let lastPopulatedRowNum = 0;
      for (const r of outModel.rows) {
        if (r.cells.length > 0) lastPopulatedRowNum = Math.max(lastPopulatedRowNum, r.rowNumber);
      }
      const previewRowCap = Math.min(250, Math.max(lastPopulatedRowNum + 2, 1));
      for (const r of outModel.rows) {
        if (r.rowNumber > previewRowCap) break;
        const cellMapRow: Record<number, PreviewCellItem> = {};
        let rowMaxCol = 0;
        for (const c of r.cells) {
          rowMaxCol = Math.max(rowMaxCol, c.col);
          cellMapRow[c.col] = {
            row: c.row,
            col: c.col,
            ref: c.ref,
            text: c.resolvedText,
            isFormula: c.hasFormula,
            isZoneHeader: detectZoneLabel(c.resolvedText) !== null,
            isFactoryBanner: detectTargetFactoryInText(c.resolvedText) === params.targetFactory,
          };
        }
        previewRows.push({
          rowNumber: r.rowNumber,
          cells: cellMapRow,
          maxCol: Math.min(26, Math.max(rowMaxCol, outModel.maxCol)),
        });
      }
    }
  }

  if (!remainingFactoryDataValid && errors.length === 0) {
    errors.push(`${params.targetFactory} planning section was not found in the uploaded Master Plan sheet.`);
  }

  // 6. Verify calcChain.xml has no dangling cleared refs
  const outCalcChainXml = await outZip.file('xl/calcChain.xml')?.async('string');
  if (outCalcChainXml) {
    const entries = findAllElements(outCalcChainXml, 'c');
    let curId = '';
    for (const entry of entries) {
      const attrs = parseXmlAttrs(entry.attrsRaw);
      if (attrs.i) curId = attrs.i;
      const clearedSet = clearedRefsBySheetId.get(curId);
      if (clearedSet && attrs.r && clearedSet.has(attrs.r)) {
        calcChainConsistent = false;
        errors.push(`xl/calcChain.xml still references cleared cell ${attrs.r}.`);
        break;
      }
    }
  }

  const checks: SplitValidationChecks = {
    layoutUnchanged,
    remainingFactoryDataValid,
    zonesPreserved,
    planningValuesUnaltered,
    noRowOrColShifted,
    formulasAndFormattingUnchanged,
    calcChainConsistent,
  };

  const passed =
    Object.values(checks).every(Boolean) && errors.length === 0;

  return {
    passed,
    checks,
    detectedZones: Array.from(detectedZonesSet),
    previewRows,
    errors,
    limitations,
  };
}

// ---------------------------------------------------------------------------
// Public Entry Point: Native OOXML Master Plan Splitter
// ---------------------------------------------------------------------------

export async function splitMasterPlanWorkbookExact(
  buffer: ArrayBuffer,
  sourceFileName: string
): Promise<MasterPlanSplitBundle> {
  const bytes = new Uint8Array(buffer);
  if (bytes.length < 32) {
    throw new Error('Uploaded file is empty or truncated.');
  }
  const isZip =
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    (bytes[2] === 0x03 || bytes[2] === 0x05 || bytes[2] === 0x07);
  if (!isZip) {
    throw new Error(
      'Exact Master Plan preservation requires a native .xlsx or .xlsm OOXML workbook (legacy .xls and .csv cannot preserve styles, merges, and formulas).'
    );
  }

  const sourceZip = await JSZip.loadAsync(buffer);
  const workbookXml = await sourceZip.file('xl/workbook.xml')?.async('string');
  const relsXml = await sourceZip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!workbookXml || !relsXml) {
    throw new Error('Invalid .xlsx package: missing xl/workbook.xml or workbook relationships.');
  }

  const sstXml = (await sourceZip.file('xl/sharedStrings.xml')?.async('string')) || null;
  const sharedStrings = extractSharedStrings(sstXml);
  const sheetEntries = resolveWorkbookSheets(workbookXml, relsXml);
  if (sheetEntries.length === 0) {
    throw new Error('Workbook contains no worksheets.');
  }

  const sourceModels = new Map<
    string,
    { model: ParsedWorksheetModel; cls: SheetOwnershipClassification }
  >();
  const planSheets: SplitterSheetAnalysis[] = [];
  const otherSheets: string[] = [];
  const globalLimitations: string[] = [];

  for (const entry of sheetEntries) {
    const sheetXml = await sourceZip.file(entry.targetPath)?.async('string');
    if (!sheetXml) continue;

    const model = parseWorksheetXmlModel(sheetXml, sharedStrings);
    const cls = classifyWorksheetBlocks(model);

    // Check worksheet rels for pivotTables
    const sheetFileName = entry.targetPath.split('/').pop() || '';
    const sheetRelsPath = `xl/worksheets/_rels/${sheetFileName}.rels`;
    const sheetRelsXml = await sourceZip.file(sheetRelsPath)?.async('string');
    const hasPivotTables = Boolean(sheetRelsXml && /pivotTable/i.test(sheetRelsXml));
    model.hasPivotTables = hasPivotTables;

    sourceModels.set(entry.targetPath, { model, cls });

    if (cls.isPlanSheet) {
      const formulaCount = Array.from(model.cellMap.values()).filter((c) => c.hasFormula).length;
      planSheets.push({
        sheetName: entry.name,
        sheetPath: entry.targetPath,
        sheetId: entry.sheetId,
        isPlanSheet: true,
        factoriesFound: cls.factoriesFound,
        zonesByFactory: cls.zonesByFactory,
        rowCount: model.maxRow,
        colCount: model.maxCol,
        mergeCount: model.merges.length,
        formulaCount,
        hasDrawings: model.hasDrawings,
        hasPivotTables,
        hasConditionalFormatting: model.hasConditionalFormatting,
      });

      if (model.hasDrawings) {
        globalLimitations.push(
          `Worksheet "${entry.name}" contains floating drawings/shapes/images (xl/drawings). Floating drawings are preserved untouched at their original anchors and are not filtered per factory.`
        );
      }
      if (hasPivotTables) {
        globalLimitations.push(
          `Worksheet "${entry.name}" is linked to a PivotTable. PivotTable caches remain unchanged until refreshed in desktop Excel.`
        );
      }
    } else {
      otherSheets.push(entry.name);
    }
  }

  if (planSheets.length === 0) {
    throw new Error(
      'Could not detect a combined multi-factory Master Plan sheet containing ALEX 1, ALEX 3, ALEX 5, or ALEX 12 planning blocks.'
    );
  }

  const baseName = sourceFileName.replace(/\.(xlsx|xlsm)$/i, '').trim() || 'Master_Plan';
  const isXlsm = /\.xlsm$/i.test(sourceFileName.trim());
  const ext = isXlsm ? 'xlsm' : 'xlsx';

  const calcChainXml = (await sourceZip.file('xl/calcChain.xml')?.async('string')) || null;

  const results = {} as Record<SplitFactoryTarget, FactorySplitResult>;

  for (const targetFactory of SPLIT_FACTORY_TARGETS) {
    // Clone original ZIP files byte-for-byte
    const outZip = new JSZip();
    const copyPromises: Promise<void>[] = [];
    sourceZip.forEach((relPath, zipObj) => {
      if (zipObj.dir) return;
      copyPromises.push(
        zipObj.async('uint8array').then((data) => {
          outZip.file(relPath, data, { binary: true });
        })
      );
    });
    await Promise.all(copyPromises);

    const rewriteStatsByPath = new Map<string, SheetRewriteOutcome>();
    const clearedBySheetId = new Map<string, Set<string>>();
    let totalPreservedCells = 0;
    let totalClearedCells = 0;
    let totalPreservedMerges = 0;
    let totalPreservedFormulas = 0;
    let firstGlobalHeaderRows: number[] = [];
    let firstRowRange: { startRow: number; endRow: number } | null = null;

    for (const entry of sheetEntries) {
      const info = sourceModels.get(entry.targetPath);
      if (!info || !info.cls.isPlanSheet) continue;

      const outcome = rewriteWorksheetForFactory(info.model, info.cls, targetFactory);
      rewriteStatsByPath.set(entry.targetPath, outcome);
      clearedBySheetId.set(entry.sheetId, outcome.clearedCellRefs);
      outZip.file(entry.targetPath, outcome.rewrittenXml);

      totalPreservedCells += outcome.preservedCellsCount;
      totalClearedCells += outcome.clearedCellsCount;
      totalPreservedMerges += outcome.preservedMergesCount;
      totalPreservedFormulas += outcome.preservedFormulasCount;
      if (firstGlobalHeaderRows.length === 0) {
        firstGlobalHeaderRows = [...info.cls.globalHeaderRows];
      }
      if (!firstRowRange && info.cls.factoryRowBounds[targetFactory]) {
        firstRowRange = info.cls.factoryRowBounds[targetFactory];
      }
    }

    if (calcChainXml && clearedBySheetId.size > 0) {
      const prunedCalcChain = pruneCalcChainXml(calcChainXml, clearedBySheetId);
      outZip.file('xl/calcChain.xml', prunedCalcChain);
    }

    const outBuffer = await outZip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });

    const validation = await validateSplitWorkbookPreservation({
      targetFactory,
      sourceZip,
      outputBuffer: outBuffer,
      sharedStrings,
      sheetEntries,
      sourceModels,
      rewriteStatsByPath,
    });

    const factorySlug = targetFactory.replace(/\s+/g, '_');
    results[targetFactory] = {
      factory: targetFactory,
      fileName: `${baseName}_${factorySlug}.${ext}`,
      buffer: outBuffer,
      validationPassed: validation.passed,
      checks: validation.checks,
      detectedZones: validation.detectedZones,
      preservedCellsCount: totalPreservedCells,
      clearedCellsCount: totalClearedCells,
      preservedMergesCount: totalPreservedMerges,
      preservedFormulasCount: totalPreservedFormulas,
      globalHeaderRows: firstGlobalHeaderRows,
      factoryRowRange: firstRowRange,
      previewRows: validation.previewRows,
      errors: validation.errors,
      limitations: [...globalLimitations, ...validation.limitations],
    };
  }

  return {
    sourceFileName,
    sourceByteLength: bytes.length,
    planSheets,
    otherSheets,
    globalLimitations,
    results,
  };
}

// ---------------------------------------------------------------------------
// Sample Combined Master Plan .xlsx Generator (For Immediate Testing)
// ---------------------------------------------------------------------------

export async function buildSampleCombinedMasterPlanXlsx(): Promise<{
  fileName: string;
  buffer: ArrayBuffer;
}> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Alpine Egypt Master Plan';
  wb.created = new Date();

  const ws = wb.addWorksheet('Master Plan', {
    views: [{ state: 'frozen', ySplit: 1, xSplit: 1 }],
  });
  const wsNotes = wb.addWorksheet('Reference Notes');
  wsNotes.addRow(['Cluster 1 Planning Reference', 'Notes']);
  wsNotes.addRow(['Factories', 'ALEX 1, ALEX 3, ALEX 5, ALEX 12 (Zone 1, Zone 2, Zone 3)']);

  const csvRows = parseCsvRows(DEFAULT_MASTER_PLAN_CSV);
  const maxCols = 22;

  for (let c = 1; c <= maxCols; c++) {
    ws.getColumn(c).width = c === 1 ? 10 : c % 2 === 0 ? 32 : 13;
  }

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  };

  for (let r = 0; r < csvRows.length; r++) {
    const srcRow = csvRows[r] || [];
    const excelRow = ws.getRow(r + 1);
    const col1Val = (srcRow[0] || '').trim();
    const col2Val = (srcRow[1] || '').trim();

    const isTitleRow = r === 0;
    const isFactoryBanner = Boolean(detectTargetFactoryInText(col2Val)) && !/^\d+$/.test(col1Val);
    const isZoneBanner = Boolean(detectZoneLabel(col2Val));
    const isLineHeader = col1Val === '' && (/^Line\b|^SMPL\b|^Fab\b|^TSA\b|^BC\b|^G1\b|^maytex/i.test(col2Val));

    excelRow.height = isTitleRow ? 28 : isFactoryBanner ? 24 : isZoneBanner ? 22 : 19;

    for (let c = 0; c < Math.min(maxCols, srcRow.length); c++) {
      const val = (srcRow[c] || '').trim();
      if (!val) continue;
      const cell = excelRow.getCell(c + 1);
      if (/^\d+(\.\d+)?$/.test(val)) {
        cell.value = Number(val);
        if (val.includes('.')) cell.numFmt = '#,##0.00';
      } else {
        cell.value = val;
      }

      cell.font = {
        name: 'Calibri',
        size: isTitleRow ? 12 : isFactoryBanner ? 11 : 10,
        bold: isTitleRow || isFactoryBanner || isZoneBanner || isLineHeader,
        color: {
          argb: isTitleRow || isFactoryBanner ? 'FFFFFFFF' : isZoneBanner ? 'FF0F766E' : 'FF0F172A',
        },
      };

      if (isTitleRow) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
      } else if (isFactoryBanner) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0E7490' } };
      } else if (isZoneBanner) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFCCFBF1' } };
      } else if (isLineHeader) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
      }
      cell.border = thinBorder;
    }

    if (isTitleRow || isFactoryBanner || isZoneBanner) {
      ws.mergeCells(r + 1, 2, r + 1, 18);
    }

    // Add real Excel formula on ALEX 1 Line 11..17 capacity row (Row 3) as formula preservation test
    if (r === 2) {
      excelRow.getCell(20).value = { formula: 'COUNTA(B5:B9)', result: 5 };
      excelRow.getCell(20).numFmt = '#,##0';
    }
  }

  const rawBuf = await wb.xlsx.writeBuffer();
  const view =
    rawBuf instanceof ArrayBuffer
      ? new Uint8Array(rawBuf)
      : new Uint8Array(rawBuf as Uint8Array);
  const copy = new Uint8Array(view.byteLength);
  copy.set(view);

  return {
    fileName: 'Alpine_Cluster1_Combined_Master_Plan_Sample.xlsx',
    buffer: copy.buffer,
  };
}
