import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { DEFAULT_MASTER_PLAN_CSV, } from '../../shared/defaultMasterPlanCsv.ts';
import { parseCsvRows } from '../../shared/plannerTypes.ts';
import { SPLIT_FACTORY_TARGETS } from './masterPlanSplitterTypes.ts';
import type {
  FactorySplitResult,
  MasterPlanSplitBundle,
  MasterPlanSplitOptions,
  PreviewCellItem,
  PrintSetupSheetSummary,
  SplitFactoryTarget,
  SplitterSheetAnalysis,
  SplitValidationChecks,
  WorkbookDateCandidate,
  WorkbookDateInspectionResult,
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
    // Skip single-quoted sheet names like 'Sheet 1'!A1:B2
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
      if (formula[i] === '!') {
        i++;
        const mExt = /^\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?/.exec(formula.slice(i));
        if (mExt) i += mExt[0].length;
      }
      out += formula.slice(start, i);
      continue;
    }

    // Match cell reference outside identifier prefixes / unquoted sheet prefixes
    const prev = i > 0 ? formula[i - 1] : '';
    const isBoundaryBefore = !prev || !/[A-Za-z0-9_!.]/.test(prev);
    if (isBoundaryBefore) {
      const slice = formula.slice(i);
      const m = /^(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(!])/.exec(slice);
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

function relocateFormulaRefsForMovedBlock(
  formula: string,
  params: {
    srcMinRow: number;
    srcMaxRow: number;
    srcMinCol: number;
    srcMaxCol: number;
    dRow: number;
    dCol: number;
  }
): string {
  if (!formula || (params.dRow === 0 && params.dCol === 0)) return formula;
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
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
      if (formula[i] === '!') {
        i++;
        const mExt = /^\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?/.exec(formula.slice(i));
        if (mExt) i += mExt[0].length;
      }
      out += formula.slice(start, i);
      continue;
    }

    const prev = i > 0 ? formula[i - 1] : '';
    if (!prev || !/[A-Za-z0-9_!.]/.test(prev)) {
      const slice = formula.slice(i);
      // Skip unquoted sheet names like Sheet2!A1:B2
      const unquotedSheet = /^[A-Za-z0-9_]+!(\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)/.exec(
        slice
      );
      if (unquotedSheet) {
        out += unquotedSheet[0];
        i += unquotedSheet[0].length;
        continue;
      }

      const m = /^(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(!])/.exec(slice);
      if (m) {
        const colAbs = m[1] === '$';
        const colNum = colLettersToNumber(m[2]);
        const rowAbs = m[3] === '$';
        const rowNum = Number(m[4]);
        if (colNum >= 1 && colNum <= 16384 && rowNum >= 1 && rowNum <= 1048576) {
          const inMovedRows = rowNum >= params.srcMinRow && rowNum <= params.srcMaxRow;
          const inMovedCols =
            params.dCol === 0 || (colNum >= params.srcMinCol && colNum <= params.srcMaxCol);
          if (inMovedRows && inMovedCols) {
            const nextCol = Math.max(1, Math.min(16384, colNum + params.dCol));
            const nextRow = Math.max(1, Math.min(1048576, rowNum + params.dRow));
            out += `${colAbs ? '$' : ''}${numberToColLetters(nextCol)}${rowAbs ? '$' : ''}${nextRow}`;
          } else {
            out += m[0];
          }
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

function escapeXmlAttr(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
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

function parseXmlAttrEntries(attrsRaw: string): Array<[string, string]> {
  const entries: Array<[string, string]> = [];
  if (!attrsRaw) return entries;
  const re = /([A-Za-z0-9_:\-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(attrsRaw)) !== null) {
    entries.push([m[1], decodeXmlEntities(m[2] ?? m[3] ?? '')]);
  }
  return entries;
}

function upsertXmlAttrs(
  attrsRaw: string,
  updates: Record<string, string | null>
): string {
  const entries = parseXmlAttrEntries(attrsRaw);
  const map = new Map<string, string>();
  const order: string[] = [];
  for (const [k, v] of entries) {
    if (!map.has(k)) order.push(k);
    map.set(k, v);
  }
  for (const [k, v] of Object.entries(updates)) {
    if (v === null) {
      map.delete(k);
    } else {
      if (!map.has(k)) order.push(k);
      map.set(k, v);
    }
  }
  return order
    .filter((k) => map.has(k))
    .map((k) => `${k}="${escapeXmlAttr(map.get(k) || '')}"`)
    .join(' ');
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

function relocateCellXml(
  cellRawXml: string,
  newRef: string,
  newFormulaText: string | null
): string {
  const { gtIndex, selfClosing } = findTagEnd(cellRawXml, 0);
  if (gtIndex < 0) return cellRawXml;
  const rawAttrs = cellRawXml
    .slice(2, selfClosing ? gtIndex - 1 : gtIndex)
    .trim();
  const nextAttrs = upsertXmlAttrs(rawAttrs, { r: newRef });
  if (selfClosing) {
    return `<c ${nextAttrs}/>`;
  }
  const inner = cellRawXml.slice(gtIndex + 1, cellRawXml.lastIndexOf('</c>'));
  let nextInner = inner;
  if (newFormulaText !== null) {
    const fSlice = findNextElement(inner, 'f', 0);
    if (fSlice) {
      nextInner =
        inner.slice(0, fSlice.start) +
        `<f>${escapeXmlText(newFormulaText)}</f>` +
        inner.slice(fSlice.end);
    }
  }
  return `<c ${nextAttrs}>${nextInner}</c>`;
}

function shiftSpansAttr(spans: string | undefined, dCol: number): string | null {
  if (!spans) return null;
  if (dCol === 0) return spans;
  const parts = spans.trim().split(/\s+/).map((seg) => {
    const m = /^(\d+):(\d+)$/.exec(seg);
    if (!m) return seg;
    const a = Math.max(1, Number(m[1]) + dCol);
    const b = Math.max(a, Number(m[2]) + dCol);
    return `${a}:${b}`;
  });
  return parts.join(' ');
}

function shiftColsXmlForBlock(
  colsRaw: string,
  srcMinCol: number,
  srcMaxCol: number,
  dCol: number
): string {
  if (!colsRaw || dCol === 0) return colsRaw;
  const colsSlice = findNextElement(colsRaw, 'cols', 0);
  if (!colsSlice || colsSlice.selfClosing) return colsRaw;
  const colEls = findAllElements(colsSlice.innerXml, 'col');
  const shiftedCols: string[] = [];

  for (const colEl of colEls) {
    const attrs = parseXmlAttrs(colEl.attrsRaw);
    const cMin = Number(attrs.min);
    const cMax = Number(attrs.max);
    if (!Number.isFinite(cMin) || !Number.isFinite(cMax)) continue;
    const overlapMin = Math.max(cMin, srcMinCol);
    const overlapMax = Math.min(cMax, srcMaxCol);
    if (overlapMin > overlapMax) continue;
    const nextMin = overlapMin + dCol;
    const nextMax = overlapMax + dCol;
    if (nextMax < 1) continue;
    const nextAttrs = upsertXmlAttrs(colEl.attrsRaw, {
      min: String(Math.max(1, nextMin)),
      max: String(Math.max(1, nextMax)),
    });
    shiftedCols.push(`<col ${nextAttrs}/>`);
  }

  return shiftedCols.length > 0 ? `<cols>${shiftedCols.join('')}</cols>` : colsRaw;
}

const TARGET_FACTORY_START_ROW = 10;
const TARGET_FACTORY_START_COL = 1; // A10

interface SheetRewriteOutcome {
  rewrittenXml: string;
  clearedCellRefs: Set<string>;
  relocatedCellRefsMap: Map<string, string>; // oldRef -> newRef (for kept + moved cells)
  srcBounds: { minRow: number; maxRow: number; minCol: number; maxCol: number } | null;
  relocatedBounds: { minRow: number; maxRow: number; minCol: number; maxCol: number } | null;
  dRow: number;
  dCol: number;
  keptGlobalMaxRow: number;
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
  // 1. Compute bounding box of the target factory's cells + merges
  let srcMinRow = Number.MAX_SAFE_INTEGER;
  let srcMaxRow = 0;
  let srcMinCol = Number.MAX_SAFE_INTEGER;
  let srcMaxCol = 0;

  for (const cell of model.cellMap.values()) {
    if (classification.getOwner(cell.row, cell.col) !== targetFactory) continue;
    srcMinRow = Math.min(srcMinRow, cell.row);
    srcMaxRow = Math.max(srcMaxRow, cell.row);
    srcMinCol = Math.min(srcMinCol, cell.col);
    srcMaxCol = Math.max(srcMaxCol, cell.col);
  }

  for (const m of model.merges) {
    let touchesTarget = false;
    for (let r = m.sr; r <= m.er && !touchesTarget; r++) {
      for (let c = m.sc; c <= m.ec; c++) {
        if (classification.getOwner(r, c) === targetFactory) {
          touchesTarget = true;
          break;
        }
      }
    }
    if (touchesTarget) {
      srcMinRow = Math.min(srcMinRow, m.sr);
      srcMaxRow = Math.max(srcMaxRow, m.er);
      srcMinCol = Math.min(srcMinCol, m.sc);
      srcMaxCol = Math.max(srcMaxCol, m.ec);
    }
  }

  const hasFactoryBlock = Number.isFinite(srcMinRow) && srcMinRow <= srcMaxRow;
  const dRow = hasFactoryBlock ? TARGET_FACTORY_START_ROW - srcMinRow : 0;
  const dCol = hasFactoryBlock ? TARGET_FACTORY_START_COL - srcMinCol : 0;

  const keepGlobalCell = (r: number, c: number): boolean =>
    r < TARGET_FACTORY_START_ROW && classification.getOwner(r, c) === 'GLOBAL';
  const keepFactoryCell = (r: number, c: number): boolean =>
    classification.getOwner(r, c) === targetFactory;

  const sharedMasters = collectSharedFormulaMasters(model);
  const siNeedsMaterialize = new Set<string>();
  for (const row of model.rows) {
    for (const cell of row.cells) {
      if (!cell.hasFormula) continue;
      const fAttrs = parseXmlAttrs(cell.formulaAttrsRaw);
      if (fAttrs.t === 'shared' && fAttrs.si !== undefined) {
        if (
          !keepGlobalCell(cell.row, cell.col) ||
          (dRow !== 0 || dCol !== 0)
        ) {
          siNeedsMaterialize.add(fAttrs.si);
        }
      }
    }
  }

  const clearedCellRefs = new Set<string>();
  const relocatedCellRefsMap = new Map<string, string>();
  let preservedCellsCount = 0;
  let clearedCellsCount = 0;
  let preservedFormulasCount = 0;
  let materializedSharedFormulasCount = 0;
  const crossFactoryFormulaRefs: Array<{ cellRef: string; referencedRef: string }> = [];

  // Track output rows (keyed by target rowNumber so global rows 1..9 and moved factory rows 10+ never collide)
  const emittedRowsByNum = new Map<number, string>();
  let keptGlobalMaxRow = 0;
  let outputMaxRow = hasFactoryBlock ? srcMaxRow + dRow : 1;
  let outputMaxCol = hasFactoryBlock ? srcMaxCol + dCol : 1;

  for (const row of model.rows) {
    // A. Global Header Rows strictly above A10 (Rows 1..9)
    if (row.rowNumber < TARGET_FACTORY_START_ROW) {
      const globalCellsInRow = row.cells.filter((c) => keepGlobalCell(c.row, c.col));
      const hasGlobalMergeTouch = model.merges.some(
        (m) =>
          m.sr <= row.rowNumber &&
          m.er >= row.rowNumber &&
          m.er < TARGET_FACTORY_START_ROW &&
          classification.getOwner(m.sr, m.sc) === 'GLOBAL'
      );

      if (globalCellsInRow.length > 0 || hasGlobalMergeTouch) {
        keptGlobalMaxRow = Math.max(keptGlobalMaxRow, row.rowNumber);
        outputMaxRow = Math.max(outputMaxRow, row.rowNumber);
        const cellXmlList: string[] = [];

        for (const cell of globalCellsInRow) {
          preservedCellsCount++;
          relocatedCellRefsMap.set(cell.ref, cell.ref);
          outputMaxCol = Math.max(outputMaxCol, cell.col);

          let outCellXml = cell.rawXml;
          let effectiveFormula = cell.formulaText;
          if (cell.hasFormula) {
            preservedFormulasCount++;
            const fAttrs = parseXmlAttrs(cell.formulaAttrsRaw);
            if (fAttrs.t === 'shared' && fAttrs.si !== undefined && siNeedsMaterialize.has(fAttrs.si)) {
              const master = sharedMasters.get(fAttrs.si);
              if (master) {
                effectiveFormula = shiftExcelFormula(
                  master.masterFormula,
                  cell.row - master.masterRow,
                  cell.col - master.masterCol
                );
                materializedSharedFormulasCount++;
              }
            }
            if (effectiveFormula && hasFactoryBlock) {
              const shiftedFormula = relocateFormulaRefsForMovedBlock(effectiveFormula, {
                srcMinRow,
                srcMaxRow,
                srcMinCol,
                srcMaxCol,
                dRow,
                dCol,
              });
              if (shiftedFormula !== cell.formulaText) {
                outCellXml = relocateCellXml(cell.rawXml, cell.ref, shiftedFormula);
              }
              effectiveFormula = shiftedFormula;
            }
          }
          cellXmlList.push(outCellXml);
        }

        const rowOpenEnd = row.rawXml.indexOf('>');
        const openTag =
          rowOpenEnd >= 0 && !row.selfClosing
            ? row.rawXml.slice(0, rowOpenEnd + 1)
            : `<row ${upsertXmlAttrs(row.attrsRaw, { r: String(row.rowNumber) })}>`;
        emittedRowsByNum.set(row.rowNumber, `${openTag}${cellXmlList.join('')}</row>`);
      } else if (!row.cells.some((c) => keepFactoryCell(c.row, c.col))) {
        // Count cleared unrelated cells in rows 1..9
        for (const c of row.cells) {
          clearedCellsCount++;
          clearedCellRefs.add(c.ref);
        }
      }
    }

    // B. Factory Rows inside [srcMinRow..srcMaxRow] -> relocate rigidly to Row 10+
    if (hasFactoryBlock && row.rowNumber >= srcMinRow && row.rowNumber <= srcMaxRow) {
      const targetRowNum = row.rowNumber + dRow;
      outputMaxRow = Math.max(outputMaxRow, targetRowNum);
      const factoryCellsInRow = row.cells.filter((c) => keepFactoryCell(c.row, c.col));

      for (const c of row.cells) {
        if (!keepFactoryCell(c.row, c.col)) {
          clearedCellsCount++;
          clearedCellRefs.add(c.ref);
        }
      }

      const movedCellsXml: string[] = [];
      for (const cell of factoryCellsInRow) {
        preservedCellsCount++;
        const newRow = cell.row + dRow;
        const newCol = cell.col + dCol;
        const newRef = `${numberToColLetters(newCol)}${newRow}`;
        relocatedCellRefsMap.set(cell.ref, newRef);
        outputMaxCol = Math.max(outputMaxCol, newCol);

        let formulaToWrite: string | null = null;
        if (cell.hasFormula) {
          preservedFormulasCount++;
          let baseFormula = cell.formulaText;
          const fAttrs = parseXmlAttrs(cell.formulaAttrsRaw);
          if (fAttrs.t === 'shared' && fAttrs.si !== undefined && siNeedsMaterialize.has(fAttrs.si)) {
            const master = sharedMasters.get(fAttrs.si);
            if (master) {
              baseFormula = shiftExcelFormula(
                master.masterFormula,
                cell.row - master.masterRow,
                cell.col - master.masterCol
              );
              materializedSharedFormulasCount++;
            }
          }

          if (baseFormula) {
            const refs = extractLocalFormulaCellRefs(baseFormula);
            for (const rr of refs) {
              const erClamped = Math.min(rr.er, model.maxRow);
              const ecClamped = Math.min(rr.ec, model.maxCol);
              let hitCleared = false;
              for (let rScan = rr.sr; rScan <= erClamped && !hitCleared; rScan++) {
                for (let cScan = rr.sc; cScan <= ecClamped; cScan++) {
                  if (!keepGlobalCell(rScan, cScan) && !keepFactoryCell(rScan, cScan)) {
                    hitCleared = true;
                    crossFactoryFormulaRefs.push({
                      cellRef: newRef,
                      referencedRef: `${numberToColLetters(cScan)}${rScan}`,
                    });
                    break;
                  }
                }
              }
            }

            formulaToWrite = relocateFormulaRefsForMovedBlock(baseFormula, {
              srcMinRow,
              srcMaxRow,
              srcMinCol,
              srcMaxCol,
              dRow,
              dCol,
            });
          }
        }

        movedCellsXml.push(relocateCellXml(cell.rawXml, newRef, formulaToWrite));
      }

      const nextSpans = shiftSpansAttr(parseXmlAttrs(row.attrsRaw).spans, dCol);
      const nextRowAttrs = upsertXmlAttrs(row.attrsRaw, {
        r: String(targetRowNum),
        spans: nextSpans,
      });

      if (movedCellsXml.length > 0) {
        emittedRowsByNum.set(
          targetRowNum,
          `<row ${nextRowAttrs}>${movedCellsXml.join('')}</row>`
        );
      } else {
        // Keep internal blank spacer row inside factory block with original row height
        const cleanedSpacerAttrs = stripRowStyleAttrs(nextRowAttrs);
        emittedRowsByNum.set(targetRowNum, `<row ${cleanedSpacerAttrs}/>`);
      }
    } else if (row.rowNumber >= TARGET_FACTORY_START_ROW) {
      // Unrelated factory rows outside [srcMinRow..srcMaxRow]
      for (const c of row.cells) {
        if (!keepFactoryCell(c.row, c.col)) {
          clearedCellsCount++;
          clearedCellRefs.add(c.ref);
        }
      }
    }
  }

  const sortedRowNums = Array.from(emittedRowsByNum.keys()).sort((a, b) => a - b);
  const newSheetDataXml = `<sheetData>${sortedRowNums
    .map((rn) => emittedRowsByNum.get(rn) || '')
    .join('')}</sheetData>`;

  // 2. Relocate <mergeCells>
  let preservedMergesCount = 0;
  let newMergeCellsXml: string | null = null;
  if (model.mergeCellsSlice) {
    const outMergesXml: string[] = [];
    const seenMergeRefs = new Set<string>();

    for (const m of model.merges) {
      let touchesGlobal = false;
      let touchesTarget = false;
      for (let r = m.sr; r <= m.er; r++) {
        for (let c = m.sc; c <= m.ec; c++) {
          if (keepGlobalCell(r, c)) touchesGlobal = true;
          if (keepFactoryCell(r, c)) touchesTarget = true;
        }
      }

      if (touchesTarget) {
        const nSr = m.sr + dRow;
        const nSc = m.sc + dCol;
        const nEr = m.er + dRow;
        const nEc = m.ec + dCol;
        if (nSr >= TARGET_FACTORY_START_ROW && nSc >= 1) {
          const ref = `${numberToColLetters(nSc)}${nSr}:${numberToColLetters(nEc)}${nEr}`;
          if (!seenMergeRefs.has(ref)) {
            seenMergeRefs.add(ref);
            outMergesXml.push(`<mergeCell ref="${ref}"/>`);
            outputMaxRow = Math.max(outputMaxRow, nEr);
            outputMaxCol = Math.max(outputMaxCol, nEc);
          }
        }
      } else if (touchesGlobal && m.er < TARGET_FACTORY_START_ROW) {
        if (!seenMergeRefs.has(m.ref)) {
          seenMergeRefs.add(m.ref);
          outMergesXml.push(m.rawXml);
          outputMaxCol = Math.max(outputMaxCol, m.ec);
        }
      }
    }

    preservedMergesCount = outMergesXml.length;
    newMergeCellsXml =
      outMergesXml.length > 0
        ? `<mergeCells count="${outMergesXml.length}">${outMergesXml.join('')}</mergeCells>`
        : '';
  }

  // 3. Relocate <hyperlinks>
  let newHyperlinksXml: string | null = null;
  if (model.hyperlinksSlice && !model.hyperlinksSlice.selfClosing) {
    const linkEls = findAllElements(model.hyperlinksSlice.innerXml, 'hyperlink');
    const outLinks: string[] = [];
    for (const el of linkEls) {
      const attrs = parseXmlAttrs(el.attrsRaw);
      const ref = attrs.ref || '';
      const parsedRef = parseCellRef(ref);
      if (!parsedRef) continue;
      if (keepGlobalCell(parsedRef.row, parsedRef.col)) {
        outLinks.push(el.rawXml);
      } else if (keepFactoryCell(parsedRef.row, parsedRef.col)) {
        const nextRef = `${numberToColLetters(parsedRef.col + dCol)}${parsedRef.row + dRow}`;
        const nextAttrs = upsertXmlAttrs(el.attrsRaw, { ref: nextRef });
        outLinks.push(`<hyperlink ${nextAttrs}/>`);
      }
    }
    if (outLinks.length === 0) {
      newHyperlinksXml = '';
    } else {
      newHyperlinksXml = `<hyperlinks>${outLinks.join('')}</hyperlinks>`;
    }
  }

  // 4. Relocate <conditionalFormatting> sqref if present
  const wsBodyStart = getWorksheetOpenTagEnd(model.rawXml);
  const replacements: Array<{ start: number; end: number; value: string }> = [];

  if (wsBodyStart >= 0) {
    const cfEls = findAllElements(model.rawXml, 'conditionalFormatting');
    for (const cf of cfEls) {
      const attrs = parseXmlAttrs(cf.attrsRaw);
      const ranges = (attrs.sqref || '').split(/\s+/).filter(Boolean);
      const keptRanges: string[] = [];
      for (const rg of ranges) {
        const parsed = parseRangeRef(rg);
        if (!parsed) continue;
        if (parsed.er < TARGET_FACTORY_START_ROW && keepGlobalCell(parsed.sr, parsed.sc)) {
          keptRanges.push(rg);
        } else if (
          hasFactoryBlock &&
          parsed.sr >= srcMinRow &&
          parsed.er <= srcMaxRow &&
          (dCol === 0 || (parsed.sc >= srcMinCol && parsed.ec <= srcMaxCol))
        ) {
          const nSr = parsed.sr + dRow;
          const nSc = parsed.sc + dCol;
          const nEr = parsed.er + dRow;
          const nEc = parsed.ec + dCol;
          if (nSr >= 1 && nSc >= 1) {
            keptRanges.push(
              parsed.sr === parsed.er && parsed.sc === parsed.ec
                ? `${numberToColLetters(nSc)}${nSr}`
                : `${numberToColLetters(nSc)}${nSr}:${numberToColLetters(nEc)}${nEr}`
            );
          }
        }
      }
      if (keptRanges.length === 0) {
        replacements.push({ start: cf.start, end: cf.end, value: '' });
      } else {
        const nextAttrs = upsertXmlAttrs(cf.attrsRaw, { sqref: keptRanges.join(' ') });
        replacements.push({
          start: cf.start,
          end: cf.end,
          value: `<conditionalFormatting ${nextAttrs}>${cf.innerXml}</conditionalFormatting>`,
        });
      }
    }
  }

  // 5. Update <dimension> and shift <cols> only if dCol !== 0
  const dimSlice = findNextElement(model.rawXml, 'dimension', 0);
  if (dimSlice) {
    const dimRef = `A1:${numberToColLetters(Math.max(1, outputMaxCol))}${Math.max(1, outputMaxRow)}`;
    replacements.push({
      start: dimSlice.start,
      end: dimSlice.end,
      value: `<dimension ref="${dimRef}"/>`,
    });
  }
  if (dCol !== 0 && hasFactoryBlock) {
    const colsSlice = findNextElement(model.rawXml, 'cols', 0);
    if (colsSlice) {
      replacements.push({
        start: colsSlice.start,
        end: colsSlice.end,
        value: shiftColsXmlForBlock(colsSlice.rawXml, srcMinCol, srcMaxCol, dCol),
      });
    }
  }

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
    relocatedCellRefsMap,
    srcBounds: hasFactoryBlock
      ? { minRow: srcMinRow, maxRow: srcMaxRow, minCol: srcMinCol, maxCol: srcMaxCol }
      : null,
    relocatedBounds: hasFactoryBlock
      ? {
          minRow: srcMinRow + dRow,
          maxRow: srcMaxRow + dRow,
          minCol: srcMinCol + dCol,
          maxCol: srcMaxCol + dCol,
        }
      : null,
    dRow,
    dCol,
    keptGlobalMaxRow,
    preservedCellsCount,
    clearedCellsCount,
    preservedMergesCount,
    preservedFormulasCount,
    materializedSharedFormulasCount,
    crossFactoryFormulaRefs,
  };
}

function relocateCalcChainXml(
  calcChainXml: string,
  relocatedMapBySheetId: Map<string, Map<string, string>>,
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
    const relocMap = relocatedMapBySheetId.get(currentSheetId);
    const ref = attrs.r || '';
    const isCleared = Boolean(clearedSet && ref && clearedSet.has(ref));
    const relocatedRef = relocMap?.get(ref);

    if (isCleared || (relocMap && ref && !relocatedRef)) {
      if (explicitSheetId) {
        prevWasDroppedWithI = true;
      }
      continue;
    }

    let entryXml = entry.rawXml;
    if (relocatedRef && relocatedRef !== ref) {
      const nextAttrs = upsertXmlAttrs(entry.attrsRaw, { r: relocatedRef });
      entryXml = entry.selfClosing
        ? `<c ${nextAttrs}/>`
        : `<c ${nextAttrs}>${entry.innerXml}</c>`;
    }

    if (prevWasDroppedWithI && !explicitSheetId && currentSheetId) {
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
// Reliable Updated Date Detection & Standardized Factory Output Filenames
// ---------------------------------------------------------------------------

const MONTH_SHORT_NAMES = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const;

const MONTH_NAME_TO_INDEX: Record<string, number> = {
  jan: 1,
  january: 1,
  feb: 2,
  february: 2,
  mar: 3,
  march: 3,
  apr: 4,
  april: 4,
  may: 5,
  jun: 6,
  june: 6,
  jul: 7,
  july: 7,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  nov: 11,
  november: 11,
  dec: 12,
  december: 12,
};

const FACTORY_FILENAME_TOKENS: Record<SplitFactoryTarget, string> = {
  'ALEX 1': 'Alex_1',
  'ALEX 3': 'Alex_3',
  'ALEX 5': 'Alex_5',
  'ALEX 12': 'Alex_12',
};

export function formatIsoToDdMmmYyyy(iso: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec((iso || '').trim());
  if (!m) return '';
  const yyyy = Number(m[1]);
  const mm = Number(m[2]);
  const dd = Number(m[3]);
  if (mm < 1 || mm > 12 || dd < 1 || dd > 31 || yyyy < 1990 || yyyy > 2099) return '';
  const check = new Date(Date.UTC(yyyy, mm - 1, dd));
  if (
    check.getUTCFullYear() !== yyyy ||
    check.getUTCMonth() + 1 !== mm ||
    check.getUTCDate() !== dd
  ) {
    return '';
  }
  return `${String(dd).padStart(2, '0')}-${MONTH_SHORT_NAMES[mm - 1]}-${yyyy}`;
}

export function formatFactoryOutputFileName(
  dateIso: string,
  factory: SplitFactoryTarget,
  ext: 'xlsx' | 'xlsm' = 'xlsx'
): string {
  const formattedDate = formatIsoToDdMmmYyyy(dateIso);
  if (!formattedDate) {
    throw new Error('A valid Plan Updated Date is required to generate factory filenames.');
  }
  const token = FACTORY_FILENAME_TOKENS[factory];
  return `${formattedDate}_${token}_Updated_Planning_Summary.${ext}`;
}

function toValidIsoDate(yyyy: number, mm: number, dd: number): string | null {
  if (yyyy >= 0 && yyyy < 100) {
    yyyy = yyyy <= 49 ? 2000 + yyyy : 1900 + yyyy;
  }
  if (yyyy < 2000 || yyyy > 2099 || mm < 1 || mm > 12 || dd < 1 || dd > 31) return null;
  const d = new Date(Date.UTC(yyyy, mm - 1, dd));
  if (d.getUTCFullYear() !== yyyy || d.getUTCMonth() + 1 !== mm || d.getUTCDate() !== dd) {
    return null;
  }
  return `${yyyy}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
}

function parseExcelSerialToIso(serial: number, date1904: boolean): string | null {
  if (!Number.isFinite(serial) || serial < 25000 || serial > 73050) return null;
  const wholeDays = Math.floor(serial);
  let utcMs: number;
  if (date1904) {
    utcMs = Date.UTC(1904, 0, 1) + wholeDays * 86400000;
  } else {
    const adjusted = wholeDays >= 60 ? wholeDays - 1 : wholeDays;
    utcMs = Date.UTC(1899, 11, 31) + adjusted * 86400000;
  }
  const d = new Date(utcMs);
  return toValidIsoDate(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
}

function extractDateStyleIndices(stylesXml: string | null): Set<number> {
  const dateStyleIndices = new Set<number>();
  if (!stylesXml) return dateStyleIndices;

  const customDateNumFmtIds = new Set<number>();
  const numFmtsEl = findNextElement(stylesXml, 'numFmts', 0);
  if (numFmtsEl && !numFmtsEl.selfClosing) {
    for (const nf of findAllElements(numFmtsEl.innerXml, 'numFmt')) {
      const attrs = parseXmlAttrs(nf.attrsRaw);
      const id = Number(attrs.numFmtId);
      const code = (attrs.formatCode || '').replace(/"[^"]*"|\[[^\]]*\]|\\./g, '').toLowerCase();
      if (Number.isFinite(id) && (code.includes('yy') || (code.includes('d') && code.includes('m')))) {
        customDateNumFmtIds.add(id);
      }
    }
  }

  const isBuiltinDateNumFmt = (id: number): boolean =>
    (id >= 14 && id <= 22) ||
    (id >= 27 && id <= 36) ||
    (id >= 45 && id <= 47) ||
    (id >= 50 && id <= 58);

  const cellXfsEl = findNextElement(stylesXml, 'cellXfs', 0);
  if (cellXfsEl && !cellXfsEl.selfClosing) {
    const xfs = findAllElements(cellXfsEl.innerXml, 'xf');
    xfs.forEach((xf, idx) => {
      const attrs = parseXmlAttrs(xf.attrsRaw);
      const nfId = Number(attrs.numFmtId);
      if (Number.isFinite(nfId) && (isBuiltinDateNumFmt(nfId) || customDateNumFmtIds.has(nfId))) {
        dateStyleIndices.add(idx);
      }
    });
  }
  return dateStyleIndices;
}

function parseExplicitDateToken(
  raw: string
): { iso: string; unambiguous: boolean } | null {
  const text = (raw || '').trim().replace(/\s+/g, ' ');
  if (!text) return null;

  // 1. YYYY-MM-DD or YYYY/MM/DD
  const ymd = /\b(20\d{2})[-\/](\d{1,2})[-\/](\d{1,2})\b/.exec(text);
  if (ymd) {
    const iso = toValidIsoDate(Number(ymd[1]), Number(ymd[2]), Number(ymd[3]));
    if (iso) return { iso, unambiguous: true };
  }

  // 2. DD-MMM-YYYY or DD-MMM-YY or DD MMM YYYY
  const dmyName = /\b(\d{1,2})[-\/\s,]+([A-Za-z]{3,9})[-\/\s,]+(\d{2,4})\b/.exec(text);
  if (dmyName) {
    const mon = MONTH_NAME_TO_INDEX[dmyName[2].toLowerCase()];
    if (mon) {
      const iso = toValidIsoDate(Number(dmyName[3]), mon, Number(dmyName[1]));
      if (iso) return { iso, unambiguous: true };
    }
  }

  // 3. MMM DD, YYYY or MMM-DD-YYYY
  const mdyName = /\b([A-Za-z]{3,9})[-\/\s]+(\d{1,2})[,\s\-\/]+(\d{2,4})\b/.exec(text);
  if (mdyName) {
    const mon = MONTH_NAME_TO_INDEX[mdyName[1].toLowerCase()];
    if (mon) {
      const iso = toValidIsoDate(Number(mdyName[3]), mon, Number(mdyName[2]));
      if (iso) return { iso, unambiguous: true };
    }
  }

  // 4. Numeric DD/MM/YYYY vs MM/DD/YYYY (only unambiguous if one side > 12)
  const numeric = /\b(\d{1,2})[-\/](\d{1,2})[-\/](\d{2,4})\b/.exec(text);
  if (numeric) {
    const a = Number(numeric[1]);
    const b = Number(numeric[2]);
    const y = Number(numeric[3]);
    if (a > 12 && b <= 12) {
      const iso = toValidIsoDate(y, b, a);
      if (iso) return { iso, unambiguous: true };
    } else if (b > 12 && a <= 12) {
      const iso = toValidIsoDate(y, a, b);
      if (iso) return { iso, unambiguous: true };
    } else if (a === b && a <= 12) {
      const iso = toValidIsoDate(y, a, b);
      if (iso) return { iso, unambiguous: true };
    } else {
      const iso = toValidIsoDate(y, b, a);
      if (iso) return { iso, unambiguous: false };
    }
  }

  return null;
}

export async function inspectMasterPlanWorkbookDate(
  buffer: ArrayBuffer,
  sourceFileName: string
): Promise<WorkbookDateInspectionResult> {
  const bytes = new Uint8Array(buffer);
  if (bytes.length < 32) {
    return {
      status: 'needs_confirmation',
      detectedDateIso: null,
      detectedDateFormatted: null,
      sourceHint: null,
      candidateDates: [],
      reason: 'Workbook file is empty or too small.',
    };
  }

  const zip = await JSZip.loadAsync(buffer);
  const workbookXml = await zip.file('xl/workbook.xml')?.async('string');
  const relsXml = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!workbookXml || !relsXml) {
    return {
      status: 'needs_confirmation',
      detectedDateIso: null,
      detectedDateFormatted: null,
      sourceHint: null,
      candidateDates: [],
      reason: 'Missing workbook metadata while inspecting plan date.',
    };
  }

  const wbPrSlice = findNextElement(workbookXml, 'workbookPr', 0);
  const isDate1904 = wbPrSlice ? parseXmlAttrs(wbPrSlice.attrsRaw).date1904 === '1' : false;
  const sstXml = (await zip.file('xl/sharedStrings.xml')?.async('string')) || null;
  const stylesXml = (await zip.file('xl/styles.xml')?.async('string')) || null;
  const sharedStrings = extractSharedStrings(sstXml);
  const dateStyleIndices = extractDateStyleIndices(stylesXml);
  const sheetEntries = resolveWorkbookSheets(workbookXml, relsXml);

  const highConfidence = new Map<string, { label: string; sourceRef: string }>();
  const candidateMap = new Map<string, WorkbookDateCandidate>();

  const addCandidate = (iso: string, label: string, sourceRef: string) => {
    const formatted = formatIsoToDdMmmYyyy(iso);
    if (!formatted) return;
    if (!candidateMap.has(iso)) {
      candidateMap.set(iso, { dateIso: iso, formatted, label, sourceRef });
    }
  };

  const resolveCellDate = (cell: ParsedXmlCell): { iso: string; unambiguous: boolean } | null => {
    if (cell.resolvedText) {
      const parsed = parseExplicitDateToken(cell.resolvedText);
      if (parsed) return parsed;
    }
    const styleIdx = cell.sAttr ? Number(cell.sAttr) : -1;
    if (
      (cell.tAttr === '' || cell.tAttr === 'n') &&
      Number.isInteger(styleIdx) &&
      dateStyleIndices.has(styleIdx)
    ) {
      const serial = Number(cell.valueText);
      const iso = parseExcelSerialToIso(serial, isDate1904);
      if (iso) return { iso, unambiguous: true };
    }
    return null;
  };

  for (const entry of sheetEntries) {
    const sheetXml = await zip.file(entry.targetPath)?.async('string');
    if (!sheetXml) continue;
    const model = parseWorksheetXmlModel(sheetXml, sharedStrings);
    const cls = classifyWorksheetBlocks(model);
    if (!cls.isPlanSheet) continue;

    const maxHeaderScanRow = Math.min(8, Math.max(4, ...cls.globalHeaderRows, model.maxRow));

    for (const row of model.rows) {
      if (row.rowNumber > maxHeaderScanRow) break;
      for (const cell of row.cells) {
        const text = cell.resolvedText.trim();
        if (!text) continue;

        // Pattern A: Explicit "As of 18-Nov-2026" / "Updated: ..." inside the same cell
        const labeledMatch =
          /(?:AS\s+OF|UPDATED(?:\s+(?:ON|AS\s+OF|DATE))?|LAST\s+UPDATED|REVISED(?:\s+(?:ON|DATE))?|PLAN\s+DATE|REPORT\s+DATE)\s*[:\-–]?\s*([0-9A-Za-z,\-\/\s]{6,28})/i.exec(
            text
          );
        if (labeledMatch?.[1]) {
          const parsed = parseExplicitDateToken(labeledMatch[1]);
          const refLabel = `${entry.name}!${cell.ref}`;
          if (parsed?.unambiguous) {
            highConfidence.set(parsed.iso, {
              label: `Detected from "${text.slice(0, 60)}"`,
              sourceRef: refLabel,
            });
            addCandidate(parsed.iso, text.slice(0, 60), refLabel);
            continue;
          } else if (parsed) {
            addCandidate(parsed.iso, `Ambiguous numeric date in "${text}"`, refLabel);
          }
        }

        // Pattern B: Label-only cell followed by adjacent value cell (right or below)
        if (
          /^(?:AS\s+OF|UPDATED(?:\s+(?:ON|AS\s+OF|DATE))?|LAST\s+UPDATED|UPDATE\s+DATE|PLAN\s+DATE|REV(?:ISED)?\s+DATE|REPORT\s+DATE)\s*:?$/i.test(
            text
          )
        ) {
          const neighbors = [
            model.cellMap.get(`${cell.row}:${cell.col + 1}`),
            model.cellMap.get(`${cell.row}:${cell.col + 2}`),
            model.cellMap.get(`${cell.row + 1}:${cell.col}`),
          ];
          for (const nb of neighbors) {
            if (!nb) continue;
            const parsedNb = resolveCellDate(nb);
            if (!parsedNb) continue;
            const refLabel = `${entry.name}!${nb.ref}`;
            if (parsedNb.unambiguous) {
              highConfidence.set(parsedNb.iso, {
                label: `Detected beside "${text}"`,
                sourceRef: refLabel,
              });
              addCandidate(parsedNb.iso, `${text} ${nb.resolvedText}`.trim(), refLabel);
              break;
            } else {
              addCandidate(parsedNb.iso, `Ambiguous date beside "${text}"`, refLabel);
            }
          }
          continue;
        }

        // Pattern C: Weak standalone header date (only top 3 rows, lower confidence candidate)
        if (row.rowNumber <= 3) {
          const standalone = resolveCellDate(cell);
          if (standalone) {
            addCandidate(
              standalone.iso,
              `Unlabeled header date (${cell.resolvedText || formatIsoToDdMmmYyyy(standalone.iso)})`,
              `${entry.name}!${cell.ref}`
            );
          }
        }
      }
    }
  }

  // Also inspect filename as low-confidence candidate only
  const fnDate = parseExplicitDateToken(sourceFileName);
  if (fnDate) {
    addCandidate(fnDate.iso, `Found in filename "${sourceFileName}"`, 'Filename');
  }

  const candidateDates = Array.from(candidateMap.values());

  if (highConfidence.size === 1) {
    const [iso, info] = Array.from(highConfidence.entries())[0];
    return {
      status: 'detected',
      detectedDateIso: iso,
      detectedDateFormatted: formatIsoToDdMmmYyyy(iso),
      sourceHint: `${info.label} (${info.sourceRef})`,
      candidateDates,
      reason: null,
    };
  }

  if (highConfidence.size > 1) {
    return {
      status: 'needs_confirmation',
      detectedDateIso: null,
      detectedDateFormatted: null,
      sourceHint: null,
      candidateDates,
      reason:
        'Multiple different updated dates were found in the workbook header. Please confirm the exact Plan Updated Date before generating factory files.',
    };
  }

  return {
    status: 'needs_confirmation',
    detectedDateIso: null,
    detectedDateFormatted: null,
    sourceHint: null,
    candidateDates,
    reason:
      candidateDates.length > 0
        ? 'No explicit "As of" or "Updated" label was found for the header date. Please confirm or pick the Plan Updated Date before generating files.'
        : 'No reliable Plan Updated Date was detected inside the uploaded workbook. Please select the Updated Date before generating files.',
  };
}

// ---------------------------------------------------------------------------
// OOXML One-Page Print Setup & Print Area / Print Titles Helpers
// ---------------------------------------------------------------------------

const WORKSHEET_ELEMENT_ORDER = [
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'sheetCalcPr',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'autoFilter',
  'sortState',
  'dataConsolidate',
  'customSheetViews',
  'mergeCells',
  'phoneticPr',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'drawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
] as const;

const WORKBOOK_POST_DEFINED_NAMES_TAGS = [
  'calcPr',
  'oleSize',
  'customWorkbookViews',
  'pivotCaches',
  'smartTagPr',
  'smartTagTypes',
  'webPublishing',
  'fileRecoveryPr',
  'webPublishObjects',
  'extLst',
] as const;

const PAPER_SIZE_LABELS: Record<string, string> = {
  '1': 'Letter',
  '5': 'Legal',
  '8': 'A3 (297 × 420 mm)',
  '9': 'A4 (210 × 297 mm)',
  '11': 'A5',
};

function describePaperSize(code: string): string {
  return PAPER_SIZE_LABELS[code] || (code ? `Paper #${code}` : 'Default');
}

function getWorksheetOpenTagEnd(xml: string): number {
  const wsIdx = xml.indexOf('<worksheet');
  if (wsIdx < 0) return -1;
  const { gtIndex } = findTagEnd(xml, wsIdx);
  return gtIndex >= 0 ? gtIndex + 1 : -1;
}

function upsertWorksheetElement(
  xml: string,
  tagName: (typeof WORKSHEET_ELEMENT_ORDER)[number],
  newElementXml: string
): string {
  const wsBodyStart = getWorksheetOpenTagEnd(xml);
  if (wsBodyStart < 0) return xml;
  const existing = findNextElement(xml, tagName, wsBodyStart);
  if (existing) {
    return xml.slice(0, existing.start) + newElementXml + xml.slice(existing.end);
  }
  if (!newElementXml) return xml;

  const orderIdx = WORKSHEET_ELEMENT_ORDER.indexOf(tagName);
  let insertPos = xml.lastIndexOf('</worksheet>');
  if (insertPos < 0) return xml;

  if (orderIdx >= 0) {
    for (let i = orderIdx + 1; i < WORKSHEET_ELEMENT_ORDER.length; i++) {
      const nextSlice = findNextElement(xml, WORKSHEET_ELEMENT_ORDER[i], wsBodyStart);
      if (nextSlice && nextSlice.start < insertPos) {
        insertPos = nextSlice.start;
        break;
      }
    }
  }

  return xml.slice(0, insertPos) + newElementXml + xml.slice(insertPos);
}

function applyOnePagePrintSetupToSheetXml(
  sheetXml: string,
  options?: { paperSizeMode?: 'A3' | 'preserve' }
): string {
  const wsBodyStart = getWorksheetOpenTagEnd(sheetXml);
  if (wsBodyStart < 0) return sheetXml;

  let outXml = sheetXml;

  // 1. Ensure <sheetPr> contains <pageSetUpPr fitToPage="1"/> (preserving tabColor / outlinePr)
  const existingSheetPr = findNextElement(outXml, 'sheetPr', wsBodyStart);
  let nextSheetPrXml = '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>';
  if (existingSheetPr) {
    const attrsPart = existingSheetPr.attrsRaw ? ` ${existingSheetPr.attrsRaw}` : '';
    if (existingSheetPr.selfClosing || !existingSheetPr.innerXml.trim()) {
      nextSheetPrXml = `<sheetPr${attrsPart}><pageSetUpPr fitToPage="1"/></sheetPr>`;
    } else {
      const existingPageSetUpPr = findNextElement(existingSheetPr.innerXml, 'pageSetUpPr', 0);
      let updatedInner = existingSheetPr.innerXml;
      if (existingPageSetUpPr) {
        const mergedAttrs = upsertXmlAttrs(existingPageSetUpPr.attrsRaw, { fitToPage: '1' });
        updatedInner =
          updatedInner.slice(0, existingPageSetUpPr.start) +
          `<pageSetUpPr ${mergedAttrs}/>` +
          updatedInner.slice(existingPageSetUpPr.end);
      } else {
        // pageSetUpPr is always the last child element inside CT_SheetPr
        updatedInner = `${updatedInner}<pageSetUpPr fitToPage="1"/>`;
      }
      nextSheetPrXml = `<sheetPr${attrsPart}>${updatedInner}</sheetPr>`;
    }
  }
  outXml = upsertWorksheetElement(outXml, 'sheetPr', nextSheetPrXml);

  // 2. Set <printOptions horizontalCentered="1"/> before <pageMargins>/<pageSetup>
  const bodyAfterPr = getWorksheetOpenTagEnd(outXml);
  const existingPrintOptions = findNextElement(outXml, 'printOptions', bodyAfterPr);
  const printOptionsAttrs = upsertXmlAttrs(existingPrintOptions?.attrsRaw || '', {
    horizontalCentered: '1',
  });
  outXml = upsertWorksheetElement(outXml, 'printOptions', `<printOptions ${printOptionsAttrs}/>`);

  // 3. Configure <pageSetup> (keep <pageMargins> untouched)
  const bodyAfterPrintOpts = getWorksheetOpenTagEnd(outXml);
  const existingPageSetup = findNextElement(outXml, 'pageSetup', bodyAfterPrintOpts);
  const existingSetupAttrs = parseXmlAttrs(existingPageSetup?.attrsRaw || '');
  const paperSizeCode =
    options?.paperSizeMode === 'preserve' && existingSetupAttrs.paperSize
      ? existingSetupAttrs.paperSize
      : '8'; // OOXML paperSize="8" = A3 (297x420mm)

  const pageSetupAttrs = upsertXmlAttrs(existingPageSetup?.attrsRaw || '', {
    paperSize: paperSizeCode,
    orientation: 'landscape',
    fitToWidth: '1',
    fitToHeight: '1',
    scale: null,
  });
  outXml = upsertWorksheetElement(outXml, 'pageSetup', `<pageSetup ${pageSetupAttrs}/>`);

  // 4. Remove manual rowBreaks / colBreaks inherited from combined sheet so 1-page scaling isn't split
  outXml = upsertWorksheetElement(outXml, 'rowBreaks', '');
  outXml = upsertWorksheetElement(outXml, 'colBreaks', '');

  return outXml;
}

function formatExcelSheetRef(sheetName: string): string {
  return `'${sheetName.replace(/'/g, "''")}'`;
}

interface ComputedSheetPrintBounds {
  sheetName: string;
  localSheetId: number;
  minR: number;
  maxR: number;
  minC: number;
  maxC: number;
  printArea: string;
  printTitles: string | null;
}

function computeRelocatedPrintBoundsForSheet(params: {
  sheetName: string;
  localSheetId: number;
  outcome: SheetRewriteOutcome;
}): ComputedSheetPrintBounds {
  const rel = params.outcome.relocatedBounds || {
    minRow: TARGET_FACTORY_START_ROW,
    maxRow: TARGET_FACTORY_START_ROW,
    minCol: TARGET_FACTORY_START_COL,
    maxCol: TARGET_FACTORY_START_COL,
  };
  let minR = rel.minRow;
  const maxR = rel.maxRow;
  const minC = rel.minCol;
  const maxC = rel.maxCol;

  let printTitles: string | null = null;
  const sheetRef = formatExcelSheetRef(params.sheetName);

  if (params.outcome.keptGlobalMaxRow > 0) {
    const rowGap = minR - params.outcome.keptGlobalMaxRow - 1;
    if (rowGap >= 0 && rowGap <= 2) {
      minR = 1;
    } else if (rowGap > 2) {
      printTitles = `${sheetRef}!$1:$${params.outcome.keptGlobalMaxRow}`;
    }
  }

  const printArea = `${sheetRef}!$${numberToColLetters(minC)}$${minR}:$${numberToColLetters(maxC)}$${maxR}`;

  return {
    sheetName: params.sheetName,
    localSheetId: params.localSheetId,
    minR,
    maxR,
    minC,
    maxC,
    printArea,
    printTitles,
  };
}

function upsertWorkbookPrintDefinedNames(
  workbookXml: string,
  printEntries: ComputedSheetPrintBounds[]
): string {
  const wbIdx = workbookXml.indexOf('<workbook');
  if (wbIdx < 0) return workbookXml;
  const { gtIndex: wbGt } = findTagEnd(workbookXml, wbIdx);
  if (wbGt < 0) return workbookXml;
  const wbBodyStart = wbGt + 1;

  const targetLocalIds = new Set(printEntries.map((e) => String(e.localSheetId)));
  const existingDefinedNames = findNextElement(workbookXml, 'definedNames', wbBodyStart);

  const keptDefinedNamesXml: string[] = [];
  if (existingDefinedNames && !existingDefinedNames.selfClosing) {
    for (const dn of findAllElements(existingDefinedNames.innerXml, 'definedName')) {
      const attrs = parseXmlAttrs(dn.attrsRaw);
      const isTargetPrintDef =
        targetLocalIds.has(attrs.localSheetId || '') &&
        (attrs.name === '_xlnm.Print_Area' || attrs.name === '_xlnm.Print_Titles');
      if (!isTargetPrintDef) {
        keptDefinedNamesXml.push(dn.rawXml);
      }
    }
  }

  for (const entry of printEntries) {
    keptDefinedNamesXml.push(
      `<definedName name="_xlnm.Print_Area" localSheetId="${entry.localSheetId}">${escapeXmlText(entry.printArea)}</definedName>`
    );
    if (entry.printTitles) {
      keptDefinedNamesXml.push(
        `<definedName name="_xlnm.Print_Titles" localSheetId="${entry.localSheetId}">${escapeXmlText(entry.printTitles)}</definedName>`
      );
    }
  }

  const newDefinedNamesXml = `<definedNames>${keptDefinedNamesXml.join('')}</definedNames>`;

  if (existingDefinedNames) {
    return (
      workbookXml.slice(0, existingDefinedNames.start) +
      newDefinedNamesXml +
      workbookXml.slice(existingDefinedNames.end)
    );
  }

  // Insert in strict ECMA-376 <workbook> schema order before <calcPr> / trailing elements
  let insertPos = workbookXml.lastIndexOf('</workbook>');
  if (insertPos < 0) return workbookXml;

  for (const tag of WORKBOOK_POST_DEFINED_NAMES_TAGS) {
    const slice = findNextElement(workbookXml, tag, wbBodyStart);
    if (slice && slice.start < insertPos) {
      insertPos = slice.start;
      break;
    }
  }

  return (
    workbookXml.slice(0, insertPos) +
    newDefinedNamesXml +
    workbookXml.slice(insertPos)
  );
}

// ---------------------------------------------------------------------------
// Mandatory Pre-Download OOXML Verification Engine
// ---------------------------------------------------------------------------

async function validateSplitWorkbookPreservation(params: {
  targetFactory: SplitFactoryTarget;
  expectedFileName: string;
  planDateFormatted: string;
  sourceZip: JSZip;
  outputBuffer: Uint8Array;
  sharedStrings: string[];
  sheetEntries: WorkbookSheetEntry[];
  sourceModels: Map<string, { model: ParsedWorksheetModel; cls: SheetOwnershipClassification }>;
  rewriteStatsByPath: Map<string, SheetRewriteOutcome>;
  expectedPrintBoundsByPath: Map<string, ComputedSheetPrintBounds>;
}): Promise<{
  passed: boolean;
  checks: SplitValidationChecks;
  detectedZones: string[];
  printSetup: PrintSetupSheetSummary[];
  previewRows: FactorySplitResult['previewRows'];
  errors: string[];
  limitations: string[];
}> {
  const errors: string[] = [];
  const limitations: string[] = [];
  const printSetup: PrintSetupSheetSummary[] = [];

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
        printSetupConfigured: false,
        printAreaValid: false,
        fileNameValid: false,
        planStartsAtA10: false,
      },
      detectedZones: [],
      printSetup: [],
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
  let printSetupConfigured = true;
  let printAreaValid = true;
  let planStartsAtA10 = true;

  const expectedToken = FACTORY_FILENAME_TOKENS[params.targetFactory];
  const fileNameRegex = /^\d{2}-[A-Z][a-z]{2}-\d{4}_Alex_(1|3|5|12)_Updated_Planning_Summary\.(xlsx|xlsm)$/;
  const fileNameValid =
    fileNameRegex.test(params.expectedFileName) &&
    !(/\s/.test(params.expectedFileName)) &&
    params.expectedFileName.startsWith(`${params.planDateFormatted}_${expectedToken}_`);
  if (!fileNameValid) {
    errors.push(`Output filename "${params.expectedFileName}" does not match DD-MMM-YYYY_Factory_Name_Updated_Planning_Summary.xlsx.`);
  }

  // Parse workbook-level _xlnm.Print_Area and _xlnm.Print_Titles + schema order check
  const definedNamesEl = findNextElement(outWorkbookXml, 'definedNames', 0);
  const sheetsEl = findNextElement(outWorkbookXml, 'sheets', 0);
  const calcPrEl = findNextElement(outWorkbookXml, 'calcPr', 0);
  if (
    definedNamesEl &&
    ((sheetsEl && definedNamesEl.start < sheetsEl.end) ||
      (calcPrEl && definedNamesEl.start > calcPrEl.start))
  ) {
    printSetupConfigured = false;
    errors.push('xl/workbook.xml <definedNames> is outside ECMA-376 schema element order.');
  }

  const printAreaByLocalSheetId = new Map<number, string>();
  const printTitlesByLocalSheetId = new Map<number, string>();
  if (definedNamesEl && !definedNamesEl.selfClosing) {
    for (const dn of findAllElements(definedNamesEl.innerXml, 'definedName')) {
      const attrs = parseXmlAttrs(dn.attrsRaw);
      const localId = Number(attrs.localSheetId);
      if (!Number.isInteger(localId)) continue;
      if (attrs.name === '_xlnm.Print_Area') {
        printAreaByLocalSheetId.set(localId, decodeXmlEntities(dn.innerXml).trim());
      } else if (attrs.name === '_xlnm.Print_Titles') {
        printTitlesByLocalSheetId.set(localId, decodeXmlEntities(dn.innerXml).trim());
      }
    }
  }

  if (!layoutUnchanged) {
    errors.push(`Worksheet count changed (expected ${params.sheetEntries.length}, got ${outSheets.length}).`);
  }

  const detectedZonesSet = new Set<string>();
  const previewRows: FactorySplitResult['previewRows'] = [];
  const expectedRelocFormulaRefsBySheetId = new Map<string, Set<string>>();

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
    const dRow = rewriteOutcome?.dRow ?? 0;
    const dCol = rewriteOutcome?.dCol ?? 0;
    const srcBounds = rewriteOutcome?.srcBounds || null;

    if (rewriteOutcome) {
      if (rewriteOutcome.materializedSharedFormulasCount > 0) {
        limitations.push(
          `On "${srcSheet.name}", ${rewriteOutcome.materializedSharedFormulasCount} shared formula cell(s) were converted into explicit cell formulas so references relocate cleanly to A10.`
        );
      }
      if (rewriteOutcome.crossFactoryFormulaRefs.length > 0) {
        const sampleRefs = rewriteOutcome.crossFactoryFormulaRefs
          .slice(0, 3)
          .map((x) => `${x.cellRef}->${x.referencedRef}`)
          .join(', ');
        limitations.push(
          `On "${srcSheet.name}", preserved formula(s) (${sampleRefs}${rewriteOutcome.crossFactoryFormulaRefs.length > 3 ? '...' : ''}) referenced cells outside ${params.targetFactory}.`
        );
      }
    }

    const outModel = parseWorksheetXmlModel(outXml, params.sharedStrings);
    const validFormulaRefs = new Set<string>();
    for (const c of outModel.cellMap.values()) {
      if (c.hasFormula) validFormulaRefs.add(c.ref);
    }
    expectedRelocFormulaRefsBySheetId.set(srcSheet.sheetId, validFormulaRefs);

    // 1. Structural layout tags must be preserved (when dCol === 0, <cols> is verbatim; when dCol !== 0, shifted widths checked below)
    if (
      (dCol === 0 && outModel.colsRaw !== srcModel.colsRaw) ||
      outModel.sheetViewsRaw !== srcModel.sheetViewsRaw ||
      outModel.sheetFormatPrRaw !== srcModel.sheetFormatPrRaw ||
      outModel.pageMarginsRaw !== srcModel.pageMarginsRaw
    ) {
      layoutUnchanged = false;
      errors.push(
        `Layout metadata (column widths, sheetViews, or page margins) differed on "${srcSheet.name}".`
      );
    }

    // 1b. Verify 1-page Print Setup & Print Area on this Plan sheet
    const wsBodyStart = getWorksheetOpenTagEnd(outXml);
    const outSheetPr = findNextElement(outXml, 'sheetPr', wsBodyStart);
    const outPageSetUpPr = outSheetPr ? findNextElement(outSheetPr.innerXml, 'pageSetUpPr', 0) : null;
    const fitToPage = outPageSetUpPr ? parseXmlAttrs(outPageSetUpPr.attrsRaw).fitToPage === '1' : false;

    const outPrintOpts = findNextElement(outXml, 'printOptions', wsBodyStart);
    const horizontalCentered = outPrintOpts
      ? parseXmlAttrs(outPrintOpts.attrsRaw).horizontalCentered === '1'
      : false;

    const outPageSetup = findNextElement(outXml, 'pageSetup', wsBodyStart);
    const setupAttrs = outPageSetup ? parseXmlAttrs(outPageSetup.attrsRaw) : {};
    const fitToWidth = Number(setupAttrs.fitToWidth || '0');
    const fitToHeight = Number(setupAttrs.fitToHeight || '0');
    const orientation = setupAttrs.orientation || '';
    const paperSizeCode = setupAttrs.paperSize || '';

    const outSheetDataSlice = findNextElement(outXml, 'sheetData', wsBodyStart);
    const outPageMarginsSlice = findNextElement(outXml, 'pageMargins', wsBodyStart);
    if (
      !outSheetPr ||
      !outPrintOpts ||
      !outPageSetup ||
      (outSheetDataSlice && outSheetPr.end > outSheetDataSlice.start) ||
      (outSheetDataSlice && outPrintOpts.start < outSheetDataSlice.end) ||
      (outPageMarginsSlice && outPrintOpts.end > outPageMarginsSlice.start) ||
      (outPageMarginsSlice && outPageSetup.start < outPageMarginsSlice.end)
    ) {
      printSetupConfigured = false;
      errors.push(`Worksheet "${srcSheet.name}" print XML elements violate ECMA-376 order.`);
    }

    if (!fitToPage || fitToWidth !== 1 || fitToHeight !== 1 || orientation !== 'landscape' || !horizontalCentered) {
      printSetupConfigured = false;
      errors.push(
        `One-page landscape centered print setup incomplete on "${srcSheet.name}" (fitToPage=${fitToPage}, ${fitToWidth}x${fitToHeight}, orientation=${orientation}, centered=${horizontalCentered}).`
      );
    }

    const outPrintArea = printAreaByLocalSheetId.get(idx) || '';
    const outPrintTitles = printTitlesByLocalSheetId.get(idx) || null;
    const expectedBounds = params.expectedPrintBoundsByPath.get(srcSheet.targetPath);

    if (!outPrintArea) {
      printAreaValid = false;
      errors.push(`_xlnm.Print_Area missing for "${srcSheet.name}" (localSheetId=${idx}).`);
    } else {
      const bangIdx = outPrintArea.lastIndexOf('!');
      const refPart = bangIdx >= 0 ? outPrintArea.slice(bangIdx + 1).replace(/\$/g, '') : '';
      const parsedPa = refPart && !refPart.includes(',') ? parseRangeRef(refPart) : null;
      if (!parsedPa) {
        printAreaValid = false;
        errors.push(`Print Area "${outPrintArea}" on "${srcSheet.name}" must be a single contiguous range.`);
      } else if (expectedBounds) {
        if (
          parsedPa.sr > expectedBounds.minR ||
          parsedPa.er < expectedBounds.maxR ||
          parsedPa.sc > expectedBounds.minC ||
          parsedPa.ec < expectedBounds.maxC
        ) {
          printAreaValid = false;
          errors.push(`Print Area "${outPrintArea}" does not enclose all ${params.targetFactory} content on "${srcSheet.name}".`);
        }
        if (expectedBounds.printTitles && !outPrintTitles) {
          printAreaValid = false;
          errors.push(`Expected repeating header Print_Titles missing on "${srcSheet.name}".`);
        }
      }
    }

    printSetup.push({
      sheetName: srcSheet.name,
      fitToPage,
      fitToWidth,
      fitToHeight,
      orientation,
      paperSizeCode,
      paperSizeLabel: describePaperSize(paperSizeCode),
      horizontalCentered,
      printArea: outPrintArea,
      printTitles: outPrintTitles,
    });

    // 2. Verify every relocated factory row preserves its exact row height at row + dRow (and kept GLOBAL < 10 rows preserve theirs)
    const srcRowsByNum = new Map(srcModel.rows.map((r) => [r.rowNumber, r]));
    const outRowsByNum = new Map(outModel.rows.map((r) => [r.rowNumber, r]));
    if (srcBounds) {
      for (let sr = srcBounds.minRow; sr <= srcBounds.maxRow; sr++) {
        const srcRow = srcRowsByNum.get(sr);
        const targetOutRowNum = sr + dRow;
        const outRow = outRowsByNum.get(targetOutRowNum);
        if (!outRow) {
          noRowOrColShifted = false;
          errors.push(`Relocated row ${targetOutRowNum} (from ${sr}) missing in output "${srcSheet.name}".`);
          break;
        }
        const srcHt = srcRow ? parseXmlAttrs(srcRow.attrsRaw).ht || '' : '';
        const outHt = parseXmlAttrs(outRow.attrsRaw).ht || '';
        if (srcHt !== outHt) {
          layoutUnchanged = false;
          errors.push(`Row height altered on relocated row ${targetOutRowNum} (from ${sr}) on "${srcSheet.name}".`);
          break;
        }
      }
    }

    // 3. Verify every kept cell exists at its exact rigid target coordinate with identical value, style & formula
    let targetFactoryCellHits = 0;
    let outFactoryMinRow = Number.MAX_SAFE_INTEGER;
    let outFactoryMinCol = Number.MAX_SAFE_INTEGER;
    let outFactoryMaxRow = 0;

    for (const srcCell of srcModel.cellMap.values()) {
      const owner = srcCls.getOwner(srcCell.row, srcCell.col);
      const isKeptGlobal = owner === 'GLOBAL' && srcCell.row < TARGET_FACTORY_START_ROW;
      const isKeptFactory = owner === params.targetFactory;

      if (!isKeptGlobal && !isKeptFactory) continue;

      const expectedRow = isKeptGlobal ? srcCell.row : srcCell.row + dRow;
      const expectedCol = isKeptGlobal ? srcCell.col : srcCell.col + dCol;
      const expectedRef = `${numberToColLetters(expectedCol)}${expectedRow}`;
      const outCell = outModel.cellMap.get(`${expectedRow}:${expectedCol}`);

      if (isKeptFactory) {
        targetFactoryCellHits++;
        outFactoryMinRow = Math.min(outFactoryMinRow, expectedRow);
        outFactoryMinCol = Math.min(outFactoryMinCol, expectedCol);
        outFactoryMaxRow = Math.max(outFactoryMaxRow, expectedRow);
      }

      if (!outCell) {
        noRowOrColShifted = false;
        planningValuesUnaltered = false;
        errors.push(`Expected cell ${expectedRef} (from ${srcCell.ref}) missing in output "${srcSheet.name}".`);
        continue;
      }
      if (outCell.row !== expectedRow || outCell.col !== expectedCol || outCell.ref !== expectedRef) {
        noRowOrColShifted = false;
        errors.push(`Cell coordinate mismatch at ${expectedRef}.`);
      }
      if (outCell.resolvedText !== srcCell.resolvedText || outCell.valueText !== srcCell.valueText) {
        planningValuesUnaltered = false;
        errors.push(`Cell value altered at ${expectedRef} (from ${srcCell.ref}) on "${srcSheet.name}".`);
      }
      if (outCell.sAttr !== srcCell.sAttr) {
        formulasAndFormattingUnchanged = false;
        errors.push(`Cell formatting style index altered at ${expectedRef}.`);
      }
      if (srcCell.hasFormula && !outCell.hasFormula) {
        formulasAndFormattingUnchanged = false;
        errors.push(`Formula lost at ${expectedRef} (from ${srcCell.ref}).`);
      }
    }

    // 4. Verify merged cells moved rigidly and still exist
    const outMergeSet = new Set(outModel.merges.map((m) => m.ref));
    for (const m of srcModel.merges) {
      let touchesGlobal = false;
      let touchesFactory = false;
      for (let r = m.sr; r <= m.er; r++) {
        for (let c = m.sc; c <= m.ec; c++) {
          const own = srcCls.getOwner(r, c);
          if (own === 'GLOBAL' && r < TARGET_FACTORY_START_ROW) touchesGlobal = true;
          if (own === params.targetFactory) touchesFactory = true;
        }
      }
      if (touchesFactory) {
        const expectedMRef = `${numberToColLetters(m.sc + dCol)}${m.sr + dRow}:${numberToColLetters(m.ec + dCol)}${m.er + dRow}`;
        if (!outMergeSet.has(expectedMRef)) {
          layoutUnchanged = false;
          formulasAndFormattingUnchanged = false;
          errors.push(`Relocated merged range ${expectedMRef} (from ${m.ref}) missing on "${srcSheet.name}".`);
        }
        outFactoryMinRow = Math.min(outFactoryMinRow, m.sr + dRow);
        outFactoryMinCol = Math.min(outFactoryMinCol, m.sc + dCol);
        outFactoryMaxRow = Math.max(outFactoryMaxRow, m.er + dRow);
      } else if (touchesGlobal && m.er < TARGET_FACTORY_START_ROW && !outMergeSet.has(m.ref)) {
        layoutUnchanged = false;
        errors.push(`Global header merge ${m.ref} missing on "${srcSheet.name}".`);
      }
    }

    // 4b. Verify strict A10 start position and no leftover unrelated data rows
    if (targetFactoryCellHits === 0 || outFactoryMinRow !== TARGET_FACTORY_START_ROW || outFactoryMinCol !== TARGET_FACTORY_START_COL) {
      planStartsAtA10 = false;
      errors.push(
        `${params.targetFactory} plan block starts at ${numberToColLetters(Math.max(1, outFactoryMinCol))}${outFactoryMinRow} instead of A10 on "${srcSheet.name}".`
      );
    }

    for (const outCell of outModel.cellMap.values()) {
      if (outCell.row >= TARGET_FACTORY_START_ROW) {
        if (outCell.row > outFactoryMaxRow) {
          remainingFactoryDataValid = false;
          errors.push(`Unexpected cell ${outCell.ref} found below relocated ${params.targetFactory} block.`);
        }
        const origRow = outCell.row - dRow;
        const origCol = outCell.col - dCol;
        if (srcCls.getOwner(origRow, origCol) !== params.targetFactory) {
          remainingFactoryDataValid = false;
          errors.push(`Unexpected non-${params.targetFactory} cell found at ${outCell.ref}.`);
        }
        const z = detectZoneLabel(outCell.resolvedText);
        if (z) detectedZonesSet.add(z);
      } else {
        if (srcCls.getOwner(outCell.row, outCell.col) !== 'GLOBAL') {
          planStartsAtA10 = false;
          remainingFactoryDataValid = false;
          errors.push(`Unexpected non-global cell ${outCell.ref} remained above Row 10.`);
        }
      }
    }

    // 5. Verify no unrelated ALEX factory banners remain & all target Zones are intact
    const outZonesFound = new Set<string>();
    for (const outCell of outModel.cellMap.values()) {
      if (outCell.row < TARGET_FACTORY_START_ROW) continue;
      const otherFac = detectTargetFactoryInText(outCell.resolvedText);
      if (otherFac && otherFac !== params.targetFactory) {
        remainingFactoryDataValid = false;
        errors.push(
          `Unrelated factory token "${otherFac}" found at ${outCell.ref} in ${params.targetFactory} output.`
        );
      }
      const z = detectZoneLabel(outCell.resolvedText);
      if (z) outZonesFound.add(z);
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

    // Build compact layout preview rows for the first Plan sheet
    if (previewRows.length === 0) {
      let lastPopulatedRowNum = 0;
      for (const r of outModel.rows) {
        if (r.cells.length > 0) lastPopulatedRowNum = Math.max(lastPopulatedRowNum, r.rowNumber);
      }
      const previewRowCap = Math.min(250, Math.max(lastPopulatedRowNum + 1, TARGET_FACTORY_START_ROW));
      for (let rowIdx = 1; rowIdx <= previewRowCap; rowIdx++) {
        const r = outRowsByNum.get(rowIdx);
        const cellMapRow: Record<number, PreviewCellItem> = {};
        let rowMaxCol = 0;
        if (r) {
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
        }
        previewRows.push({
          rowNumber: rowIdx,
          cells: cellMapRow,
          maxCol: Math.min(26, Math.max(rowMaxCol, outModel.maxCol)),
        });
      }
    }
  }

  if (!remainingFactoryDataValid && errors.length === 0) {
    errors.push(`${params.targetFactory} planning section was not found in the uploaded Master Plan sheet.`);
  }

  // 6. Verify calcChain.xml references valid existing formula cells in the relocated output
  const outCalcChainXml = await outZip.file('xl/calcChain.xml')?.async('string');
  if (outCalcChainXml) {
    const entries = findAllElements(outCalcChainXml, 'c');
    let curId = '';
    for (const entry of entries) {
      const attrs = parseXmlAttrs(entry.attrsRaw);
      if (attrs.i) curId = attrs.i;
      const validSet = expectedRelocFormulaRefsBySheetId.get(curId);
      if (validSet && attrs.r && !validSet.has(attrs.r)) {
        calcChainConsistent = false;
        errors.push(`xl/calcChain.xml references non-formula or unrelocated cell ${attrs.r}.`);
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
    printSetupConfigured,
    printAreaValid,
    fileNameValid,
    planStartsAtA10,
  };

  const passed =
    Object.values(checks).every(Boolean) && errors.length === 0;

  return {
    passed,
    checks,
    detectedZones: Array.from(detectedZonesSet),
    printSetup,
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
  sourceFileName: string,
  options: MasterPlanSplitOptions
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

  const planDateIso = (options?.confirmedDateIso || '').trim();
  const planDateFormatted = formatIsoToDdMmmYyyy(planDateIso);
  if (!planDateFormatted) {
    throw new Error(
      'Please confirm a valid Master Plan Updated Date (DD-MMM-YYYY) before generating factory files.'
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

  const isXlsm = /\.xlsm$/i.test(sourceFileName.trim());
  const ext: 'xlsx' | 'xlsm' = isXlsm ? 'xlsm' : 'xlsx';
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
    const relocatedMapBySheetId = new Map<string, Map<string, string>>();
    const expectedPrintBoundsByPath = new Map<string, ComputedSheetPrintBounds>();
    const workbookPrintEntries: ComputedSheetPrintBounds[] = [];

    let totalPreservedCells = 0;
    let totalClearedCells = 0;
    let totalPreservedMerges = 0;
    let totalPreservedFormulas = 0;
    let firstGlobalHeaderRows: number[] = [];
    let firstOriginalRowRange: { startRow: number; endRow: number } | null = null;
    let firstRelocatedRowRange: { startRow: number; endRow: number } | null = null;

    for (let sheetIdx = 0; sheetIdx < sheetEntries.length; sheetIdx++) {
      const entry = sheetEntries[sheetIdx];
      const info = sourceModels.get(entry.targetPath);
      if (!info || !info.cls.isPlanSheet) continue;

      const outcome = rewriteWorksheetForFactory(info.model, info.cls, targetFactory);
      const xmlWithPrintSetup = applyOnePagePrintSetupToSheetXml(outcome.rewrittenXml, {
        paperSizeMode: options.paperSizeMode || 'A3',
      });

      const printBounds = computeRelocatedPrintBoundsForSheet({
        sheetName: entry.name,
        localSheetId: sheetIdx,
        outcome,
      });

      expectedPrintBoundsByPath.set(entry.targetPath, printBounds);
      workbookPrintEntries.push(printBounds);

      rewriteStatsByPath.set(entry.targetPath, outcome);
      clearedBySheetId.set(entry.sheetId, outcome.clearedCellRefs);
      relocatedMapBySheetId.set(entry.sheetId, outcome.relocatedCellRefsMap);
      outZip.file(entry.targetPath, xmlWithPrintSetup);

      totalPreservedCells += outcome.preservedCellsCount;
      totalClearedCells += outcome.clearedCellsCount;
      totalPreservedMerges += outcome.preservedMergesCount;
      totalPreservedFormulas += outcome.preservedFormulasCount;
      if (firstGlobalHeaderRows.length === 0) {
        firstGlobalHeaderRows = [...info.cls.globalHeaderRows].filter((r) => r <= outcome.keptGlobalMaxRow);
      }
      if (!firstOriginalRowRange && outcome.srcBounds) {
        firstOriginalRowRange = {
          startRow: outcome.srcBounds.minRow,
          endRow: outcome.srcBounds.maxRow,
        };
      }
      if (!firstRelocatedRowRange && outcome.relocatedBounds) {
        firstRelocatedRowRange = {
          startRow: outcome.relocatedBounds.minRow,
          endRow: outcome.relocatedBounds.maxRow,
        };
      }
    }

    if (workbookPrintEntries.length > 0) {
      const updatedWorkbookXml = upsertWorkbookPrintDefinedNames(
        workbookXml,
        workbookPrintEntries
      );
      outZip.file('xl/workbook.xml', updatedWorkbookXml);
    }

    if (calcChainXml && relocatedMapBySheetId.size > 0) {
      const updatedCalcChain = relocateCalcChainXml(
        calcChainXml,
        relocatedMapBySheetId,
        clearedBySheetId
      );
      outZip.file('xl/calcChain.xml', updatedCalcChain);
    }

    const outBuffer = await outZip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });

    const outputFileName = formatFactoryOutputFileName(planDateIso, targetFactory, ext);

    const validation = await validateSplitWorkbookPreservation({
      targetFactory,
      expectedFileName: outputFileName,
      planDateFormatted,
      sourceZip,
      outputBuffer: outBuffer,
      sharedStrings,
      sheetEntries,
      sourceModels,
      rewriteStatsByPath,
      expectedPrintBoundsByPath,
    });

    results[targetFactory] = {
      factory: targetFactory,
      fileName: outputFileName,
      buffer: outBuffer,
      validationPassed: validation.passed,
      checks: validation.checks,
      detectedZones: validation.detectedZones,
      preservedCellsCount: totalPreservedCells,
      clearedCellsCount: totalClearedCells,
      preservedMergesCount: totalPreservedMerges,
      preservedFormulasCount: totalPreservedFormulas,
      globalHeaderRows: firstGlobalHeaderRows,
      originalRowRange: firstOriginalRowRange,
      factoryRowRange: firstRelocatedRowRange,
      relocatedStartCell: 'A10',
      printSetup: validation.printSetup,
      previewRows: validation.previewRows,
      errors: validation.errors,
      limitations: [...globalLimitations, ...validation.limitations],
    };
  }

  return {
    sourceFileName,
    sourceByteLength: bytes.length,
    planDateIso,
    planDateFormatted,
    dateSourceHint: options.dateSourceHint || `Confirmed date: ${planDateFormatted}`,
    planSheets,
    otherSheets,
    globalLimitations,
    results,
  };
}

export async function buildAllFactoriesZipArchive(
  bundle: MasterPlanSplitBundle
): Promise<{ fileName: string; buffer: Uint8Array }> {
  const archive = new JSZip();
  for (const fac of SPLIT_FACTORY_TARGETS) {
    const item = bundle.results[fac];
    if (!item || !item.validationPassed) continue;
    archive.file(item.fileName, item.buffer, { binary: true });
  }
  const buffer = await archive.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  return {
    fileName: `${bundle.planDateFormatted}_Updated_Planning_Summary_All_Factories.zip`,
    buffer,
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
