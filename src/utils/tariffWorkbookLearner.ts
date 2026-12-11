import * as XLSX from 'xlsx';
import {
  ICON_DENIM_DIRECT_ROUTES,
  STANDARD_ZONE_MAP,
  STANDARD_ZONE_ROUTES,
} from '../data/masterTables';
import {
  BracketCalculationMode,
  CustomerConfig,
  PriceTier,
  RawOrderRow,
  RouteFormulaRules,
  RoutingMode,
  WeightBracket,
  WeightRoundingStep,
} from '../types/billing';
import {
  calculateOrderCharges,
  getProvinceCanonicalKey,
  getZoneOrRouteKey,
} from './pricingEngine';

export type SheetRole = 'bk' | 'data_bi' | 'price' | 'route' | 'zone' | 'info' | 'ignore';

export interface SheetSummary {
  name: string;
  rowCount: number;
  colCount: number;
  suggestedRole: SheetRole;
  confidence: 'high' | 'medium' | 'low';
  detectedHeaders: string[];
  hasFormulas: boolean;
  sampleFormulas: string[];
  reason: string;
  structureHint?: string;
}

export interface SheetRoleMapping {
  bkSheet: string;
  dataBiSheet: string;
  priceSheet: string;
  routeSheet: string;
  zoneSheet: string;
  infoSheet: string;
}

export interface WorkbookInspection {
  fileName: string;
  workbook: XLSX.WorkBook;
  sheets: SheetSummary[];
  defaultMapping: SheetRoleMapping;
  extraUnmappedSheets: string[];
  isBinaryXlsb?: boolean;
}

export interface DetectedFormulaColumn {
  colIdx: number;
  colLetter: string;
  rawHeader: string;
  canonicalKey: string;
  sampleFormula: string;
  isPostRawZone: boolean;
  uncachedFormula?: boolean;
  isActiveSelected?: boolean;
  overrodeColLetter?: string;
}

export interface SampleOrderRow extends RawOrderRow {
  _fileVSVX?: number;
  _fileKhaiGia?: number;
  _fileVungDi?: string;
  _fileVungDen?: string;
  _hasFormulaTuyen?: boolean;
  _userSelectedTuyen?: boolean;
  _source?: 'joined' | 'data_bi' | 'bk';
}

export interface SampleOrderVerificationRow {
  maDH: string;
  tuTinh: string;
  denTinh: string;
  denQuan: string;
  routeLearned: string;
  routeInFile: string;
  routeMatched: boolean;
  vungDiLearned: string;
  vungDiInFile: string;
  vungDenLearned: string;
  vungDenInFile: string;
  weightGrams: number;
  billedKg: number;
  phiGiaoLearned: number;
  phiGiaoInFile: number;
  phiVsvxLearned: number;
  phiVsvxInFile: number;
  phiTraHangLearned: number;
  phiTraHangInFile: number;
  phiKhaiGiaLearned: number;
  phiKhaiGiaInFile: number;
  tongCuocLearned: number;
  tongCuocInFile: number;
  diff: number;
  isMatched: boolean;
  reasons: string[];
}

export interface SampleVerificationMismatch {
  maDH: string;
  routeLearned: string;
  routeInFile: string;
  vungDiLearned?: string;
  vungDiInFile?: string;
  vungDenLearned?: string;
  vungDenInFile?: string;
  weightGrams: number;
  phiGiaoLearned: number;
  phiGiaoInFile: number;
  phiVsvxLearned: number;
  phiVsvxInFile: number;
  phiTraHangLearned: number;
  phiTraHangInFile: number;
  phiKhaiGiaLearned: number;
  phiKhaiGiaInFile: number;
  tongCuocLearned: number;
  tongCuocInFile: number;
  diff: number;
  reasons: string[];
}

export interface VerificationResult {
  sampleTotal: number;
  sampleExactMatch: number;
  sampleFeeOnlyMatch: number;
  sampleRouteTotal: number;
  sampleRouteMatch: number;
  sampleZoneTotal: number;
  sampleZoneMatch: number;
  sampleSurchargeMatch: number;
  verificationTarget?: 'fee' | 'total' | 'skipped';
  mismatches: SampleVerificationMismatch[];
  samples: SampleOrderVerificationRow[];
}

export interface ColumnProbeDiagnostic {
  key: string;
  label: string;
  found: boolean;
  skipped?: boolean;
  colLetter?: string;
  rawHeader?: string;
  hasFormula: boolean;
  sampleFormula?: string;
  nonEmptySampleCount: number;
  nonZeroSampleCount: number;
  uncachedFormula: boolean;
}

export interface DataBiAvailableColumn {
  colIdx: number;
  colLetter: string;
  rawHeader: string;
  canonicalKey: string;
  hasFormula: boolean;
  isPostRawZone: boolean;
}

export interface DataBiDiagnostic {
  sheetName: string;
  headerRowExcel: number;
  totalDataRowsScanned: number;
  validOrderRowsExtracted: number;
  rowsWithFeeOrTotal: number;
  bkRowsCount: number;
  joinedCount: number;
  columns: ColumnProbeDiagnostic[];
  availableColumns?: DataBiAvailableColumn[];
  uncachedFormulaColumns: string[];
}

export interface LearnedTariffAnalysis {
  config: CustomerConfig;
  sampleRows: SampleOrderRow[];
  sampleTotal: number;
  sampleExactMatch: number;
  sampleFeeOnlyMatch: number;
  sampleRouteTotal: number;
  sampleRouteMatch: number;
  sampleZoneTotal: number;
  sampleZoneMatch: number;
  sampleSurchargeMatch: number;
  mismatches: SampleVerificationMismatch[];
  learnedNotes: string[];
  questionsForUser: string[];
  routeStructure?: 'matrix_2d' | 'list_3col';
  matrixOrientations?: {
    rowToColRoutes: [string, string, string][];
    colToRowRoutes: [string, string, string][];
  };
  detectedFormulaColumns: DetectedFormulaColumn[];
  dataBiDiagnostic?: DataBiDiagnostic;
  matchedSamples?: SampleOrderVerificationRow[];
  learnedRuleSummary?: {
    routeRule: string;
    weightRule: string;
    priceRule: string;
  };
  formulaSamples: {
    vungFormula?: string;
    routeFormula?: string;
    weightFormula?: string;
    deliveryFormula?: string;
    vsvxFormula?: string;
    returnFormula?: string;
    insuranceFormula?: string;
    totalFormula?: string;
  };
}

function normToken(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  return String(raw)
    .trim()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .replace(/[^a-zA-Z0-9_]/g, '')
    .toLowerCase();
}

function getDense(ws: XLSX.WorkSheet): (XLSX.CellObject | undefined)[][] | null {
  const dataProp = (ws as unknown as { '!data'?: (XLSX.CellObject | undefined)[][] })['!data'];
  if (Array.isArray(dataProp)) return dataProp;
  if (Array.isArray(ws)) return ws as unknown as (XLSX.CellObject | undefined)[][];
  return null;
}

function buildMergeResolver(ws: XLSX.WorkSheet): (r: number, c: number) => [number, number] {
  const merges = (ws['!merges'] as XLSX.Range[] | undefined) || [];
  if (merges.length === 0) return (r, c) => [r, c];
  return (r: number, c: number) => {
    for (let i = 0; i < merges.length; i++) {
      const m = merges[i];
      if (r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c) {
        return [m.s.r, m.s.c];
      }
    }
    return [r, c];
  };
}

function readCellObj(
  ws: XLSX.WorkSheet,
  dense: (XLSX.CellObject | undefined)[][] | null,
  r: number,
  c: number
): XLSX.CellObject | undefined {
  if (dense) return dense[r]?.[c];
  return ws[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined;
}

function readCellVal(
  ws: XLSX.WorkSheet,
  dense: (XLSX.CellObject | undefined)[][] | null,
  r: number,
  c: number,
  resolveMerge?: (r: number, c: number) => [number, number]
): unknown {
  let cell = readCellObj(ws, dense, r, c);
  if ((!cell || (cell.v === undefined && cell.w === undefined)) && resolveMerge) {
    const [mr, mc] = resolveMerge(r, c);
    if (mr !== r || mc !== c) {
      cell = readCellObj(ws, dense, mr, mc);
    }
  }
  if (!cell) return '';
  if (cell.v !== undefined && cell.v !== null) return cell.v;
  if (cell.w !== undefined && cell.w !== null) return cell.w;
  return '';
}

function parseNum(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const s = String(val ?? '').trim();
  if (!s) return 0;
  // Handle Vietnamese/English formatted numbers & rate suffixes cleanly
  const cleaned = s
    .replace(/\s+/g, '')
    .replace(/\/(?:kg|g|gr|đơn|don|kien)$/i, '')
    .replace(/(?:vnđ|vnd|đ|kg|gr|gram|g)$/i, '');
  if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(cleaned)) {
    return Number(cleaned.replace(/,/g, '')) || 0;
  }
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
    return Number(cleaned.replace(/\./g, '').replace(',', '.')) || 0;
  }
  if (/^-?\d+,\d{1,2}$/.test(cleaned)) {
    return Number(cleaned.replace(',', '.')) || 0;
  }
  const fallback = Number(cleaned.replace(/,/g, ''));
  return Number.isFinite(fallback) ? fallback : 0;
}

function getSheetDimensions(
  ws: XLSX.WorkSheet,
  dense: (XLSX.CellObject | undefined)[][] | null
): { maxRow: number; maxCol: number } {
  const ref = ws['!ref'];
  const range = ref ? XLSX.utils.decode_range(ref) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
  let maxRow = range.e.r;
  let maxCol = range.e.c;
  if (dense) {
    if (dense.length - 1 > maxRow) maxRow = dense.length - 1;
    for (let r = 0; r < Math.min(dense.length, 500); r++) {
      if (dense[r] && dense[r].length - 1 > maxCol) {
        maxCol = dense[r].length - 1;
      }
    }
  }
  return { maxRow: Math.max(0, maxRow), maxCol: Math.min(Math.max(0, maxCol), 400) };
}

function looksLikeZoneOrProvinceLabel(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 45) return false;
  if (!Number.isNaN(Number(t))) return false;
  if (/^(vùng|vung|zone|kv|khu vực|miền|mien)\s*[0-9a-zA-ZÀ-ỹ\s-]*$/i.test(t) && t.length <= 28) {
    return true;
  }
  if (/^(hồ chí minh|hcm|tp\.?\s*hcm|hà nội|hn|tp\.?\s*hn|đà nẵng|dn|cần thơ|hải phòng|bắc|trung|nam)$/i.test(t)) {
    return true;
  }
  const key = getProvinceCanonicalKey(t);
  if (!key) return false;
  return STANDARD_ZONE_MAP.some(([prov]) => getProvinceCanonicalKey(prov) === key);
}

function detect2DMatrixQuick(ws: XLSX.WorkSheet): {
  isMatrix: boolean;
  rows: number;
  cols: number;
} {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const resolveMerge = buildMergeResolver(ws);
  const scanR = Math.min(maxRow, 30);
  const scanC = Math.min(maxCol, 40);

  for (let r = 0; r <= scanR; r++) {
    for (let labelCol = 0; labelCol <= Math.min(4, scanC); labelCol++) {
      let colHits = 0;
      const colTokens: string[] = [];
      for (let c = labelCol + 1; c <= scanC; c++) {
        const val = String(readCellVal(ws, dense, r, c, resolveMerge) ?? '').trim();
        if (!val) continue;
        colTokens.push(getZoneOrRouteKey(val));
        if (looksLikeZoneOrProvinceLabel(val)) colHits++;
      }
      if (colTokens.length < 2) continue;

      const colTokenSet = new Set(colTokens);
      let rowHits = 0;
      let rowLabels = 0;
      let overlapHits = 0;
      let matrixCellCount = 0;
      for (let rr = r + 1; rr <= Math.min(maxRow, r + 80); rr++) {
        const rLabel = String(readCellVal(ws, dense, rr, labelCol, resolveMerge) ?? '').trim();
        if (!rLabel) continue;
        rowLabels++;
        if (looksLikeZoneOrProvinceLabel(rLabel)) rowHits++;
        if (colTokenSet.has(getZoneOrRouteKey(rLabel))) overlapHits++;
        for (let cc = labelCol + 1; cc <= Math.min(scanC, labelCol + 20); cc++) {
          const cellVal = String(readCellVal(ws, dense, rr, cc) ?? '').trim();
          if (cellVal) matrixCellCount++;
        }
      }

      const isKnownLabels = colHits >= 2 && rowHits >= 2;
      const isSymmetricMatrix = overlapHits >= 2 && colTokens.length >= 2 && rowLabels >= 2;
      if ((isKnownLabels || isSymmetricMatrix) && matrixCellCount >= 4) {
        return { isMatrix: true, rows: rowLabels, cols: colTokens.length };
      }
    }
  }
  return { isMatrix: false, rows: 0, cols: 0 };
}

function collectSampleHeadersAndFormulas(ws: XLSX.WorkSheet): {
  rowCount: number;
  colCount: number;
  headers: string[];
  allHeaders: string[];
  hasFormulas: boolean;
  sampleFormulas: string[];
} {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  let bestHeaders: string[] = [];
  let bestScore = -1;
  const postRawFormulas: string[] = [];
  const earlyFormulas: string[] = [];
  const seenFormulaCols = new Set<number>();

  const scanRows = Math.min(maxRow, 50);
  const tableColFormulas = (ws as unknown as { '!tableColFormulas'?: Record<string, string> })[
    '!tableColFormulas'
  ];
  const resolveCellFormulaText = (cell: XLSX.CellObject | undefined): string => {
    if (!cell) return '';
    if (cell.f && String(cell.f).trim()) return String(cell.f).trim().replace(/^=/, '');
    if (cell.F) {
      try {
        const anchor = XLSX.utils.decode_range(cell.F).s;
        const anchorCell = readCellObj(ws, dense, anchor.r, anchor.c);
        if (anchorCell?.f && String(anchorCell.f).trim()) {
          return String(anchorCell.f).trim().replace(/^=/, '');
        }
      } catch {
        // fallback below
      }
      return `ARRAY(${cell.F})`;
    }
    return '';
  };

  for (let r = 0; r <= scanRows; r++) {
    const rowStrs: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const cell = readCellObj(ws, dense, r, c);
      const fTxt = resolveCellFormulaText(cell);
      if (fTxt && !seenFormulaCols.has(c)) {
        seenFormulaCols.add(c);
        const entry = `${XLSX.utils.encode_col(c)}${r + 1}: =${fTxt}`;
        if (c >= 41) {
          if (postRawFormulas.length < 8) postRawFormulas.push(entry);
        } else {
          if (earlyFormulas.length < 8) earlyFormulas.push(entry);
        }
      }
      const val = cell?.v ?? cell?.w ?? '';
      const s = String(val).trim();
      if (s) rowStrs.push(s);
    }
    const score = rowStrs.filter((s) => Number.isNaN(Number(s))).length;
    if (rowStrs.length >= 2 && score > bestScore) {
      bestScore = score;
      bestHeaders = rowStrs;
    }
  }

  const combinedFormulas = [...postRawFormulas, ...earlyFormulas].slice(0, 10);
  if (combinedFormulas.length === 0 && tableColFormulas) {
    for (const [colHdr, fStr] of Object.entries(tableColFormulas).slice(0, 6)) {
      combinedFormulas.push(`${colHdr}: =${fStr}`);
    }
  }

  return {
    rowCount: maxRow + 1,
    colCount: maxCol + 1,
    headers: bestHeaders.slice(0, 24),
    allHeaders: bestHeaders,
    hasFormulas: combinedFormulas.length > 0,
    sampleFormulas: combinedFormulas,
  };
}

function unescapeXmlEntities(s: string): string {
  return s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function shiftXmlCellRefs(formula: string, dR: number, dC: number): string {
  if (dR === 0 && dC === 0) return formula;
  let out = '';
  let inQuote = false;
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      inQuote = !inQuote;
      out += ch;
      i++;
      continue;
    }
    if (!inQuote) {
      const slice = formula.slice(i);
      const m = slice.match(/^(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(])/);
      if (m && (i === 0 || !/[A-Za-z0-9_]/.test(formula[i - 1]))) {
        const colAbs = m[1] === '$';
        const colStr = m[2];
        const rowAbs = m[3] === '$';
        const rowNum = parseInt(m[4], 10);
        const colIdx = XLSX.utils.decode_col(colStr);
        const newColIdx = colAbs ? colIdx : Math.max(0, colIdx + dC);
        const newRowNum = rowAbs ? rowNum : Math.max(1, rowNum + dR);
        out += `${colAbs ? '$' : ''}${XLSX.utils.encode_col(newColIdx)}${rowAbs ? '$' : ''}${newRowNum}`;
        i += m[0].length;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return out;
}

function decodeCfbEntryText(cfb: unknown, paths: string[]): string {
  for (const p of paths) {
    try {
      const entry = XLSX.CFB.find(cfb, p);
      if (entry?.content) {
        const bytes = entry.content instanceof Uint8Array ? entry.content : new Uint8Array(entry.content);
        return new TextDecoder('utf-8').decode(bytes);
      }
    } catch {
      // try next path
    }
  }
  return '';
}

function hydrateMissingXmlFormulasFromXlsx(data: Uint8Array, wb: XLSX.WorkBook): void {
  if (!XLSX.CFB) return;
  let cfb: unknown;
  try {
    cfb = XLSX.CFB.read(data, { type: 'array' });
  } catch {
    return;
  }
  if (!cfb) return;

  const workbookXml = decodeCfbEntryText(cfb, ['/xl/workbook.xml', 'xl/workbook.xml']);
  const wbRelsXml = decodeCfbEntryText(cfb, ['/xl/_rels/workbook.xml.rels', 'xl/_rels/workbook.xml.rels']);
  if (!workbookXml || !wbRelsXml) return;

  const relTargets = new Map<string, string>();
  const relRe = /<Relationship\b([^>]+?)\/?>/g;
  let rm: RegExpExecArray | null;
  while ((rm = relRe.exec(wbRelsXml)) !== null) {
    const attrs = rm[1];
    const idM = attrs.match(/\bId=["']([^"']+)["']/);
    const tgtM = attrs.match(/\bTarget=["']([^"']+)["']/);
    if (idM && tgtM) {
      let tgt = tgtM[1].replace(/^\/+/, '');
      if (!tgt.startsWith('xl/')) tgt = `xl/${tgt.replace(/^\.\//, '')}`;
      relTargets.set(idM[1], `/${tgt}`);
    }
  }

  const sheetXmlByName = new Map<string, string>();
  const sheetTagRe = /<sheet\b([^>]+?)\/?>/g;
  let sm: RegExpExecArray | null;
  while ((sm = sheetTagRe.exec(workbookXml)) !== null) {
    const attrs = sm[1];
    const nameM = attrs.match(/\bname=["']([^"']+)["']/);
    const ridM = attrs.match(/\b(?:r:)?id=["']([^"']+)["']/);
    if (nameM && ridM) {
      const sheetName = unescapeXmlEntities(nameM[1]);
      const targetPath = relTargets.get(ridM[1]);
      if (targetPath) sheetXmlByName.set(sheetName, targetPath);
    }
  }

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const xmlPath = sheetXmlByName.get(sheetName);
    if (!ws || !xmlPath) continue;

    const sheetXml = decodeCfbEntryText(cfb, [xmlPath, xmlPath.slice(1)]);
    if (!sheetXml) continue;

    const dense = getDense(ws);
    const setCellFormula = (r0: number, c0: number, formula: string) => {
      const cleanF = formula.replace(/^_xlfn\./gi, '').trim();
      if (!cleanF) return;
      if (dense) {
        if (!dense[r0]) dense[r0] = [];
        const existing = dense[r0][c0];
        if (existing) {
          if (!existing.f) existing.f = cleanF;
        } else {
          dense[r0][c0] = { t: 'z', f: cleanF };
        }
      } else {
        const addr = XLSX.utils.encode_cell({ r: r0, c: c0 });
        const existing = ws[addr] as XLSX.CellObject | undefined;
        if (existing) {
          if (!existing.f) existing.f = cleanF;
        } else {
          ws[addr] = { t: 'z', f: cleanF };
        }
      }
    };

    // Fast path: only parse rows if the sheet XML actually contains <f or <x:f tags
    if (/<(?:\w+:)?f[\s>/]/.test(sheetXml)) {
      const sharedf = new Map<string, { formula: string; baseR: number; baseC: number }>();
      const arrayRanges: { range: XLSX.Range; formula: string }[] = [];
      const rowRe = /<(?:\w+:)?row\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?row>/g;
      let rowM: RegExpExecArray | null;
      let currentR0 = -1;

      while ((rowM = rowRe.exec(sheetXml)) !== null) {
        const rowAttrs = rowM[1];
        const rAttr = rowAttrs.match(/\br=["'](\d+)["']/);
        currentR0 = rAttr ? parseInt(rAttr[1], 10) - 1 : currentR0 + 1;
        if (currentR0 < 0) continue;

        const rowBody = rowM[2];
        if (!/<(?:\w+:)?f[\s>/]/.test(rowBody)) continue;

        const cellRe = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
        let cellM: RegExpExecArray | null;
        let currentC0 = -1;

        while ((cellM = cellRe.exec(rowBody)) !== null) {
          const cAttrs = cellM[1];
          const cBody = cellM[2] || '';
          const cRefM = cAttrs.match(/\br=["']([A-Z]{1,3}\d+)["']/);
          if (cRefM) {
            const decoded = XLSX.utils.decode_cell(cRefM[1]);
            currentC0 = decoded.c;
          } else {
            currentC0++;
          }
          if (currentC0 < 0) continue;

          if (!/<(?:\w+:)?f[\s>/]/.test(cBody)) continue;

          const fFullM = cBody.match(/<(?:\w+:)?f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?f>)/);
          if (!fFullM) continue;
          const fAttrs = fFullM[1] || '';
          const rawF = fFullM[2] ? unescapeXmlEntities(fFullM[2]).trim() : '';
          const typeM = fAttrs.match(/\bt=["']([^"']+)["']/);
          const fType = typeM ? typeM[1] : '';
          const siM = fAttrs.match(/\bsi=["']([^"']+)["']/);
          const refM = fAttrs.match(/\bref=["']([^"']+)["']/);

          let resolvedFormula = rawF;
          if (fType === 'shared' && siM) {
            const si = siM[1];
            if (rawF) {
              sharedf.set(si, { formula: rawF, baseR: currentR0, baseC: currentC0 });
            } else {
              const master = sharedf.get(si);
              if (master) {
                resolvedFormula = shiftXmlCellRefs(
                  master.formula,
                  currentR0 - master.baseR,
                  currentC0 - master.baseC
                );
              }
            }
          } else if (fType === 'array' && refM && rawF) {
            try {
              arrayRanges.push({ range: XLSX.utils.decode_range(refM[1]), formula: rawF });
            } catch {
              // ignore bad range
            }
          }

          if (resolvedFormula) {
            setCellFormula(currentR0, currentC0, resolvedFormula);
          }
        }
      }

      for (const ar of arrayRanges) {
        const maxFillRow = Math.min(ar.range.e.r, ar.range.s.r + 50);
        for (let rr = ar.range.s.r; rr <= maxFillRow; rr++) {
          for (let cc = ar.range.s.c; cc <= ar.range.e.c; cc++) {
            setCellFormula(rr, cc, ar.formula);
          }
        }
      }
    }

    // Read Excel Table calculatedColumnFormula definitions (xl/worksheets/_rels/sheetN.xml.rels -> xl/tables/tableM.xml)
    const fileBase = xmlPath.split('/').pop() || '';
    const sheetRelsPath = `/xl/worksheets/_rels/${fileBase}.rels`;
    const sheetRelsXml = decodeCfbEntryText(cfb, [sheetRelsPath, sheetRelsPath.slice(1)]);
    if (sheetRelsXml) {
      const tableFormulas: Record<string, string> = {};
      const tblRelRe = /<Relationship\b([^>]+?)\/?>/g;
      let trM: RegExpExecArray | null;
      while ((trM = tblRelRe.exec(sheetRelsXml)) !== null) {
        const attrs = trM[1];
        const tgtM = attrs.match(/\bTarget=["']([^"']*tables\/[^"']+)["']/i);
        if (!tgtM) continue;
        const tblPath = `/xl/${tgtM[1].replace(/^\/+/, '').replace(/^(?:\.\.\/)+/, '').replace(/^xl\//, '')}`;
        const tblXml = decodeCfbEntryText(cfb, [tblPath, tblPath.slice(1)]);
        if (!tblXml) continue;
        const colRe = /<tableColumn\b([^>]*?)>([\s\S]*?)<\/tableColumn>/g;
        let cm: RegExpExecArray | null;
        while ((cm = colRe.exec(tblXml)) !== null) {
          const colNameM = cm[1].match(/\bname=["']([^"']+)["']/);
          const calcM = cm[2].match(/<calculatedColumnFormula[^>]*>([\s\S]*?)<\/calculatedColumnFormula>/);
          if (colNameM && calcM && calcM[1].trim()) {
            tableFormulas[unescapeXmlEntities(colNameM[1]).trim()] = unescapeXmlEntities(
              calcM[1]
            ).trim();
          }
        }
      }
      if (Object.keys(tableFormulas).length > 0) {
        (ws as unknown as { '!tableColFormulas'?: Record<string, string> })['!tableColFormulas'] =
          tableFormulas;
      }
    }
  }
}

export function inspectTariffWorkbook(buffer: ArrayBuffer, fileName: string): WorkbookInspection {
  const data = new Uint8Array(buffer);
  const isBinaryXlsb = /\.xlsb$/i.test(fileName);
  const wb = XLSX.read(data, {
    type: 'array',
    dense: true,
    cellFormula: true,
    cellStyles: false,
    cellHTML: false,
    cellNF: false,
  });
  if (!isBinaryXlsb) {
    hydrateMissingXmlFormulasFromXlsx(data, wb);
  }

  const sheets: SheetSummary[] = [];
  const defaultMapping: SheetRoleMapping = {
    bkSheet: '',
    dataBiSheet: '',
    priceSheet: '',
    routeSheet: '',
    zoneSheet: '',
    infoSheet: '',
  };

  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    if (!ws) continue;
    const stats = collectSampleHeadersAndFormulas(ws);
    const nameTok = normToken(name);
    const headerToks = stats.allHeaders.map(normToken);
    const joinedHeaders = headerToks.join(' ');
    const matrixProbe = detect2DMatrixQuick(ws);

    let suggestedRole: SheetRole = 'ignore';
    let confidence: SheetSummary['confidence'] = 'low';
    let reason = 'Sheet phụ hoặc chưa nhận diện vai trò tự động';
    let structureHint: string | undefined;

    const hasOrderCols =
      joinedHeaders.includes('madh') ||
      joinedHeaders.includes('mavandon') ||
      joinedHeaders.includes('kltinhcuoc') ||
      joinedHeaders.includes('phigiaohang') ||
      joinedHeaders.includes('cuocchinh') ||
      joinedHeaders.includes('tongcuoc');

    if (
      nameTok === 'info' ||
      (!hasOrderCols &&
        stats.colCount <= 5 &&
        (joinedHeaders.includes('thongso') || joinedHeaders.includes('truong')) &&
        joinedHeaders.includes('giatri'))
    ) {
      suggestedRole = 'info';
      confidence = 'high';
      reason = 'Chứa thông tin cấu hình khách hàng (Info)';
    } else if (/^bk|bangke/.test(nameTok)) {
      suggestedRole = 'bk';
      confidence = 'high';
      reason = 'Khớp tên sheet Bảng Kê (BK) — chứa kết quả đối chiếu chuẩn';
    } else if (
      /databi|doisoat|raw|data/.test(nameTok) &&
      (hasOrderCols || joinedHeaders.includes('makh') || stats.hasFormulas)
    ) {
      suggestedRole = 'data_bi';
      confidence = stats.hasFormulas ? 'high' : 'medium';
      reason = stats.hasFormulas
        ? 'Chứa dữ liệu đơn hàng kèm công thức Excel để học quy tắc tính cước'
        : 'Chứa dữ liệu đơn hàng chi tiết (Data BI)';
    } else if (/price|banggia|dongia|giacuoc/.test(nameTok)) {
      suggestedRole = 'price';
      confidence = 'high';
      reason = 'Khớp tên sheet Bảng Giá (Price)';
    } else if (/route|tuyen|phantuyen/.test(nameTok)) {
      suggestedRole = 'route';
      confidence = 'high';
      reason = matrixProbe.isMatrix
        ? `Bảng Tuyến ma trận 2 chiều (${matrixProbe.rows}×${matrixProbe.cols})`
        : 'Khớp tên sheet Tuyến (Route)';
      if (matrixProbe.isMatrix) {
        structureHint = `Ma trận 2 chiều (${matrixProbe.rows}×${matrixProbe.cols})`;
      }
    } else if (/zone|vung|phanvung/.test(nameTok)) {
      suggestedRole = 'zone';
      confidence = 'high';
      reason = 'Khớp tên sheet Phân Vùng (Zone)';
    } else if (hasOrderCols && stats.hasFormulas) {
      suggestedRole = 'data_bi';
      confidence = 'medium';
      reason = 'Phát hiện cột đơn hàng kèm công thức tính cước';
    } else if (matrixProbe.isMatrix) {
      suggestedRole = 'route';
      confidence = 'medium';
      reason = `Phát hiện bảng ma trận tuyến 2 chiều (${matrixProbe.rows}×${matrixProbe.cols})`;
      structureHint = `Ma trận 2 chiều (${matrixProbe.rows}×${matrixProbe.cols})`;
    } else if (
      stats.colCount >= 2 &&
      stats.colCount <= 6 &&
      (joinedHeaders.includes('tinh') || joinedHeaders.includes('vung')) &&
      joinedHeaders.includes('tuyen')
    ) {
      suggestedRole = 'route';
      confidence = 'medium';
      reason = 'Phát hiện bảng tra cặp Tỉnh/Vùng → Tuyến';
      structureHint = 'Bảng danh sách 3 cột';
    } else if (
      stats.colCount >= 2 &&
      stats.colCount <= 12 &&
      joinedHeaders.includes('tinh') &&
      joinedHeaders.includes('vung')
    ) {
      suggestedRole = 'zone';
      confidence = 'medium';
      reason = 'Phát hiện bảng ánh xạ Tỉnh → Vùng';
    } else if (
      stats.headers.some((h) => /min|kg|<=|>=|trên|dưới|\d+\s*[-–]\s*\d+/i.test(h)) &&
      (joinedHeaders.includes('tuyen') ||
        joinedHeaders.includes('loaihinh') ||
        joinedHeaders.includes('route') ||
        stats.headers.length >= 3)
    ) {
      suggestedRole = 'price';
      confidence = 'medium';
      reason = 'Phát hiện bảng đơn giá theo tuyến & khung cân nặng ngang';
    }

    sheets.push({
      name,
      rowCount: stats.rowCount,
      colCount: stats.colCount,
      suggestedRole,
      confidence,
      detectedHeaders: stats.headers,
      hasFormulas: stats.hasFormulas,
      sampleFormulas: stats.sampleFormulas,
      reason,
      structureHint,
    });

    if (suggestedRole === 'bk' && !defaultMapping.bkSheet) defaultMapping.bkSheet = name;
    if (suggestedRole === 'data_bi' && !defaultMapping.dataBiSheet) defaultMapping.dataBiSheet = name;
    if (suggestedRole === 'price' && !defaultMapping.priceSheet) defaultMapping.priceSheet = name;
    if (suggestedRole === 'route' && !defaultMapping.routeSheet) defaultMapping.routeSheet = name;
    if (suggestedRole === 'zone' && !defaultMapping.zoneSheet) defaultMapping.zoneSheet = name;
    if (suggestedRole === 'info' && !defaultMapping.infoSheet) defaultMapping.infoSheet = name;
  }

  const used = new Set(Object.values(defaultMapping).filter(Boolean));
  const extraUnmappedSheets = wb.SheetNames.filter((n) => !used.has(n));

  return {
    fileName,
    workbook: wb,
    sheets,
    defaultMapping,
    extraUnmappedSheets,
    isBinaryXlsb: /\.xlsb$/i.test(fileName),
  };
}

function parseNumberTokens(text: string): number[] {
  // Preserve thousands-grouped numbers like 1,000 or 20,000 while converting decimal commas like 0,5 -> 0.5
  const normalized = text
    .replace(/(\d{1,3}(?:,\d{3})+)(?!\d)/g, (m) => m.replace(/,/g, ''))
    .replace(/(\d+),(\d{1,2})(?!\d)/g, '$1.$2');
  const matches = normalized.match(/\d+(?:\.\d+)?/g);
  if (!matches) return [];
  return matches.map((m) => Number(m)).filter((n) => !Number.isNaN(n));
}

export function parseWeightBracketHeader(
  rawHeader: string,
  colIndex: number,
  prevBracket?: WeightBracket
): WeightBracket | null {
  const header = String(rawHeader || '').trim();
  if (!header) return null;
  const lower = header.toLowerCase();

  // Ignore purely descriptive / leadtime / non-bracket columns
  if (
    /^(tuyến|tuyen|mã tuyến|mô tả|diễn giải|loại hình|khu vực|route|stt|ghi chú|đơn vị|dvt|nội dung)$/i.test(
      lower
    ) ||
    /(ngày|ngay|giờ|gio|leadtime|toàn trình|toan trinh|cam kết|cam ket|kpi|thời gian|thoi gian|\bsla\b|\bvat\b)/i.test(
      lower
    ) ||
    (/^(vùng|vung|zone|khu vực|khuvuc|tuyến|tuyen)\s*\d+$/i.test(lower) &&
      !/\bkg\b|\bg\b|\bgram\b|<=|>=|<|>|min/i.test(lower))
  ) {
    return null;
  }

  // Strip parenthetical per-step notes like "(+1kg)", "(+1,000g)", "(mỗi 1kg)" before parsing range bounds
  const rangeText = header.replace(/\(\s*(?:\+|mỗi|moi|tiếp|tiep|add)[^)]*\)/gi, ' ').trim();
  const nums = parseNumberTokens(rangeText);
  const id = `b_${colIndex}_${normToken(header).slice(0, 14) || 'col'}`;

  // "Mỗi kg tiếp theo" / "Vượt mốc" (no explicit number or explicit "+1 kg" / "mỗi kg")
  if (
    (nums.length === 0 && /(tiếp theo|vượt|phát sinh|per\s*kg|đơn giá|cước vượt)/i.test(lower)) ||
    (/(mỗi\s*kg|1\s*kg\s*tiếp|kg\s*tiếp\s*theo|\+\s*1\s*kg)/i.test(lower) && nums.length <= 1 && !/trên|trở lên|vượt|>=|≥|>/i.test(lower))
  ) {
    return {
      id,
      label: header,
      minKg: prevBracket?.maxKg ?? 0,
      maxKg: null,
      maxInclusive: true,
      rateType: 'per_kg',
    };
  }

  if (nums.length === 0) return null;

  // Explicit "Min X kg" or "Mức min <= X kg" or "Đến X kg" or "<= X kg" or "Dưới X kg"
  if (
    /\bmin\b|tối thiểu|mức đầu|khởi điểm|^(<=|≤|<|đến|dưới)\s*\d/i.test(lower) ||
    (!prevBracket && nums.length === 1 && !/^(>|>=|≥|trên|từ|\+)\s*/i.test(lower))
  ) {
    const upper = nums[nums.length - 1];
    const isStrictLess = /(dưới|<)(?!=)/i.test(lower) && !/<=|≤|min/i.test(lower);
    return {
      id,
      label: header,
      minKg: prevBracket?.maxKg ?? 0,
      maxKg: upper,
      maxInclusive: !isStrictLess,
      rateType: 'flat',
    };
  }

  // Open upper bound: "Trên 300kg", "Trên 2kg (+1kg)", ">= 300kg", "> 300kg", "Từ 300kg trở lên", "300kg+", ">15"
  if (
    nums.length === 1 &&
    (/trên|trở lên|vượt|\+|>=|≥|>/i.test(lower) || /^từ\s*\d/i.test(lower))
  ) {
    const lowerVal = nums[0];
    return {
      id,
      label: header,
      minKg: lowerVal,
      maxKg: null,
      maxInclusive: true,
      rateType: 'per_kg',
    };
  }

  // Range: "0 - 2kg", "20kg - 100kg", ">20 - 100kg", "100kg - dưới 300kg", "3 - <15", "3-15"
  if (nums.length >= 2) {
    const low = nums[0];
    const high = nums[1];
    if (high < low && /trên|trở lên|vượt|>/i.test(lower)) {
      return {
        id,
        label: header,
        minKg: low,
        maxKg: null,
        maxInclusive: true,
        rateType: 'per_kg',
      };
    }
    const isStrictLess = /dưới|</i.test(lower) && !/<=|≤/i.test(lower);
    const isFirstZeroBracket = low === 0 && !prevBracket;
    return {
      id,
      label: header,
      minKg: low,
      maxKg: high,
      maxInclusive: !isStrictLess,
      rateType: isFirstZeroBracket ? 'flat' : 'per_kg',
    };
  }

  // Fallback single number column (e.g. "2", "3", "15", "2000", "15000" missing "kg")
  return {
    id,
    label: header,
    minKg: prevBracket?.maxKg ?? 0,
    maxKg: nums[0],
    maxInclusive: true,
    rateType: prevBracket ? 'per_kg' : 'flat',
  };
}

function finalizeParsedBracketsAndPrices(
  brackets: WeightBracket[],
  prices: PriceTier[],
  bracketColIdxById: Map<string, number>,
  warnings: string[]
): {
  brackets: WeightBracket[];
  prices: PriceTier[];
  bracketColIdxById: Map<string, number>;
  warnings: string[];
} {
  // Auto-normalize gram-based bracket headers (e.g. <=1000, <=2000, 3000-15000, >=15000 without 'kg')
  const nonNullBounds = brackets
    .flatMap((b) => [b.minKg, b.maxKg ?? 0])
    .filter((v) => v > 0);
  const allLookLikeGrams =
    nonNullBounds.length > 0 &&
    nonNullBounds.every((v) => v >= 500) &&
    brackets.every((b) => !/\bkg\b|\btấn\b|\bton\b/i.test(b.label));
  if (allLookLikeGrams) {
    for (const b of brackets) {
      b.minKg = Number((b.minKg / 1000).toFixed(3));
      if (b.maxKg !== null && b.maxKg !== undefined) {
        b.maxKg = Number((b.maxKg / 1000).toFixed(3));
      }
    }
  }

  if (prices.length === 0) {
    warnings.push('Tìm thấy tiêu đề khung cân nặng nhưng không đọc được dòng đơn giá nào.');
  } else if (brackets.length >= 2) {
    // Infer flat vs per_kg across ALL bracket columns using price magnitudes
    const avgs = brackets.map((b) => {
      const vals = prices.map((p) => p.bracketPrices?.[b.id] || 0).filter((v) => v > 0);
      return vals.length > 0 ? vals.reduce((s, v) => s + v, 0) / vals.length : 0;
    });
    for (let i = 0; i < brackets.length; i++) {
      const avg = avgs[i];
      if (avg <= 0) continue;
      const hasMuchSmallerNext = avgs
        .slice(i + 1)
        .some((nextAvg) => nextAvg > 0 && nextAvg < avg * 0.45 && nextAvg < 25000);
      if (avg >= 12000 && hasMuchSmallerNext) {
        brackets[i].rateType = 'flat';
      } else if (i > 0 && brackets[i - 1].rateType === 'flat' && avg >= avgs[i - 1] && avg >= 15000) {
        const hasSmallerLater = avgs
          .slice(i + 1)
          .some((nextAvg) => nextAvg > 0 && nextAvg < 20000);
        if (hasSmallerLater) brackets[i].rateType = 'flat';
      }
    }

    // Link consecutive flat-base + per_kg excess pairs when multiple base segments exist
    for (let i = 0; i < brackets.length; i++) {
      if (brackets[i].rateType === 'per_kg' && i > 0) {
        let baseIdx = -1;
        for (let j = i - 1; j >= 0; j--) {
          if (brackets[j].rateType === 'flat') {
            baseIdx = j;
            break;
          }
        }
        if (baseIdx !== -1) {
          const baseB = brackets[baseIdx];
          if (baseIdx > 0 && brackets[baseIdx - 1].rateType === 'per_kg') {
            const anchorKg = baseB.maxKg ?? baseB.minKg;
            baseB.minKg = anchorKg;
            baseB.maxKg = anchorKg;
            baseB.maxInclusive = true;
            brackets[i].minKg = anchorKg;
          }
          brackets[i].baseBracketId = baseB.id;
          brackets[i].baseWeightKg = baseB.maxKg ?? baseB.minKg;
        }
      }
    }
  }

  return { brackets, prices, bracketColIdxById, warnings };
}

function parseTransposedPriceSheet(
  ws: XLSX.WorkSheet,
  dense: (XLSX.CellObject | undefined)[][] | null,
  maxRow: number,
  maxCol: number,
  resolveMerge: (r: number, c: number) => [number, number]
): {
  brackets: WeightBracket[];
  prices: PriceTier[];
  bracketColIdxById: Map<string, number>;
  warnings: string[];
} | null {
  for (let r = 0; r <= Math.min(maxRow, 20); r++) {
    for (let labelCol = 0; labelCol <= Math.min(maxCol, 4); labelCol++) {
      const routeCols: { colIdx: number; code: string }[] = [];
      for (let c = labelCol + 1; c <= Math.min(maxCol, 40); c++) {
        const directCell = readCellObj(ws, dense, r, c);
        const directTxt = String(directCell?.v ?? directCell?.w ?? '').trim();
        const txt = directTxt || String(readCellVal(ws, dense, r, c, resolveMerge) ?? '').trim();
        if (!txt) continue;
        if (!directTxt && routeCols.some((rc) => rc.code === txt)) continue;
        if (/^(ghi chú|lưu ý|note|mô tả|diễn giải|đơn vị|dvt)$/i.test(txt)) continue;
        routeCols.push({ colIdx: c, code: txt });
      }
      if (routeCols.length < 2) continue;

      const parsedRows: { rowIdx: number; bracket: WeightBracket; vals: number[] }[] = [];
      let prevB: WeightBracket | undefined;
      for (let rr = r + 1; rr <= Math.min(maxRow, r + 40); rr++) {
        const lbl = String(readCellVal(ws, dense, rr, labelCol, resolveMerge) ?? '').trim();
        if (!lbl || /^(tổng|ghi chú|lưu ý|note)/i.test(lbl)) continue;
        const b = parseWeightBracketHeader(lbl, rr, prevB);
        if (!b) continue;
        const vals = routeCols.map((rc) => parseNum(readCellVal(ws, dense, rr, rc.colIdx)));
        if (vals.some((v) => v > 0)) {
          parsedRows.push({ rowIdx: rr, bracket: b, vals });
          prevB = b;
        }
      }
      if (parsedRows.length >= 2) {
        const brackets = parsedRows.map((pr) => pr.bracket);
        const bracketColIdxById = new Map<string, number>();
        const prices: PriceTier[] = routeCols.map((rc, rIdx) => {
          const bracketPrices: Record<string, number> = {};
          for (const pr of parsedRows) {
            bracketPrices[pr.bracket.id] = pr.vals[rIdx] || 0;
          }
          return {
            code: rc.code,
            name: rc.code,
            min20: bracketPrices[brackets[0]?.id] || 0,
            t20_100: bracketPrices[brackets[1]?.id] || 0,
            t100_300: bracketPrices[brackets[2]?.id] || 0,
            t300: bracketPrices[brackets[3]?.id] || 0,
            bracketPrices,
          };
        });
        return finalizeParsedBracketsAndPrices(brackets, prices, bracketColIdxById, []);
      }
    }
  }
  return null;
}

function parsePriceSheet(ws: XLSX.WorkSheet): {
  brackets: WeightBracket[];
  prices: PriceTier[];
  bracketColIdxById: Map<string, number>;
  warnings: string[];
} {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const resolveMerge = buildMergeResolver(ws);
  const warnings: string[] = [];

  let headerRow = -1;
  let routeCol = -1;
  let descCol = -1;
  let bracketCols: { colIdx: number; bracket: WeightBracket }[] = [];

  for (let r = 0; r <= Math.min(maxRow, 35); r++) {
    let candidateRouteCol = -1;
    let candidateDescCol = -1;
    const candidateBrackets: { colIdx: number; bracket: WeightBracket }[] = [];
    const seenCols = new Set<string>();

    for (let c = 0; c <= maxCol; c++) {
      // Read direct cell first to avoid repeating merged title spans across columns as duplicate brackets
      const directCell = readCellObj(ws, dense, r, c);
      const rawTextDirect = String(directCell?.v ?? directCell?.w ?? '').trim();
      const rawTextMerged = String(readCellVal(ws, dense, r, c, resolveMerge) ?? '').trim();
      const rawText = rawTextDirect || rawTextMerged;
      if (!rawText) continue;

      const tok = normToken(rawText);

      if (
        candidateRouteCol === -1 &&
        (tok === 'tuyen' ||
          tok === 'matuyen' ||
          tok === 'route' ||
          tok === 'routecode' ||
          tok === 'loaihinh' ||
          tok === 'loaituyen' ||
          tok === 'khuvuc' ||
          tok === 'tuyendung' ||
          tok === 'tuyenduong' ||
          tok === 'phamvi' ||
          tok.includes('tentuyen') ||
          tok.includes('tuyenvanchuyen'))
      ) {
        candidateRouteCol = c;
        continue;
      }
      if (
        candidateDescCol === -1 &&
        (tok === 'motatuyen' || tok === 'mota' || tok === 'diengiai' || tok === 'ghichu')
      ) {
        candidateDescCol = c;
        continue;
      }

      // Skip merged header spans repeating identical label in adjacent columns
      if (!rawTextDirect && seenCols.has(rawTextMerged)) continue;
      seenCols.add(rawText);

      const prevB =
        candidateBrackets.length > 0
          ? candidateBrackets[candidateBrackets.length - 1].bracket
          : undefined;
      const parsedB = parseWeightBracketHeader(rawText, c, prevB);
      if (parsedB) {
        candidateBrackets.push({ colIdx: c, bracket: parsedB });
      }
    }

    if (candidateBrackets.length >= 1) {
      if (candidateRouteCol === -1) {
        // Find leftmost non-empty text column before first bracket column
        const firstBracketCol = candidateBrackets[0].colIdx;
        for (let cc = 0; cc < firstBracketCol; cc++) {
          const belowSample = String(readCellVal(ws, dense, r + 1, cc, resolveMerge) ?? '').trim();
          if (belowSample && !/^\d+$/.test(belowSample)) {
            candidateRouteCol = cc;
            break;
          }
        }
        if (candidateRouteCol === -1 && firstBracketCol > 0) candidateRouteCol = 0;
      }
      if (candidateRouteCol !== -1) {
        // Ensure at least one row below has numeric prices in these bracket columns
        let numericRows = 0;
        for (let rr = r + 1; rr <= Math.min(maxRow, r + 10); rr++) {
          const code = String(readCellVal(ws, dense, rr, candidateRouteCol, resolveMerge) ?? '').trim();
          if (!code) continue;
          const hasNum = candidateBrackets.some(
            (bc) => parseNum(readCellVal(ws, dense, rr, bc.colIdx)) > 0
          );
          if (hasNum) numericRows++;
        }
        if (numericRows > 0) {
          headerRow = r;
          routeCol = candidateRouteCol;
          descCol = candidateDescCol;
          bracketCols = candidateBrackets;
          break;
        }
      }
    }
  }

  if (headerRow === -1 || bracketCols.length === 0) {
    const transposed = parseTransposedPriceSheet(ws, dense, maxRow, maxCol, resolveMerge);
    if (transposed && transposed.prices.length > 0) {
      return transposed;
    }
    warnings.push('Không tìm thấy cấu trúc cột khung cân nặng rõ ràng trong sheet Price.');
    return { brackets: [], prices: [], bracketColIdxById: new Map(), warnings };
  }

  const brackets = bracketCols.map((b) => b.bracket);
  const bracketColIdxById = new Map<string, number>();
  bracketCols.forEach((bc) => bracketColIdxById.set(bc.bracket.id, bc.colIdx));

  const prices: PriceTier[] = [];

  for (let r = headerRow + 1; r <= maxRow; r++) {
    const code = String(readCellVal(ws, dense, r, routeCol, resolveMerge) ?? '').trim();
    if (!code) continue;
    if (/^(ghi chú|lưu ý|note|tổng|cộng|stt|\*)/i.test(code)) continue;

    const name = descCol !== -1 ? String(readCellVal(ws, dense, r, descCol, resolveMerge) ?? '').trim() : code;
    const bracketPrices: Record<string, number> = {};
    let hasAnyNumeric = false;

    for (const bc of bracketCols) {
      const cleaned = parseNum(readCellVal(ws, dense, r, bc.colIdx));
      bracketPrices[bc.bracket.id] = cleaned;
      if (cleaned > 0) hasAnyNumeric = true;
    }

    if (!hasAnyNumeric) continue;

    prices.push({
      code,
      name: name || code,
      min20: bracketPrices[brackets[0]?.id] || 0,
      t20_100: bracketPrices[brackets[1]?.id] || 0,
      t100_300: bracketPrices[brackets[2]?.id] || 0,
      t300: bracketPrices[brackets[3]?.id] || 0,
      bracketPrices,
    });
  }

  return finalizeParsedBracketsAndPrices(brackets, prices, bracketColIdxById, warnings);
}

function splitTopLevelArgs(expr: string): string[] {
  const args: string[] = [];
  let depth = 0;
  let inQuotes = false;
  let start = 0;
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (ch === '"') inQuotes = !inQuotes;
    if (inQuotes) continue;
    if (ch === '(') depth++;
    else if (ch === ')') depth = Math.max(0, depth - 1);
    else if (ch === ',' && depth === 0) {
      args.push(expr.slice(start, i).trim());
      start = i + 1;
    }
  }
  args.push(expr.slice(start).trim());
  return args;
}

function extractFunctionCalls(
  expr: string,
  funcName: string
): { fullMatch: string; args: string[]; startIdx: number }[] {
  const results: { fullMatch: string; args: string[]; startIdx: number }[] = [];
  const re = new RegExp(`(?<![A-Z0-9_])${funcName}\\(`, 'gi');
  let m: RegExpExecArray | null;
  while ((m = re.exec(expr)) !== null) {
    const startIdx = m.index;
    const openParenIdx = startIdx + m[0].length - 1;
    let depth = 1;
    let inQuotes = false;
    let endIdx = -1;
    for (let i = openParenIdx + 1; i < expr.length; i++) {
      const ch = expr[i];
      if (ch === '"') inQuotes = !inQuotes;
      if (inQuotes) continue;
      if (ch === '(') depth++;
      else if (ch === ')') {
        depth--;
        if (depth === 0) {
          endIdx = i;
          break;
        }
      }
    }
    if (endIdx !== -1) {
      const inner = expr.slice(openParenIdx + 1, endIdx);
      results.push({
        fullMatch: expr.slice(startIdx, endIdx + 1),
        args: splitTopLevelArgs(inner),
        startIdx,
      });
    }
  }
  return results;
}

function unwrapOuterIferror(formula: string): string {
  let s = formula.trim().replace(/^=/, '').replace(/^@/, '').trim();
  for (let i = 0; i < 3; i++) {
    if (/^IFERROR\(/i.test(s) && s.endsWith(')')) {
      const inner = s.slice(s.indexOf('(') + 1, -1);
      const args = splitTopLevelArgs(inner);
      if (args.length >= 1) {
        s = args[0].replace(/^@/, '').trim();
        continue;
      }
    }
    break;
  }
  return s.replace(/^@/, '').trim();
}

function parseSheetRangeArg(
  rangeExpr: string
): { sheetName: string; c1: number; c2: number } | null {
  const clean = rangeExpr.trim().replace(/^@/, '');
  const m = clean.match(
    /^(?:(?:'([^']+)'|([A-Za-z0-9_À-ỹ\s.-]+))!)?\$?([A-Z]{1,3})(?:\$?\d+)?(?::\$?([A-Z]{1,3})(?:\$?\d+)?)?$/i
  );
  if (!m) return null;
  const sheetName = (m[1] || m[2] || '').trim();
  const c1 = XLSX.utils.decode_col(m[3].toUpperCase());
  const c2 = m[4] ? XLSX.utils.decode_col(m[4].toUpperCase()) : c1;
  return { sheetName, c1, c2 };
}

function isLikelyPriceSheetRef(refSheet: string, priceSheetName: string): boolean {
  if (!refSheet) return false;
  const normRef = normToken(refSheet);
  const normPrice = normToken(priceSheetName);
  if (normPrice && normRef === normPrice) return true;
  return (
    normRef === 'price' ||
    normRef === 'banggia' ||
    normRef === 'dongia' ||
    normRef.includes('price') ||
    normRef.includes('banggia')
  );
}

function extractPriceColsFromExpr(
  expr: string,
  priceSheetName: string,
  bracketColIdxById: Map<string, number>,
  brackets: WeightBracket[]
): WeightBracket[] {
  const colToBracket = new Map<number, WeightBracket>();
  for (const b of brackets) {
    const idx = bracketColIdxById.get(b.id);
    if (idx !== undefined) colToBracket.set(idx, b);
  }

  const hits: WeightBracket[] = [];
  const pushColIdx = (idx: number) => {
    const b = colToBracket.get(idx);
    if (b && !hits.some((h) => h.id === b.id)) hits.push(b);
  };

  // 1. VLOOKUP(lookup, Price!$A$2:$G$13, colNum, ...)
  for (const call of extractFunctionCalls(expr, 'VLOOKUP')) {
    if (call.args.length < 3) continue;
    const rng = parseSheetRangeArg(call.args[1]);
    const colNum = Number(call.args[2].replace(/[^0-9]/g, ''));
    if (rng && colNum >= 1 && (!rng.sheetName || isLikelyPriceSheetRef(rng.sheetName, priceSheetName))) {
      pushColIdx(rng.c1 + colNum - 1);
    }
  }

  // 2. XLOOKUP(lookup, Price!$A$2:$A$13, Price!$B$2:$B$13, ...)
  for (const call of extractFunctionCalls(expr, 'XLOOKUP')) {
    if (call.args.length < 3) continue;
    const retRng = parseSheetRangeArg(call.args[2]);
    if (retRng && retRng.c1 === retRng.c2 && (!retRng.sheetName || isLikelyPriceSheetRef(retRng.sheetName, priceSheetName))) {
      pushColIdx(retRng.c1);
    }
  }

  // 3. INDEX(Price!$B$2:$B$13, MATCH(...)) or 2D INDEX(Price!$A$2:$G$13, MATCH(...), colNum)
  for (const call of extractFunctionCalls(expr, 'INDEX')) {
    if (call.args.length < 2) continue;
    const arrRng = parseSheetRangeArg(call.args[0]);
    if (!arrRng || (arrRng.sheetName && !isLikelyPriceSheetRef(arrRng.sheetName, priceSheetName))) {
      continue;
    }
    if (arrRng.c1 === arrRng.c2) {
      pushColIdx(arrRng.c1);
    } else if (call.args.length >= 3) {
      const colArg = call.args[2].trim();
      if (/^\d+$/.test(colArg)) {
        pushColIdx(arrRng.c1 + Number(colArg) - 1);
      }
    }
  }

  // 4. Fallback sheet range scan for single-column Price!$X$2:$X$13 references
  const escapedSheet = (priceSheetName || 'Price').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const sheetRe = new RegExp(
    `(?:'?${escapedSheet}'?|Price|BangGia)!\\$?([A-Z]{1,3})(?:\\$?\\d+)?(?::\\$?([A-Z]{1,3})(?:\\$?\\d+)?)?`,
    'gi'
  );
  let sm: RegExpExecArray | null;
  while ((sm = sheetRe.exec(expr)) !== null) {
    const c1 = XLSX.utils.decode_col(sm[1].toUpperCase());
    const c2 = sm[2] ? XLSX.utils.decode_col(sm[2].toUpperCase()) : c1;
    if (c1 === c2) {
      pushColIdx(c1);
    }
  }

  return hits;
}

function parseConditionWeightBound(cond: string): {
  op: '<=' | '<' | '>' | '>=';
  kg: number;
} | null {
  // Handle AND(cell>3000, cell<=15000) -> pick upper bound '<=' / '<'
  const andCalls = extractFunctionCalls(cond, 'AND');
  if (andCalls.length > 0) {
    for (const arg of andCalls[0].args) {
      const mUpper = arg.match(/(<=|<)\s*(\d+(?:\.\d+)?)/);
      if (mUpper) {
        const rawNum = Number(mUpper[2]);
        return {
          op: mUpper[1] as '<=' | '<',
          kg: rawNum >= 500 ? rawNum / 1000 : rawNum,
        };
      }
    }
  }
  const m = cond.match(/(<=|>=|<|>)\s*(\d+(?:\.\d+)?)/);
  if (m) {
    const rawNum = Number(m[2]);
    return {
      op: m[1] as '<=' | '<' | '>' | '>=',
      kg: rawNum >= 500 ? rawNum / 1000 : rawNum,
    };
  }
  // Handle reversed comparison like 1000>=AS3
  const rev = cond.match(/(\d+(?:\.\d+)?)\s*(<=|>=|<|>)\s*@?[A-Z]{1,3}\d+/i);
  if (rev) {
    const rawNum = Number(rev[1]);
    const flipped: Record<string, '<=' | '<' | '>' | '>='> = {
      '>=': '<=',
      '>': '<',
      '<=': '>=',
      '<': '>',
    };
    return {
      op: flipped[rev[2]],
      kg: rawNum >= 500 ? rawNum / 1000 : rawNum,
    };
  }
  return null;
}

function applyDeliveryFormulaToBrackets(
  deliveryFormula: string,
  priceSheetName: string,
  brackets: WeightBracket[],
  bracketColIdxById: Map<string, number>
): boolean {
  if (!deliveryFormula || brackets.length === 0) return false;
  let current = unwrapOuterIferror(deliveryFormula);

  type RawBranch = {
    op: '<=' | '<' | '>' | '>=' | 'ELSE';
    threshKg: number | null;
    expr: string;
  };
  const rawBranches: RawBranch[] = [];

  if (/^IFS\(/i.test(current) && current.endsWith(')')) {
    const inner = current.slice(current.indexOf('(') + 1, -1);
    const args = splitTopLevelArgs(inner);
    for (let i = 0; i + 1 < args.length; i += 2) {
      const cond = args[i].trim();
      const expr = args[i + 1].trim();
      if (/^(TRUE|1\s*=\s*1)$/i.test(cond)) {
        rawBranches.push({ op: 'ELSE', threshKg: null, expr });
        continue;
      }
      const b = parseConditionWeightBound(cond);
      if (b) {
        rawBranches.push({ op: b.op, threshKg: b.kg, expr });
      }
    }
  } else if (/^IF\(/i.test(current)) {
    for (let guard = 0; guard < 15 && /^IF\(/i.test(current); guard++) {
      if (!current.endsWith(')')) break;
      const args = splitTopLevelArgs(current.slice(current.indexOf('(') + 1, -1));
      if (args.length < 3) break;
      const cond = args[0];
      const trueExpr = args[1];
      const falseExpr = args[2];
      const b = parseConditionWeightBound(cond);
      if (!b) break;
      rawBranches.push({ op: b.op, threshKg: b.kg, expr: trueExpr });
      current = falseExpr.replace(/^@/, '').trim();
    }
    if (current && rawBranches.length > 0 && !/^\d+(?:\.\d+)?$/.test(current)) {
      rawBranches.push({ op: 'ELSE', threshKg: null, expr: current });
    }
  } else {
    // Direct unbranched formula (e.g. =AS3 * XLOOKUP(AR3, Price!...) or single lookup)
    const referenced = extractPriceColsFromExpr(
      current,
      priceSheetName || 'Price',
      bracketColIdxById,
      brackets
    );
    if (referenced.length === 1) {
      const target = referenced[0];
      target.rateType = /\*/.test(current) ? 'per_kg' : 'flat';
      return true;
    }
    return false;
  }

  if (rawBranches.length === 0) return false;

  const branches: {
    maxKg: number | null;
    maxInclusive: boolean;
    expr: string;
  }[] = [];

  const hasDescending = rawBranches.some((b) => b.op === '>' || b.op === '>=');
  if (hasDescending && !rawBranches.some((b) => b.op === '<' || b.op === '<=')) {
    // Convert descending thresholds (>15, >3, >1, ELSE) to ascending upper-bound brackets
    const gtBranches = rawBranches
      .filter((b) => (b.op === '>' || b.op === '>=') && b.threshKg !== null)
      .sort((a, b) => (a.threshKg ?? 0) - (b.threshKg ?? 0));
    const elseBranch = rawBranches.find((b) => b.op === 'ELSE');
    if (elseBranch && gtBranches.length > 0) {
      branches.push({
        maxKg: gtBranches[0].threshKg,
        maxInclusive: gtBranches[0].op === '>',
        expr: elseBranch.expr,
      });
    }
    for (let i = 0; i < gtBranches.length; i++) {
      const next = gtBranches[i + 1];
      branches.push({
        maxKg: next ? next.threshKg : null,
        maxInclusive: next ? next.op === '>' : true,
        expr: gtBranches[i].expr,
      });
    }
  } else {
    for (const rb of rawBranches) {
      if (rb.op === '<=' || rb.op === '<') {
        branches.push({
          maxKg: rb.threshKg,
          maxInclusive: rb.op === '<=',
          expr: rb.expr,
        });
      } else if (rb.op === 'ELSE') {
        branches.push({
          maxKg: null,
          maxInclusive: true,
          expr: rb.expr,
        });
      }
    }
  }

  if (branches.length === 0) return false;

  let prevMaxKg = 0;
  let appliedAny = false;

  for (const br of branches) {
    const referenced = extractPriceColsFromExpr(
      br.expr,
      priceSheetName || 'Price',
      bracketColIdxById,
      brackets
    );
    if (referenced.length === 0) continue;

    const excessMatch = br.expr.match(/(?:CEILING|ROUNDUP)\([^)]*-\s*(\d+(?:\.\d+)?)/i);
    const simpleMinusMatch = !excessMatch
      ? br.expr.match(/-\s*(\d+(?:\.\d+)?)\s*\)\s*\*|\*\s*\([^)]*-\s*(\d+(?:\.\d+)?)\s*\)/)
      : null;
    if (excessMatch || simpleMinusMatch || /\*/.test(br.expr)) {
      const subRaw = excessMatch
        ? Number(excessMatch[1])
        : simpleMinusMatch
          ? Number(simpleMinusMatch[1] || simpleMinusMatch[2])
          : prevMaxKg;
      const baseKg = subRaw >= 500 ? subRaw / 1000 : subRaw;

      // Determine which referenced column is base (not multiplied) vs rate (multiplied by excess/weight)
      let baseB: WeightBracket | undefined;
      let rateB: WeightBracket | undefined;
      if (referenced.length >= 2) {
        const vlookupCalls = extractFunctionCalls(br.expr, 'VLOOKUP');
        const defaultVlookupStart = Math.max(0, Math.min(...Array.from(bracketColIdxById.values())) - 1);
        for (const b of referenced) {
          const colIdx = bracketColIdxById.get(b.id);
          if (colIdx === undefined) continue;
          const colLetter = XLSX.utils.encode_col(colIdx);
          const nearMulRe = new RegExp(
            `(?:\\*[^+]*\\$?${colLetter}\\$?\\d*|\\$?${colLetter}\\$?\\d*[^+]*\\*|\\*\\s*(?:VLOOKUP|XLOOKUP|INDEX)\\([^+]*\\$${colLetter}\\$?)`,
            'i'
          );
          let vlookupIsMultiplied = false;
          for (const vc of vlookupCalls) {
            if (vc.args.length < 3) continue;
            const rng = parseSheetRangeArg(vc.args[1]);
            const colNum = Number(vc.args[2].replace(/[^0-9]/g, ''));
            const c1 = rng ? rng.c1 : defaultVlookupStart;
            if (c1 + colNum - 1 === colIdx) {
              const idxInExpr = br.expr.indexOf(vc.fullMatch);
              const beforeChar = idxInExpr > 0 ? br.expr.slice(Math.max(0, idxInExpr - 8), idxInExpr) : '';
              const afterChar = br.expr.slice(idxInExpr + vc.fullMatch.length, idxInExpr + vc.fullMatch.length + 8);
              if (/\*\s*$/.test(beforeChar) || /^\s*\*/.test(afterChar)) {
                vlookupIsMultiplied = true;
                break;
              }
            }
          }
          if (nearMulRe.test(br.expr) || vlookupIsMultiplied) {
            rateB = b;
          } else {
            baseB = b;
          }
        }
        if (!baseB || !rateB) {
          baseB = referenced[0];
          rateB = referenced[referenced.length - 1];
        }
      } else {
        rateB = referenced[0];
      }

      if (baseB) {
        baseB.rateType = 'flat';
        if (baseB.minKg < prevMaxKg && baseKg > 0 && baseB.id !== rateB?.id) {
          const baseIdx = brackets.findIndex((x) => x.id === baseB!.id);
          if (baseIdx > 0 && brackets[baseIdx - 1].rateType === 'per_kg') {
            baseB.minKg = baseKg;
            baseB.maxKg = baseKg;
            baseB.maxInclusive = true;
          }
        }
      }
      if (rateB) {
        rateB.rateType = 'per_kg';
        rateB.minKg = baseKg || prevMaxKg;
        rateB.maxKg = br.maxKg;
        rateB.maxInclusive = br.maxInclusive;
        rateB.baseWeightKg = baseKg;
        if (baseB) rateB.baseBracketId = baseB.id;
        appliedAny = true;
      }
    } else {
      const flatB = referenced[0];
      flatB.rateType = 'flat';
      flatB.minKg = prevMaxKg;
      flatB.maxKg = br.maxKg;
      flatB.maxInclusive = br.maxInclusive;
      appliedAny = true;
    }

    if (br.maxKg !== null) {
      prevMaxKg = br.maxKg;
    }
  }

  return appliedAny;
}

function parseZoneSheet(
  ws: XLSX.WorkSheet,
  hints?: { zoneKeyColIdx?: number; zoneLookupCol1Based?: number; urbanCol1Based?: number }
): {
  zoneMap: [string, string][];
  urbanAreaMap: [string, string][];
  warnings: string[];
} {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const resolveMerge = buildMergeResolver(ws);
  const warnings: string[] = [];

  // Format A: Table with lookup key (Tỉnh or Quận/Huyện) + Vùng column + optional Urban/Rural column
  let headerRow = -1;
  let provinceCol = -1;
  let tinhCol = -1;
  let zoneCol = -1;
  let urbanCol = -1;

  for (let r = 0; r <= Math.min(maxRow, 25); r++) {
    let pCol = -1;
    let tCol = -1;
    let zCol = -1;
    let uCol = -1;
    for (let c = 0; c <= Math.min(maxCol, 20); c++) {
      const tok = normToken(readCellVal(ws, dense, r, c, resolveMerge));
      if (!tok) continue;
      if (
        pCol === -1 &&
        (tok.includes('denquan') ||
          tok.includes('quanhuyen') ||
          tok.includes('tinh') ||
          tok.includes('province') ||
          tok.includes('thanhpho') ||
          tok.includes('diaphuong'))
      ) {
        pCol = c;
      }
      if (
        tCol === -1 &&
        (tok.includes('tinh') || tok.includes('province') || tok.includes('thanhpho')) &&
        !tok.includes('quan') &&
        !tok.includes('huyen')
      ) {
        tCol = c;
      }
      if (
        zCol === -1 &&
        c !== pCol &&
        (tok.includes('vung') || tok.includes('zone') || tok.includes('khuvuc') || tok === 'mien' || tok.includes('region'))
      ) {
        zCol = c;
      } else if (
        uCol === -1 &&
        c !== pCol &&
        (tok.includes('noithanh') ||
          tok.includes('ngoaithanh') ||
          tok.includes('urban') ||
          tok.includes('rural') ||
          tok.includes('loaikv') ||
          tok.includes('phanloai'))
      ) {
        uCol = c;
      }
    }
    if (pCol !== -1 && (zCol !== -1 || uCol !== -1 || (hints?.zoneLookupCol1Based && hints.zoneLookupCol1Based >= 2))) {
      headerRow = r;
      provinceCol = pCol;
      tinhCol = tCol;
      zoneCol = zCol;
      urbanCol = uCol;
      break;
    }
  }

  // Apply explicit VLOOKUP column hints from DATA BI formulas only if header wasn't already explicitly matched
  if (
    zoneCol === -1 &&
    hints?.zoneLookupCol1Based &&
    hints.zoneLookupCol1Based >= 2 &&
    hints.zoneLookupCol1Based - 1 <= maxCol
  ) {
    zoneCol = hints.zoneLookupCol1Based - 1;
    if (provinceCol === -1) provinceCol = 0;
    if (headerRow === -1) headerRow = 0;
  }
  if (
    urbanCol === -1 &&
    hints?.urbanCol1Based &&
    hints.urbanCol1Based >= 2 &&
    hints.urbanCol1Based - 1 <= maxCol
  ) {
    urbanCol = hints.urbanCol1Based - 1;
    if (provinceCol === -1) provinceCol = 0;
    if (headerRow === -1) headerRow = 0;
  }

  // Fallback scan for Noi Thanh / Ngoai Thanh / Urban / Rural column if header wasn't explicit
  if (urbanCol === -1) {
    const startProbe = headerRow !== -1 ? headerRow + 1 : 1;
    for (let c = 1; c <= Math.min(maxCol, 15); c++) {
      let areaHits = 0;
      for (let rr = startProbe; rr <= Math.min(maxRow, startProbe + 25); rr++) {
        const valTok = normToken(readCellVal(ws, dense, rr, c, resolveMerge));
        if (
          valTok === 'noithanh' ||
          valTok === 'ngoaithanh' ||
          valTok === 'urban' ||
          valTok === 'rural'
        ) {
          areaHits++;
        }
      }
      if (areaHits >= 2) {
        urbanCol = c;
        if (provinceCol === -1) provinceCol = 0;
        if (headerRow === -1) headerRow = 0;
        break;
      }
    }
  }

  const zoneMap: [string, string][] = [];
  const urbanAreaMap: [string, string][] = [];

  if (headerRow !== -1 && provinceCol !== -1) {
    const keyCol =
      hints?.zoneKeyColIdx !== undefined
        ? hints.zoneKeyColIdx
        : hints?.urbanCol1Based || hints?.zoneLookupCol1Based
          ? 0
          : provinceCol;
    const provSourceCol = tinhCol !== -1 ? tinhCol : provinceCol;
    const provZoneMap = new Map<string, Set<string>>();
    const provDisplayMap = new Map<string, string>();
    for (let r = headerRow + 1; r <= maxRow; r++) {
      const keyVal = String(readCellVal(ws, dense, r, keyCol, resolveMerge) ?? '').trim();
      if (!keyVal || /^(tổng|ghi chú|note)/i.test(keyVal)) continue;

      if (zoneCol !== -1) {
        const zone = String(readCellVal(ws, dense, r, zoneCol, resolveMerge) ?? '').trim();
        if (zone) {
          zoneMap.push([keyVal, zone]);
          if (provSourceCol !== keyCol) {
            const pVal = String(readCellVal(ws, dense, r, provSourceCol, resolveMerge) ?? '').trim();
            if (pVal) {
              const pk = getProvinceCanonicalKey(pVal);
              if (pk) {
                if (!provZoneMap.has(pk)) provZoneMap.set(pk, new Set());
                provZoneMap.get(pk)!.add(zone);
                if (!provDisplayMap.has(pk)) provDisplayMap.set(pk, pVal);
              }
            }
          }
        }
      }
      if (urbanCol !== -1) {
        const areaVal = String(readCellVal(ws, dense, r, urbanCol, resolveMerge) ?? '').trim();
        if (areaVal) urbanAreaMap.push([keyVal, areaVal]);
      }
    }
    for (const [pk, zSet] of provZoneMap.entries()) {
      if (zSet.size === 1) {
        const pDisplay = provDisplayMap.get(pk);
        const zSingle = Array.from(zSet)[0];
        if (pDisplay && zSingle) zoneMap.push([pDisplay, zSingle]);
      }
    }
  }

  // Format B: Grouped columns where each column header is a Zone name and rows below list Provinces
  if (zoneMap.length === 0) {
    for (let r = 0; r <= Math.min(maxRow, 15); r++) {
      const zoneCols: { col: number; zoneName: string }[] = [];
      for (let c = 0; c <= Math.min(maxCol, 20); c++) {
        const val = String(readCellVal(ws, dense, r, c, resolveMerge) ?? '').trim();
        if (val && looksLikeZoneOrProvinceLabel(val)) {
          zoneCols.push({ col: c, zoneName: val });
        }
      }
      if (zoneCols.length >= 2) {
        for (let rr = r + 1; rr <= maxRow; rr++) {
          for (const zc of zoneCols) {
            const prov = String(readCellVal(ws, dense, rr, zc.col) ?? '').trim();
            if (prov && !/^(tổng|ghi chú|note)/i.test(prov)) {
              zoneMap.push([prov, zc.zoneName]);
            }
          }
        }
        if (zoneMap.length > 0) break;
      }
    }
  }

  if (zoneMap.length === 0) {
    warnings.push('Không đọc được cặp Tỉnh → Vùng trong sheet Zone.');
  }

  return { zoneMap, urbanAreaMap, warnings };
}

interface ParsedRouteResult {
  routes: [string, string, string][];
  rowToColRoutes?: [string, string, string][];
  colToRowRoutes?: [string, string, string][];
  structure: 'matrix_2d' | 'list_3col';
  matrixDims?: { rows: number; cols: number };
  detectedMode: RoutingMode;
  warnings: string[];
}

function parse2DRouteMatrix(
  ws: XLSX.WorkSheet,
  zoneMap: [string, string][],
  priceRouteCodes: string[]
): ParsedRouteResult | null {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const resolveMerge = buildMergeResolver(ws);

  const priceCodeSet = new Set(priceRouteCodes.map((p) => getZoneOrRouteKey(p)).filter(Boolean));
  const priceCodeBaseSet = new Set(
    priceRouteCodes
      .map((p) =>
        getZoneOrRouteKey(p)
          .replace(/\s+(?:urban|rural|noi thanh|ngoai thanh|inner|outer|nt|ngt)$/i, '')
          .trim()
      )
      .filter(Boolean)
  );
  const zoneLabelSet = new Set(zoneMap.map((z) => getZoneOrRouteKey(z[1])).filter(Boolean));

  let bestCandidate: {
    headerRow: number;
    labelCol: number;
    colHeaders: { col: number; label: string }[];
    rowHeaders: { row: number; label: string }[];
    score: number;
  } | null = null;

  const scanMaxR = Math.min(maxRow, 30);
  const scanMaxC = Math.min(maxCol, 10);

  for (let r = 0; r <= scanMaxR; r++) {
    for (let labelCol = 0; labelCol <= scanMaxC; labelCol++) {
      const colHeaders: { col: number; label: string }[] = [];
      let colZoneOrProvHits = 0;
      for (let c = labelCol + 1; c <= maxCol; c++) {
        const directText = String(readCellObj(ws, dense, r, c)?.v ?? readCellObj(ws, dense, r, c)?.w ?? '').trim();
        const val = directText || String(readCellVal(ws, dense, r, c, resolveMerge) ?? '').trim();
        if (!val) continue;
        // Skip repeated merged cell horizontally unless direct
        if (!directText && colHeaders.some((h) => h.label === val)) continue;
        if (/^(ghi chú|note|diễn giải|tuyến|mô tả)$/i.test(val)) continue;
        colHeaders.push({ col: c, label: val });
        if (
          looksLikeZoneOrProvinceLabel(val) ||
          zoneLabelSet.has(getZoneOrRouteKey(val))
        ) {
          colZoneOrProvHits++;
        }
      }
      if (colHeaders.length < 2) continue;
      const colKeySet = new Set(colHeaders.map((h) => getZoneOrRouteKey(h.label)));

      const rowHeaders: { row: number; label: string }[] = [];
      let rowZoneOrProvHits = 0;
      let rowColOverlap = 0;
      let populatedMatrixCells = 0;
      let priceCodeHits = 0;

      for (let rr = r + 1; rr <= maxRow; rr++) {
        const rVal = String(readCellVal(ws, dense, rr, labelCol, resolveMerge) ?? '').trim();
        if (!rVal) continue;
        if (/^(ghi chú|lưu ý|note|tổng|bảng giá)/i.test(rVal)) break;

        let rowPopulated = 0;
        for (const ch of colHeaders) {
          const cellVal = String(readCellVal(ws, dense, rr, ch.col, resolveMerge) ?? '').trim();
          if (cellVal) {
            rowPopulated++;
            const cellKey = getZoneOrRouteKey(cellVal);
            if (priceCodeSet.has(cellKey) || priceCodeBaseSet.has(cellKey)) {
              priceCodeHits++;
            }
          }
        }
        if (rowPopulated === 0) continue;

        rowHeaders.push({ row: rr, label: rVal });
        populatedMatrixCells += rowPopulated;
        const rKey = getZoneOrRouteKey(rVal);
        if (colKeySet.has(rKey)) rowColOverlap++;
        if (
          looksLikeZoneOrProvinceLabel(rVal) ||
          zoneLabelSet.has(rKey)
        ) {
          rowZoneOrProvHits++;
        }
      }

      const validKnown = colZoneOrProvHits >= 2 && rowZoneOrProvHits >= 2;
      const validSymmetric = rowColOverlap >= 2 || (priceCodeHits >= 4 && rowHeaders.length >= 2);
      if (rowHeaders.length < 2 || (!validKnown && !validSymmetric) || populatedMatrixCells < 4) {
        continue;
      }

      const score =
        colZoneOrProvHits * 10 +
        rowZoneOrProvHits * 10 +
        rowColOverlap * 12 +
        priceCodeHits * 6 +
        populatedMatrixCells;

      if (!bestCandidate || score > bestCandidate.score) {
        bestCandidate = {
          headerRow: r,
          labelCol,
          colHeaders,
          rowHeaders,
          score,
        };
      }
    }
  }

  if (!bestCandidate) return null;

  const rowToColRoutes: [string, string, string][] = [];
  const colToRowRoutes: [string, string, string][] = [];
  let zoneHits = 0;

  for (const rh of bestCandidate.rowHeaders) {
    const rIsZone =
      zoneLabelSet.has(getZoneOrRouteKey(rh.label)) ||
      /^(vùng|vung|zone|kv|khu vực)/i.test(rh.label);
    if (rIsZone) zoneHits++;

    for (const ch of bestCandidate.colHeaders) {
      const routeVal = String(readCellVal(ws, dense, rh.row, ch.col, resolveMerge) ?? '').trim();
      if (!routeVal) continue;
      rowToColRoutes.push([rh.label, ch.label, routeVal]);
      colToRowRoutes.push([ch.label, rh.label, routeVal]);
    }
  }

  const cornerText = String(
    readCellVal(ws, dense, bestCandidate.headerRow, bestCandidate.labelCol, resolveMerge) ?? ''
  ).toLowerCase();
  const isZoneByHeader =
    zoneHits > 0 || zoneMap.length > 0 || /vùng|zone/i.test(cornerText);

  return {
    routes: rowToColRoutes,
    rowToColRoutes,
    colToRowRoutes,
    structure: 'matrix_2d',
    matrixDims: {
      rows: bestCandidate.rowHeaders.length,
      cols: bestCandidate.colHeaders.length,
    },
    detectedMode: isZoneByHeader ? 'zone' : 'direct',
    warnings: [],
  };
}

function parseRouteSheet(
  ws: XLSX.WorkSheet,
  zoneMap: [string, string][],
  priceRouteCodes: string[]
): ParsedRouteResult {
  // 1. Try 2D matrix first (e.g. Vùng đi x Vùng đến)
  const matrixRes = parse2DRouteMatrix(ws, zoneMap, priceRouteCodes);
  if (matrixRes && matrixRes.routes.length >= 4) {
    return matrixRes;
  }

  // 2. Fallback to 3-column list (Từ vùng/Tỉnh, Đến vùng/Tỉnh, Tuyến)
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const resolveMerge = buildMergeResolver(ws);
  const warnings: string[] = [];

  let headerRow = 0;
  let fromCol = 0;
  let toCol = 1;
  let routeCol = 2;
  let explicitZoneHeader = false;

  for (let r = 0; r <= Math.min(maxRow, 25); r++) {
    let fCol = -1;
    let tCol = -1;
    let rCol = -1;
    let sawVung = false;

    for (let c = 0; c <= Math.min(maxCol, 15); c++) {
      const tok = normToken(readCellVal(ws, dense, r, c, resolveMerge));
      if (!tok) continue;
      if (
        fCol === -1 &&
        (tok.includes('vungdi') ||
          tok.includes('tutinh') ||
          tok.includes('noidi') ||
          tok.includes('vunggui') ||
          tok.includes('tinhgui') ||
          tok.includes('from') ||
          tok === 'di')
      ) {
        fCol = c;
        if (tok.includes('vung')) sawVung = true;
      } else if (
        tCol === -1 &&
        (tok.includes('vungden') ||
          tok.includes('dentinh') ||
          tok.includes('noiden') ||
          tok.includes('vungnhan') ||
          tok.includes('tinhnhan') ||
          tok.includes('to') ||
          tok === 'den')
      ) {
        tCol = c;
        if (tok.includes('vung')) sawVung = true;
      } else if (
        rCol === -1 &&
        (tok === 'tuyen' ||
          tok === 'route' ||
          tok === 'matuyen' ||
          tok === 'loaihinh' ||
          tok === 'loaituyen' ||
          tok === 'tuyencuoc' ||
          tok === 'tuyenvanchuyen' ||
          tok === 'nhomtuyen' ||
          tok === 'tentuyen')
      ) {
        rCol = c;
      }
    }

    if (fCol !== -1 && tCol !== -1 && rCol !== -1) {
      headerRow = r;
      fromCol = fCol;
      toCol = tCol;
      routeCol = rCol;
      explicitZoneHeader = sawVung;
      break;
    }
  }

  const routes: [string, string, string][] = [];
  const zoneSet = new Set(zoneMap.map((z) => getZoneOrRouteKey(z[1])).filter(Boolean));
  let zoneValueHits = 0;

  for (let r = headerRow + 1; r <= maxRow; r++) {
    const fromVal = String(readCellVal(ws, dense, r, fromCol, resolveMerge) ?? '').trim();
    const toVal = String(readCellVal(ws, dense, r, toCol, resolveMerge) ?? '').trim();
    const routeVal = String(readCellVal(ws, dense, r, routeCol, resolveMerge) ?? '').trim();
    if (!fromVal || !toVal || !routeVal) continue;
    routes.push([fromVal, toVal, routeVal]);
    if (
      zoneSet.has(getZoneOrRouteKey(fromVal)) ||
      zoneSet.has(getZoneOrRouteKey(toVal)) ||
      /^vùng\s*\d+/i.test(fromVal)
    ) {
      zoneValueHits++;
    }
  }

  if (matrixRes && matrixRes.routes.length > routes.length) {
    return matrixRes;
  }

  const detectedMode: RoutingMode =
    explicitZoneHeader || zoneMap.length > 0 || zoneValueHits > Math.min(3, routes.length / 3)
      ? 'zone'
      : 'direct';

  if (routes.length === 0) {
    warnings.push('Không đọc được bảng tra tuyến (Ma trận 2 chiều hoặc Từ → Đến → Tuyến) trong sheet Route.');
  }

  return { routes, structure: 'list_3col', detectedMode, warnings };
}

const ORDER_TABLE_ALIASES: Record<string, string> = {
  makh: 'MaKH',
  makhachhang: 'MaKH',
  customerid: 'MaKH',
  clientid: 'MaKH',
  tenkh: 'TenKH',
  tenkhachhang: 'TenKH',
  madh: 'MaDH',
  madon: 'MaDH',
  madonhang: 'MaDH',
  madonhangghn: 'MaDH',
  maghn: 'MaDH',
  mavandon: 'MaDH',
  sobill: 'MaDH',
  ordercode: 'MaDH',
  orderid: 'MaDH',
  billcode: 'MaDH',
  trackingcode: 'MaDH',
  madhshop: 'MaDHShop',
  madonhangshop: 'MaDHShop',
  tuquan: 'TuQuan',
  tuquanhuyen: 'TuQuan',
  quandi: 'TuQuan',
  quanhuyendi: 'TuQuan',
  quanhuyengui: 'TuQuan',
  quangui: 'TuQuan',
  denquan: 'DenQuan',
  denquanhuyen: 'DenQuan',
  quanden: 'DenQuan',
  quanhuyenden: 'DenQuan',
  quanhuyennhan: 'DenQuan',
  quannhan: 'DenQuan',
  tutinh: 'TuTinh',
  tutinhtp: 'TuTinh',
  tinhdi: 'TuTinh',
  tinhgui: 'TuTinh',
  tinhthanhgui: 'TuTinh',
  noidi: 'TuTinh',
  dentinh: 'DenTinh',
  dentinhtp: 'DenTinh',
  tinhden: 'DenTinh',
  tinhnhan: 'DenTinh',
  tinhthanhnhan: 'DenTinh',
  noiden: 'DenTinh',
  tutinhchuan: 'TuTinhChuan',
  tinhdichuan: 'TuTinhChuan',
  tinhguichuan: 'TuTinhChuan',
  tinhthanhdi: 'TuTinhChuan',
  dentinhchuan: 'DenTinhChuan',
  tinhdenchuan: 'DenTinhChuan',
  tinhnhanchuan: 'DenTinhChuan',
  tinhthanhden: 'DenTinhChuan',
  vungdi: 'VungDi',
  vunggui: 'VungDi',
  vungnoidi: 'VungDi',
  vungxuat: 'VungDi',
  fromzone: 'VungDi',
  zonefrom: 'VungDi',
  vungden: 'VungDen',
  vungnhan: 'VungDen',
  vungnoiden: 'VungDen',
  tozone: 'VungDen',
  zoneto: 'VungDen',
  trangthai: 'TrangThai',
  tinhtrang: 'TrangThai',
  tinhtrangdonhang: 'TrangThai',
  tlthucte: 'TLThucTe',
  khoiluongthuc: 'TLThucTe',
  khoiluongthucte: 'TLThucTe',
  trongluongthuc: 'TLThucTe',
  trongluongthucte: 'TLThucTe',
  klquydoi: 'KLQuyDoi',
  khoiluongquydoi: 'KLQuyDoi',
  trongluongquydoi: 'KLQuyDoi',
  kltinhcuoc: 'KLTinhCuoc',
  klcuoc: 'KLTinhCuoc',
  khoiluongtinhcuoc: 'KLTinhCuoc',
  khoiluong: 'KLTinhCuoc',
  khoiluonggr: 'KLTinhCuoc',
  khoiluongg: 'KLTinhCuoc',
  khoiluongkg: 'KLTinhCuoc',
  trongluong: 'KLTinhCuoc',
  trongluonggr: 'KLTinhCuoc',
  trongluongg: 'KLTinhCuoc',
  trongluongkg: 'KLTinhCuoc',
  trongluongtinhcuoc: 'KLTinhCuoc',
  cannang: 'KLTinhCuoc',
  cannanggr: 'KLTinhCuoc',
  cannangg: 'KLTinhCuoc',
  cannangkg: 'KLTinhCuoc',
  weight: 'KLTinhCuoc',
  weightgr: 'KLTinhCuoc',
  weightg: 'KLTinhCuoc',
  weightkg: 'KLTinhCuoc',
  kllamtron: 'KLLamTron',
  khoiluonglamtron: 'KLLamTron',
  trongluonglamtron: 'KLLamTron',
  tlquydoilamtron: 'KLLamTron',
  sokglamtron: 'KLLamTron',
  kglamtron: 'KLLamTron',
  kltinhcuockg: 'KLTinhCuoc',
  trongluongtinhtien: 'KLLamTron',
  klvuot: 'KLVuot',
  khoiluongvuot: 'KLVuot',
  vuotmoc: 'KLVuot',
  phanvuot: 'KLVuot',
  sokgvuot: 'KLVuot',
  kgvuot: 'KLVuot',
  vuotmin: 'KLVuot',
  cuocvuot: 'CuocVuot',
  phivuot: 'CuocVuot',
  cuocphatsinh: 'CuocVuot',
  tienvuot: 'CuocVuot',
  giatrikhaigia: 'GiaTriKhaiGia',
  khaigia: 'GiaTriKhaiGia',
  giatridonhang: 'GiaTriKhaiGia',
  tuyen: 'Tuyen',
  matuyen: 'Tuyen',
  route: 'Tuyen',
  tentuyen: 'Tuyen',
  tuyenvanchuyen: 'Tuyen',
  tuyenduong: 'Tuyen',
  loaituyen: 'Tuyen',
  phigiaohang: 'PhiGiaoHang',
  phigh: 'PhiGiaoHang',
  cuocvc: 'PhiGiaoHang',
  cuocvanchuyen: 'PhiGiaoHang',
  cuocchinh: 'PhiGiaoHang',
  phivanchuyen: 'PhiGiaoHang',
  phigiao: 'PhiGiaoHang',
  tiencuoc: 'PhiGiaoHang',
  cuocchuan: 'PhiGiaoHang',
  cuocgiao: 'PhiGiaoHang',
  cuocgiaohang: 'PhiGiaoHang',
  cuocphigiaohang: 'PhiGiaoHang',
  tiengiaohang: 'PhiGiaoHang',
  phitrahang: 'PhiTraHang',
  phihoan: 'PhiTraHang',
  phihoanhang: 'PhiTraHang',
  cuocchuyenhoan: 'PhiTraHang',
  cuoctrahang: 'PhiTraHang',
  phichuyenhoan: 'PhiTraHang',
  phivungsauvungxa: 'PhiVSVX',
  phivsvx: 'PhiVSVX',
  vsvx: 'PhiVSVX',
  phuphivsvx: 'PhiVSVX',
  cuocvsvx: 'PhiVSVX',
  phivungxa: 'PhiVSVX',
  phuphivungxa: 'PhiVSVX',
  phidvkhaigia: 'PhiDVKhiaGia',
  phidvkhiagia: 'PhiDVKhiaGia',
  phidichvukhaigia: 'PhiDVKhiaGia',
  phikhaigia: 'PhiDVKhiaGia',
  phibaohiem: 'PhiDVKhiaGia',
  cuockhaigia: 'PhiDVKhiaGia',
  tongcuoc: 'TongCuoc',
  tongcuocbk: 'TongCuoc',
  tongtiencuoc: 'TongCuoc',
  tongcong: 'TongCuoc',
  tongcongbk: 'TongCuoc',
  thanhtien: 'TongCuoc',
  tongcongtruocvat: 'TongCuoc',
  tongtruocvat: 'TongCuoc',
  tongcuoctruocvat: 'TongCuoc',
  cuoctruocvat: 'TongCuoc',
  tongsauvat: 'TongSauVAT',
  tongcongsauvat: 'TongSauVAT',
  tongtiensauvat: 'TongSauVAT',
  phigt1p: 'PhiGT1P',
  phigiaolai: 'PhiGiaoLai',
  phidropoffstation: 'PhiDropOffStation',
  phipickupstation: 'PhiPickUpStation',
  phithuho: 'PhiThuHo',
  phithuhoichungtu: 'PhiThuHoiChungTu',
  phidongkiem: 'PhiDongKiem',
  khuyenmai: 'KhuyenMai',
  miencuoc: 'MienCuoc',
};

const CALCULATED_OUTPUT_KEYS = new Set<string>([
  'VungDi',
  'VungDen',
  'TuTinhChuan',
  'DenTinhChuan',
  'Tuyen',
  'KLTinhCuoc',
  'KLLamTron',
  'KLVuot',
  'CuocVuot',
  'PhiGiaoHang',
  'PhiVSVX',
  'PhiTraHang',
  'PhiDVKhiaGia',
  'TongCuoc',
  'TongSauVAT',
]);

const PRIMARY_NUMERIC_FEE_KEYS = new Set<string>(['PhiGiaoHang', 'TongCuoc']);

function resolveCanonicalHeaderKey(txt: string, allowStripped = true): { canonical: string; isExact: boolean } {
  const tok = normToken(txt);
  if (!tok) return { canonical: '', isExact: false };
  if (ORDER_TABLE_ALIASES[tok]) {
    return { canonical: ORDER_TABLE_ALIASES[tok], isExact: true };
  }

  // Never misclassify variance/comparison/diff columns as true fee or total columns
  if (/(chenhlech|sailech|\blech|diff|sosanh)/.test(tok)) {
    return { canonical: '', isExact: false };
  }

  let canonical = '';
  if (tok.startsWith('vungdi') || tok.startsWith('vunggui') || tok.startsWith('vungnoidi')) canonical = 'VungDi';
  else if (tok.startsWith('vungden') || tok.startsWith('vungnhan') || tok.startsWith('vungnoiden')) canonical = 'VungDen';
  else if (tok.startsWith('tutinhchuan') || tok.startsWith('tinhdichuan') || tok.startsWith('tinhguichuan')) canonical = 'TuTinhChuan';
  else if (tok.startsWith('dentinhchuan') || tok.startsWith('tinhdenchuan') || tok.startsWith('tinhnhanchuan')) canonical = 'DenTinhChuan';
  else if (tok.startsWith('kllamtron') || tok.startsWith('khoiluonglamtron') || tok.startsWith('sokglamtron')) canonical = 'KLLamTron';
  else if (tok.startsWith('klvuot') || tok.startsWith('khoiluongvuot') || tok.startsWith('sokgvuot') || tok.startsWith('phanvuot')) canonical = 'KLVuot';
  else if (tok.startsWith('cuocvuot') || tok.startsWith('phivuot')) canonical = 'CuocVuot';
  else if (tok.startsWith('kltinhcuoc') || tok.startsWith('khoiluongtinhcuoc')) {
    canonical = 'KLTinhCuoc';
  } else if (tok.startsWith('tlthucte') || tok.startsWith('khoiluongthuc') || tok.startsWith('trongluongthuc')) canonical = 'TLThucTe';
  else if (tok.startsWith('klquydoi') || tok.startsWith('khoiluongquydoi') || tok.startsWith('trongluongquydoi')) canonical = 'KLQuyDoi';
  else if ((tok.startsWith('khoiluong') || tok.startsWith('trongluong') || tok.startsWith('cannang')) && !tok.includes('lamtron') && !tok.includes('vuot')) canonical = 'KLTinhCuoc';
  else if ((tok.startsWith('madh') || tok.startsWith('madon') || tok.startsWith('mavandon')) && !tok.includes('shop')) canonical = 'MaDH';
  else if ((tok.startsWith('tuyen') || tok.startsWith('matuyen') || tok.startsWith('route')) && !tok.includes('mota')) canonical = 'Tuyen';
  else if (
    tok.startsWith('phigiaohang') ||
    tok.startsWith('cuocvanchuyen') ||
    tok.startsWith('cuocchinh') ||
    tok.startsWith('cuocgiao') ||
    tok.startsWith('phigh') ||
    tok.startsWith('tiengiaohang')
  ) canonical = 'PhiGiaoHang';
  else if (tok.startsWith('phivsvx') || tok.startsWith('phivungsauvungxa') || tok.startsWith('phivungxa')) canonical = 'PhiVSVX';
  else if (tok.startsWith('phitrahang') || tok.startsWith('phichuyenhoan') || tok.startsWith('phihoan')) canonical = 'PhiTraHang';
  else if (tok.startsWith('phidvkhaigia') || tok.startsWith('phidvkhiagia') || tok.startsWith('phikhaigia')) canonical = 'PhiDVKhiaGia';
  else if (tok.includes('sauvat') && (tok.includes('tong') || tok.includes('cuoc'))) canonical = 'TongSauVAT';
  else if (tok.startsWith('tongcuoc') || tok.startsWith('tongcongbk') || tok.startsWith('tongcongtruocvat')) canonical = 'TongCuoc';

  // Handle common formula-column decorators like "Check Tuyến", "Tính Phí GH", "Vùng đi (CT)", "Tổng cước (BK)"
  if (!canonical && allowStripped) {
    const stripped = txt
      .replace(/\([^)]*\)/g, ' ')
      .replace(/^\s*(check|tính\s+lại|tinh\s+lai|tính|tinh|công\s+thức|cong\s+thuc|ct|hàm|ham|kq|kết\s+quả|ket\s+qua|đối\s+soát|doi\s+soat|ds)\s+/i, '')
      .replace(/\s+(check|tính\s+lại|tinh\s+lai|công\s+thức|cong\s+thuc|ct|hàm|ham|bk|đs|ds|mới|moi|chuẩn|chuan)\s*$/i, '')
      .trim();
    if (stripped && normToken(stripped) !== tok) {
      const sub = resolveCanonicalHeaderKey(stripped, false);
      if (sub.canonical) return { canonical: sub.canonical, isExact: false };
    }
  }

  return { canonical, isExact: false };
}

interface HeaderColCandidate {
  colIdx: number;
  colLetter: string;
  rawHeader: string;
  canonicalKey: string;
  isExact: boolean;
  hasFormula: boolean;
  formulaCount: number;
  nonEmptyCount: number;
  nonZeroNumCount: number;
  uncachedFormula: boolean;
  sampleFormula: string;
  isPostRawZone: boolean;
}

function findOrderHeaderRow(
  ws: XLSX.WorkSheet,
  dense: (XLSX.CellObject | undefined)[][] | null,
  maxRow: number,
  maxCol: number,
  resolveMerge: (r: number, c: number) => [number, number],
  colRoleOverrides?: Record<string, string>,
  sheetHints?: { priceSheet?: string; routeSheet?: string; zoneSheet?: string }
): {
  headerRow: number;
  colByKey: Map<string, number>;
  colLetterToKey: Map<string, string>;
  rawHeadersByKey: Map<string, string>;
  colInfoByLetter: Map<string, HeaderColCandidate>;
  selectedColByKey: Map<string, HeaderColCandidate>;
  allCandidatesByKey: Map<string, HeaderColCandidate[]>;
  detectedFormulaColumns: DetectedFormulaColumn[];
  availableColumns: DataBiAvailableColumn[];
} {
  let bestRow = -1;
  let bestScore = -1;
  let bestMatchedCols: {
    colIdx: number;
    colLetter: string;
    rawHeader: string;
    canonical: string;
    isExact: boolean;
  }[] = [];

  for (let r = 0; r <= Math.min(maxRow, 120); r++) {
    const distinctKeys = new Set<string>();
    const rowCols: {
      colIdx: number;
      colLetter: string;
      rawHeader: string;
      canonical: string;
      isExact: boolean;
    }[] = [];
    const probeCols: number[] = [];

    for (let c = 0; c <= maxCol; c++) {
      const directCell = readCellObj(ws, dense, r, c);
      const directTxt = String(directCell?.v ?? directCell?.w ?? '').trim();
      const txt = directTxt || String(readCellVal(ws, dense, r, c, resolveMerge) ?? '').trim();
      const colLetter = XLSX.utils.encode_col(c);
      if (!txt) {
        rowCols.push({ colIdx: c, colLetter, rawHeader: '', canonical: '', isExact: false });
        continue;
      }
      const overrideRole = colRoleOverrides?.[colLetter];
      let { canonical, isExact } = resolveCanonicalHeaderKey(txt);
      if (overrideRole) {
        if (overrideRole === 'Khac' || overrideRole === 'IGNORE') {
          canonical = '';
          isExact = false;
        } else {
          canonical = overrideRole;
          isExact = true;
        }
      }
      if (canonical) {
        distinctKeys.add(canonical);
        if (canonical === 'MaDH' || canonical === 'PhiGiaoHang' || canonical === 'TongCuoc') {
          probeCols.push(c);
        }
      }
      rowCols.push({ colIdx: c, colLetter, rawHeader: txt, canonical, isExact });
    }

    if (
      !(
        distinctKeys.has('MaDH') ||
        distinctKeys.has('MaDHShop') ||
        distinctKeys.has('PhiGiaoHang') ||
        distinctKeys.has('TongCuoc')
      )
    ) {
      continue;
    }

    // Verify that rows directly below contain actual data (prevents banner/note rows from winning)
    let belowPopulatedBonus = 0;
    for (const pc of probeCols.slice(0, 4)) {
      for (let probe = 1; probe <= Math.min(5, maxRow - r); probe++) {
        const val = String(readCellVal(ws, dense, r + probe, pc) ?? '').trim();
        if (val !== '') {
          belowPopulatedBonus += 8;
          break;
        }
      }
    }

    const score =
      (distinctKeys.has('MaDH') ? 20 : 0) +
      (distinctKeys.has('KLTinhCuoc') ? 15 : 0) +
      (distinctKeys.has('PhiGiaoHang') ? 15 : 0) +
      (distinctKeys.has('TongCuoc') ? 15 : 0) +
      distinctKeys.size * 2 +
      belowPopulatedBonus;

    if (score > bestScore) {
      bestScore = score;
      bestRow = r;
      bestMatchedCols = rowCols;
    }
  }

  const colByKey = new Map<string, number>();
  const colLetterToKey = new Map<string, string>();
  const rawHeadersByKey = new Map<string, string>();
  const colInfoByLetter = new Map<string, HeaderColCandidate>();
  const selectedColByKey = new Map<string, HeaderColCandidate>();
  const allCandidatesByKey = new Map<string, HeaderColCandidate[]>();
  const detectedFormulaColumns: DetectedFormulaColumn[] = [];
  const availableColumns: DataBiAvailableColumn[] = [];

  if (bestRow === -1) {
    return {
      headerRow: -1,
      colByKey,
      colLetterToKey,
      rawHeadersByKey,
      colInfoByLetter,
      selectedColByKey,
      allCandidatesByKey,
      detectedFormulaColumns,
      availableColumns,
    };
  }

  // Probe up to 500 data rows below bestRow for BOTH Excel formulas (including array .F & deep rows) and populated/non-zero values,
  // and recover 2-row headers (row bestRow - 1) if a formula column's header cell at bestRow is blank.
  const inspectEndRow = Math.min(maxRow, bestRow + 500);
  const deepScanEndRow = Math.min(maxRow, bestRow + 50000);
  const tableColFormulas = (ws as unknown as { '!tableColFormulas'?: Record<string, string> })[
    '!tableColFormulas'
  ];

  const extractCellFormula = (cell: XLSX.CellObject | undefined): string => {
    if (!cell) return '';
    if (cell.f && String(cell.f).trim()) {
      return String(cell.f).trim().replace(/^=/, '');
    }
    if (cell.F) {
      try {
        const anchor = XLSX.utils.decode_range(cell.F).s;
        const anchorCell = readCellObj(ws, dense, anchor.r, anchor.c);
        if (anchorCell?.f && String(anchorCell.f).trim()) {
          return String(anchorCell.f).trim().replace(/^=/, '');
        }
      } catch {
        // fallback below
      }
      return `ARRAY(${cell.F})`;
    }
    return '';
  };

  for (const colMeta of bestMatchedCols) {
    const c = colMeta.colIdx;
    let formulaCount = 0;
    let nonEmptyCount = 0;
    let nonZeroNumCount = 0;
    let sampleFormula = '';
    for (let rr = bestRow + 1; rr <= inspectEndRow; rr++) {
      const cell = readCellObj(ws, dense, rr, c);
      const cellF = extractCellFormula(cell);
      if (cellF) {
        formulaCount++;
        if (!sampleFormula) sampleFormula = cellF;
      }
      if (rr <= bestRow + 100) {
        const val = readCellVal(ws, dense, rr, c);
        const valStr = String(val ?? '').trim();
        if (valStr !== '') {
          nonEmptyCount++;
          if (parseNum(val) > 0) nonZeroNumCount++;
        }
      }
    }

    // If first 500 rows were static/blank, scan remaining rows in the sheet so late formula rows are never missed
    if (formulaCount === 0 && deepScanEndRow > inspectEndRow) {
      for (let rr = inspectEndRow + 1; rr <= deepScanEndRow; rr++) {
        const cell = readCellObj(ws, dense, rr, c);
        const cellF = extractCellFormula(cell);
        if (cellF) {
          formulaCount = 1;
          sampleFormula = cellF;
          break;
        }
      }
    }

    // Fallback to Excel Table <calculatedColumnFormula> metadata if present
    if (formulaCount === 0 && tableColFormulas && colMeta.rawHeader) {
      const directTableFormula =
        tableColFormulas[colMeta.rawHeader] ||
        Object.entries(tableColFormulas).find(
          ([k]) => normToken(k) === normToken(colMeta.rawHeader)
        )?.[1];
      if (directTableFormula) {
        formulaCount = 1;
        sampleFormula = directTableFormula.replace(/^=/, '');
      }
    }

    const hasFormula = formulaCount > 0;
    if (!colMeta.rawHeader && hasFormula && bestRow > 0) {
      const upperTxt = String(readCellVal(ws, dense, bestRow - 1, c, resolveMerge) ?? '').trim();
      if (upperTxt) {
        colMeta.rawHeader = upperTxt;
        const overrideRole = colRoleOverrides?.[colMeta.colLetter];
        if (overrideRole) {
          colMeta.canonical = overrideRole === 'Khac' || overrideRole === 'IGNORE' ? '' : overrideRole;
          colMeta.isExact = Boolean(colMeta.canonical);
        } else {
          const parsedUp = resolveCanonicalHeaderKey(upperTxt);
          colMeta.canonical = parsedUp.canonical;
          colMeta.isExact = parsedUp.isExact;
        }
      }
    }

    const uncachedFormula = formulaCount > 0 && nonEmptyCount === 0;
    const isPostRawZone = c >= 41; // Column 'AP' onwards
    const candidate: HeaderColCandidate = {
      colIdx: c,
      colLetter: colMeta.colLetter,
      rawHeader: colMeta.rawHeader,
      canonicalKey: colMeta.canonical,
      isExact: colMeta.isExact,
      hasFormula,
      formulaCount,
      nonEmptyCount,
      nonZeroNumCount,
      uncachedFormula,
      sampleFormula,
      isPostRawZone,
    };

    if (colMeta.rawHeader || hasFormula) {
      colInfoByLetter.set(colMeta.colLetter, candidate);
      availableColumns.push({
        colIdx: c,
        colLetter: colMeta.colLetter,
        rawHeader: colMeta.rawHeader || `(Cột ${colMeta.colLetter})`,
        canonicalKey: colMeta.canonical || '',
        hasFormula,
        isPostRawZone,
      });
    }

    if (colMeta.canonical) {
      colLetterToKey.set(colMeta.colLetter, colMeta.canonical);
      const list = allCandidatesByKey.get(colMeta.canonical) || [];
      list.push(candidate);
      allCandidatesByKey.set(colMeta.canonical, list);
    }

    if (hasFormula) {
      detectedFormulaColumns.push({
        colIdx: c,
        colLetter: colMeta.colLetter,
        rawHeader: colMeta.rawHeader || `(Cột ${colMeta.colLetter})`,
        canonicalKey: colMeta.canonical || 'Khac',
        sampleFormula: `=${sampleFormula}`,
        isPostRawZone,
        uncachedFormula,
      });
    }
  }

  const skippedRoles = new Set<string>();
  const manuallyPinnedRoles = new Set<string>();
  if (colRoleOverrides) {
    for (const [ok, ov] of Object.entries(colRoleOverrides)) {
      if (ok.startsWith('__SKIP__:') && ov === '1') {
        skippedRoles.add(ok.slice('__SKIP__:'.length));
      } else if (ov && ov !== 'Khac' && ov !== 'IGNORE') {
        manuallyPinnedRoles.add(ov);
      }
    }
  }

  const addOrPromoteCandidate = (cand: HeaderColCandidate, newRole: string) => {
    const existingList = allCandidatesByKey.get(newRole) || [];
    if (!existingList.some((x) => x.colLetter === cand.colLetter)) {
      existingList.push(cand);
      allCandidatesByKey.set(newRole, existingList);
    }
    if (!cand.canonicalKey) {
      cand.canonicalKey = newRole;
      colLetterToKey.set(cand.colLetter, newRole);
    }
    const fc = detectedFormulaColumns.find((x) => x.colLetter === cand.colLetter);
    if (fc && fc.canonicalKey === 'Khac') {
      fc.canonicalKey = newRole;
    }
    const av = availableColumns.find((x) => x.colLetter === cand.colLetter);
    if (av && !av.canonicalKey) {
      av.canonicalKey = newRole;
    }
  };

  // Multi-hop Reverse Dependency Tracing:
  // 1) Identify any formula column referencing the Price sheet (PhiGiaoHang source of truth)
  // 2) Trace lookup key column (Tuyen) & weight column (KLTinhCuoc) referenced by PhiGiaoHang
  // 3) Trace VungDi / VungDen referenced inside Tuyen Route formula
  const depBonus = new Map<string, number>();
  const priceSheetName = sheetHints?.priceSheet || 'Price';
  const formulaUsesPriceSheet = (formulaStr: string): boolean => {
    if (!formulaStr) return false;
    for (const fn of ['XLOOKUP', 'VLOOKUP', 'INDEX'] as const) {
      for (const call of extractFunctionCalls(formulaStr, fn)) {
        const rngIdx = fn === 'INDEX' ? 0 : fn === 'VLOOKUP' ? 1 : 2;
        if (call.args.length <= rngIdx) continue;
        const rng = parseSheetRangeArg(call.args[rngIdx]);
        if (rng?.sheetName && isLikelyPriceSheetRef(rng.sheetName, priceSheetName)) {
          return true;
        }
      }
    }
    return false;
  };

  if (!skippedRoles.has('PhiGiaoHang') && !manuallyPinnedRoles.has('PhiGiaoHang')) {
    for (const fc of detectedFormulaColumns) {
      const overrideForCol = colRoleOverrides?.[fc.colLetter];
      if (overrideForCol && overrideForCol !== 'PhiGiaoHang') continue;
      if (
        fc.canonicalKey === 'PhiVSVX' ||
        fc.canonicalKey === 'PhiTraHang' ||
        fc.canonicalKey === 'PhiDVKhiaGia' ||
        fc.canonicalKey === 'TongCuoc' ||
        fc.canonicalKey === 'TongSauVAT'
      ) {
        continue;
      }
      const cand = colInfoByLetter.get(fc.colLetter);
      if (cand && formulaUsesPriceSheet(cand.sampleFormula)) {
        addOrPromoteCandidate(cand, 'PhiGiaoHang');
        depBonus.set(`PhiGiaoHang:${cand.colLetter}`, 100000);
      }
    }
  }

  const phiCands = allCandidatesByKey.get('PhiGiaoHang') || [];
  const primaryPhiFormulaCand =
    phiCands
      .filter((c) => c.hasFormula && colRoleOverrides?.[c.colLetter] !== 'Khac')
      .sort((a, b) => {
        const bA = (depBonus.get(`PhiGiaoHang:${a.colLetter}`) || 0) + (a.isPostRawZone ? 5000 : 0);
        const bB = (depBonus.get(`PhiGiaoHang:${b.colLetter}`) || 0) + (b.isPostRawZone ? 5000 : 0);
        return bB - bA;
      })[0];

  if (primaryPhiFormulaCand) {
    const fStr = primaryPhiFormulaCand.sampleFormula;
    const lookupKeyLetters = new Set<string>();
    const refLettersFromLookupExpr = (lookupExpr: string) => {
      const re = /(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+/g;
      let m: RegExpExecArray | null;
      while ((m = re.exec(lookupExpr)) !== null) {
        const letter = m[1].toUpperCase();
        lookupKeyLetters.add(letter);
        if (skippedRoles.has('Tuyen') || manuallyPinnedRoles.has('Tuyen')) continue;
        const refCand = colInfoByLetter.get(letter);
        const overrideForCol = colRoleOverrides?.[letter];
        if (
          refCand &&
          (!overrideForCol || overrideForCol === 'Tuyen') &&
          refCand.canonicalKey !== 'KLTinhCuoc' &&
          refCand.canonicalKey !== 'KLLamTron' &&
          refCand.canonicalKey !== 'PhiGiaoHang'
        ) {
          addOrPromoteCandidate(refCand, 'Tuyen');
          depBonus.set(`Tuyen:${letter}`, 150000);
        }
      }
    };

    for (const fn of ['XLOOKUP', 'VLOOKUP'] as const) {
      for (const call of extractFunctionCalls(fStr, fn)) {
        const rngIdx = fn === 'VLOOKUP' ? 1 : 2;
        if (call.args.length <= rngIdx) continue;
        const rng = parseSheetRangeArg(call.args[rngIdx]);
        if (!rng?.sheetName || isLikelyPriceSheetRef(rng.sheetName, priceSheetName)) {
          refLettersFromLookupExpr(call.args[0]);
        }
      }
    }
    for (const call of extractFunctionCalls(fStr, 'INDEX')) {
      if (call.args.length < 2) continue;
      const rng = parseSheetRangeArg(call.args[0]);
      if (!rng?.sheetName || isLikelyPriceSheetRef(rng.sheetName, priceSheetName)) {
        for (const matchCall of extractFunctionCalls(call.args[1], 'MATCH')) {
          if (matchCall.args.length >= 1) refLettersFromLookupExpr(matchCall.args[0]);
        }
      }
    }

    // Trace weight formula column referenced inside IF/IFS conditions of PhiGiaoHang (e.g. AS3<=1000)
    if (!skippedRoles.has('KLTinhCuoc') && !manuallyPinnedRoles.has('KLTinhCuoc')) {
      const weightRefRe = /(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+/g;
      let wm: RegExpExecArray | null;
      while ((wm = weightRefRe.exec(fStr)) !== null) {
        const letter = wm[1].toUpperCase();
        if (lookupKeyLetters.has(letter)) continue;
        const refCand = colInfoByLetter.get(letter);
        if (
          refCand &&
          refCand.hasFormula &&
          (!colRoleOverrides?.[letter] || colRoleOverrides[letter] === 'KLTinhCuoc') &&
          (!refCand.canonicalKey || refCand.canonicalKey === 'KLLamTron' || refCand.canonicalKey === 'KLTinhCuoc')
        ) {
          addOrPromoteCandidate(refCand, 'KLTinhCuoc');
          depBonus.set(`KLTinhCuoc:${letter}`, 80000);
        }
      }
    }
  }

  // Trace Route formula -> VungDi / VungDen formula columns when headers are non-standard
  const routeFormulaCand = (allCandidatesByKey.get('Tuyen') || []).find((c) => c.hasFormula);
  if (routeFormulaCand && routeFormulaCand.sampleFormula) {
    const rf = routeFormulaCand.sampleFormula;
    const x2 = rf.match(
      /XLOOKUP\(\s*[^,]*(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+[^,]*,\s*[^,]*,\s*XLOOKUP\(\s*[^,]*(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+/i
    );
    if (x2) {
      const c1 = colInfoByLetter.get(x2[1].toUpperCase());
      const c2 = colInfoByLetter.get(x2[2].toUpperCase());
      if (c1 && c1.hasFormula && !c1.canonicalKey && !skippedRoles.has('VungDi') && !manuallyPinnedRoles.has('VungDi')) {
        addOrPromoteCandidate(c1, 'VungDi');
        depBonus.set(`VungDi:${c1.colLetter}`, 80000);
      }
      if (c2 && c2.hasFormula && !c2.canonicalKey && !skippedRoles.has('VungDen') && !manuallyPinnedRoles.has('VungDen')) {
        addOrPromoteCandidate(c2, 'VungDen');
        depBonus.set(`VungDen:${c2.colLetter}`, 80000);
      }
    }
  }

  // Resolve duplicates between Raw BI (A->AO) and Formula Zone (AP+):
  // UNCONDITIONALLY prioritize Excel formula columns over static data columns across ALL roles (unless manually overridden).
  const overrodeRawByFormulaLetter = new Map<string, string>();
  for (const [key, list] of allCandidatesByKey.entries()) {
    if (skippedRoles.has(key)) {
      continue;
    }
    const isPrimaryFee = PRIMARY_NUMERIC_FEE_KEYS.has(key);
    let bestCand = list[0];
    let bestCandScore = -Infinity;

    for (const cand of list) {
      let candScore = 0;
      if (colRoleOverrides?.[cand.colLetter] === key) {
        candScore += 2000000;
      }
      candScore += depBonus.get(`${key}:${cand.colLetter}`) || 0;
      // Always force Excel formula columns ahead of static data columns for every role
      candScore += cand.hasFormula ? 500000 : 0;
      if (isPrimaryFee) {
        candScore += cand.nonZeroNumCount > 0 ? 50000 : cand.nonEmptyCount > 0 ? 15000 : 0;
      } else {
        candScore += cand.nonEmptyCount > 0 ? 50000 : 0;
      }
      if (cand.hasFormula) {
        candScore += cand.isPostRawZone ? 5000 : 0;
      } else {
        candScore += !cand.isPostRawZone ? 1000 : 0;
      }
      candScore += cand.isExact ? 200 : 0;
      candScore += cand.hasFormula ? cand.colIdx * 0.1 : -cand.colIdx * 0.01;

      if (candScore > bestCandScore) {
        bestCandScore = candScore;
        bestCand = cand;
      }
    }

    if (bestCand.hasFormula) {
      const rawShadow = list.find((item) => item.colLetter !== bestCand.colLetter && !item.hasFormula);
      if (rawShadow) {
        overrodeRawByFormulaLetter.set(bestCand.colLetter, rawShadow.colLetter);
      }
    }

    colByKey.set(key, bestCand.colIdx);
    selectedColByKey.set(key, bestCand);
    rawHeadersByKey.set(key, bestCand.rawHeader);
  }

  for (const fc of detectedFormulaColumns) {
    const selectedForKey = fc.canonicalKey !== 'Khac' ? selectedColByKey.get(fc.canonicalKey) : undefined;
    fc.isActiveSelected = selectedForKey?.colLetter === fc.colLetter;
    fc.overrodeColLetter = overrodeRawByFormulaLetter.get(fc.colLetter);
  }

  // Sort detected formula columns: post-raw zone (AP+) first, then ascending column index
  detectedFormulaColumns.sort((a, b) => {
    if (a.isPostRawZone !== b.isPostRawZone) return a.isPostRawZone ? -1 : 1;
    return a.colIdx - b.colIdx;
  });

  return {
    headerRow: bestRow,
    colByKey,
    colLetterToKey,
    rawHeadersByKey,
    colInfoByLetter,
    selectedColByKey,
    allCandidatesByKey,
    detectedFormulaColumns,
    availableColumns,
  };
}

function isSummaryOrEmptyOrderId(maDH: string): boolean {
  const s = maDH.trim().toLowerCase();
  if (!s) return true;
  return /^(tổng|tong|cộng|cong|total|subtotal|vat|thuế|thanh toán|grand total)/i.test(s);
}

function extractCustomerInfoFromBKAndInfo(
  wb: XLSX.WorkBook,
  mapping: SheetRoleMapping,
  fileName: string
): {
  maKH: string;
  shortName: string;
  legalName: string;
  address: string;
  taxCode: string;
  contact: string;
  vatPct: number;
  bkSampleRows: SampleOrderRow[];
  bkFormulas: LearnedTariffAnalysis['formulaSamples'];
} {
  let maKH = '';
  let shortName = '';
  let legalName = '';
  let address = '';
  let taxCode = '';
  let contact = '';
  let vatPct = 8;
  const bkSampleRows: SampleOrderRow[] = [];
  const bkFormulas: LearnedTariffAnalysis['formulaSamples'] = {};

  if (mapping.infoSheet && wb.Sheets[mapping.infoSheet]) {
    const wsInfo = wb.Sheets[mapping.infoSheet];
    const dense = getDense(wsInfo);
    const { maxRow } = getSheetDimensions(wsInfo, dense);
    for (let r = 0; r <= Math.min(maxRow, 40); r++) {
      const k = normToken(readCellVal(wsInfo, dense, r, 0));
      const v = String(readCellVal(wsInfo, dense, r, 1) ?? '').trim();
      if (!k || !v) continue;
      if (k === 'makh') maKH = v;
      if (k === 'tenviettat') shortName = v;
      if (k === 'tencongty') legalName = v;
      if (k === 'diachi') address = v;
      if (k === 'masothue') taxCode = v;
      if (k === 'nguoilienhe') contact = v;
      if (k === 'vatpct') vatPct = Number(v) || 8;
    }
  }

  if (mapping.bkSheet && wb.Sheets[mapping.bkSheet]) {
    const wsBk = wb.Sheets[mapping.bkSheet];
    const dense = getDense(wsBk);
    const { maxRow, maxCol } = getSheetDimensions(wsBk, dense);
    const resolveMerge = buildMergeResolver(wsBk);

    // Scan top rows for customer metadata labels & VAT formula
    for (let r = 0; r <= Math.min(maxRow, 35); r++) {
      for (let c = 0; c <= Math.min(maxCol, 45); c++) {
        const cell = readCellObj(wsBk, dense, r, c);
        const text = String(cell?.v ?? cell?.w ?? '').trim();
        if (!text) continue;
        const lower = text.toLowerCase();

        if (r < 25) {
          if (lower.startsWith('tên khách hàng:') || lower.startsWith('khách hàng:')) {
            legalName = legalName || text.replace(/^(tên )?khách hàng:\s*/i, '').trim();
          } else if (lower.startsWith('địa chỉ:') || lower.startsWith('đc:')) {
            address = address || text.replace(/^(địa chỉ|đc):\s*/i, '').trim();
          } else if (lower.startsWith('mã số thuế:') || lower.startsWith('mst:')) {
            taxCode = taxCode || text.replace(/^(mã số thuế|mst):\s*/i, '').trim();
          } else if (lower.startsWith('người liên hệ:')) {
            contact = contact || text.replace(/^người liên hệ:\s*/i, '').trim();
          } else if (lower.startsWith('mã kh:') || lower.startsWith('makh:')) {
            maKH = maKH || text.replace(/^(mã kh|makh):\s*/i, '').trim();
          }
          if (cell?.f) {
            const mVat = cell.f.match(/\*\s*(8%|10%|0\.08|0\.1\b)/);
            if (mVat) {
              vatPct = mVat[1].includes('10') || mVat[1] === '0.1' ? 10 : 8;
            }
          }
        }
      }
    }

    const { headerRow, colByKey } = findOrderHeaderRow(wsBk, dense, maxRow, maxCol, resolveMerge);

    if (headerRow !== -1) {
      const firstFormula = (k: string) => {
        const c = colByKey.get(k);
        if (c === undefined) return '';
        for (let r = headerRow + 1; r <= Math.min(maxRow, headerRow + 25); r++) {
          const cell = readCellObj(wsBk, dense, r, c);
          if (cell?.f) return `=${cell.f}`;
        }
        return '';
      };
      const rf = firstFormula('Tuyen');
      const df = firstFormula('PhiGiaoHang');
      const vf = firstFormula('PhiVSVX');
      const rtf = firstFormula('PhiTraHang');
      const inf = firstFormula('PhiDVKhiaGia');
      const tf = firstFormula('TongCuoc');
      if (rf) bkFormulas.routeFormula = rf;
      if (df) bkFormulas.deliveryFormula = df;
      if (vf) bkFormulas.vsvxFormula = vf;
      if (rtf) bkFormulas.returnFormula = rtf;
      if (inf) bkFormulas.insuranceFormula = inf;
      if (tf) bkFormulas.totalFormula = tf;

      for (let r = headerRow + 1; r <= Math.min(maxRow, headerRow + 5000); r++) {
        const str = (k: string) =>
          colByKey.has(k) ? String(readCellVal(wsBk, dense, r, colByKey.get(k)!) ?? '').trim() : '';
        const num = (k: string) =>
          colByKey.has(k) ? parseNum(readCellVal(wsBk, dense, r, colByKey.get(k)!)) : 0;

        const maDHVal = str('MaDH') || str('MaDHShop');
        if (isSummaryOrEmptyOrderId(maDHVal)) continue;

        const rowMaKH = str('MaKH');
        const rowTenKH = str('TenKH');
        if (!maKH && rowMaKH) maKH = rowMaKH;
        if (!shortName && rowTenKH) shortName = rowTenKH;

        bkSampleRows.push({
          MaKH: rowMaKH || maKH,
          TenKH: rowTenKH || shortName,
          MaDH: maDHVal,
          MaDHShop: str('MaDHShop'),
          TuQuan: str('TuQuan'),
          DenQuan: str('DenQuan'),
          TuTinh: str('TuTinh'),
          DenTinh: str('DenTinh'),
          TrangThai: str('TrangThai'),
          TLThucTe: num('TLThucTe'),
          KLQuyDoi: num('KLQuyDoi'),
          KLTinhCuoc: num('KLTinhCuoc'),
          GiaTriKhaiGia: num('GiaTriKhaiGia'),
          PhiGiaoHang: num('PhiGiaoHang'),
          PhiTraHang: num('PhiTraHang'),
          PhiDVKhiaGia: num('PhiDVKhiaGia'),
          PhiGT1P: num('PhiGT1P'),
          PhiGiaoLai: num('PhiGiaoLai'),
          PhiDropOffStation: num('PhiDropOffStation'),
          PhiPickUpStation: num('PhiPickUpStation'),
          PhiThuHo: num('PhiThuHo'),
          PhiThuHoiChungTu: num('PhiThuHoiChungTu'),
          PhiDongKiem: num('PhiDongKiem'),
          KhuyenMai: num('KhuyenMai'),
          MienCuoc: num('MienCuoc'),
          TongCuoc: num('TongCuoc'),
          Tuyen: str('Tuyen'),
          _fileVSVX: num('PhiVSVX'),
          _fileKhaiGia: num('PhiDVKhiaGia'),
          _fileVungDi: str('VungDi'),
          _fileVungDen: str('VungDen'),
          _source: 'bk',
        });
      }
    }
  }

  // Filename fallback e.g. "5552098 - Icon Denim_Bang tinh..." or "3749646 - S&S Glove..."
  const mFile = fileName.match(/^(\d{4,10})\s*[-–_\s]+\s*([^_.\n]+)/);
  if (mFile) {
    if (!maKH) maKH = mFile[1].trim();
    if (!shortName) shortName = mFile[2].trim();
  }
  if (!shortName) {
    shortName = fileName.replace(/\.[^.]+$/, '');
  }

  return {
    maKH,
    shortName,
    legalName,
    address,
    taxCode,
    contact,
    vatPct,
    bkSampleRows,
    bkFormulas,
  };
}

interface DataBiFormulaLearning {
  sampleRows: SampleOrderRow[];
  detectedMaKH?: string;
  detectedShortName?: string;
  zoneSourceField: 'quan_then_tinh' | 'tinh_only';
  routeFormulaRules?: RouteFormulaRules;
  zoneColHints?: { zoneKeyColIdx?: number; zoneLookupCol1Based?: number; urbanCol1Based?: number };
  detectedFormulaOrientation?: 'row_to_col' | 'col_to_row';
  weightField: 'KLTinhCuoc' | 'TLThucTe' | 'KLQuyDoi' | 'MAX_TL_KL';
  weightUnit: 'g' | 'kg';
  detectedFormulaMode?: BracketCalculationMode;
  detectedRoundingStep?: WeightRoundingStep;
  detectedExcessRounding?: 'round_excess' | 'round_total_first';
  detectedBaseMinKg?: number;
  vsvxPct?: number;
  vsvxKeywords?: string[];
  vsvxSourceField?: 'DenQuan' | 'DenTinh' | 'both';
  returnPct?: number;
  returnStatuses?: string[];
  insPct?: number;
  insThreshold?: number;
  selectedHeaders: Record<string, string>;
  routeSourceMode: 'formula_rules' | 'raw_column';
  routeColLetter?: string;
  routeRawHeader?: string;
  weightSourceRawHeader?: string;
  detectedFormulaColumns: DetectedFormulaColumn[];
  expandedDeliveryFormula?: string;
  formulaSamples: LearnedTariffAnalysis['formulaSamples'];
  diagnostic: DataBiDiagnostic;
  notes: string[];
}

function learnFromDataBiSheet(
  ws: XLSX.WorkSheet,
  sheetName = 'data bi',
  colRoleOverrides?: Record<string, string>,
  sheetHints?: { priceSheet?: string; routeSheet?: string; zoneSheet?: string }
): DataBiFormulaLearning {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const resolveMerge = buildMergeResolver(ws);
  const notes: string[] = [];
  const skippedRoles = new Set<string>();
  if (colRoleOverrides) {
    for (const [ok, ov] of Object.entries(colRoleOverrides)) {
      if (ok.startsWith('__SKIP__:') && ov === '1') {
        skippedRoles.add(ok.slice('__SKIP__:'.length));
      }
    }
  }

  const {
    headerRow,
    colByKey,
    colLetterToKey,
    rawHeadersByKey,
    colInfoByLetter,
    selectedColByKey,
    allCandidatesByKey,
    detectedFormulaColumns,
    availableColumns,
  } = findOrderHeaderRow(
    ws,
    dense,
    maxRow,
    maxCol,
    resolveMerge,
    colRoleOverrides,
    sheetHints
  );

  const sampleRows: SampleOrderRow[] = [];
  const formulaSamples: LearnedTariffAnalysis['formulaSamples'] = {};
  let detectedMaKH = '';
  let detectedShortName = '';
  let zoneSourceField: 'quan_then_tinh' | 'tinh_only' = 'quan_then_tinh';
  let weightField: 'KLTinhCuoc' | 'TLThucTe' | 'KLQuyDoi' | 'MAX_TL_KL' = 'KLTinhCuoc';
  let weightUnit: 'g' | 'kg' = 'g';
  let detectedFormulaMode: BracketCalculationMode | undefined;
  let detectedRoundingStep: WeightRoundingStep | undefined;
  let detectedExcessRounding: 'round_excess' | 'round_total_first' | undefined;
  let detectedBaseMinKg: number | undefined;
  let vsvxPct: number | undefined;
  const vsvxKeywordSet = new Set<string>();
  let vsvxSourceField: 'DenQuan' | 'DenTinh' | 'both' | undefined;
  let returnPct: number | undefined;
  const returnStatusSet = new Set<string>();
  let insPct: number | undefined;
  let insThreshold: number | undefined;

  const diagnosticSpecs: { key: string; label: string }[] = [
    { key: 'MaDH', label: 'Mã ĐH' },
    { key: 'TuTinh', label: 'Từ Tỉnh' },
    { key: 'DenTinh', label: 'Đến Tỉnh' },
    { key: 'TuQuan', label: 'Từ Quận' },
    { key: 'DenQuan', label: 'Đến Quận' },
    { key: 'VungDi', label: 'Vùng đi' },
    { key: 'VungDen', label: 'Vùng đến' },
    { key: 'Tuyen', label: 'Tuyến' },
    { key: 'KLTinhCuoc', label: 'KL tính cước' },
    { key: 'PhiGiaoHang', label: 'Phí Giao hàng' },
    { key: 'PhiVSVX', label: 'Phí VSVX' },
    { key: 'PhiTraHang', label: 'Phí Trả hàng' },
    { key: 'PhiDVKhiaGia', label: 'Phí Khai giá' },
    { key: 'TongCuoc', label: 'Tổng cước' },
  ];
  const buildColumnDiagnostics = (): {
    columns: ColumnProbeDiagnostic[];
    uncachedFormulaColumns: string[];
  } => {
    const columns: ColumnProbeDiagnostic[] = [];
    const uncachedFormulaColumns: string[] = [];
    for (const spec of diagnosticSpecs) {
      if (skippedRoles.has(spec.key)) {
        columns.push({
          key: spec.key,
          label: spec.label,
          found: false,
          skipped: true,
          hasFormula: false,
          nonEmptySampleCount: 0,
          nonZeroSampleCount: 0,
          uncachedFormula: false,
        });
        continue;
      }
      const sel = selectedColByKey.get(spec.key);
      if (sel) {
        columns.push({
          key: spec.key,
          label: spec.label,
          found: true,
          colLetter: sel.colLetter,
          rawHeader: sel.rawHeader,
          hasFormula: sel.hasFormula,
          ...(sel.hasFormula && sel.sampleFormula ? { sampleFormula: `=${sel.sampleFormula}` } : {}),
          nonEmptySampleCount: sel.nonEmptyCount,
          nonZeroSampleCount: sel.nonZeroNumCount,
          uncachedFormula: sel.uncachedFormula,
        });
        if (sel.uncachedFormula) {
          uncachedFormulaColumns.push(`${sel.rawHeader || spec.label} (Cột ${sel.colLetter})`);
        }
      } else {
        columns.push({
          key: spec.key,
          label: spec.label,
          found: false,
          hasFormula: false,
          nonEmptySampleCount: 0,
          nonZeroSampleCount: 0,
          uncachedFormula: false,
        });
      }
    }
    return { columns, uncachedFormulaColumns };
  };

  if (headerRow === -1) {
    const colDiag = buildColumnDiagnostics();
    return {
      sampleRows,
      zoneSourceField,
      weightField,
      weightUnit,
      selectedHeaders: {},
      routeSourceMode: 'formula_rules',
      detectedFormulaColumns,
      formulaSamples,
      diagnostic: {
        sheetName,
        headerRowExcel: 0,
        totalDataRowsScanned: 0,
        validOrderRowsExtracted: 0,
        rowsWithFeeOrTotal: 0,
        bkRowsCount: 0,
        joinedCount: 0,
        columns: colDiag.columns,
        uncachedFormulaColumns: colDiag.uncachedFormulaColumns,
      },
      notes: ['Không tìm thấy bảng dữ liệu chuẩn trong sheet Data BI.'],
    };
  }

  const postRawFormulas = detectedFormulaColumns.filter((fc) => fc.isPostRawZone);
  if (postRawFormulas.length > 0) {
    const colList = postRawFormulas
      .map((fc) => `${fc.colLetter} (${fc.rawHeader})`)
      .slice(0, 8)
      .join(', ');
    notes.push(
      `Đã tách vùng Raw BI (A→AO) và phát hiện ${postRawFormulas.length} cột công thức từ cột AP trở đi: ${colList}${postRawFormulas.length > 8 ? '…' : ''}.`
    );
  } else if (detectedFormulaColumns.length > 0) {
    notes.push(
      `Đã phát hiện ${detectedFormulaColumns.length} cột chứa công thức Excel trong Data BI để học quy tắc tính cước.`
    );
  }

  const inspectFormulaCol = (key: string): string => {
    const selected = selectedColByKey.get(key);
    if (selected) return selected.sampleFormula || '';
    const c = colByKey.get(key);
    if (c === undefined) return '';
    for (let r = headerRow + 1; r <= Math.min(maxRow, headerRow + 40); r++) {
      const cell = readCellObj(ws, dense, r, c);
      if (cell?.f) return cell.f;
    }
    return '';
  };

  const collectChainedFormulas = (seedFormula: string, maxDepth = 2): string[] => {
    const collected: string[] = [];
    const visited = new Set<string>();
    const queue: { f: string; depth: number }[] = seedFormula ? [{ f: seedFormula, depth: 0 }] : [];
    while (queue.length > 0) {
      const cur = queue.shift()!;
      collected.push(cur.f);
      if (cur.depth >= maxDepth) continue;
      const cellRefRe = /(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+/g;
      let rm: RegExpExecArray | null;
      while ((rm = cellRefRe.exec(cur.f)) !== null) {
        const letter = rm[1].toUpperCase();
        if (visited.has(letter)) continue;
        visited.add(letter);
        const info = colInfoByLetter.get(letter);
        if (info?.sampleFormula) {
          queue.push({ f: info.sampleFormula, depth: cur.depth + 1 });
        }
      }
    }
    return collected;
  };

  const vungDiFormula = inspectFormulaCol('VungDi');
  const vungDenFormula = inspectFormulaCol('VungDen');
  const routeFormula = inspectFormulaCol('Tuyen');
  const weightRoundFormula = inspectFormulaCol('KLLamTron');
  const weightExcessFormula = inspectFormulaCol('KLVuot');
  const kltcFormula = inspectFormulaCol('KLTinhCuoc');
  const deliveryFormula = inspectFormulaCol('PhiGiaoHang');
  const vsvxFormula = inspectFormulaCol('PhiVSVX');
  const returnFormula = inspectFormulaCol('PhiTraHang');
  const insFormula = inspectFormulaCol('PhiDVKhiaGia');
  const totalFormula = inspectFormulaCol('TongCuoc');

  const vungCombinedLabel = [
    vungDiFormula ? `Vùng đi: ${vungDiFormula}` : '',
    vungDenFormula ? `Vùng đến: ${vungDenFormula}` : '',
  ]
    .filter(Boolean)
    .join(' | ');
  const weightCombinedLabel = [
    weightRoundFormula ? `KL làm tròn: ${weightRoundFormula}` : '',
    weightExcessFormula ? `KL vượt: ${weightExcessFormula}` : '',
    !weightRoundFormula && !weightExcessFormula && kltcFormula ? kltcFormula : '',
  ]
    .filter(Boolean)
    .join(' | ');

  if (vungCombinedLabel) formulaSamples.vungFormula = vungCombinedLabel;
  if (routeFormula) formulaSamples.routeFormula = routeFormula;
  if (weightCombinedLabel) formulaSamples.weightFormula = weightCombinedLabel;
  if (deliveryFormula) formulaSamples.deliveryFormula = deliveryFormula;
  if (vsvxFormula) formulaSamples.vsvxFormula = vsvxFormula;
  if (returnFormula) formulaSamples.returnFormula = returnFormula;
  if (insFormula) formulaSamples.insuranceFormula = insFormula;
  if (totalFormula) formulaSamples.totalFormula = totalFormula;

  const referencesColKeyInList = (formulas: string[], targetKey: string): boolean => {
    for (const f of formulas) {
      const refRe = /(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+/g;
      let rm: RegExpExecArray | null;
      while ((rm = refRe.exec(f)) !== null) {
        if (colLetterToKey.get(rm[1].toUpperCase()) === targetKey) return true;
      }
    }
    return false;
  };

  // Expand same-sheet helper cell references inline (e.g., AT5 -> VLOOKUP(H5, Zone!...)) up to maxDepth hops
  const inlineHelperFormulas = (
    seedFormula: string,
    maxDepth = 2,
    preserveKeys = new Set<string>([
      'VungDi',
      'VungDen',
      'TuTinh',
      'DenTinh',
      'TuQuan',
      'DenQuan',
      'Tuyen',
      'KLTinhCuoc',
      'TLThucTe',
      'KLQuyDoi',
    ])
  ): string => {
    if (!seedFormula) return '';
    let expr = seedFormula;
    for (let depth = 0; depth < maxDepth; depth++) {
      let replacedAny = false;
      expr = expr.replace(
        /(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?(\d+)(?![A-Za-z0-9_(])/g,
        (full, colL: string) => {
          const letter = colL.toUpperCase();
          const role = colLetterToKey.get(letter) || '';
          if (preserveKeys.has(role)) return full;
          const info = colInfoByLetter.get(letter);
          if (info?.sampleFormula) {
            replacedAny = true;
            return `(${info.sampleFormula})`;
          }
          return full;
        }
      );
      if (!replacedAny) break;
    }
    return expr;
  };

  const expandedDeliveryFormula = deliveryFormula
    ? inlineHelperFormulas(
        deliveryFormula,
        2,
        new Set(['KLTinhCuoc', 'TLThucTe', 'KLQuyDoi', 'Tuyen', 'PhiGiaoHang'])
      )
    : undefined;

  // Parse Route/Zone Excel formulas (VLOOKUP, XLOOKUP, INDEX/MATCH, IF/IFS, helper columns, any Zone sheet name)
  const zoneColHints: {
    zoneKeyColIdx?: number;
    zoneLookupCol1Based?: number;
    urbanCol1Based?: number;
  } = {};
  let detectedFormulaOrientation: 'row_to_col' | 'col_to_row' | undefined;
  let routeFormulaRules: RouteFormulaRules | undefined;

  const isZoneOrAuxiliarySheet = (sheetRef: string): boolean => {
    if (!sheetRef) return false;
    const normRef = normToken(sheetRef);
    const normZone = normToken(sheetHints?.zoneSheet || '');
    const normRoute = normToken(sheetHints?.routeSheet || '');
    const normPrice = normToken(sheetHints?.priceSheet || '');
    if (normZone && normRef === normZone) return true;
    if (/zone|vung|khuvuc|phanvung|area/i.test(normRef)) return true;
    if (normRoute && normRef === normRoute) return false;
    if (normPrice && normRef === normPrice) return false;
    if (/^(route|tuyen|price|banggia)$/.test(normRef)) return false;
    return true;
  };

  const isRouteSheetRef = (sheetRef: string): boolean => {
    if (!sheetRef) return false;
    const normRef = normToken(sheetRef);
    const normRoute = normToken(sheetHints?.routeSheet || '');
    if (normRoute && normRef === normRoute) return true;
    return /route|tuyen/i.test(normRef);
  };

  const extractFirstColLetterFromExpr = (expr: string): string | null => {
    const m = expr.match(/(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+/);
    return m ? m[1].toUpperCase() : null;
  };

  const parseLookupHint = (
    formula: string,
    acceptSheetFn: (sheetName: string) => boolean
  ): { lookupExpr: string; keyColIdx: number; returnCol1Based: number } | undefined => {
    for (const call of extractFunctionCalls(formula, 'VLOOKUP')) {
      if (call.args.length < 3) continue;
      const rng = parseSheetRangeArg(call.args[1]);
      const colNum = Number(call.args[2].replace(/[^0-9]/g, ''));
      if (rng && colNum >= 1 && (!rng.sheetName || acceptSheetFn(rng.sheetName))) {
        return {
          lookupExpr: call.args[0],
          keyColIdx: rng.c1,
          returnCol1Based: rng.c1 + colNum,
        };
      }
    }
    for (const call of extractFunctionCalls(formula, 'XLOOKUP')) {
      if (call.args.length < 3) continue;
      const keyRng = parseSheetRangeArg(call.args[1]);
      const retRng = parseSheetRangeArg(call.args[2]);
      if (
        keyRng &&
        retRng &&
        (!keyRng.sheetName || acceptSheetFn(keyRng.sheetName)) &&
        (!retRng.sheetName || acceptSheetFn(retRng.sheetName))
      ) {
        return {
          lookupExpr: call.args[0],
          keyColIdx: keyRng.c1,
          returnCol1Based: retRng.c1 + 1,
        };
      }
    }
    for (const call of extractFunctionCalls(formula, 'INDEX')) {
      if (call.args.length < 2) continue;
      const retRng = parseSheetRangeArg(call.args[0]);
      if (!retRng || (retRng.sheetName && !acceptSheetFn(retRng.sheetName))) continue;
      const matchCalls = extractFunctionCalls(call.args[1], 'MATCH');
      if (matchCalls.length === 0 || matchCalls[0].args.length < 2) continue;
      const keyRng = parseSheetRangeArg(matchCalls[0].args[1]);
      if (!keyRng) continue;
      let retColIdx = retRng.c1;
      if (retRng.c1 !== retRng.c2 && call.args.length >= 3 && /^\d+$/.test(call.args[2].trim())) {
        retColIdx = retRng.c1 + Number(call.args[2].trim()) - 1;
      }
      return {
        lookupExpr: matchCalls[0].args[0],
        keyColIdx: keyRng.c1,
        returnCol1Based: retColIdx + 1,
      };
    }
    return undefined;
  };

  for (const zf of [vungDenFormula, vungDiFormula].filter(Boolean)) {
    const hint = parseLookupHint(zf, isZoneOrAuxiliarySheet);
    if (hint) {
      if (zoneColHints.zoneKeyColIdx === undefined) zoneColHints.zoneKeyColIdx = hint.keyColIdx;
      if (!zoneColHints.zoneLookupCol1Based) zoneColHints.zoneLookupCol1Based = hint.returnCol1Based;
    }
  }

  if (routeFormula) {
    // 1. Check 2D Route matrix orientation on raw routeFormula before inlining VungDi/VungDen
    const xlookup2DMatch = routeFormula.match(
      /XLOOKUP\(\s*[^,]*(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+[^,]*,\s*[^,]*,\s*XLOOKUP\(\s*[^,]*(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+/i
    );
    if (xlookup2DMatch) {
      const k1 = colLetterToKey.get(xlookup2DMatch[1].toUpperCase());
      const k2 = colLetterToKey.get(xlookup2DMatch[2].toUpperCase());
      if (k1 === 'VungDi' && k2 === 'VungDen') detectedFormulaOrientation = 'row_to_col';
      else if (k1 === 'VungDen' && k2 === 'VungDi') detectedFormulaOrientation = 'col_to_row';
    } else {
      for (const idxCall of extractFunctionCalls(routeFormula, 'INDEX')) {
        if (idxCall.args.length < 3) continue;
        const arrRng = parseSheetRangeArg(idxCall.args[0]);
        if (arrRng && arrRng.c1 !== arrRng.c2 && (!arrRng.sheetName || isRouteSheetRef(arrRng.sheetName))) {
          const rMatch = extractFunctionCalls(idxCall.args[1], 'MATCH')[0];
          const cMatch = extractFunctionCalls(idxCall.args[2], 'MATCH')[0];
          if (rMatch && cMatch) {
            const l1 = extractFirstColLetterFromExpr(rMatch.args[0]);
            const l2 = extractFirstColLetterFromExpr(cMatch.args[0]);
            const k1 = l1 ? colLetterToKey.get(l1) : '';
            const k2 = l2 ? colLetterToKey.get(l2) : '';
            if (k1 === 'VungDi' && k2 === 'VungDen') detectedFormulaOrientation = 'row_to_col';
            else if (k1 === 'VungDen' && k2 === 'VungDi') detectedFormulaOrientation = 'col_to_row';
          }
        }
      }
    }

    // Inline same-sheet helper columns (e.g., AT5 holding Zone lookup) while keeping input/zone cols intact
    const expandedRouteFormula = inlineHelperFormulas(routeFormula, 2);

    const sameProvConcatMatch = expandedRouteFormula.match(
      /(?:IF|IFS)\([^,]*?(?:TRIM\()?\s*@?\$?([A-Z]{1,3})\$?\d+\)?\s*=\s*(?:TRIM\()?\s*@?\$?([A-Z]{1,3})\$?\d+\)?\s*,\s*"([^"]+)"\s*&/i
    );
    const sameProvDirectMatch = !sameProvConcatMatch
      ? expandedRouteFormula.match(
          /(?:IF|IFS)\([^,]*?(?:TRIM\()?\s*@?\$?([A-Z]{1,3})\$?\d+\)?\s*=\s*(?:TRIM\()?\s*@?\$?([A-Z]{1,3})\$?\d+\)?\s*,\s*"([^"]+)"\s*,/i
        )
      : null;
    const rawSameProvStr = sameProvConcatMatch
      ? sameProvConcatMatch[3]
      : sameProvDirectMatch
        ? sameProvDirectMatch[3]
        : '';
    const sameProvSepMatch = rawSameProvStr.match(/([-–_ ]+)$/);
    const sameProvincePrefix = rawSameProvStr
      ? rawSameProvStr.replace(/[-–_\s]+$/, '').trim()
      : undefined;
    const sameProvinceDirect = Boolean(sameProvDirectMatch && !sameProvConcatMatch);

    // 2. Parse IF(ZoneLookup = / <> "Val", "A", "B") OR IFS(...) OR direct & "-" & ZoneLookup
    let urbanMatchValue: string | undefined;
    let ruralMatchValue: string | undefined;
    let urbanLabel: string | undefined;
    let ruralLabel: string | undefined;
    let urbanLookupField: 'DenQuan' | 'DenTinh' = 'DenQuan';
    let urbanRuralSeparator: string | undefined = sameProvSepMatch ? sameProvSepMatch[1] : undefined;

    const looksUrbanTag = (s: string) => /\b(urban|noithanh|noi_thanh|inner|nt)\b/i.test(normToken(s));
    const looksRuralTag = (s: string) => /\b(rural|ngoaithanh|ngoai_thanh|outer|ngt)\b/i.test(normToken(s));

    const tryParseZoneIfBranch = (condExpr: string, trueValExpr: string, falseValExpr: string): boolean => {
      const cmpM = condExpr.match(/^(.+?)\s*(<>|=)\s*"([^"]+)"\s*$/);
      if (!cmpM) return false;
      const lhs = cmpM[1].trim();
      const op = cmpM[2];
      const matchVal = cmpM[3].trim();
      const tLblM = trueValExpr.trim().match(/^"([^"]+)"$/);
      const fLblM = falseValExpr.trim().match(/^"([^"]+)"$/);
      if (!tLblM || !fLblM) return false;
      const tLbl = tLblM[1].trim();
      const fLbl = fLblM[1].trim();

      const hint = parseLookupHint(lhs, isZoneOrAuxiliarySheet);
      if (!hint) return false;

      zoneColHints.urbanCol1Based = hint.returnCol1Based;
      if (zoneColHints.zoneKeyColIdx === undefined) zoneColHints.zoneKeyColIdx = hint.keyColIdx;
      const refCol = extractFirstColLetterFromExpr(hint.lookupExpr);
      const lookupKey = refCol ? colLetterToKey.get(refCol) : '';
      urbanLookupField = lookupKey === 'DenTinh' ? 'DenTinh' : 'DenQuan';

      if (op === '<>') {
        // IF(lookup <> "Val", trueLbl, falseLbl): falseLbl matches "Val", trueLbl does NOT match "Val"
        if (looksRuralTag(fLbl) || looksUrbanTag(tLbl)) {
          ruralMatchValue = matchVal;
          urbanLabel = tLbl;
          ruralLabel = fLbl;
        } else {
          urbanMatchValue = matchVal;
          ruralLabel = tLbl;
          urbanLabel = fLbl;
        }
      } else {
        // IF(lookup = "Val", trueLbl, falseLbl): trueLbl matches "Val"
        if (looksRuralTag(tLbl) || looksUrbanTag(fLbl)) {
          ruralMatchValue = matchVal;
          ruralLabel = tLbl;
          urbanLabel = fLbl;
        } else {
          urbanMatchValue = matchVal;
          urbanLabel = tLbl;
          ruralLabel = fLbl;
        }
      }
      return true;
    };

    for (const ifCall of extractFunctionCalls(expandedRouteFormula, 'IF')) {
      if (ifCall.args.length >= 3 && tryParseZoneIfBranch(ifCall.args[0], ifCall.args[1], ifCall.args[2])) {
        break;
      }
    }

    if (!urbanLabel) {
      for (const ifsCall of extractFunctionCalls(expandedRouteFormula, 'IFS')) {
        if (ifsCall.args.length >= 4 && /^(TRUE|1\s*=\s*1)$/i.test(ifsCall.args[2].trim())) {
          if (tryParseZoneIfBranch(ifsCall.args[0], ifsCall.args[1], ifsCall.args[3])) {
            break;
          }
        }
      }
    }

    // Fallback: direct concatenation "& '-' & VLOOKUP/XLOOKUP/INDEX(Zone!...)" where Zone col stores Urban/Rural directly
    if (!urbanLabel) {
      const directConcatM = expandedRouteFormula.match(/&\s*"([-–_ ])"\s*&\s*([^&]+)/);
      if (directConcatM) {
        const hint = parseLookupHint(directConcatM[2], isZoneOrAuxiliarySheet);
        if (hint) {
          urbanRuralSeparator = directConcatM[1];
          zoneColHints.urbanCol1Based = hint.returnCol1Based;
          if (zoneColHints.zoneKeyColIdx === undefined) zoneColHints.zoneKeyColIdx = hint.keyColIdx;
          const refCol = extractFirstColLetterFromExpr(hint.lookupExpr);
          const lookupKey = refCol ? colLetterToKey.get(refCol) : '';
          urbanLookupField = lookupKey === 'DenTinh' ? 'DenTinh' : 'DenQuan';
          urbanMatchValue = 'Urban';
          urbanLabel = 'Urban';
          ruralLabel = 'Rural';
        }
      }
    }

    if (!urbanRuralSeparator) {
      const sepMatch = expandedRouteFormula.match(/&\s*"([-–_ ])"\s*&\s*(?:IF|IFS)\(/i);
      if (sepMatch) urbanRuralSeparator = sepMatch[1];
    }

    if (urbanLabel && ruralLabel) {
      routeFormulaRules = {
        sameProvincePrefix,
        sameProvinceDirect,
        appendUrbanRural: true,
        ...(urbanRuralSeparator ? { urbanRuralSeparator } : {}),
        ...(urbanMatchValue ? { urbanMatchValue } : {}),
        ...(ruralMatchValue ? { ruralMatchValue } : {}),
        urbanLabel,
        ruralLabel,
        urbanLookupField,
      };
    } else if (sameProvincePrefix) {
      routeFormulaRules = { sameProvincePrefix, sameProvinceDirect };
    }

    const activeRouteCol = selectedColByKey.get('Tuyen');
    if (routeFormulaRules) {
      const rawShadow = (allCandidatesByKey.get('Tuyen') || []).find((c) => !c.hasFormula);
      const colNote = activeRouteCol
        ? `cột ${activeRouteCol.colLetter}${rawShadow ? ` (thay cho cột thô ${rawShadow.colLetter})` : ''}`
        : 'cột công thức';
      const ruleBits: string[] = [];
      if (routeFormulaRules.sameProvincePrefix) {
        ruleBits.push(`cùng Tỉnh → "${routeFormulaRules.sameProvincePrefix}"`);
      }
      if (detectedFormulaOrientation) {
        ruleBits.push(
          `Ma trận Route (${detectedFormulaOrientation === 'row_to_col' ? 'Dòng Vùng đi × Cột Vùng đến' : 'Cột Vùng đi × Dòng Vùng đến'})`
        );
      }
      if (routeFormulaRules.appendUrbanRural) {
        const sep = routeFormulaRules.urbanRuralSeparator ?? '-';
        ruleBits.push(
          `ghép ${sep}${routeFormulaRules.urbanLabel}/${sep}${routeFormulaRules.ruralLabel} theo cột ${zoneColHints.urbanCol1Based || '?'} sheet Zone`
        );
      }
      notes.push(`Đã học công thức Tuyến tại ${colNote}: ${ruleBits.join(', ')}.`);
    }
  }

  // Trace route + zone formulas across intermediate VungDi/VungDen/TuTinhChuan/DenTinhChuan columns
  const routeChain = [
    ...collectChainedFormulas(routeFormula, 2),
    vungDiFormula,
    vungDenFormula,
  ].filter(Boolean);

  if (routeChain.length > 0) {
    if (
      referencesColKeyInList(routeChain, 'TuQuan') ||
      referencesColKeyInList(routeChain, 'DenQuan')
    ) {
      zoneSourceField = 'quan_then_tinh';
      notes.push('Công thức Vùng/Tuyến trong Data BI tra cứu từ Từ Quận / Đến Quận.');
    } else if (
      referencesColKeyInList(routeChain, 'TuTinh') ||
      referencesColKeyInList(routeChain, 'DenTinh')
    ) {
      zoneSourceField = 'tinh_only';
      notes.push('Công thức Vùng/Tuyến trong Data BI tra cứu trực tiếp từ Từ Tỉnh / Đến Tỉnh.');
    }
  }

  // Trace delivery + intermediate weight rounding/excess formulas
  const deliveryChain = [
    ...collectChainedFormulas(deliveryFormula, 2),
    expandedDeliveryFormula || '',
    weightRoundFormula,
    weightExcessFormula,
    kltcFormula,
  ].filter(Boolean);
  const combinedDeliveryStr = deliveryChain.join(' || ');
  const deliveryStrForMode = expandedDeliveryFormula || deliveryFormula;

  if (combinedDeliveryStr) {
    const usesTL = referencesColKeyInList(deliveryChain, 'TLThucTe');
    const usesKLQD = referencesColKeyInList(deliveryChain, 'KLQuyDoi');
    const usesKLTC = referencesColKeyInList(deliveryChain, 'KLTinhCuoc');
    if (usesTL && usesKLQD && /MAX\(/i.test(combinedDeliveryStr)) {
      weightField = 'MAX_TL_KL';
      notes.push('Công thức Data BI lấy MAX(TLThucTe, KLQuyDoi) làm cân nặng tính cước.');
    } else if (usesTL && !usesKLTC) {
      weightField = 'TLThucTe';
    } else if (usesKLQD && !usesKLTC) {
      weightField = 'KLQuyDoi';
    }

    if (
      /\/\s*500\b|CEILING\([^,]+,\s*0\.5\)|ROUNDUP\([^)]*\*\s*2\s*,\s*0\)\s*\/\s*2/i.test(
        combinedDeliveryStr
      )
    ) {
      detectedRoundingStep = 0.5;
      notes.push('Phát hiện công thức làm tròn bậc 0.5kg trong Data BI.');
    } else if (/ROUNDUP\(|CEILING\(/i.test(combinedDeliveryStr)) {
      detectedRoundingStep = 1;
      notes.push('Phát hiện công thức làm tròn lên 1kg (ROUNDUP/CEILING) trong Data BI.');
    } else if (/\/\s*1000\b/.test(combinedDeliveryStr)) {
      detectedRoundingStep = 0;
    }

    const minusExcessMatch = combinedDeliveryStr.match(/-\s*(\d+(?:\.\d+)?)\s*\)/);
    if (
      (weightExcessFormula || /(\+|SUM\().*(ROUNDUP|CEILING|\/1000|\/500)/i.test(combinedDeliveryStr)) &&
      minusExcessMatch
    ) {
      detectedFormulaMode = 'base_plus_excess';
      const rawSub = Number(minusExcessMatch[1]);
      detectedBaseMinKg = rawSub >= 1000 ? rawSub / 1000 : rawSub;
      notes.push(
        `Phát hiện công thức cộng phần vượt mốc ${detectedBaseMinKg}kg + phí Min.`
      );
      if (
        /ROUNDUP\([^)]*-\s*\d+/i.test(combinedDeliveryStr) ||
        /CEILING\([^)]*-\s*\d+/i.test(combinedDeliveryStr)
      ) {
        detectedExcessRounding = 'round_excess';
      } else {
        detectedExcessRounding = 'round_total_first';
      }
    } else if (
      /\*\s*(VLOOKUP|XLOOKUP|INDEX|IFS|IF)\(/i.test(deliveryStrForMode) ||
      /(VLOOKUP|XLOOKUP|INDEX)\([^)]+\)\s*\*/i.test(deliveryStrForMode)
    ) {
      detectedFormulaMode = 'total_times_rate';
      notes.push('Phát hiện công thức lấy Tổng khối lượng × Đơn giá khung.');
    } else if (/^(?:IFERROR\()?(?:IF|IFS|VLOOKUP|XLOOKUP|INDEX)\(/i.test(deliveryStrForMode.trim())) {
      detectedFormulaMode = 'flat_bracket';
    }
  }

  // Preserve raw gram weight reading if KLTinhCuoc selected a g->kg formula column OR an uncached formula column
  const activeKltcCand = selectedColByKey.get('KLTinhCuoc');
  const kltcChain = activeKltcCand?.sampleFormula
    ? collectChainedFormulas(activeKltcCand.sampleFormula, 2)
    : [];
  const kltcChainStr = kltcChain.join(' || ');
  let rawGramFallbackColIdx: number | undefined;
  let kltcFormulaConvertsToKg = false;
  if (activeKltcCand?.hasFormula && activeKltcCand.sampleFormula) {
    kltcFormulaConvertsToKg =
      /\/\s*(1000|500)\b|ROUNDUP\([^)]*\/\s*1000|CEILING\([^)]*\/\s*1000/i.test(
        kltcChainStr
      ) ||
      (/\bkg\b|\(kg\)/i.test(activeKltcCand.rawHeader) &&
        !/\bg\b|\(g\)|\bgram/i.test(activeKltcCand.rawHeader));
    if (kltcFormulaConvertsToKg || activeKltcCand.uncachedFormula) {
      const staticKltc = (allCandidatesByKey.get('KLTinhCuoc') || []).find(
        (x) => !x.hasFormula && x.nonEmptyCount > 0
      );
      if (staticKltc) {
        rawGramFallbackColIdx = staticKltc.colIdx;
      } else if (!/MAX\(/i.test(activeKltcCand.sampleFormula)) {
        const refM = activeKltcCand.sampleFormula.match(/(?<![A-Za-z0-9_!'])\$?([A-Z]{1,3})\$?\d+/);
        const refCand = refM ? colInfoByLetter.get(refM[1].toUpperCase()) : undefined;
        if (refCand && !refCand.hasFormula && refCand.nonEmptyCount > 0) {
          rawGramFallbackColIdx = refCand.colIdx;
        }
      } else if (
        referencesColKeyInList(kltcChain, 'TLThucTe') &&
        referencesColKeyInList(kltcChain, 'KLQuyDoi')
      ) {
        weightField = 'MAX_TL_KL';
      }
    }
  }

  // Detect weight unit from raw input header label e.g. "(kg)"
  const rawWeightHeaderForUnit =
    rawGramFallbackColIdx !== undefined
      ? String(
          readCellVal(ws, dense, headerRow, rawGramFallbackColIdx, resolveMerge) ?? ''
        ).toLowerCase()
      : (rawHeadersByKey.get(weightField) || rawHeadersByKey.get('KLTinhCuoc') || '').toLowerCase();
  if (
    (/\((?:kg)\)|\bkg\b/i.test(rawWeightHeaderForUnit) &&
      !/\((?:g)\)|\bgram/i.test(rawWeightHeaderForUnit)) ||
    (kltcFormulaConvertsToKg && rawGramFallbackColIdx === undefined && !activeKltcCand?.uncachedFormula)
  ) {
    weightUnit = 'kg';
  }

  if (vsvxFormula) {
    const vsvxChain = collectChainedFormulas(vsvxFormula, 1);
    const pctMatches = vsvxFormula.match(/\*\s*(\d+(?:\.\d+)?%|0?\.\d+)/g);
    if (pctMatches && pctMatches.length > 0) {
      const rawToken = pctMatches[0].replace('*', '').trim();
      vsvxPct = rawToken.endsWith('%') ? parseFloat(rawToken) : parseFloat(rawToken) * 100;
    }
    const quotedRe = /"([^"]+)"/g;
    let qm: RegExpExecArray | null;
    while ((qm = quotedRe.exec(vsvxFormula)) !== null) {
      const token = qm[1].trim();
      if (token && token.length >= 2 && !/^(0|true|false|\*)$/i.test(token)) {
        vsvxKeywordSet.add(token);
      }
    }
    if (referencesColKeyInList(vsvxChain, 'DenTinh') && !referencesColKeyInList(vsvxChain, 'DenQuan')) {
      vsvxSourceField = 'DenTinh';
    } else if (referencesColKeyInList(vsvxChain, 'DenQuan')) {
      vsvxSourceField = 'DenQuan';
    }
  }

  if (returnFormula) {
    const pctM = returnFormula.match(/\*\s*(\d+(?:\.\d+)?%?|0?\.\d+)/);
    if (pctM) {
      const rawToken = pctM[1].trim();
      returnPct = rawToken.endsWith('%')
        ? parseFloat(rawToken)
        : parseFloat(rawToken) <= 2
          ? parseFloat(rawToken) * 100
          : parseFloat(rawToken);
    }
    const statusRe = /"([^"]+)"/g;
    let sm: RegExpExecArray | null;
    while ((sm = statusRe.exec(returnFormula)) !== null) {
      const s = sm[1].trim();
      if (/trả|hoàn|return/i.test(s)) returnStatusSet.add(s);
    }
  }

  if (insFormula) {
    const threshM = insFormula.match(/>\s*=?\s*(\d+(?:\.\d+)?)/);
    if (threshM) insThreshold = Number(threshM[1]);
    const rateM = insFormula.match(/\*\s*(\d+(?:\.\d+)?%|0?\.\d+)/);
    if (rateM) {
      const rawToken = rateM[1].trim();
      insPct = rawToken.endsWith('%') ? parseFloat(rawToken) : parseFloat(rawToken) * 100;
    }
  }

  const empVsvxRatios: number[] = [];
  const empReturnRatios: number[] = [];
  const empInsRatios: number[] = [];
  const rawWeightsForUnitCheck: number[] = [];
  let minNonZeroInsVal = Infinity;
  let totalDataRowsScanned = 0;
  let rowsWithFeeOrTotal = 0;
  const hasOrderIdCol = colByKey.has('MaDH') || colByKey.has('MaDHShop');
  const maxScanRow = Math.min(maxRow, headerRow + 5000);
  const fallbackNoIdRows: SampleOrderRow[] = [];

  for (let r = headerRow + 1; r <= maxScanRow; r++) {
    totalDataRowsScanned++;
    const getStr = (k: string) => {
      const c = colByKey.get(k);
      return c !== undefined ? String(readCellVal(ws, dense, r, c) ?? '').trim() : '';
    };
    const getNum = (k: string) => {
      const c = colByKey.get(k);
      if (c === undefined) return 0;
      return parseNum(readCellVal(ws, dense, r, c));
    };

    const rawMaDH = getStr('MaDH') || getStr('MaDHShop');
    const isExplicitSummary =
      rawMaDH !== '' &&
      /^(tổng|tong|cộng|cong|total|subtotal|vat|thuế|thanh toán|grand total)/i.test(rawMaDH.trim());
    if (isExplicitSummary) continue;

    const tl = getNum('TLThucTe');
    const klqd = getNum('KLQuyDoi');
    const kltc =
      rawGramFallbackColIdx !== undefined
        ? parseNum(readCellVal(ws, dense, r, rawGramFallbackColIdx)) || getNum('KLTinhCuoc')
        : getNum('KLTinhCuoc');
    const kl = kltc || Math.max(tl, klqd);
    const phiGiao = getNum('PhiGiaoHang');
    const tongCuoc = getNum('TongCuoc');
    const tuyenStr = getStr('Tuyen');
    const tuTinhStr = getStr('TuTinh');
    const denTinhStr = getStr('DenTinh');
    if (
      !rawMaDH &&
      kl === 0 &&
      phiGiao === 0 &&
      tongCuoc === 0 &&
      !tuyenStr &&
      !tuTinhStr &&
      !denTinhStr
    ) {
      continue;
    }

    const tuyenCand = selectedColByKey.get('Tuyen');
    const userOverrodeTuyen = Boolean(
      tuyenCand && colRoleOverrides?.[tuyenCand.colLetter] === 'Tuyen'
    );

    const rowObj: SampleOrderRow = {
      MaKH: getStr('MaKH'),
      TenKH: getStr('TenKH'),
      MaDH: rawMaDH || `ROW-${r + 1}`,
      MaDHShop: getStr('MaDHShop'),
      TuQuan: getStr('TuQuan'),
      DenQuan: getStr('DenQuan'),
      TuTinh: tuTinhStr,
      DenTinh: denTinhStr,
      TrangThai: getStr('TrangThai'),
      TLThucTe: tl,
      KLQuyDoi: klqd,
      KLTinhCuoc: kltc || kl,
      GiaTriKhaiGia: getNum('GiaTriKhaiGia'),
      PhiGiaoHang: phiGiao,
      PhiTraHang: getNum('PhiTraHang'),
      PhiDVKhiaGia: getNum('PhiDVKhiaGia'),
      PhiGT1P: getNum('PhiGT1P'),
      PhiGiaoLai: getNum('PhiGiaoLai'),
      PhiDropOffStation: getNum('PhiDropOffStation'),
      PhiPickUpStation: getNum('PhiPickUpStation'),
      PhiThuHo: getNum('PhiThuHo'),
      PhiThuHoiChungTu: getNum('PhiThuHoiChungTu'),
      PhiDongKiem: getNum('PhiDongKiem'),
      KhuyenMai: getNum('KhuyenMai'),
      MienCuoc: getNum('MienCuoc'),
      TongCuoc: tongCuoc,
      Tuyen: tuyenStr,
      _fileVSVX: getNum('PhiVSVX'),
      _fileKhaiGia: getNum('PhiDVKhiaGia'),
      _fileVungDi: getStr('VungDi'),
      _fileVungDen: getStr('VungDen'),
      _hasFormulaTuyen: Boolean(tuyenCand?.hasFormula),
      _userSelectedTuyen: userOverrodeTuyen,
      _source: 'data_bi',
    };

    if (hasOrderIdCol && !rawMaDH) {
      if (fallbackNoIdRows.length < 500 && (phiGiao > 0 || tongCuoc > 0 || kl > 0)) {
        fallbackNoIdRows.push(rowObj);
      }
      continue;
    }

    if (phiGiao > 0 || tongCuoc > 0) rowsWithFeeOrTotal++;
    if (kl > 0) rawWeightsForUnitCheck.push(kl);

    if (!detectedMaKH && rowObj.MaKH) detectedMaKH = String(rowObj.MaKH);
    if (!detectedShortName && rowObj.TenKH) detectedShortName = String(rowObj.TenKH);

    const phiVSVX = rowObj._fileVSVX || 0;
    const phiTraHang = rowObj.PhiTraHang || 0;
    const giaTriKG = rowObj.GiaTriKhaiGia || 0;
    const phiKG = rowObj.PhiDVKhiaGia || 0;
    const trangThai = String(rowObj.TrangThai || '');

    if (phiGiao > 0 && phiVSVX > 0) {
      empVsvxRatios.push(Math.round((phiVSVX / phiGiao) * 100));
    }
    if (phiGiao > 0 && phiTraHang > 0) {
      empReturnRatios.push(Math.round((phiTraHang / phiGiao) * 100));
      if (trangThai) returnStatusSet.add(trangThai);
    }
    if (giaTriKG > 0 && phiKG > 0) {
      empInsRatios.push(Number(((phiKG / giaTriKG) * 100).toFixed(3)));
      if (giaTriKG < minNonZeroInsVal) minNonZeroInsVal = giaTriKG;
    }

    if (sampleRows.length < 500 || rowsWithFeeOrTotal > 0) {
      sampleRows.push(rowObj);
    }

    if (rowsWithFeeOrTotal >= 500 || (sampleRows.length >= 500 && rowsWithFeeOrTotal > 0)) {
      break;
    }
  }

  if (sampleRows.length === 0 && fallbackNoIdRows.length > 0) {
    sampleRows.push(...fallbackNoIdRows);
    rowsWithFeeOrTotal = fallbackNoIdRows.filter(
      (r) => (r.PhiGiaoHang || 0) > 0 || (r.TongCuoc || 0) > 0
    ).length;
  }

  // Empirical kg vs g check if header didn't specify and formula didn't divide by 1000
  if (rawWeightsForUnitCheck.length > 0 && !/\/\s*1000\b/.test(combinedDeliveryStr)) {
    const hasDecimalWeight = rawWeightsForUnitCheck.some((w) => !Number.isInteger(w));
    const maxW = Math.max(...rawWeightsForUnitCheck);
    if (hasDecimalWeight && maxW < 2000) {
      weightUnit = 'kg';
      notes.push('Cột khối lượng trong Data BI đang dùng đơn vị kg.');
    }
  }

  const modeOf = <T,>(arr: T[]): T | undefined => {
    if (arr.length === 0) return undefined;
    const freq = new Map<T, number>();
    let best = arr[0];
    let bestC = 0;
    for (const item of arr) {
      const next = (freq.get(item) || 0) + 1;
      freq.set(item, next);
      if (next > bestC) {
        bestC = next;
        best = item;
      }
    }
    return best;
  };

  if (skippedRoles.has('PhiVSVX')) vsvxPct = 0;
  if (skippedRoles.has('PhiTraHang')) returnPct = 0;
  if (skippedRoles.has('PhiDVKhiaGia')) insPct = 0;

  if (vsvxPct === undefined) vsvxPct = modeOf(empVsvxRatios) ?? 20;
  if (returnPct === undefined) returnPct = modeOf(empReturnRatios) ?? 50;
  if (insPct === undefined) insPct = modeOf(empInsRatios) ?? 0.15;
  if (insThreshold === undefined) {
    insThreshold = minNonZeroInsVal > 3000000 && minNonZeroInsVal < Infinity ? 3000000 : 0;
  }

  const colDiag = buildColumnDiagnostics();
  if (colDiag.uncachedFormulaColumns.length > 0) {
    notes.push(
      `Lưu ý: Cột công thức chưa có giá trị tính sẵn trong file Excel (${colDiag.uncachedFormulaColumns.join(', ')}). Hãy mở file bằng Excel và nhấn Ctrl+S để lưu kết quả công thức.`
    );
  }

  const selectedHeaders: Record<string, string> = {};
  for (const [k, cand] of selectedColByKey.entries()) {
    if (cand.rawHeader) selectedHeaders[k] = cand.rawHeader;
  }
  const activeRouteCand = selectedColByKey.get('Tuyen');
  const activeWeightCand = selectedColByKey.get(weightField) || selectedColByKey.get('KLTinhCuoc');
  const staticWeightFallbackHeader =
    rawGramFallbackColIdx !== undefined
      ? String(readCellVal(ws, dense, headerRow, rawGramFallbackColIdx, resolveMerge) ?? '').trim() || undefined
      : (allCandidatesByKey.get('KLTinhCuoc') || []).find((x) => !x.hasFormula && x.nonEmptyCount > 0)
          ?.rawHeader;
  const routeSourceMode: 'formula_rules' | 'raw_column' =
    activeRouteCand && !activeRouteCand.hasFormula ? 'raw_column' : 'formula_rules';

  return {
    sampleRows,
    detectedMaKH: detectedMaKH || undefined,
    detectedShortName: detectedShortName || undefined,
    zoneSourceField,
    routeFormulaRules,
    zoneColHints:
      zoneColHints.zoneKeyColIdx !== undefined ||
      zoneColHints.zoneLookupCol1Based ||
      zoneColHints.urbanCol1Based
        ? zoneColHints
        : undefined,
    detectedFormulaOrientation,
    weightField,
    weightUnit,
    detectedFormulaMode,
    detectedRoundingStep,
    detectedExcessRounding,
    detectedBaseMinKg,
    vsvxPct,
    vsvxKeywords: vsvxKeywordSet.size > 0 ? Array.from(vsvxKeywordSet) : undefined,
    vsvxSourceField,
    returnPct,
    returnStatuses: returnStatusSet.size > 0 ? Array.from(returnStatusSet) : undefined,
    insPct,
    insThreshold,
    selectedHeaders,
    routeSourceMode,
    routeColLetter: activeRouteCand?.colLetter,
    routeRawHeader: activeRouteCand?.rawHeader,
    weightSourceRawHeader:
      activeWeightCand && !activeWeightCand.hasFormula
        ? activeWeightCand.rawHeader
        : staticWeightFallbackHeader,
    detectedFormulaColumns,
    expandedDeliveryFormula,
    formulaSamples,
    diagnostic: {
      sheetName,
      headerRowExcel: headerRow + 1,
      totalDataRowsScanned,
      validOrderRowsExtracted: sampleRows.length,
      rowsWithFeeOrTotal,
      bkRowsCount: 0,
      joinedCount: 0,
      columns: colDiag.columns,
      availableColumns,
      uncachedFormulaColumns: colDiag.uncachedFormulaColumns,
    },
    notes,
  };
}

/**
 * Joins Data BI input rows (plus AP+ formula columns) with BK output rows by MaDH / MaDHShop
 * so inputs (TuQuan, DenQuan, KLTinhCuoc, etc.) combine seamlessly with authoritative billed totals.
 */
function mergeDataBiAndBKSamples(
  dataBiRows: SampleOrderRow[],
  bkRows: SampleOrderRow[],
  skippedVerifyFields?: string[]
): { merged: SampleOrderRow[]; joinedCount: number } {
  if (dataBiRows.length === 0) {
    return { merged: bkRows, joinedCount: 0 };
  }
  if (bkRows.length === 0) {
    return { merged: dataBiRows, joinedCount: 0 };
  }

  const bkByOrder = new Map<string, SampleOrderRow>();
  for (const r of bkRows) {
    const k1 = String(r.MaDH || '').trim().toUpperCase();
    const k2 = String(r.MaDHShop || '').trim().toUpperCase();
    if (k1) bkByOrder.set(k1, r);
    if (k2 && !bkByOrder.has(k2)) bkByOrder.set(k2, r);
  }

  const merged: SampleOrderRow[] = [];
  const matchedBkKeys = new Set<string>();
  let joinedCount = 0;

  for (const dRow of dataBiRows) {
    const k1 = String(dRow.MaDH || '').trim().toUpperCase();
    const k2 = String(dRow.MaDHShop || '').trim().toUpperCase();
    const bk = (k1 && bkByOrder.get(k1)) || (k2 && bkByOrder.get(k2));
    if (bk) {
      joinedCount++;
      if (k1) matchedBkKeys.add(k1);
      if (k2) matchedBkKeys.add(k2);
      merged.push({
        ...dRow,
        TuQuan: dRow.TuQuan || bk.TuQuan,
        DenQuan: dRow.DenQuan || bk.DenQuan,
        TuTinh: dRow.TuTinh || bk.TuTinh,
        DenTinh: dRow.DenTinh || bk.DenTinh,
        TrangThai: dRow.TrangThai || bk.TrangThai,
        KLTinhCuoc: dRow.KLTinhCuoc || bk.KLTinhCuoc,
        GiaTriKhaiGia: dRow.GiaTriKhaiGia || bk.GiaTriKhaiGia,
        Tuyen:
          (dRow._hasFormulaTuyen || dRow._userSelectedTuyen) && dRow.Tuyen
            ? dRow.Tuyen
            : bk.Tuyen || dRow.Tuyen,
        PhiGiaoHang: bk.PhiGiaoHang || dRow.PhiGiaoHang,
        PhiTraHang: bk.PhiTraHang || dRow.PhiTraHang,
        PhiDVKhiaGia: bk.PhiDVKhiaGia || dRow.PhiDVKhiaGia,
        TongCuoc: bk.TongCuoc || dRow.TongCuoc,
        _fileVSVX: bk._fileVSVX !== undefined && bk._fileVSVX > 0 ? bk._fileVSVX : dRow._fileVSVX,
        _fileKhaiGia:
          bk._fileKhaiGia !== undefined && bk._fileKhaiGia > 0 ? bk._fileKhaiGia : dRow._fileKhaiGia,
        _fileVungDi: dRow._fileVungDi || bk._fileVungDi,
        _fileVungDen: dRow._fileVungDen || bk._fileVungDen,
        _source: 'joined',
      });
    } else {
      merged.push(dRow);
    }
  }

  if (joinedCount === 0) {
    const skippedSet = new Set(skippedVerifyFields || []);
    const skipFeeOrTotal = skippedSet.has('PhiGiaoHang') || skippedSet.has('TongCuoc');
    const dataBiHasTotals = dataBiRows.some((r) => (r.TongCuoc || 0) > 0 || (r.PhiGiaoHang || 0) > 0);
    const bkHasTotals = bkRows.some((r) => (r.TongCuoc || 0) > 0 || (r.PhiGiaoHang || 0) > 0);
    if (!dataBiHasTotals && bkHasTotals && !skipFeeOrTotal) {
      return { merged: bkRows, joinedCount: 0 };
    }
  }

  return { merged, joinedCount };
}

export function verifyLearnedConfig(
  cfg: CustomerConfig,
  samples: SampleOrderRow[]
): VerificationResult {
  let sampleExactMatch = 0;
  let sampleFeeOnlyMatch = 0;
  let sampleRouteTotal = 0;
  let sampleRouteMatch = 0;
  let sampleZoneTotal = 0;
  let sampleZoneMatch = 0;
  let sampleSurchargeMatch = 0;
  const samplesList: SampleOrderVerificationRow[] = [];
  const priceCodeSet = new Set(
    (cfg.prices || []).map((p) => getZoneOrRouteKey(p.code)).filter(Boolean)
  );
  const mismatches: SampleVerificationMismatch[] = [];
  let comparableCount = 0;

  const skipped = new Set(cfg.learnedMeta?.skippedVerifyFields || []);
  const skipVungDi = skipped.has('VungDi');
  const skipVungDen = skipped.has('VungDen');
  const skipRoute = skipped.has('Tuyen');
  const skipFee = skipped.has('PhiGiaoHang');
  const skipTotal = skipped.has('TongCuoc');
  const skipVsvx = skipped.has('PhiVSVX');
  const skipReturn = skipped.has('PhiTraHang');
  const skipIns = skipped.has('PhiDVKhiaGia');

  const hasAnyNonSkippedFee =
    !skipFee && samples.some((r) => Math.round(Number(r.PhiGiaoHang) || 0) > 0);
  const hasAnyNonSkippedTotal =
    !skipTotal && samples.some((r) => Math.round(Number(r.TongCuoc) || 0) > 0);
  const verificationTarget: 'fee' | 'total' | 'skipped' = hasAnyNonSkippedFee
    ? 'fee'
    : hasAnyNonSkippedTotal
      ? 'total'
      : 'skipped';

  for (const row of samples) {
    const fileTotal = skipTotal ? 0 : Math.round(Number(row.TongCuoc) || 0);
    const fileFee = skipFee ? 0 : Math.round(Number(row.PhiGiaoHang) || 0);
    if (hasAnyNonSkippedFee) {
      if (fileFee === 0) continue;
    } else if (hasAnyNonSkippedTotal) {
      if (fileTotal === 0) continue;
    } else if (skipFee || skipTotal) {
      if (
        !row.MaDH &&
        !(Number(row.KLTinhCuoc) > 0) &&
        !row.Tuyen &&
        !row.TuTinh &&
        !row.DenTinh
      ) {
        continue;
      }
    } else if (fileTotal === 0 && fileFee === 0) {
      continue;
    }
    comparableCount++;

    const calc = calculateOrderCharges(row, cfg);
    const fileRoute = skipRoute ? '' : String(row.Tuyen || '').trim();
    const routeMatched =
      !fileRoute || getZoneOrRouteKey(calc.routeCode) === getZoneOrRouteKey(fileRoute);
    if (fileRoute) {
      sampleRouteTotal++;
      if (routeMatched) {
        sampleRouteMatch++;
      }
    }

    const fileVungDi = skipVungDi ? '' : String(row._fileVungDi || '').trim();
    const fileVungDen = skipVungDen ? '' : String(row._fileVungDen || '').trim();
    let zoneMatches = true;
    if (fileVungDi || fileVungDen) {
      sampleZoneTotal++;
      const diOk = !fileVungDi || getZoneOrRouteKey(calc.vungDi) === getZoneOrRouteKey(fileVungDi);
      const denOk = !fileVungDen || getZoneOrRouteKey(calc.vungDen) === getZoneOrRouteKey(fileVungDen);
      zoneMatches = diOk && denOk;
      if (zoneMatches) sampleZoneMatch++;
    }

    const feeMatches = skipFee || fileFee === 0 || Math.abs(calc.phiGiaoHang - fileFee) <= 2;
    const totalMatches = skipTotal || fileTotal === 0 || Math.abs(calc.tongCuocBK - fileTotal) <= 2;

    const fileVsvx = skipVsvx ? 0 : Math.round(Number(row._fileVSVX) || 0);
    const fileTraHang = skipReturn ? 0 : Math.round(Number(row.PhiTraHang) || 0);
    const fileKhaiGia = skipIns ? 0 : Math.round(Number(row._fileKhaiGia ?? row.PhiDVKhiaGia) || 0);

    const vsvxMatches = skipVsvx || Math.abs(calc.phiVSVX - fileVsvx) <= 2;
    const returnMatches = skipReturn || Math.abs(calc.phiTraHang - fileTraHang) <= 2;
    const insMatches = skipIns || Math.abs(calc.phiKhaiGia - fileKhaiGia) <= 2;

    if (feeMatches) sampleFeeOnlyMatch++;
    if (vsvxMatches && returnMatches && insMatches) sampleSurchargeMatch++;

    // Enforce route matching when the sample's Tuyen came from a Data BI formula, user selection, or matches a Price tier key
    const enforceRouteMatch = Boolean(
      !skipRoute &&
        fileRoute &&
        (row._hasFormulaTuyen ||
          row._userSelectedTuyen ||
          priceCodeSet.has(getZoneOrRouteKey(fileRoute)))
    );

    const rowExactMatch =
      (!enforceRouteMatch || routeMatched) &&
      (verificationTarget === 'fee'
        ? feeMatches
        : verificationTarget === 'total'
          ? totalMatches
          : true);

    const reasons: string[] = [];
    if (!rowExactMatch) {
      if (!zoneMatches) {
        reasons.push(
          `Lệch Vùng (${calc.vungDi || '?'}→${calc.vungDen || '?'} ≠ ${fileVungDi || '?'}→${fileVungDen || '?'})`
        );
      }
      if (!routeMatched && fileRoute) {
        reasons.push(`Lệch Tuyến (${calc.routeCode} ≠ ${fileRoute})`);
      }
      if (calc.phiGiaoHang === 0 && fileFee > 0) {
        if ((Number(row.KLTinhCuoc) || 0) <= 0 && (Number(row.TLThucTe) || 0) <= 0 && (Number(row.KLQuyDoi) || 0) <= 0) {
          reasons.push('KL tính cước = 0');
        } else if (!priceCodeSet.has(getZoneOrRouteKey(calc.routeCode))) {
          reasons.push(`Không khớp tuyến "${calc.routeCode}" trong bảng Price`);
        } else {
          reasons.push('Phí giao tính = 0 (kiểm tra khung kg trong Price)');
        }
      } else if (!feeMatches) {
        reasons.push('Lệch Phí Giao');
      }
      if (verificationTarget === 'total') {
        if (!vsvxMatches) reasons.push('Lệch VSVX');
        if (!returnMatches) reasons.push('Lệch Trả hàng');
        if (!insMatches) reasons.push('Lệch Khai giá');
      }
      if (reasons.length === 0) {
        reasons.push(
          verificationTarget === 'fee' ? 'Lệch Phí Giao hàng' : 'Lệch Tổng cước / Phí khác'
        );
      }
    }

    const diffVal =
      verificationTarget === 'fee'
        ? calc.phiGiaoHang - fileFee
        : fileTotal > 0
          ? calc.tongCuocBK - fileTotal
          : calc.phiGiaoHang - fileFee;

    if (samplesList.length < 200) {
      samplesList.push({
        maDH: String(row.MaDH || ''),
        tuTinh: String(row.TuTinh || ''),
        denTinh: String(row.DenTinh || ''),
        denQuan: String(row.DenQuan || ''),
        routeLearned: calc.routeCode,
        routeInFile: fileRoute,
        routeMatched,
        vungDiLearned: calc.vungDi,
        vungDiInFile: fileVungDi,
        vungDenLearned: calc.vungDen,
        vungDenInFile: fileVungDen,
        weightGrams: Number(row.KLTinhCuoc) || 0,
        billedKg: calc.billedKg,
        phiGiaoLearned: calc.phiGiaoHang,
        phiGiaoInFile: fileFee,
        phiVsvxLearned: calc.phiVSVX,
        phiVsvxInFile: fileVsvx,
        phiTraHangLearned: calc.phiTraHang,
        phiTraHangInFile: fileTraHang,
        phiKhaiGiaLearned: calc.phiKhaiGia,
        phiKhaiGiaInFile: fileKhaiGia,
        tongCuocLearned: calc.tongCuocBK,
        tongCuocInFile: fileTotal,
        diff: diffVal,
        isMatched: rowExactMatch,
        reasons,
      });
    }

    if (rowExactMatch) {
      sampleExactMatch++;
    } else if (mismatches.length < 25) {
      mismatches.push({
        maDH: String(row.MaDH || ''),
        routeLearned: calc.routeCode,
        routeInFile: fileRoute,
        vungDiLearned: calc.vungDi,
        vungDiInFile: fileVungDi || undefined,
        vungDenLearned: calc.vungDen,
        vungDenInFile: fileVungDen || undefined,
        weightGrams: Number(row.KLTinhCuoc) || 0,
        phiGiaoLearned: calc.phiGiaoHang,
        phiGiaoInFile: fileFee,
        phiVsvxLearned: calc.phiVSVX,
        phiVsvxInFile: fileVsvx,
        phiTraHangLearned: calc.phiTraHang,
        phiTraHangInFile: fileTraHang,
        phiKhaiGiaLearned: calc.phiKhaiGia,
        phiKhaiGiaInFile: fileKhaiGia,
        tongCuocLearned: calc.tongCuocBK,
        tongCuocInFile: fileTotal,
        diff: diffVal,
        reasons,
      });
    }
  }

  return {
    sampleTotal: comparableCount,
    sampleExactMatch,
    sampleFeeOnlyMatch,
    sampleRouteTotal,
    sampleRouteMatch,
    sampleZoneTotal,
    sampleZoneMatch,
    sampleSurchargeMatch,
    verificationTarget,
    mismatches,
    samples: samplesList,
  };
}

export function calibrateConfigAgainstSamples(
  initialConfig: CustomerConfig,
  samples: SampleOrderRow[],
  matrixOrientations?: {
    rowToColRoutes: [string, string, string][];
    colToRowRoutes: [string, string, string][];
  }
): {
  config: CustomerConfig;
  orientationUsed: 'row_to_col' | 'col_to_row';
} {
  let cfg: CustomerConfig = JSON.parse(JSON.stringify(initialConfig));
  let orientationUsed: 'row_to_col' | 'col_to_row' =
    cfg.learnedMeta?.routeMatrixOrientation || 'row_to_col';

  if (samples.length === 0) {
    return { config: cfg, orientationUsed };
  }

  // Step 1: Calibrate Routing (matrix orientation + zoneSourceField against Route & AP+ VungDi/VungDen)
  const routeOrientations: ('row_to_col' | 'col_to_row')[] =
    matrixOrientations &&
    matrixOrientations.rowToColRoutes.length > 0 &&
    matrixOrientations.colToRowRoutes.length > 0
      ? ['row_to_col', 'col_to_row']
      : [orientationUsed];

  const zoneSources: ('quan_then_tinh' | 'tinh_only')[] =
    cfg.routingMode === 'zone' ? ['quan_then_tinh', 'tinh_only'] : ['quan_then_tinh'];

  let bestRouteScore = -1;
  let bestZoneSrc = cfg.zoneSourceField || 'quan_then_tinh';

  const skippedCal = new Set(cfg.learnedMeta?.skippedVerifyFields || []);
  for (const orient of routeOrientations) {
    for (const zSrc of zoneSources) {
      const candidate: CustomerConfig = {
        ...cfg,
        zoneSourceField: zSrc,
        ...(matrixOrientations
          ? cfg.routingMode === 'zone'
            ? {
                zoneRoutes:
                  orient === 'col_to_row'
                    ? matrixOrientations.colToRowRoutes
                    : matrixOrientations.rowToColRoutes,
              }
            : {
                directRoutes:
                  orient === 'col_to_row'
                    ? matrixOrientations.colToRowRoutes
                    : matrixOrientations.rowToColRoutes,
              }
          : {}),
      };
      let routeScore = 0;
      for (const row of samples.slice(0, 150)) {
        const calc = calculateOrderCharges(row, candidate);
        const fileRoute = skippedCal.has('Tuyen') ? '' : String(row.Tuyen || '').trim();
        if (fileRoute && getZoneOrRouteKey(calc.routeCode) === getZoneOrRouteKey(fileRoute)) {
          routeScore += 10;
        }
        const fDi = skippedCal.has('VungDi') ? '' : String(row._fileVungDi || '').trim();
        const fDen = skippedCal.has('VungDen') ? '' : String(row._fileVungDen || '').trim();
        if (fDi && getZoneOrRouteKey(calc.vungDi) === getZoneOrRouteKey(fDi)) routeScore += 2;
        if (fDen && getZoneOrRouteKey(calc.vungDen) === getZoneOrRouteKey(fDen)) routeScore += 2;
      }
      if (routeScore > bestRouteScore) {
        bestRouteScore = routeScore;
        orientationUsed = orient;
        bestZoneSrc = zSrc;
      }
    }
  }

  cfg.zoneSourceField = bestZoneSrc;
  if (matrixOrientations) {
    if (cfg.routingMode === 'zone') {
      cfg.zoneRoutes =
        orientationUsed === 'col_to_row'
          ? matrixOrientations.colToRowRoutes
          : matrixOrientations.rowToColRoutes;
    } else {
      cfg.directRoutes =
        orientationUsed === 'col_to_row'
          ? matrixOrientations.colToRowRoutes
          : matrixOrientations.rowToColRoutes;
    }
  }

  // Step 2: Calibrate Weight Field, Weight Unit, Formula Mode, Rounding Step, Excess Rounding
  const brackets = cfg.weightBrackets || [];
  if (brackets.length > 0 && cfg.prices.length > 0) {
    const flatBrackets = brackets.filter((b) => b.rateType === 'flat');
    const inferredBaseMinKg =
      cfg.pricingFormula?.baseMinKg ??
      (flatBrackets.length > 0 ? flatBrackets[flatBrackets.length - 1].maxKg ?? 0 : 0);

    const weightFieldCandidates: ('KLTinhCuoc' | 'TLThucTe' | 'KLQuyDoi' | 'MAX_TL_KL')[] = [
      cfg.pricingFormula?.weightField || 'KLTinhCuoc',
      'KLTinhCuoc',
      'MAX_TL_KL',
      'TLThucTe',
    ].filter((v, idx, arr) => arr.indexOf(v) === idx) as (
      | 'KLTinhCuoc'
      | 'TLThucTe'
      | 'KLQuyDoi'
      | 'MAX_TL_KL'
    )[];

    const unitCandidates: ('g' | 'kg')[] = [
      cfg.pricingFormula?.weightUnit || 'g',
      cfg.pricingFormula?.weightUnit === 'kg' ? 'g' : 'kg',
    ];

    const modeCandidates: BracketCalculationMode[] = [
      cfg.pricingFormula?.mode || 'base_plus_excess',
      'base_plus_excess',
      'total_times_rate',
      'progressive_steps',
      'flat_bracket',
    ].filter((v, idx, arr) => arr.indexOf(v) === idx) as BracketCalculationMode[];

    const stepCandidates: WeightRoundingStep[] = [
      cfg.pricingFormula?.roundingStepKg ?? 1,
      1,
      0.5,
      0.1,
      0,
    ].filter((v, idx, arr) => arr.indexOf(v) === idx) as WeightRoundingStep[];

    const excessRoundingCandidates: ('round_excess' | 'round_total_first')[] = [
      cfg.pricingFormula?.excessRounding || 'round_excess',
      'round_total_first',
    ];

    const testSlice = samples.slice(0, 120);
    let bestFeeScore = -1;
    let bestFormula = cfg.pricingFormula!;

    for (const wf of weightFieldCandidates) {
      for (const wu of unitCandidates) {
        // Quick sanity skip if weight unit makes weights absurd (> 50,000 kg)
        const sampleW = Number(testSlice[0]?.[wf === 'MAX_TL_KL' ? 'KLTinhCuoc' : wf] ?? testSlice[0]?.KLTinhCuoc) || 0;
        if (wu === 'kg' && sampleW > 50000) continue;
        if (wu === 'g' && sampleW > 0 && sampleW < 10) continue;

        for (const m of modeCandidates) {
          for (const st of stepCandidates) {
            const exList: ('round_excess' | 'round_total_first')[] =
              m === 'base_plus_excess' || m === 'progressive_steps'
                ? excessRoundingCandidates
                : ['round_excess'];

            for (const ex of exList) {
              const candidate: CustomerConfig = {
                ...cfg,
                pricingMethod: 'dynamic_brackets',
                pricingFormula: {
                  ...cfg.pricingFormula!,
                  mode: m,
                  roundingStepKg: st,
                  baseMinKg: inferredBaseMinKg,
                  weightField: wf,
                  weightUnit: wu,
                  excessRounding: ex,
                },
              };
              let feeHits = 0;
              let totalHits = 0;
              for (const row of testSlice) {
                const fileFee = skippedCal.has('PhiGiaoHang') ? 0 : Math.round(Number(row.PhiGiaoHang) || 0);
                const fileTotal = skippedCal.has('TongCuoc') ? 0 : Math.round(Number(row.TongCuoc) || 0);
                if (fileFee === 0 && fileTotal === 0) continue;
                const calc = calculateOrderCharges(row, candidate);
                if (fileFee > 0 && Math.abs(calc.phiGiaoHang - fileFee) <= 2) feeHits++;
                if (fileTotal > 0 && Math.abs(calc.tongCuocBK - fileTotal) <= 2) totalHits++;
              }
              const score = feeHits * 100 + totalHits * 10;
              if (score > bestFeeScore) {
                bestFeeScore = score;
                bestFormula = candidate.pricingFormula!;
              }
            }
          }
        }
      }
    }

    cfg.pricingMethod = 'dynamic_brackets';
    cfg.pricingFormula = bestFormula;
  }

  // Step 3: Calibrate Surcharges (VSVX, Return, Insurance) against individual columns
  if (!skippedCal.has('PhiVSVX')) {
    const vsvxRows = samples.filter((r) => (r._fileVSVX || 0) > 0);
    if (vsvxRows.length === 0) {
      // Check if any sample has PhiGiaoHang > 0 and DenQuan matches Huyện/Thị xã — if so and _fileVSVX is explicitly 0 on all rows, vsvxPct might be 0
      const hasExplicitZeroVsvx = samples.some(
        (r) => (r.PhiGiaoHang || 0) > 0 && /huyện|thị xã/i.test(String(r.DenQuan || ''))
      );
      if (hasExplicitZeroVsvx && samples.some((r) => r._fileVSVX !== undefined)) {
        // Keep vsvxPct = 0 if none of the rural orders were charged VSVX
        cfg.surcharges.vsvxPct = 0;
      }
    } else {
      const sourceCandidates: ('DenQuan' | 'DenTinh' | 'both')[] = ['DenQuan', 'DenTinh', 'both'];
      let bestVsvxHits = -1;
      let bestSource: 'DenQuan' | 'DenTinh' | 'both' = cfg.surcharges.vsvxSourceField || 'DenQuan';
      for (const src of sourceCandidates) {
        const testCfg: CustomerConfig = {
          ...cfg,
          surcharges: { ...cfg.surcharges, vsvxSourceField: src },
        };
        let hits = 0;
        for (const r of samples.slice(0, 200)) {
          const calc = calculateOrderCharges(r, testCfg);
          if (Math.abs(calc.phiVSVX - Math.round(r._fileVSVX || 0)) <= 2) hits++;
        }
        if (hits > bestVsvxHits) {
          bestVsvxHits = hits;
          bestSource = src;
        }
      }
      cfg.surcharges.vsvxSourceField = bestSource;
    }
  }

  // Calibrate insThreshold against _fileKhaiGia
  if (!skippedCal.has('PhiDVKhiaGia')) {
    const kgWithValues = samples.filter((r) => (r.GiaTriKhaiGia || 0) > 0);
    if (kgWithValues.length > 0) {
      const thresholdCandidates = [
        cfg.surcharges.insThreshold,
        0,
        1000000,
        2000000,
        3000000,
        5000000,
      ].filter((v, i, a) => a.indexOf(v) === i);
      let bestInsHits = -1;
      let bestThresh = cfg.surcharges.insThreshold;
      for (const th of thresholdCandidates) {
        const testCfg: CustomerConfig = {
          ...cfg,
          surcharges: { ...cfg.surcharges, insThreshold: th },
        };
        let hits = 0;
        for (const r of kgWithValues) {
          const calc = calculateOrderCharges(r, testCfg);
          const fileKG = Math.round(Number(r._fileKhaiGia ?? r.PhiDVKhiaGia) || 0);
          if (Math.abs(calc.phiKhaiGia - fileKG) <= 2) hits++;
        }
        if (hits > bestInsHits) {
          bestInsHits = hits;
          bestThresh = th;
        }
      }
      cfg.surcharges.insThreshold = bestThresh;
    }
  }

  return { config: cfg, orientationUsed };
}

export function learnTariffFromWorkbook(
  inspection: WorkbookInspection,
  mapping: SheetRoleMapping,
  colRoleOverrides?: Record<string, string>
): LearnedTariffAnalysis {
  const { workbook: wb, fileName } = inspection;
  const learnedNotes: string[] = [];
  const questionsForUser: string[] = [];

  // 1. Parse Customer metadata & BK sample orders
  const meta = extractCustomerInfoFromBKAndInfo(wb, mapping, fileName);

  // 2. Parse dynamic Price table so we know valid route codes for 2D matrix detection
  let weightBrackets: WeightBracket[] = [];
  let prices: PriceTier[] = [];
  let priceBracketColIdxById = new Map<string, number>();
  if (mapping.priceSheet && wb.Sheets[mapping.priceSheet]) {
    const pr = parsePriceSheet(wb.Sheets[mapping.priceSheet]);
    weightBrackets = pr.brackets;
    prices = pr.prices;
    priceBracketColIdxById = pr.bracketColIdxById;
    if (pr.prices.length > 0) {
      learnedNotes.push(
        `Đã đọc ${pr.prices.length} tuyến và ${pr.brackets.length} khung cân nặng (${pr.brackets.map((b) => b.label).join(' | ')}) từ sheet "${mapping.priceSheet}".`
      );
    }
    questionsForUser.push(...pr.warnings);
  } else {
    questionsForUser.push('Chưa chọn sheet Đơn giá (Price) để đọc khung cân nặng và giá.');
  }

  // 3. Learn formulas & samples from Data BI FIRST so Zone/Route/Price parsing receives formula column hints
  let dataBiLearn: DataBiFormulaLearning = {
    sampleRows: [],
    zoneSourceField: 'quan_then_tinh',
    weightField: 'KLTinhCuoc',
    weightUnit: 'g',
    selectedHeaders: {},
    routeSourceMode: 'formula_rules',
    detectedFormulaColumns: [],
    formulaSamples: {},
    diagnostic: {
      sheetName: mapping.dataBiSheet || '',
      headerRowExcel: 0,
      totalDataRowsScanned: 0,
      validOrderRowsExtracted: 0,
      rowsWithFeeOrTotal: 0,
      bkRowsCount: meta.bkSampleRows.length,
      joinedCount: 0,
      columns: [],
      uncachedFormulaColumns: [],
    },
    notes: [],
  };

  if (mapping.dataBiSheet && wb.Sheets[mapping.dataBiSheet]) {
    dataBiLearn = learnFromDataBiSheet(
      wb.Sheets[mapping.dataBiSheet],
      mapping.dataBiSheet,
      colRoleOverrides,
      {
        priceSheet: mapping.priceSheet,
        routeSheet: mapping.routeSheet,
        zoneSheet: mapping.zoneSheet,
      }
    );
    learnedNotes.push(...dataBiLearn.notes);
    if (inspection.isBinaryXlsb && dataBiLearn.detectedFormulaColumns.length === 0) {
      questionsForUser.push(
        'File đang ở định dạng nhị phân .xlsb nên trình duyệt không đọc được chuỗi công thức Excel. Hãy mở bằng Excel và Save As sang .xlsx nếu muốn hệ thống học trực tiếp các cột hàm.'
      );
    }
  } else {
    questionsForUser.push(
      'Chưa ghép sheet "data bi" — cần sheet data bi và BK có đơn mẫu để đối chiếu khớp 100%.'
    );
  }

  // Refine weightBrackets & multi-base links directly from Excel deliveryFormula (including expanded helper references)
  const rawDeliveryFormula =
    dataBiLearn.expandedDeliveryFormula ||
    dataBiLearn.formulaSamples.deliveryFormula ||
    meta.bkFormulas.deliveryFormula ||
    '';
  if (rawDeliveryFormula && weightBrackets.length > 0 && priceBracketColIdxById.size > 0) {
    const appliedFromFormula = applyDeliveryFormulaToBrackets(
      rawDeliveryFormula,
      mapping.priceSheet || 'Price',
      weightBrackets,
      priceBracketColIdxById
    );
    if (appliedFromFormula) {
      learnedNotes.push(
        'Đã đối chiếu công thức Phí giao hàng trong Data BI để khớp chính xác từng mốc trọn gói và phần vượt trên sheet Price.'
      );
    }
  }

  // 4. Parse Zone & Route sheets using formula hints from Data BI (including Zone Urban/Rural column)
  let zoneMap: [string, string][] = STANDARD_ZONE_MAP;
  let urbanAreaMap: [string, string][] = [];
  if (mapping.zoneSheet && wb.Sheets[mapping.zoneSheet]) {
    const zr = parseZoneSheet(wb.Sheets[mapping.zoneSheet], dataBiLearn.zoneColHints);
    if (zr.zoneMap.length > 0) {
      zoneMap = zr.zoneMap;
      learnedNotes.push(`Đã nạp ${zr.zoneMap.length} dòng tra Vùng từ sheet "${mapping.zoneSheet}".`);
    }
    if (zr.urbanAreaMap.length > 0) {
      urbanAreaMap = zr.urbanAreaMap;
      learnedNotes.push(
        `Đã nạp ${zr.urbanAreaMap.length} vùng Nội thành / Ngoại thành từ sheet "${mapping.zoneSheet}".`
      );
    }
    questionsForUser.push(...zr.warnings);
  }

  let routeFormulaRules: RouteFormulaRules | undefined = dataBiLearn.routeFormulaRules
    ? {
        ...dataBiLearn.routeFormulaRules,
        ...(urbanAreaMap.length > 0 ? { urbanAreaMap } : {}),
      }
    : undefined;

  let routingMode: RoutingMode = mapping.zoneSheet ? 'zone' : 'direct';
  let directRoutes: [string, string, string][] = ICON_DENIM_DIRECT_ROUTES;
  let zoneRoutes: [string, string, string][] = STANDARD_ZONE_ROUTES;
  let routeStructure: 'matrix_2d' | 'list_3col' = 'list_3col';
  let matrixOrientations:
    | {
        rowToColRoutes: [string, string, string][];
        colToRowRoutes: [string, string, string][];
      }
    | undefined;

  if (mapping.routeSheet && wb.Sheets[mapping.routeSheet]) {
    const rr = parseRouteSheet(
      wb.Sheets[mapping.routeSheet],
      mapping.zoneSheet ? zoneMap : [],
      prices.map((p) => p.code)
    );
    routingMode = rr.detectedMode;
    routeStructure = rr.structure;
    if (rr.rowToColRoutes && rr.colToRowRoutes) {
      matrixOrientations = {
        rowToColRoutes: rr.rowToColRoutes,
        colToRowRoutes: rr.colToRowRoutes,
      };
    }

    if (rr.routes.length > 0) {
      const structLabel =
        rr.structure === 'matrix_2d' && rr.matrixDims
          ? `ma trận 2 chiều ${rr.matrixDims.rows}×${rr.matrixDims.cols}`
          : 'danh sách 3 cột';
      const initialOrientedRoutes =
        dataBiLearn.detectedFormulaOrientation === 'col_to_row' && rr.colToRowRoutes
          ? rr.colToRowRoutes
          : rr.routes;
      if (rr.detectedMode === 'zone') {
        zoneRoutes = initialOrientedRoutes;
        learnedNotes.push(
          `Đã nạp ${rr.routes.length} cặp tuyến theo Vùng (${structLabel}) từ sheet "${mapping.routeSheet}".`
        );
      } else {
        directRoutes = initialOrientedRoutes;
        learnedNotes.push(
          `Đã nạp ${rr.routes.length} cặp Tỉnh trực tiếp (${structLabel}) từ sheet "${mapping.routeSheet}".`
        );
      }
    }
    questionsForUser.push(...rr.warnings);
  } else {
    questionsForUser.push(
      'Chưa chọn sheet Tuyến (Route). Hệ thống sẽ học thêm quy tắc tuyến trực tiếp từ cột Tuyến trong Data BI.'
    );
  }

  const skippedVerifyFields = Object.entries(colRoleOverrides || {})
    .filter(([k, v]) => k.startsWith('__SKIP__:') && v === '1')
    .map(([k]) => k.slice('__SKIP__:'.length));

  const { merged: mergedSamples, joinedCount } = mergeDataBiAndBKSamples(
    dataBiLearn.sampleRows,
    meta.bkSampleRows,
    skippedVerifyFields
  );
  dataBiLearn.diagnostic.bkRowsCount = meta.bkSampleRows.length;
  dataBiLearn.diagnostic.joinedCount = joinedCount;

  // Empirically enrich Route/Zone/Urban-Rural & Province-pair fallbacks from the selected Tuyen column in Data BI
  if (!skippedVerifyFields.includes('Tuyen') && mergedSamples.length > 0) {
    const existingZoneRouteKeys = new Set(
      zoneRoutes.map((r) => `${getZoneOrRouteKey(r[0])}__${getZoneOrRouteKey(r[1])}`)
    );
    const existingAreaKeys = new Set(urbanAreaMap.map((m) => getZoneOrRouteKey(m[0])));
    const empiricalProvMap = new Map<string, [string, string, string]>();

    for (const s of mergedSamples) {
      const sTuyen = String(s.Tuyen || '').trim();
      if (!sTuyen) continue;

      if (routeFormulaRules?.appendUrbanRural && s.DenQuan) {
        const urbanLbl = routeFormulaRules.urbanLabel || 'Urban';
        const ruralLbl = routeFormulaRules.ruralLabel || 'Rural';
        const sep = routeFormulaRules.urbanRuralSeparator ?? '-';
        const areaKey = getZoneOrRouteKey(s.DenQuan);
        if (areaKey && !existingAreaKeys.has(areaKey)) {
          if (sTuyen.toLowerCase().endsWith(`${sep}${urbanLbl}`.toLowerCase())) {
            urbanAreaMap.push([s.DenQuan, routeFormulaRules.urbanMatchValue || 'Noi Thanh']);
            existingAreaKeys.add(areaKey);
          } else if (sTuyen.toLowerCase().endsWith(`${sep}${ruralLbl}`.toLowerCase())) {
            urbanAreaMap.push([s.DenQuan, routeFormulaRules.ruralMatchValue || 'Ngoai Thanh']);
            existingAreaKeys.add(areaKey);
          }
        }
      }

      const vDi = String(s._fileVungDi || '').trim();
      const vDen = String(s._fileVungDen || '').trim();
      if (vDi && vDen) {
        const baseRoute = sTuyen.replace(/[-–_\s]+(urban|rural|noithanh|ngoaithanh|nt|ngt)$/i, '').trim();
        const zrKey = `${getZoneOrRouteKey(vDi)}__${getZoneOrRouteKey(vDen)}`;
        if (baseRoute && !existingZoneRouteKeys.has(zrKey)) {
          zoneRoutes.push([vDi, vDen, baseRoute]);
          existingZoneRouteKeys.add(zrKey);
        }
      }

      if (s.TuTinh && s.DenTinh) {
        const pKey = `${getProvinceCanonicalKey(s.TuTinh)}__${getProvinceCanonicalKey(s.DenTinh)}`;
        if (pKey && !empiricalProvMap.has(pKey)) {
          const stripped = sTuyen.replace(/[-–_\s]+(urban|rural|noithanh|ngoaithanh|nt|ngt)$/i, '').trim();
          empiricalProvMap.set(pKey, [
            s.TuTinh,
            s.DenTinh,
            routeFormulaRules?.appendUrbanRural ? stripped : sTuyen,
          ]);
        }
      }
    }

    if (empiricalProvMap.size > 0) {
      routeFormulaRules = {
        ...(routeFormulaRules || {}),
        ...(urbanAreaMap.length > 0 ? { urbanAreaMap } : {}),
        empiricalProvinceRoutes: Array.from(empiricalProvMap.values()),
      };
    } else if (routeFormulaRules && urbanAreaMap.length > 0) {
      routeFormulaRules = { ...routeFormulaRules, urbanAreaMap };
    }
  }

  // Price-Driven Route Suffix Reconciler: ensure Route output matches Price tier names (e.g. LienVung-Urban / LienVung-Rural)
  if (prices.length > 0) {
    const priceCodeByNorm = new Map<string, string>();
    for (const p of prices) {
      const nk = getZoneOrRouteKey(p.code);
      if (nk && !priceCodeByNorm.has(nk)) priceCodeByNorm.set(nk, p.code);
    }

    const baseRouteCodes = new Set(
      (routingMode === 'zone' ? zoneRoutes : directRoutes)
        .map((r) => getZoneOrRouteKey(r[2]))
        .filter(Boolean)
    );

    const suffixPairCounts = new Map<string, { sep: string; suffixes: Set<string> }>();
    let detectedUrbanSep: string | undefined;
    let detectedUrbanLbl: string | undefined;
    let detectedRuralLbl: string | undefined;

    for (const p of prices) {
      const m = p.code
        .trim()
        .match(/^(.+?)\s*(?:\(\s*([^)]+)\s*\)|([-_ /–])\s*([^\s-_()/–]+(?:\s+[^\s-_()/–]+)?))$/);
      if (!m) continue;
      const basePart = m[1].trim();
      const sep = m[3] || '-';
      const suffixPart = (m[2] || m[4] || '').trim();
      const normSuf = normToken(suffixPart);
      if (['urban', 'noithanh', 'inner', 'nt'].includes(normSuf)) {
        detectedUrbanSep = sep;
        detectedUrbanLbl = suffixPart;
      } else if (['rural', 'ngoaithanh', 'outer', 'ngt'].includes(normSuf)) {
        detectedUrbanSep = detectedUrbanSep || sep;
        detectedRuralLbl = suffixPart;
      }
      const normBase = getZoneOrRouteKey(basePart);
      if (baseRouteCodes.has(normBase)) {
        const entry = suffixPairCounts.get(`${normBase}__${sep}`) || { sep, suffixes: new Set<string>() };
        entry.suffixes.add(suffixPart);
        suffixPairCounts.set(`${normBase}__${sep}`, entry);
      }
    }

    // If Price has suffixed routes (e.g. LienVung-Urban / LienVung-Rural) while Route sheet has bare codes (LienVung),
    // always ensure appendUrbanRural is active so calculateOrderCharges & Raw BI never drop the suffix.
    const hasBareRoutesAndSuffixedPrices =
      (detectedUrbanLbl && detectedRuralLbl) ||
      Array.from(suffixPairCounts.values()).some((e) => e.suffixes.size >= 2);

    if (hasBareRoutesAndSuffixedPrices) {
      const sep = routeFormulaRules?.urbanRuralSeparator ?? detectedUrbanSep ?? '-';
      const uLbl = routeFormulaRules?.urbanLabel || detectedUrbanLbl || 'Urban';
      const rLbl = routeFormulaRules?.ruralLabel || detectedRuralLbl || 'Rural';

      // Reconcile urbanMatchValue / ruralMatchValue against actual values inside urbanAreaMap
      const areaVals = new Set(urbanAreaMap.map((m) => normToken(m[1])));
      let uMatch = routeFormulaRules?.urbanMatchValue;
      let rMatch = routeFormulaRules?.ruralMatchValue;
      if (!uMatch && !rMatch) {
        if (areaVals.has(normToken(uLbl))) uMatch = uLbl;
        else if (areaVals.has('noithanh')) uMatch = 'Noi Thanh';
      } else if (uMatch && !areaVals.has(normToken(uMatch)) && areaVals.has(normToken(uLbl))) {
        uMatch = uLbl;
      } else if (rMatch && !areaVals.has(normToken(rMatch)) && areaVals.has(normToken(rLbl))) {
        rMatch = rLbl;
      }

      // Enrich missing urbanAreaMap districts from mergedSamples if we just activated appendUrbanRural
      if (!routeFormulaRules?.appendUrbanRural && mergedSamples.length > 0) {
        const existingAreaKeys = new Set(urbanAreaMap.map((m) => getZoneOrRouteKey(m[0])));
        for (const s of mergedSamples) {
          const sTuyen = String(s.Tuyen || '').trim();
          if (!sTuyen || !s.DenQuan) continue;
          const areaKey = getZoneOrRouteKey(s.DenQuan);
          if (!areaKey || existingAreaKeys.has(areaKey)) continue;
          if (sTuyen.toLowerCase().endsWith(`${sep}${uLbl}`.toLowerCase())) {
            urbanAreaMap.push([s.DenQuan, uMatch || 'Noi Thanh']);
            existingAreaKeys.add(areaKey);
          } else if (sTuyen.toLowerCase().endsWith(`${sep}${rLbl}`.toLowerCase())) {
            urbanAreaMap.push([s.DenQuan, rMatch || 'Ngoai Thanh']);
            existingAreaKeys.add(areaKey);
          }
        }
      }

      routeFormulaRules = {
        ...(routeFormulaRules || {}),
        appendUrbanRural: true,
        urbanRuralSeparator: sep,
        urbanLabel: uLbl,
        ruralLabel: rLbl,
        ...(uMatch ? { urbanMatchValue: uMatch } : {}),
        ...(rMatch ? { ruralMatchValue: rMatch } : {}),
        urbanLookupField: routeFormulaRules?.urbanLookupField || 'DenQuan',
        ...(urbanAreaMap.length > 0 ? { urbanAreaMap } : {}),
      };
    }

    // Reconcile sameProvincePrefix & sameProvinceDirect with Price tier codes
    let sameProvPrefix = routeFormulaRules?.sameProvincePrefix;
    if (!sameProvPrefix) {
      const sameProvSample = mergedSamples.find(
        (s) =>
          s.TuTinh &&
          s.DenTinh &&
          getProvinceCanonicalKey(s.TuTinh) === getProvinceCanonicalKey(s.DenTinh) &&
          String(s.Tuyen || '').trim()
      );
      if (sameProvSample) {
        const rawT = String(sameProvSample.Tuyen || '').trim();
        sameProvPrefix = rawT
          .replace(/[-–_\s]+(urban|rural|noithanh|ngoaithanh|nt|ngt)$/i, '')
          .trim();
      } else if (priceCodeByNorm.has('noitinh')) {
        sameProvPrefix = priceCodeByNorm.get('noitinh');
      } else {
        const suffixedNoiTinh = prices.find((p) => /^noitinh([-_ ]|$)/i.test(normToken(p.code)));
        if (suffixedNoiTinh) {
          sameProvPrefix = suffixedNoiTinh.code
            .replace(/[-–_\s]+(urban|rural|noithanh|ngoaithanh|nt|ngt)$/i, '')
            .trim();
        }
      }
    }

    if (sameProvPrefix) {
      const normPrefix = getZoneOrRouteKey(sameProvPrefix);
      const exactSameProvInPrice = priceCodeByNorm.has(normPrefix);
      const sep = routeFormulaRules?.urbanRuralSeparator ?? '-';
      const uLbl = routeFormulaRules?.urbanLabel || 'Urban';
      const hasSuffixedSameProvInPrice =
        priceCodeByNorm.has(getZoneOrRouteKey(`${sameProvPrefix}${sep}${uLbl}`)) ||
        Array.from(priceCodeByNorm.keys()).some(
          (k) => k.startsWith(normPrefix) && k.length > normPrefix.length
        );
      const reconciledDirect = exactSameProvInPrice
        ? true
        : hasSuffixedSameProvInPrice
          ? false
          : routeFormulaRules?.sameProvinceDirect;

      routeFormulaRules = {
        ...(routeFormulaRules || {}),
        sameProvincePrefix: sameProvPrefix,
        ...(reconciledDirect !== undefined ? { sameProvinceDirect: reconciledDirect } : {}),
      };
    }
  }

  if (joinedCount > 0) {
    learnedNotes.push(
      `Đã ghép chéo ${joinedCount} đơn hàng giữa "${mapping.dataBiSheet}" (đầu vào & công thức) và "${mapping.bkSheet}" (kết quả đối chiếu).`
    );
  } else if (mergedSamples.length > 0) {
    learnedNotes.push(
      `Đã nạp ${mergedSamples.length} đơn hàng mẫu để kiểm chứng từ ${mapping.dataBiSheet || mapping.bkSheet}.`
    );
  }

  const combinedFormulas: LearnedTariffAnalysis['formulaSamples'] = {
    vungFormula: dataBiLearn.formulaSamples.vungFormula,
    routeFormula: dataBiLearn.formulaSamples.routeFormula || meta.bkFormulas.routeFormula,
    weightFormula: dataBiLearn.formulaSamples.weightFormula,
    deliveryFormula: dataBiLearn.formulaSamples.deliveryFormula || meta.bkFormulas.deliveryFormula,
    vsvxFormula: dataBiLearn.formulaSamples.vsvxFormula || meta.bkFormulas.vsvxFormula,
    returnFormula: dataBiLearn.formulaSamples.returnFormula || meta.bkFormulas.returnFormula,
    insuranceFormula:
      dataBiLearn.formulaSamples.insuranceFormula || meta.bkFormulas.insuranceFormula,
    totalFormula: dataBiLearn.formulaSamples.totalFormula || meta.bkFormulas.totalFormula,
  };

  const maKH = (meta.maKH || dataBiLearn.detectedMaKH || '').trim();
  const shortName = (meta.shortName || dataBiLearn.detectedShortName || '').trim();
  if (!maKH) {
    questionsForUser.push('Chưa tự động tìm thấy Mã Khách Hàng (MaKH) — vui lòng nhập thủ công.');
  }

  const flatBrackets = weightBrackets.filter((b) => b.rateType === 'flat');
  const inferredBaseKg =
    dataBiLearn.detectedBaseMinKg ??
    (flatBrackets.length > 0 ? flatBrackets[flatBrackets.length - 1].maxKg ?? 0 : 0);

  const selectedColumnSummary: string[] = [];
  if (dataBiLearn.routeRawHeader) {
    selectedColumnSummary.push(
      `Tuyến: ${dataBiLearn.routeColLetter ? `${dataBiLearn.routeColLetter} (${dataBiLearn.routeRawHeader})` : dataBiLearn.routeRawHeader} [${dataBiLearn.routeSourceMode === 'raw_column' ? 'Đọc từ cột Raw' : 'Công thức Route/Zone'}]`
    );
  }
  const weightHeaderLabel =
    dataBiLearn.selectedHeaders[dataBiLearn.weightField] ||
    dataBiLearn.selectedHeaders['KLTinhCuoc'];
  if (weightHeaderLabel) {
    selectedColumnSummary.push(
      `Cân nặng: ${dataBiLearn.weightField} (${weightHeaderLabel})`
    );
  }

  const initialConfig: CustomerConfig = {
    maKH,
    shortName,
    legalName: meta.legalName,
    address: meta.address,
    taxCode: meta.taxCode,
    contact: meta.contact,
    routingMode,
    zoneSourceField: dataBiLearn.zoneSourceField,
    ...(routeFormulaRules ? { routeFormulaRules } : {}),
    learnedColumns: {
      ...(colRoleOverrides && Object.keys(colRoleOverrides).length > 0
        ? { colRoleOverrides }
        : {}),
      selectedHeaders: dataBiLearn.selectedHeaders,
      routeSourceMode: dataBiLearn.routeSourceMode,
      routeColLetter: dataBiLearn.routeColLetter,
      routeRawHeader: dataBiLearn.routeRawHeader,
      weightSourceRawHeader: dataBiLearn.weightSourceRawHeader,
    },
    pricingMethod: 'dynamic_brackets',
    weightBrackets,
    pricingFormula: {
      mode: dataBiLearn.detectedFormulaMode || 'base_plus_excess',
      roundingStepKg: dataBiLearn.detectedRoundingStep ?? 1,
      baseMinKg: inferredBaseKg,
      weightField: dataBiLearn.weightField,
      weightUnit: dataBiLearn.weightUnit,
      excessRounding: dataBiLearn.detectedExcessRounding || 'round_excess',
      learnedFormulaPreview: combinedFormulas.deliveryFormula,
    },
    prices,
    directRoutes,
    zoneMap,
    zoneRoutes,
    surcharges: {
      vsvxPct: dataBiLearn.vsvxPct ?? 20,
      returnPct: dataBiLearn.returnPct ?? 50,
      insPct: dataBiLearn.insPct ?? 0.15,
      insThreshold: dataBiLearn.insThreshold ?? 3000000,
      vatPct: meta.vatPct || 8,
      vsvxKeywords: dataBiLearn.vsvxKeywords,
      vsvxSourceField: dataBiLearn.vsvxSourceField || 'DenQuan',
      returnStatuses: dataBiLearn.returnStatuses,
    },
    ...(dataBiLearn.detectedFormulaOrientation || skippedVerifyFields.length > 0
      ? {
          learnedMeta: {
            sourceFileName: fileName,
            sheetMapping: {},
            sampleTotal: 0,
            sampleExactMatch: 0,
            ...(dataBiLearn.detectedFormulaOrientation
              ? { routeMatrixOrientation: dataBiLearn.detectedFormulaOrientation }
              : {}),
            ...(skippedVerifyFields.length > 0 ? { skippedVerifyFields } : {}),
            warnings: [],
            importedAt: '',
          },
        }
      : {}),
  };

  // 5. Multi-factor calibration against joined data bi + BK samples
  const calibrated = calibrateConfigAgainstSamples(
    initialConfig,
    mergedSamples,
    matrixOrientations
  );
  const finalConfig = calibrated.config;

  const verification = verifyLearnedConfig(finalConfig, mergedSamples);
  if (verification.sampleTotal === 0) {
    questionsForUser.push(
      'Chưa tìm thấy đơn mẫu có phí giao hàng / tổng cước trong sheet data bi / BK — cần có dữ liệu mẫu để kiểm chứng khớp 100% trước khi lưu.'
    );
  } else if (verification.sampleExactMatch < verification.sampleTotal) {
    questionsForUser.push(
      `Còn ${verification.sampleTotal - verification.sampleExactMatch}/${verification.sampleTotal} đơn mẫu chưa khớp với file gốc — hãy kiểm tra ở Bước 3 hoặc nhấn "Tự Động Dò & Khớp Lại" trước khi lưu.`
    );
  }

  const usedSheets = new Set(Object.values(mapping).filter(Boolean));
  const ignoredExtra = inspection.sheets
    .filter((s) => !usedSheets.has(s.name))
    .map((s) => s.name);
  if (ignoredExtra.length > 0) {
    questionsForUser.push(
      `File còn có sheet phụ (${ignoredExtra.join(', ')}). Nếu trong đó có bảng phụ phí/VSVX/tuyến riêng, hãy ghép lại vai trò tương ứng.`
    );
  }

  // Build concise 3-stage summary of how PhiGiaoHang is calculated for this customer
  const buildLearnedRuleSummary = (): {
    routeRule: string;
    weightRule: string;
    priceRule: string;
  } => {
    const rfr = finalConfig.routeFormulaRules;
    let routeRule = '';
    if (finalConfig.learnedColumns?.routeSourceMode === 'raw_column' && finalConfig.learnedColumns.routeRawHeader) {
      routeRule = `Đọc trực tiếp cột "${finalConfig.learnedColumns.routeRawHeader}" (${finalConfig.learnedColumns.routeColLetter || '?'})`;
    } else {
      const routeParts: string[] = [];
      if (rfr?.sameProvincePrefix) {
        routeParts.push(
          `Cùng Tỉnh → "${rfr.sameProvincePrefix}"${rfr.sameProvinceDirect ? ' (giữ nguyên)' : ''}`
        );
      }
      if (finalConfig.routingMode === 'zone') {
        const orientTxt =
          calibrated.orientationUsed === 'col_to_row'
            ? 'Cột Vùng đi × Dòng Vùng đến'
            : 'Dòng Vùng đi × Cột Vùng đến';
        routeParts.push(
          `Khác Tỉnh tra Vùng (${mapping.zoneSheet || 'Zone'}) → ma trận ${mapping.routeSheet || 'Route'} (${orientTxt})`
        );
      } else {
        routeParts.push(`Tra cặp Tỉnh trực tiếp (${mapping.routeSheet || 'Route'})`);
      }
      if (rfr?.appendUrbanRural) {
        const sep = rfr.urbanRuralSeparator ?? '-';
        const uLbl = rfr.urbanLabel || 'Urban';
        const rLbl = rfr.ruralLabel || 'Rural';
        routeParts.push(
          `ghép "${sep}${uLbl}/${sep}${rLbl}" theo ${rfr.urbanLookupField || 'DenQuan'}`
        );
      }
      routeRule = routeParts.join(' · ');
    }

    const pf = finalConfig.pricingFormula;
    const wfName =
      pf?.weightField === 'MAX_TL_KL'
        ? 'MAX(TL thực tế, KL quy đổi)'
        : pf?.weightField || 'KLTinhCuoc';
    const stepTxt =
      (pf?.roundingStepKg ?? 1) === 0
        ? 'kg thực tế'
        : `làm tròn bậc ${pf?.roundingStepKg ?? 1}kg`;
    const modeTxt =
      pf?.mode === 'base_plus_excess'
        ? `phí nền + vượt mỗi ${pf.roundingStepKg || 1}kg (mốc >${pf.baseMinKg || 0}kg)`
        : pf?.mode === 'total_times_rate'
          ? 'Tổng kg × Đơn giá khung'
          : pf?.mode === 'flat_bracket'
            ? 'Trọn gói theo khung cân nặng'
            : 'Cộng dồn nhiều nấc';
    const weightRule = `${wfName} (${pf?.weightUnit === 'kg' ? 'kg' : 'g → kg'}) · ${stepTxt} · ${modeTxt}`;

    const bracketsLabel = (finalConfig.weightBrackets || []).map((b) => b.label).join(' | ');
    const priceRule = `Dò Tuyến trên "${mapping.priceSheet || 'Price'}" (${finalConfig.prices.length} tuyến) · ${finalConfig.weightBrackets?.length || 0} khung: ${bracketsLabel || '—'}`;

    return { routeRule, weightRule, priceRule };
  };

  const learnedRuleSummary = buildLearnedRuleSummary();

  finalConfig.learnedMeta = {
    sourceFileName: fileName,
    sheetMapping: {
      bkSheet: mapping.bkSheet || undefined,
      dataBiSheet: mapping.dataBiSheet || undefined,
      priceSheet: mapping.priceSheet || undefined,
      routeSheet: mapping.routeSheet || undefined,
      zoneSheet: mapping.zoneSheet || undefined,
    },
    sampleTotal: verification.sampleTotal,
    sampleExactMatch: verification.sampleExactMatch,
    routeMatchCount: verification.sampleRouteMatch,
    feeMatchCount: verification.sampleFeeOnlyMatch,
    verified100Pct:
      verification.sampleTotal > 0 && verification.sampleExactMatch === verification.sampleTotal,
    routeStructure,
    routeMatrixOrientation:
      routeStructure === 'matrix_2d' ? calibrated.orientationUsed : undefined,
    ...(skippedVerifyFields.length > 0 ? { skippedVerifyFields } : {}),
    ...(selectedColumnSummary.length > 0 ? { selectedColumnSummary } : {}),
    learnedRuleSummary,
    warnings: questionsForUser,
    importedAt: new Date().toISOString(),
  };

  return {
    config: finalConfig,
    sampleRows: mergedSamples,
    sampleTotal: verification.sampleTotal,
    sampleExactMatch: verification.sampleExactMatch,
    sampleFeeOnlyMatch: verification.sampleFeeOnlyMatch,
    sampleRouteTotal: verification.sampleRouteTotal,
    sampleRouteMatch: verification.sampleRouteMatch,
    sampleZoneTotal: verification.sampleZoneTotal,
    sampleZoneMatch: verification.sampleZoneMatch,
    sampleSurchargeMatch: verification.sampleSurchargeMatch,
    mismatches: verification.mismatches,
    matchedSamples: verification.samples,
    learnedNotes,
    questionsForUser,
    routeStructure,
    matrixOrientations,
    detectedFormulaColumns: dataBiLearn.detectedFormulaColumns,
    dataBiDiagnostic: dataBiLearn.diagnostic,
    learnedRuleSummary,
    formulaSamples: combinedFormulas,
  };
}
