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
  PricingFormulaConfig,
  RawOrderRow,
  RoutingMode,
  WeightBracket,
  WeightRoundingStep,
} from '../types/billing';
import { calculateOrderCharges } from './pricingEngine';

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
}

export interface SampleVerificationMismatch {
  maDH: string;
  routeLearned: string;
  routeInFile: string;
  weightGrams: number;
  phiGiaoLearned: number;
  phiGiaoInFile: number;
  tongCuocLearned: number;
  tongCuocInFile: number;
  diff: number;
}

export interface LearnedTariffAnalysis {
  config: CustomerConfig;
  sampleRows: (RawOrderRow & { _fileVSVX?: number })[];
  sampleTotal: number;
  sampleExactMatch: number;
  sampleFeeOnlyMatch: number;
  mismatches: SampleVerificationMismatch[];
  learnedNotes: string[];
  questionsForUser: string[];
  formulaSamples: {
    routeFormula?: string;
    deliveryFormula?: string;
    vsvxFormula?: string;
    returnFormula?: string;
    insuranceFormula?: string;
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
  c: number
): unknown {
  const cell = readCellObj(ws, dense, r, c);
  if (!cell) return '';
  if (cell.v !== undefined && cell.v !== null) return cell.v;
  if (cell.w !== undefined && cell.w !== null) return cell.w;
  return '';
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
    for (let r = 0; r < Math.min(dense.length, 250); r++) {
      if (dense[r] && dense[r].length - 1 > maxCol) {
        maxCol = dense[r].length - 1;
      }
    }
  }
  return { maxRow: Math.max(0, maxRow), maxCol: Math.min(Math.max(0, maxCol), 120) };
}

function collectSampleHeadersAndFormulas(ws: XLSX.WorkSheet): {
  rowCount: number;
  colCount: number;
  headers: string[];
  hasFormulas: boolean;
  sampleFormulas: string[];
} {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  let bestHeaders: string[] = [];
  let bestScore = -1;
  const sampleFormulas: string[] = [];

  const scanRows = Math.min(maxRow, 45);
  for (let r = 0; r <= scanRows; r++) {
    const rowStrs: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const cell = readCellObj(ws, dense, r, c);
      if (cell?.f && sampleFormulas.length < 6) {
        sampleFormulas.push(`${XLSX.utils.encode_col(c)}${r + 1}: =${cell.f}`);
      }
      const val = cell?.v ?? cell?.w ?? '';
      const s = String(val).trim();
      if (s) rowStrs.push(s);
    }
    const score = rowStrs.filter((s) => isNaN(Number(s))).length;
    if (rowStrs.length >= 2 && score > bestScore) {
      bestScore = score;
      bestHeaders = rowStrs;
    }
  }

  return {
    rowCount: maxRow + 1,
    colCount: maxCol + 1,
    headers: bestHeaders.slice(0, 16),
    hasFormulas: sampleFormulas.length > 0,
    sampleFormulas,
  };
}

export function inspectTariffWorkbook(buffer: ArrayBuffer, fileName: string): WorkbookInspection {
  const data = new Uint8Array(buffer);
  const wb = XLSX.read(data, {
    type: 'array',
    dense: true,
    cellFormula: true,
    cellStyles: false,
    cellHTML: false,
    cellNF: false,
  });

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
    const headerToks = stats.headers.map(normToken);
    const joinedHeaders = headerToks.join(' ');

    let suggestedRole: SheetRole = 'ignore';
    let confidence: SheetSummary['confidence'] = 'low';
    let reason = 'Sheet phụ hoặc chưa nhận diện vai trò tự động';

    const hasOrderCols =
      joinedHeaders.includes('madh') ||
      joinedHeaders.includes('kltinhcuoc') ||
      joinedHeaders.includes('phigiaohang') ||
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
      reason = 'Khớp tên sheet Bảng Kê (BK)';
    } else if (/databi|doisoat|raw|data/.test(nameTok) && (hasOrderCols || joinedHeaders.includes('makh'))) {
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
      reason = 'Khớp tên sheet Tuyến (Route)';
    } else if (/zone|vung|phanvung/.test(nameTok)) {
      suggestedRole = 'zone';
      confidence = 'high';
      reason = 'Khớp tên sheet Phân Vùng (Zone)';
    } else if (hasOrderCols && stats.hasFormulas) {
      suggestedRole = 'data_bi';
      confidence = 'medium';
      reason = 'Phát hiện cột đơn hàng kèm công thức tính cước';
    } else if (
      stats.colCount >= 2 &&
      stats.colCount <= 6 &&
      (joinedHeaders.includes('tinh') || joinedHeaders.includes('vung')) &&
      joinedHeaders.includes('tuyen')
    ) {
      suggestedRole = 'route';
      confidence = 'medium';
      reason = 'Phát hiện bảng tra cặp Tỉnh/Vùng → Tuyến';
    } else if (
      stats.colCount >= 2 &&
      stats.colCount <= 4 &&
      joinedHeaders.includes('tinh') &&
      joinedHeaders.includes('vung')
    ) {
      suggestedRole = 'zone';
      confidence = 'medium';
      reason = 'Phát hiện bảng ánh xạ Tỉnh → Vùng';
    } else if (
      stats.headers.some((h) => /min|kg|<=|>=|trên|dưới/i.test(h)) &&
      (joinedHeaders.includes('tuyen') || joinedHeaders.includes('loaihinh') || joinedHeaders.includes('route'))
    ) {
      suggestedRole = 'price';
      confidence = 'medium';
      reason = 'Phát hiện bảng đơn giá theo tuyến & khung cân nặng';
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
  };
}

function parseNumberTokens(text: string): number[] {
  const matches = text.replace(/,/g, '.').match(/\d+(?:\.\d+)?/g);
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

  // Ignore purely descriptive / non-bracket columns
  if (
    /^(tuyến|tuyen|mã tuyến|mô tả|diễn giải|loại hình|khu vực|route|stt|ghi chú)$/i.test(lower)
  ) {
    return null;
  }

  const nums = parseNumberTokens(header);
  const id = `b_${colIndex}_${normToken(header).slice(0, 14) || 'col'}`;

  // "Mỗi kg tiếp theo" / "Vượt mốc"
  if (nums.length === 0 && /(tiếp theo|vượt|phát sinh|per\s*kg|đơn giá)/i.test(lower)) {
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
    (!prevBracket && nums.length === 1 && !/^(>|>=|≥|trên|từ)\s*/i.test(lower))
  ) {
    const upper = nums[nums.length - 1];
    const isStrictLess = /(dưới|<)(?!=)/i.test(lower) && !/<=|≤|min/i.test(lower);
    return {
      id,
      label: header,
      minKg: 0,
      maxKg: upper,
      maxInclusive: !isStrictLess,
      rateType: 'flat',
    };
  }

  // Open upper bound: "Trên 300kg", ">= 300kg", "> 300kg", "Từ 300kg trở lên", "300kg+"
  if (
    nums.length === 1 &&
    (/trên|trở lên|\+|>=|≥|>/i.test(lower) || /^từ\s*\d/i.test(lower))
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

  // Range: "20kg - 100kg", "100kg - dưới 300kg", "Từ 5 đến 20kg"
  if (nums.length >= 2) {
    const low = nums[0];
    const high = nums[1];
    const isStrictLess = /dưới|</i.test(lower) && !/<=|≤/i.test(lower);
    return {
      id,
      label: header,
      minKg: low,
      maxKg: high,
      maxInclusive: !isStrictLess,
      rateType: 'per_kg',
    };
  }

  // Fallback single number column
  return {
    id,
    label: header,
    minKg: prevBracket?.maxKg ?? 0,
    maxKg: nums[0],
    maxInclusive: true,
    rateType: prevBracket ? 'per_kg' : 'flat',
  };
}

function parsePriceSheet(ws: XLSX.WorkSheet): {
  brackets: WeightBracket[];
  prices: PriceTier[];
  warnings: string[];
} {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const warnings: string[] = [];

  let headerRow = -1;
  let routeCol = -1;
  let descCol = -1;
  let bracketCols: { colIdx: number; bracket: WeightBracket }[] = [];

  for (let r = 0; r <= Math.min(maxRow, 30); r++) {
    let candidateRouteCol = -1;
    let candidateDescCol = -1;
    const candidateBrackets: { colIdx: number; bracket: WeightBracket }[] = [];

    for (let c = 0; c <= maxCol; c++) {
      const rawText = String(readCellVal(ws, dense, r, c) ?? '').trim();
      if (!rawText) continue;
      const tok = normToken(rawText);

      if (
        candidateRouteCol === -1 &&
        (tok === 'tuyen' ||
          tok === 'matuyen' ||
          tok === 'route' ||
          tok === 'loaihinh' ||
          tok === 'khuvuc' ||
          tok.includes('trongluong'))
      ) {
        candidateRouteCol = c;
        continue;
      }
      if (
        candidateDescCol === -1 &&
        (tok === 'motatuyen' || tok === 'mota' || tok === 'diengiai' || tok === 'tentuyen')
      ) {
        candidateDescCol = c;
        continue;
      }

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
      // If route column wasn't explicitly named, assume column 0 or leftmost text column before brackets
      if (candidateRouteCol === -1) {
        const firstBracketCol = candidateBrackets[0].colIdx;
        if (firstBracketCol > 0) candidateRouteCol = 0;
      }
      if (candidateRouteCol !== -1) {
        headerRow = r;
        routeCol = candidateRouteCol;
        descCol = candidateDescCol;
        bracketCols = candidateBrackets;
        break;
      }
    }
  }

  if (headerRow === -1 || bracketCols.length === 0) {
    warnings.push('Không tìm thấy cấu trúc cột khung cân nặng rõ ràng trong sheet Price.');
    return { brackets: [], prices: [], warnings };
  }

  const brackets = bracketCols.map((b) => b.bracket);
  const prices: PriceTier[] = [];

  for (let r = headerRow + 1; r <= maxRow; r++) {
    const code = String(readCellVal(ws, dense, r, routeCol) ?? '').trim();
    if (!code) continue;
    if (/^(ghi chú|lưu ý|note|tổng)/i.test(code)) continue;

    const name = descCol !== -1 ? String(readCellVal(ws, dense, r, descCol) ?? '').trim() : code;
    const bracketPrices: Record<string, number> = {};
    let hasAnyNumeric = false;

    for (const bc of bracketCols) {
      const rawNum = readCellVal(ws, dense, r, bc.colIdx);
      const cleaned =
        typeof rawNum === 'number'
          ? rawNum
          : Number(String(rawNum ?? '').replace(/[^\d.-]/g, '')) || 0;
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

  if (prices.length === 0) {
    warnings.push('Tìm thấy tiêu đề khung cân nặng nhưng không đọc được dòng đơn giá nào.');
  } else if (brackets.length >= 2) {
    // Refine rateType heuristic: if first bracket values are >= 15,000 and second bracket < 15,000, first is flat
    const firstAvg =
      prices.reduce((s, p) => s + (p.bracketPrices?.[brackets[0].id] || 0), 0) / prices.length;
    const secondAvg =
      prices.reduce((s, p) => s + (p.bracketPrices?.[brackets[1].id] || 0), 0) / prices.length;
    if (firstAvg >= 15000 && secondAvg > 0 && secondAvg < 15000) {
      brackets[0].rateType = 'flat';
    }
  }

  return { brackets, prices, warnings };
}

function parseZoneSheet(ws: XLSX.WorkSheet): {
  zoneMap: [string, string][];
  warnings: string[];
} {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const warnings: string[] = [];

  let headerRow = 0;
  let provinceCol = 0;
  let zoneCol = 1;

  for (let r = 0; r <= Math.min(maxRow, 20); r++) {
    let pCol = -1;
    let zCol = -1;
    for (let c = 0; c <= Math.min(maxCol, 15); c++) {
      const tok = normToken(readCellVal(ws, dense, r, c));
      if (!tok) continue;
      if (pCol === -1 && (tok.includes('tinh') || tok.includes('province') || tok.includes('thanhpho'))) {
        pCol = c;
      } else if (zCol === -1 && (tok.includes('vung') || tok.includes('zone') || tok.includes('khuvuc'))) {
        zCol = c;
      }
    }
    if (pCol !== -1 && zCol !== -1) {
      headerRow = r;
      provinceCol = pCol;
      zoneCol = zCol;
      break;
    }
  }

  const zoneMap: [string, string][] = [];
  for (let r = headerRow + 1; r <= maxRow; r++) {
    const prov = String(readCellVal(ws, dense, r, provinceCol) ?? '').trim();
    const zone = String(readCellVal(ws, dense, r, zoneCol) ?? '').trim();
    if (prov && zone) {
      zoneMap.push([prov, zone]);
    }
  }

  if (zoneMap.length === 0) {
    warnings.push('Không đọc được cặp Tỉnh → Vùng trong sheet Zone.');
  }

  return { zoneMap, warnings };
}

function parseRouteSheet(
  ws: XLSX.WorkSheet,
  zoneMap: [string, string][]
): {
  routes: [string, string, string][];
  detectedMode: RoutingMode;
  warnings: string[];
} {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const warnings: string[] = [];

  let headerRow = 0;
  let fromCol = 0;
  let toCol = 1;
  let routeCol = 2;
  let explicitZoneHeader = false;

  for (let r = 0; r <= Math.min(maxRow, 20); r++) {
    let fCol = -1;
    let tCol = -1;
    let rCol = -1;
    let sawVung = false;

    for (let c = 0; c <= Math.min(maxCol, 15); c++) {
      const tok = normToken(readCellVal(ws, dense, r, c));
      if (!tok) continue;
      if (
        fCol === -1 &&
        (tok.includes('vungdi') ||
          tok.includes('tutinh') ||
          tok.includes('noidi') ||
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
          tok.includes('to') ||
          tok === 'den')
      ) {
        tCol = c;
        if (tok.includes('vung')) sawVung = true;
      } else if (
        rCol === -1 &&
        (tok === 'tuyen' || tok === 'route' || tok === 'matuyen' || tok === 'loaihinh')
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
  const zoneSet = new Set(zoneMap.map((z) => z[1].trim().toLowerCase()));
  let zoneValueHits = 0;

  for (let r = headerRow + 1; r <= maxRow; r++) {
    const fromVal = String(readCellVal(ws, dense, r, fromCol) ?? '').trim();
    const toVal = String(readCellVal(ws, dense, r, toCol) ?? '').trim();
    const routeVal = String(readCellVal(ws, dense, r, routeCol) ?? '').trim();
    if (!fromVal || !toVal || !routeVal) continue;
    routes.push([fromVal, toVal, routeVal]);
    if (
      zoneSet.has(fromVal.toLowerCase()) ||
      zoneSet.has(toVal.toLowerCase()) ||
      /^vùng\s*\d+/i.test(fromVal)
    ) {
      zoneValueHits++;
    }
  }

  const detectedMode: RoutingMode =
    explicitZoneHeader || zoneMap.length > 0 || zoneValueHits > Math.min(3, routes.length / 3)
      ? 'zone'
      : 'direct';

  if (routes.length === 0) {
    warnings.push('Không đọc được bảng tra tuyến (Từ → Đến → Tuyến) trong sheet Route.');
  }

  return { routes, detectedMode, warnings };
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
  bkSampleRows: RawOrderRow[];
} {
  let maKH = '';
  let shortName = '';
  let legalName = '';
  let address = '';
  let taxCode = '';
  let contact = '';
  let vatPct = 8;
  const bkSampleRows: RawOrderRow[] = [];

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

    // Scan top 25 rows for customer metadata labels & VAT formula
    let tableHeaderRow = -1;
    const colMap = new Map<string, number>();

    for (let r = 0; r <= Math.min(maxRow, 30); r++) {
      let rowHits = 0;
      const rowCols = new Map<string, number>();

      for (let c = 0; c <= Math.min(maxCol, 45); c++) {
        const cell = readCellObj(wsBk, dense, r, c);
        const text = String(cell?.v ?? cell?.w ?? '').trim();
        if (!text) continue;
        const lower = text.toLowerCase();

        if (r < 20) {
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

        const tok = normToken(text);
        if (tok === 'madh') {
          rowCols.set('MaDH', c);
          rowHits++;
        } else if (tok === 'makh') {
          rowCols.set('MaKH', c);
          rowHits++;
        } else if (tok === 'tenkh') {
          rowCols.set('TenKH', c);
          rowHits++;
        } else if (tok === 'tuyen') {
          rowCols.set('Tuyen', c);
          rowHits++;
        } else if (tok === 'tuquan') {
          rowCols.set('TuQuan', c);
        } else if (tok === 'denquan') {
          rowCols.set('DenQuan', c);
        } else if (tok === 'tutinh') {
          rowCols.set('TuTinh', c);
        } else if (tok === 'dentinh') {
          rowCols.set('DenTinh', c);
        } else if (tok === 'trangthai') {
          rowCols.set('TrangThai', c);
        } else if (tok === 'kltinhcuoc') {
          rowCols.set('KLTinhCuoc', c);
          rowHits++;
        } else if (tok === 'giatrikhaigia') {
          rowCols.set('GiaTriKhaiGia', c);
        } else if (tok === 'phidvkhaigia' || tok === 'phidvkhiagia') {
          rowCols.set('PhiDVKhiaGia', c);
        } else if (tok === 'phigiaohang') {
          rowCols.set('PhiGiaoHang', c);
          rowHits++;
        } else if (tok === 'phitrahang') {
          rowCols.set('PhiTraHang', c);
        } else if (tok === 'phivungsauvungxa' || tok === 'phivsvx') {
          rowCols.set('PhiVSVX', c);
        } else if (tok === 'tongcuoc') {
          rowCols.set('TongCuoc', c);
          rowHits++;
        }
      }

      if (tableHeaderRow === -1 && rowHits >= 3) {
        tableHeaderRow = r;
        rowCols.forEach((colIdx, k) => colMap.set(k, colIdx));
        break;
      }
    }

    if (tableHeaderRow !== -1) {
      for (let r = tableHeaderRow + 1; r <= Math.min(maxRow, tableHeaderRow + 300); r++) {
        const maDHVal = colMap.has('MaDH')
          ? String(readCellVal(wsBk, dense, r, colMap.get('MaDH')!) ?? '').trim()
          : '';
        if (!maDHVal) continue;

        const rowMaKH = colMap.has('MaKH')
          ? String(readCellVal(wsBk, dense, r, colMap.get('MaKH')!) ?? '').trim()
          : '';
        const rowTenKH = colMap.has('TenKH')
          ? String(readCellVal(wsBk, dense, r, colMap.get('TenKH')!) ?? '').trim()
          : '';
        if (!maKH && rowMaKH) maKH = rowMaKH;
        if (!shortName && rowTenKH) shortName = rowTenKH;

        const num = (k: string) =>
          colMap.has(k) ? Number(readCellVal(wsBk, dense, r, colMap.get(k)!)) || 0 : 0;
        const str = (k: string) =>
          colMap.has(k) ? String(readCellVal(wsBk, dense, r, colMap.get(k)!) ?? '').trim() : '';

        bkSampleRows.push({
          MaKH: rowMaKH || maKH,
          TenKH: rowTenKH || shortName,
          MaDH: maDHVal,
          TuQuan: str('TuQuan'),
          DenQuan: str('DenQuan'),
          TuTinh: str('TuTinh'),
          DenTinh: str('DenTinh'),
          TrangThai: str('TrangThai'),
          KLTinhCuoc: num('KLTinhCuoc'),
          GiaTriKhaiGia: num('GiaTriKhaiGia'),
          PhiGiaoHang: num('PhiGiaoHang'),
          PhiTraHang: num('PhiTraHang'),
          PhiDVKhiaGia: num('PhiDVKhiaGia'),
          TongCuoc: num('TongCuoc'),
          Tuyen: str('Tuyen'),
          _fileVSVX: num('PhiVSVX'),
        } as RawOrderRow & { _fileVSVX?: number });
      }
    }
  }

  // Filename fallback e.g. "5552098 - Icon Denim_Bang tinh..."
  const mFile = fileName.match(/^(\d{4,10})\s*[-–_]\s*([^_.\n]+)/);
  if (mFile) {
    if (!maKH) maKH = mFile[1].trim();
    if (!shortName) shortName = mFile[2].trim();
  }
  if (!shortName) {
    shortName = fileName.replace(/\.[^.]+$/, '');
  }

  return { maKH, shortName, legalName, address, taxCode, contact, vatPct, bkSampleRows };
}

interface DataBiFormulaLearning {
  sampleRows: (RawOrderRow & { _fileVSVX?: number })[];
  detectedMaKH?: string;
  detectedShortName?: string;
  zoneSourceField: 'quan_then_tinh' | 'tinh_only';
  weightField: 'KLTinhCuoc' | 'TLThucTe' | 'KLQuyDoi';
  detectedFormulaMode?: BracketCalculationMode;
  detectedRoundingStep?: WeightRoundingStep;
  detectedBaseMinKg?: number;
  vsvxPct?: number;
  vsvxKeywords?: string[];
  returnPct?: number;
  returnStatuses?: string[];
  insPct?: number;
  insThreshold?: number;
  formulaSamples: LearnedTariffAnalysis['formulaSamples'];
  notes: string[];
}

function learnFromDataBiSheet(ws: XLSX.WorkSheet): DataBiFormulaLearning {
  const dense = getDense(ws);
  const { maxRow, maxCol } = getSheetDimensions(ws, dense);
  const notes: string[] = [];

  // Map header row in data bi
  let headerRow = -1;
  const colByKey = new Map<string, number>();
  const colLetterToKey = new Map<string, string>();

  const aliasMap: Record<string, string> = {
    makh: 'MaKH',
    tenkh: 'TenKH',
    madh: 'MaDH',
    madhshop: 'MaDHShop',
    tuquan: 'TuQuan',
    denquan: 'DenQuan',
    tutinh: 'TuTinh',
    dentinh: 'DenTinh',
    trangthai: 'TrangThai',
    tlthucte: 'TLThucTe',
    klquydoi: 'KLQuyDoi',
    kltinhcuoc: 'KLTinhCuoc',
    giatrikhaigia: 'GiaTriKhaiGia',
    tuyen: 'Tuyen',
    phigiaohang: 'PhiGiaoHang',
    cuocvc: 'PhiGiaoHang',
    cuocchinh: 'PhiGiaoHang',
    phitrahang: 'PhiTraHang',
    phivungsauvungxa: 'PhiVSVX',
    phivsvx: 'PhiVSVX',
    vsvx: 'PhiVSVX',
    phidvkhaigia: 'PhiDVKhiaGia',
    phidvkhiagia: 'PhiDVKhiaGia',
    phikhaigia: 'PhiDVKhiaGia',
    tongcuoc: 'TongCuoc',
    tongcuocbk: 'TongCuoc',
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

  for (let r = 0; r <= Math.min(maxRow, 30); r++) {
    const tempMap = new Map<string, number>();
    const tempLetter = new Map<string, string>();
    for (let c = 0; c <= maxCol; c++) {
      const txt = String(readCellVal(ws, dense, r, c) ?? '').trim();
      if (!txt) continue;
      const canonical = aliasMap[normToken(txt)];
      if (canonical && !tempMap.has(canonical)) {
        tempMap.set(canonical, c);
        tempLetter.set(XLSX.utils.encode_col(c), canonical);
      }
    }
    if (tempMap.has('MaDH') || tempMap.has('PhiGiaoHang') || tempMap.has('KLTinhCuoc')) {
      headerRow = r;
      tempMap.forEach((v, k) => colByKey.set(k, v));
      tempLetter.forEach((v, k) => colLetterToKey.set(k, v));
      break;
    }
  }

  const sampleRows: (RawOrderRow & { _fileVSVX?: number })[] = [];
  const formulaSamples: LearnedTariffAnalysis['formulaSamples'] = {};
  let detectedMaKH = '';
  let detectedShortName = '';
  let zoneSourceField: 'quan_then_tinh' | 'tinh_only' = 'quan_then_tinh';
  let weightField: 'KLTinhCuoc' | 'TLThucTe' | 'KLQuyDoi' = 'KLTinhCuoc';
  let detectedFormulaMode: BracketCalculationMode | undefined;
  let detectedRoundingStep: WeightRoundingStep | undefined;
  let detectedBaseMinKg: number | undefined;
  let vsvxPct: number | undefined;
  const vsvxKeywordSet = new Set<string>();
  let returnPct: number | undefined;
  const returnStatusSet = new Set<string>();
  let insPct: number | undefined;
  let insThreshold: number | undefined;

  if (headerRow === -1) {
    return {
      sampleRows,
      zoneSourceField,
      weightField,
      formulaSamples,
      notes: ['Không tìm thấy bảng dữ liệu chuẩn trong sheet Data BI.'],
    };
  }

  // Inspect formulas from top 40 populated rows
  const inspectFormulaCol = (key: string): string => {
    const c = colByKey.get(key);
    if (c === undefined) return '';
    for (let r = headerRow + 1; r <= Math.min(maxRow, headerRow + 40); r++) {
      const cell = readCellObj(ws, dense, r, c);
      if (cell?.f) return cell.f;
    }
    return '';
  };

  const routeFormula = inspectFormulaCol('Tuyen');
  const deliveryFormula = inspectFormulaCol('PhiGiaoHang');
  const vsvxFormula = inspectFormulaCol('PhiVSVX');
  const returnFormula = inspectFormulaCol('PhiTraHang');
  const insFormula = inspectFormulaCol('PhiDVKhiaGia');

  if (routeFormula) formulaSamples.routeFormula = `=${routeFormula}`;
  if (deliveryFormula) formulaSamples.deliveryFormula = `=${deliveryFormula}`;
  if (vsvxFormula) formulaSamples.vsvxFormula = `=${vsvxFormula}`;
  if (returnFormula) formulaSamples.returnFormula = `=${returnFormula}`;
  if (insFormula) formulaSamples.insuranceFormula = `=${insFormula}`;

  // Helper to check which column key a formula references
  const referencesColKey = (formula: string, key: string): boolean => {
    for (const [colLetter, k] of colLetterToKey.entries()) {
      if (k === key) {
        const re = new RegExp(`\\$?${colLetter}\\$?\\d+`, 'i');
        if (re.test(formula)) return true;
      }
    }
    return false;
  };

  if (routeFormula) {
    if (referencesColKey(routeFormula, 'TuQuan') || referencesColKey(routeFormula, 'DenQuan')) {
      zoneSourceField = 'quan_then_tinh';
      notes.push('Công thức Tuyến trong Data BI tra cứu từ Từ Quận / Đến Quận.');
    } else if (referencesColKey(routeFormula, 'TuTinh') || referencesColKey(routeFormula, 'DenTinh')) {
      zoneSourceField = 'tinh_only';
      notes.push('Công thức Tuyến trong Data BI tra cứu trực tiếp từ Từ Tỉnh / Đến Tỉnh.');
    }
  }

  if (deliveryFormula) {
    if (referencesColKey(deliveryFormula, 'TLThucTe') && !referencesColKey(deliveryFormula, 'KLTinhCuoc')) {
      weightField = 'TLThucTe';
    } else if (
      referencesColKey(deliveryFormula, 'KLQuyDoi') &&
      !referencesColKey(deliveryFormula, 'KLTinhCuoc')
    ) {
      weightField = 'KLQuyDoi';
    }

    // Rounding step detection from Excel formula
    if (/\/\s*500\b|CEILING\([^,]+,\s*0\.5\)|ROUNDUP\([^)]*\*\s*2\s*,\s*0\)\s*\/\s*2/i.test(deliveryFormula)) {
      detectedRoundingStep = 0.5;
      notes.push('Phát hiện công thức làm tròn bậc 0.5kg trong Data BI.');
    } else if (/ROUNDUP\(|CEILING\(/i.test(deliveryFormula)) {
      detectedRoundingStep = 1;
      notes.push('Phát hiện công thức làm tròn lên 1kg (ROUNDUP/CEILING) trong Data BI.');
    } else if (/\/\s*1000\b/.test(deliveryFormula)) {
      detectedRoundingStep = 0;
    }

    // Base + excess vs total * rate vs flat bracket
    const minusExcessMatch = deliveryFormula.match(/-\s*(\d+(?:\.\d+)?)\s*\)/);
    if (
      /(\+|SUM\().*(ROUNDUP|CEILING|\/1000|\/500)/i.test(deliveryFormula) &&
      minusExcessMatch
    ) {
      detectedFormulaMode = 'base_plus_excess';
      const rawSub = Number(minusExcessMatch[1]);
      detectedBaseMinKg = rawSub >= 1000 ? rawSub / 1000 : rawSub;
      notes.push(
        `Phát hiện công thức cộng phần vượt mốc ${detectedBaseMinKg}kg + phí Min.`
      );
    } else if (/\*\s*(VLOOKUP|INDEX|IFS|IF)\(/i.test(deliveryFormula) || /(VLOOKUP|INDEX)\([^)]+\)\s*\*/i.test(deliveryFormula)) {
      detectedFormulaMode = 'total_times_rate';
      notes.push('Phát hiện công thức lấy Tổng khối lượng × Đơn giá khung.');
    } else if (/^(IF|IFS|VLOOKUP|INDEX)\(/i.test(deliveryFormula.trim())) {
      // Could be flat bracket or conditional, verified empirically below
      detectedFormulaMode = 'flat_bracket';
    }
  }

  // Learn VSVX keywords & % from formula
  if (vsvxFormula) {
    const pctMatches = vsvxFormula.match(/\*\s*(\d+(?:\.\d+)?%|0?\.\d+)/g);
    if (pctMatches && pctMatches.length > 0) {
      const rawToken = pctMatches[0].replace('*', '').trim();
      vsvxPct = rawToken.endsWith('%') ? parseFloat(rawToken) : parseFloat(rawToken) * 100;
    }
    const quotedRe = /"([^"]+)"/g;
    let qm: RegExpExecArray | null;
    while ((qm = quotedRe.exec(vsvxFormula)) !== null) {
      const token = qm[1].trim();
      if (token && token.length >= 2 && !/^(0|true|false)$/i.test(token)) {
        vsvxKeywordSet.add(token);
      }
    }
  }

  // Learn Return fee % & status from formula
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

  // Learn Insurance % & threshold from formula
  if (insFormula) {
    const threshM = insFormula.match(/>\s*=?\s*(\d+(?:\.\d+)?)/);
    if (threshM) insThreshold = Number(threshM[1]);
    const rateM = insFormula.match(/\*\s*(\d+(?:\.\d+)?%|0?\.\d+)/);
    if (rateM) {
      const rawToken = rateM[1].trim();
      insPct = rawToken.endsWith('%') ? parseFloat(rawToken) : parseFloat(rawToken) * 100;
    }
  }

  // Collect up to 250 sample rows for empirical verification + empirical fallback learning
  const empVsvxRatios: number[] = [];
  const empReturnRatios: number[] = [];
  const empInsRatios: number[] = [];
  let minNonZeroInsVal = Infinity;

  for (let r = headerRow + 1; r <= Math.min(maxRow, headerRow + 250); r++) {
    const getStr = (k: string) => {
      const c = colByKey.get(k);
      return c !== undefined ? String(readCellVal(ws, dense, r, c) ?? '').trim() : '';
    };
    const getNum = (k: string) => {
      const c = colByKey.get(k);
      if (c === undefined) return 0;
      const v = readCellVal(ws, dense, r, c);
      return typeof v === 'number' ? v : Number(String(v ?? '').replace(/,/g, '')) || 0;
    };

    const maDH = getStr('MaDH') || getStr('MaDHShop');
    const kl = getNum(weightField) || getNum('KLTinhCuoc');
    const phiGiao = getNum('PhiGiaoHang');
    if (!maDH && kl === 0 && phiGiao === 0) continue;

    const rMaKH = getStr('MaKH');
    const rTenKH = getStr('TenKH');
    if (!detectedMaKH && rMaKH) detectedMaKH = rMaKH;
    if (!detectedShortName && rTenKH) detectedShortName = rTenKH;

    const phiVSVX = getNum('PhiVSVX');
    const phiTraHang = getNum('PhiTraHang');
    const giaTriKG = getNum('GiaTriKhaiGia');
    const phiKG = getNum('PhiDVKhiaGia');
    const trangThai = getStr('TrangThai');

    if (phiGiao > 0 && phiVSVX > 0) {
      empVsvxRatios.push(Math.round((phiVSVX / phiGiao) * 100));
    }
    if (phiGiao > 0 && phiTraHang > 0) {
      empReturnRatios.push(Math.round((phiTraHang / phiGiao) * 100));
      if (trangThai) returnStatusSet.add(trangThai);
    }
    if (giaTriKG > 0 && phiKG > 0) {
      empInsRatios.push(Number(((phiKG / giaTriKG) * 100).toFixed(2)));
      if (giaTriKG < minNonZeroInsVal) minNonZeroInsVal = giaTriKG;
    }

    sampleRows.push({
      MaKH: rMaKH,
      TenKH: rTenKH,
      MaDH: maDH || `ROW-${r + 1}`,
      MaDHShop: getStr('MaDHShop'),
      TuQuan: getStr('TuQuan'),
      DenQuan: getStr('DenQuan'),
      TuTinh: getStr('TuTinh'),
      DenTinh: getStr('DenTinh'),
      TrangThai: trangThai,
      TLThucTe: getNum('TLThucTe'),
      KLQuyDoi: getNum('KLQuyDoi'),
      KLTinhCuoc: getNum('KLTinhCuoc') || kl,
      GiaTriKhaiGia: giaTriKG,
      PhiGiaoHang: phiGiao,
      PhiTraHang: phiTraHang,
      PhiDVKhiaGia: phiKG,
      PhiGT1P: getNum('PhiGT1P'),
      PhiGiaoLai: getNum('PhiGiaoLai'),
      PhiDropOffStation: getNum('PhiDropOffStation'),
      PhiPickUpStation: getNum('PhiPickUpStation'),
      PhiThuHo: getNum('PhiThuHo'),
      PhiThuHoiChungTu: getNum('PhiThuHoiChungTu'),
      PhiDongKiem: getNum('PhiDongKiem'),
      KhuyenMai: getNum('KhuyenMai'),
      MienCuoc: getNum('MienCuoc'),
      TongCuoc: getNum('TongCuoc'),
      Tuyen: getStr('Tuyen'),
      _fileVSVX: phiVSVX,
    });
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

  if (vsvxPct === undefined) vsvxPct = modeOf(empVsvxRatios) ?? 20;
  if (returnPct === undefined) returnPct = modeOf(empReturnRatios) ?? 50;
  if (insPct === undefined) insPct = modeOf(empInsRatios) ?? 0.15;
  if (insThreshold === undefined) {
    insThreshold = minNonZeroInsVal > 3000000 && minNonZeroInsVal < Infinity ? 3000000 : 0;
  }

  return {
    sampleRows,
    detectedMaKH: detectedMaKH || undefined,
    detectedShortName: detectedShortName || undefined,
    zoneSourceField,
    weightField,
    detectedFormulaMode,
    detectedRoundingStep,
    detectedBaseMinKg,
    vsvxPct,
    vsvxKeywords: vsvxKeywordSet.size > 0 ? Array.from(vsvxKeywordSet) : undefined,
    returnPct,
    returnStatuses: returnStatusSet.size > 0 ? Array.from(returnStatusSet) : undefined,
    insPct,
    insThreshold,
    formulaSamples,
    notes,
  };
}

function evaluateCandidateFormula(
  baseConfig: CustomerConfig,
  samples: (RawOrderRow & { _fileVSVX?: number })[],
  mode: BracketCalculationMode,
  step: WeightRoundingStep,
  baseMinKg?: number
): { exactTotal: number; exactFee: number } {
  const testCfg: CustomerConfig = {
    ...baseConfig,
    pricingMethod: 'dynamic_brackets',
    pricingFormula: {
      ...baseConfig.pricingFormula,
      mode,
      roundingStepKg: step,
      baseMinKg,
    },
  };
  let exactTotal = 0;
  let exactFee = 0;
  for (const row of samples) {
    const calc = calculateOrderCharges(row, testCfg);
    const fileFee = Number(row.PhiGiaoHang) || 0;
    const fileTotal = Number(row.TongCuoc) || 0;
    if (fileFee > 0 && Math.abs(calc.phiGiaoHang - fileFee) <= 1) exactFee++;
    if (fileTotal > 0 && Math.abs(calc.tongCuocBK - fileTotal) <= 2) exactTotal++;
  }
  return { exactTotal, exactFee };
}

export function verifyLearnedConfig(
  cfg: CustomerConfig,
  samples: (RawOrderRow & { _fileVSVX?: number })[]
): {
  sampleTotal: number;
  sampleExactMatch: number;
  sampleFeeOnlyMatch: number;
  mismatches: SampleVerificationMismatch[];
} {
  let sampleExactMatch = 0;
  let sampleFeeOnlyMatch = 0;
  const mismatches: SampleVerificationMismatch[] = [];
  let comparableCount = 0;

  for (const row of samples) {
    const fileTotal = Number(row.TongCuoc) || 0;
    const fileFee = Number(row.PhiGiaoHang) || 0;
    if (fileTotal === 0 && fileFee === 0) continue;
    comparableCount++;

    const calc = calculateOrderCharges(row, cfg);
    const feeMatches = fileFee === 0 || Math.abs(calc.phiGiaoHang - fileFee) <= 2;
    const totalMatches = fileTotal === 0 || Math.abs(calc.tongCuocBK - fileTotal) <= 2;

    if (feeMatches) sampleFeeOnlyMatch++;
    if (totalMatches) {
      sampleExactMatch++;
    } else if (mismatches.length < 15) {
      mismatches.push({
        maDH: String(row.MaDH || ''),
        routeLearned: calc.routeCode,
        routeInFile: String(row.Tuyen || ''),
        weightGrams: Number(row.KLTinhCuoc) || 0,
        phiGiaoLearned: calc.phiGiaoHang,
        phiGiaoInFile: fileFee,
        tongCuocLearned: calc.tongCuocBK,
        tongCuocInFile: fileTotal,
        diff: calc.tongCuocBK - fileTotal,
      });
    }
  }

  return {
    sampleTotal: comparableCount,
    sampleExactMatch,
    sampleFeeOnlyMatch,
    mismatches,
  };
}

export function learnTariffFromWorkbook(
  inspection: WorkbookInspection,
  mapping: SheetRoleMapping
): LearnedTariffAnalysis {
  const { workbook: wb, fileName } = inspection;
  const learnedNotes: string[] = [];
  const questionsForUser: string[] = [];

  // 1. Parse Customer metadata & BK sample orders
  const meta = extractCustomerInfoFromBKAndInfo(wb, mapping, fileName);

  // 2. Parse Zone & Route sheets
  let zoneMap: [string, string][] = STANDARD_ZONE_MAP;
  if (mapping.zoneSheet && wb.Sheets[mapping.zoneSheet]) {
    const zr = parseZoneSheet(wb.Sheets[mapping.zoneSheet]);
    if (zr.zoneMap.length > 0) {
      zoneMap = zr.zoneMap;
      learnedNotes.push(`Đã nạp ${zr.zoneMap.length} tỉnh/thành từ sheet "${mapping.zoneSheet}".`);
    }
    questionsForUser.push(...zr.warnings);
  }

  let routingMode: RoutingMode = mapping.zoneSheet ? 'zone' : 'direct';
  let directRoutes: [string, string, string][] = ICON_DENIM_DIRECT_ROUTES;
  let zoneRoutes: [string, string, string][] = STANDARD_ZONE_ROUTES;

  if (mapping.routeSheet && wb.Sheets[mapping.routeSheet]) {
    const rr = parseRouteSheet(wb.Sheets[mapping.routeSheet], mapping.zoneSheet ? zoneMap : []);
    routingMode = rr.detectedMode;
    if (rr.routes.length > 0) {
      if (rr.detectedMode === 'zone') {
        zoneRoutes = rr.routes;
        learnedNotes.push(
          `Đã nạp ${rr.routes.length} cặp tuyến theo Vùng từ sheet "${mapping.routeSheet}".`
        );
      } else {
        directRoutes = rr.routes;
        learnedNotes.push(
          `Đã nạp ${rr.routes.length} cặp Tỉnh trực tiếp từ sheet "${mapping.routeSheet}".`
        );
      }
    }
    questionsForUser.push(...rr.warnings);
  } else {
    questionsForUser.push(
      'Chưa chọn sheet Tuyến (Route). Hệ thống tạm dùng bảng tuyến mặc định.'
    );
  }

  // 3. Parse dynamic Price table
  let weightBrackets: WeightBracket[] = [];
  let prices: PriceTier[] = [];
  if (mapping.priceSheet && wb.Sheets[mapping.priceSheet]) {
    const pr = parsePriceSheet(wb.Sheets[mapping.priceSheet]);
    weightBrackets = pr.brackets;
    prices = pr.prices;
    if (pr.prices.length > 0) {
      learnedNotes.push(
        `Đã đọc ${pr.prices.length} tuyến và ${pr.brackets.length} khung cân nặng (${pr.brackets.map((b) => b.label).join(' | ')}) từ sheet "${mapping.priceSheet}".`
      );
    }
    questionsForUser.push(...pr.warnings);
  } else {
    questionsForUser.push('Chưa chọn sheet Đơn giá (Price) để đọc khung cân nặng và giá.');
  }

  // 4. Learn formulas & samples from data bi
  let dataBiLearn: DataBiFormulaLearning = {
    sampleRows: meta.bkSampleRows,
    zoneSourceField: 'quan_then_tinh',
    weightField: 'KLTinhCuoc',
    formulaSamples: {},
    notes: [],
  };

  if (mapping.dataBiSheet && wb.Sheets[mapping.dataBiSheet]) {
    dataBiLearn = learnFromDataBiSheet(wb.Sheets[mapping.dataBiSheet]);
    learnedNotes.push(...dataBiLearn.notes);
    if (dataBiLearn.sampleRows.length === 0 && meta.bkSampleRows.length > 0) {
      dataBiLearn.sampleRows = meta.bkSampleRows;
    }
  } else {
    questionsForUser.push(
      'Không có sheet "data bi" — bạn hãy xác nhận công thức tính phần vượt, làm tròn và phụ phí.'
    );
  }

  const maKH = (meta.maKH || dataBiLearn.detectedMaKH || '').trim();
  const shortName = (meta.shortName || dataBiLearn.detectedShortName || '').trim();
  if (!maKH) {
    questionsForUser.push('Chưa tự động tìm thấy Mã Khách Hàng (MaKH) — vui lòng nhập thủ công.');
  }

  // Determine default baseMinKg from last flat bracket
  const flatBrackets = weightBrackets.filter((b) => b.rateType === 'flat');
  const inferredBaseKg =
    dataBiLearn.detectedBaseMinKg ??
    (flatBrackets.length > 0 ? flatBrackets[flatBrackets.length - 1].maxKg ?? 20 : 20);

  let bestMode: BracketCalculationMode = dataBiLearn.detectedFormulaMode || 'base_plus_excess';
  let bestStep: WeightRoundingStep = dataBiLearn.detectedRoundingStep ?? 1;

  // Build provisional config
  const baseConfig: CustomerConfig = {
    maKH,
    shortName,
    legalName: meta.legalName,
    address: meta.address,
    taxCode: meta.taxCode,
    contact: meta.contact,
    routingMode,
    zoneSourceField: dataBiLearn.zoneSourceField,
    pricingMethod: 'dynamic_brackets',
    weightBrackets,
    pricingFormula: {
      mode: bestMode,
      roundingStepKg: bestStep,
      baseMinKg: inferredBaseKg,
      weightField: dataBiLearn.weightField,
      learnedFormulaPreview: dataBiLearn.formulaSamples.deliveryFormula,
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
      returnStatuses: dataBiLearn.returnStatuses,
    },
  };

  // Empirical calibration across formula candidates if sample orders exist
  const samples = dataBiLearn.sampleRows;
  if (samples.length > 0 && weightBrackets.length > 0 && prices.length > 0) {
    const candidateModes: BracketCalculationMode[] = [
      bestMode,
      'base_plus_excess',
      'total_times_rate',
      'progressive_steps',
      'flat_bracket',
    ];
    const candidateSteps: WeightRoundingStep[] = [bestStep, 1, 0.5, 0];
    let bestScore = -1;

    for (const m of candidateModes) {
      for (const s of candidateSteps) {
        const res = evaluateCandidateFormula(baseConfig, samples, m, s, inferredBaseKg);
        const score = res.exactFee * 10 + res.exactTotal;
        if (score > bestScore) {
          bestScore = score;
          bestMode = m;
          bestStep = s;
        }
      }
    }

    baseConfig.pricingFormula = {
      ...baseConfig.pricingFormula!,
      mode: bestMode,
      roundingStepKg: bestStep,
    };
  }

  const verification = verifyLearnedConfig(baseConfig, samples);
  if (
    verification.sampleTotal > 0 &&
    verification.sampleExactMatch < verification.sampleTotal
  ) {
    questionsForUser.push(
      `Có ${verification.sampleTotal - verification.sampleExactMatch}/${verification.sampleTotal} đơn mẫu lệch so với file gốc — hãy kiểm tra lại công thức hoặc phụ phí trước khi lưu.`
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

  baseConfig.learnedMeta = {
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
    warnings: questionsForUser,
    importedAt: new Date().toISOString(),
  };

  return {
    config: baseConfig,
    sampleRows: samples,
    sampleTotal: verification.sampleTotal,
    sampleExactMatch: verification.sampleExactMatch,
    sampleFeeOnlyMatch: verification.sampleFeeOnlyMatch,
    mismatches: verification.mismatches,
    learnedNotes,
    questionsForUser,
    formulaSamples: dataBiLearn.formulaSamples,
  };
}
