import * as XLSX from 'xlsx';
import { RawOrderRow } from '../types/billing';

export interface SheetColumnCandidate {
  colIdx: number;
  rawHeader: string;
  canonicalKey: string;
}

export interface ParsedSheetResult {
  rows: RawOrderRow[];
  totalSheetRows: number;
  headerRowIdx: number;
  detectedHeaders: string[];
  availableColumns: SheetColumnCandidate[];
  hasMaKHColumn: boolean;
  sheetRef: string;
}

const HEADER_ALIASES: Record<string, string> = {
  makh: 'MaKH',
  ma_kh: 'MaKH',
  makhachhang: 'MaKH',
  ma_khach_hang: 'MaKH',
  customerid: 'MaKH',
  customer_id: 'MaKH',
  customercode: 'MaKH',
  customer_code: 'MaKH',
  clientid: 'MaKH',
  client_id: 'MaKH',
  clientcode: 'MaKH',
  client_code: 'MaKH',
  idkhachhang: 'MaKH',
  idkh: 'MaKH',
  khachhangid: 'MaKH',
  custid: 'MaKH',
  userid: 'MaKH',

  tenkh: 'TenKH',
  ten_kh: 'TenKH',
  tenkhachhang: 'TenKH',
  customername: 'TenKH',
  clientname: 'TenKH',

  madh: 'MaDH',
  ma_dh: 'MaDH',
  madonhang: 'MaDH',
  madon: 'MaDH',
  mavandon: 'MaDH',
  ordercode: 'MaDH',
  orderid: 'MaDH',

  madhshop: 'MaDHShop',
  ma_dh_shop: 'MaDHShop',
  madonhangshop: 'MaDHShop',
  shopordercode: 'MaDHShop',

  exportdate: 'ExportDate',
  loaddate: 'LoadDate',
  ngaytaodon: 'LoadDate',
  ngaygttc: 'LoadDate',
  thangdoisoat: 'ThangDoiSoat',

  tuquan: 'TuQuan',
  tu_quan: 'TuQuan',
  tuquanhuyen: 'TuQuan',
  quandi: 'TuQuan',
  quanhuyendi: 'TuQuan',
  quanhuyengui: 'TuQuan',
  quangui: 'TuQuan',
  denquan: 'DenQuan',
  den_quan: 'DenQuan',
  denquanhuyen: 'DenQuan',
  quanden: 'DenQuan',
  quanhuyenden: 'DenQuan',
  quanhuyennhan: 'DenQuan',
  quannhan: 'DenQuan',
  tutinh: 'TuTinh',
  tu_tinh: 'TuTinh',
  tutinhtp: 'TuTinh',
  tinhdi: 'TuTinh',
  tinhgui: 'TuTinh',
  tinhthanhdi: 'TuTinh',
  tinhthanhgui: 'TuTinh',
  dentinh: 'DenTinh',
  den_tinh: 'DenTinh',
  dentinhtp: 'DenTinh',
  tinhden: 'DenTinh',
  tinhnhan: 'DenTinh',
  tinhthanhden: 'DenTinh',
  tinhthanhnhan: 'DenTinh',

  trangthai: 'TrangThai',
  trang_thai: 'TrangThai',
  tinhtrang: 'TrangThai',
  tinhtrangdonhang: 'TrangThai',

  goicuoc: 'GoiCuoc',
  tlthucte: 'TLThucTe',
  khoiluongthuc: 'TLThucTe',
  khoiluongthucte: 'TLThucTe',
  trongluongthuc: 'TLThucTe',
  trongluongthucte: 'TLThucTe',
  klquydoi: 'KLQuyDoi',
  khoiluongquydoi: 'KLQuyDoi',
  trongluongquydoi: 'KLQuyDoi',
  kltinhcuoc: 'KLTinhCuoc',
  kltinhcuocg: 'KLTinhCuoc',
  kltinhcuocgr: 'KLTinhCuoc',
  kltinhcuockg: 'KLTinhCuoc',
  klcuoc: 'KLTinhCuoc',
  khoiluongtinhcuoc: 'KLTinhCuoc',
  trongluongtinhcuoc: 'KLTinhCuoc',
  trongluong: 'KLTinhCuoc',
  khoiluong: 'KLTinhCuoc',
  cannang: 'KLTinhCuoc',
  weight: 'KLTinhCuoc',

  codamount: 'CODAmount',
  tienthuho: 'CODAmount',
  giatrikhaigia: 'GiaTriKhaiGia',
  khaigia: 'GiaTriKhaiGia',
  phidvkhiagia: 'PhiDVKhiaGia',
  phidvkhaigia: 'PhiDVKhiaGia',
  phikhaigia: 'PhiDVKhiaGia',
  phigiaohang: 'PhiGiaoHang',
  cuocchinh: 'PhiGiaoHang',
  cuocvanchuyen: 'PhiGiaoHang',
  phigt1p: 'PhiGT1P',
  phitrahang: 'PhiTraHang',
  phigiaolai: 'PhiGiaoLai',
  phidropoffstation: 'PhiDropOffStation',
  phipickupstation: 'PhiPickUpStation',
  phithuho: 'PhiThuHo',
  phithuhoichungtu: 'PhiThuHoiChungTu',
  phidongkiem: 'PhiDongKiem',
  phidoidiachigiao: 'PhiDoiDiaChiGiao',
  phidoidiachitra: 'PhiDoiDiaChiTra',
  khuyenmai: 'KhuyenMai',
  miencuoc: 'MienCuoc',
  lidomiencuoc: 'LiDoMienCuoc',
  tongcuoc: 'TongCuoc',
  tongtiencuoc: 'TongCuoc',
  loaidonhang: 'LoaiDonHang',
  tuyen: 'Tuyen',
  loaidichvu: 'LoaiDichVu',
  so_kien: 'so_kien',
  total_quantity: 'total_quantity',
  goi_dich_vu: 'Goi_dich_vu',
  mashop: 'MaShop',
};

const KNOWN_GHN_COLUMNS = new Set([
  'MaKH',
  'TenKH',
  'MaDH',
  'MaDHShop',
  'TuQuan',
  'DenQuan',
  'TuTinh',
  'DenTinh',
  'TrangThai',
  'KLTinhCuoc',
  'GiaTriKhaiGia',
  'PhiGiaoHang',
  'TongCuoc',
  'LoadDate',
  'ExportDate',
  'ThangDoiSoat',
]);

function normalizeHeaderToken(raw: unknown): string {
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

function resolveAliasWithStrippedUnits(trimmed: string, token: string): string {
  if (HEADER_ALIASES[token]) return HEADER_ALIASES[token];
  if (/(chenhlech|sailech|\blech|diff|sosanh)/.test(token)) return '';
  const withoutParens = trimmed.replace(/\([^)]*\)/g, ' ').replace(/\s+/g, ' ').trim();
  const strippedToken = normalizeHeaderToken(withoutParens);
  if (strippedToken && HEADER_ALIASES[strippedToken]) return HEADER_ALIASES[strippedToken];
  if (token.startsWith('kltinhcuoc') || token.startsWith('khoiluongtinhcuoc') || token.startsWith('trongluongtinhcuoc')) {
    return 'KLTinhCuoc';
  }
  if (token.startsWith('tlthucte') || token.startsWith('khoiluongthuc') || token.startsWith('trongluongthuc')) {
    return 'TLThucTe';
  }
  if (token.startsWith('klquydoi') || token.startsWith('khoiluongquydoi') || token.startsWith('trongluongquydoi')) {
    return 'KLQuyDoi';
  }
  return '';
}

function mapCanonicalHeader(raw: unknown): { canonical: string; isExact: boolean; token: string } {
  const trimmed = String(raw ?? '').trim();
  if (!trimmed) return { canonical: '', isExact: false, token: '' };
  const token = normalizeHeaderToken(trimmed);
  const canonical = resolveAliasWithStrippedUnits(trimmed, token) || trimmed;
  const isExact = token === 'makh' || token === 'madh' || canonical === trimmed;
  return { canonical, isExact, token };
}

function getCellValue(cell: XLSX.CellObject | undefined): unknown {
  if (!cell) return '';
  if (cell.v !== undefined && cell.v !== null) return cell.v;
  if (cell.w !== undefined && cell.w !== null) return cell.w;
  return '';
}

type DenseMatrix = (XLSX.CellObject | undefined)[][];

function getDenseMatrix(ws: XLSX.WorkSheet): DenseMatrix | null {
  const dataProp = (ws as unknown as { '!data'?: DenseMatrix })['!data'];
  if (Array.isArray(dataProp)) return dataProp;
  if (Array.isArray(ws)) return ws as unknown as DenseMatrix;
  return null;
}

function readCellAt(ws: XLSX.WorkSheet, dense: DenseMatrix | null, r: number, c: number): unknown {
  if (dense) {
    return getCellValue(dense[r]?.[c]);
  }
  const addr = XLSX.utils.encode_cell({ r, c });
  return getCellValue(ws[addr] as XLSX.CellObject | undefined);
}

interface HeaderScanResult {
  headerRowNum: number | null;
  colIndices: number[];
  colToKey: Map<number, string>;
  colToRawHeader: Map<number, string>;
  maKHColIdx: number;
  detectedHeaders: string[];
  availableColumns: SheetColumnCandidate[];
  sampleHeaders: string[];
  sampleColumns: SheetColumnCandidate[];
}

function scanSheetHeader(
  ws: XLSX.WorkSheet,
  dense: DenseMatrix | null,
  overrideMaKHColName?: string
): HeaderScanResult {
  const ref = ws['!ref'];
  const refRange = ref ? XLSX.utils.decode_range(ref) : { s: { r: 0, c: 0 }, e: { r: 199, c: 150 } };

  const denseRowCount = dense ? dense.length - 1 : 0;
  const startRow = 0;
  const maxScanRow = Math.min(Math.max(refRange.e.r, denseRowCount, 199), 199);

  // Determine widest column bound safely (never miss columns when !ref is truncated)
  let maxColBound = Math.max(refRange.e.c, 150);
  if (dense) {
    for (let r = startRow; r <= Math.min(maxScanRow, dense.length - 1); r++) {
      const rowArr = dense[r];
      if (rowArr && rowArr.length - 1 > maxColBound) {
        maxColBound = rowArr.length - 1;
      }
    }
  }
  const maxCol = Math.min(maxColBound, 300);

  const overrideToken = overrideMaKHColName ? normalizeHeaderToken(overrideMaKHColName) : '';

  let bestRow: number | null = null;
  let bestScore = -1;
  let sampleHeaders: string[] = [];
  let sampleColumns: SheetColumnCandidate[] = [];
  let bestSampleScore = -1;

  for (let r = startRow; r <= maxScanRow; r++) {
    let hasExactMaKH = false;
    let hasAliasMaKH = false;
    let hasOverrideCol = false;
    let hasExactMaDH = false;
    let hasAliasMaDH = false;
    let knownCount = 0;
    let nonEmpty = 0;
    let maKHCol = -1;
    const rowStrings: string[] = [];
    const rowCandidates: SheetColumnCandidate[] = [];

    for (let c = 0; c <= maxCol; c++) {
      const val = readCellAt(ws, dense, r, c);
      if (val === '') continue;

      const rawStr = String(val).trim();
      const { canonical, token } = mapCanonicalHeader(rawStr);
      if (!canonical) continue;
      nonEmpty++;
      rowStrings.push(rawStr);
      rowCandidates.push({ colIdx: c, rawHeader: rawStr, canonicalKey: canonical });

      if (overrideToken && token === overrideToken) {
        hasOverrideCol = true;
        maKHCol = c;
      }

      if (canonical === 'MaKH') {
        if (token === 'makh') {
          hasExactMaKH = true;
          if (!hasOverrideCol) maKHCol = c;
        } else {
          hasAliasMaKH = true;
          if (maKHCol === -1) maKHCol = c;
        }
      }
      if (canonical === 'MaDH') {
        if (token === 'madh') hasExactMaDH = true;
        else hasAliasMaDH = true;
      }
      if (KNOWN_GHN_COLUMNS.has(canonical)) {
        knownCount++;
      }
    }

    // Track best candidate row for diagnostics even if MaKH header isn't matched
    const sampleScore = knownCount * 15 + rowStrings.length;
    if (rowStrings.length >= 2 && sampleScore > bestSampleScore) {
      bestSampleScore = sampleScore;
      sampleHeaders = rowStrings;
      sampleColumns = rowCandidates;
    }

    if (overrideToken) {
      if (!hasOverrideCol) continue;
    } else if (!hasExactMaKH && !hasAliasMaKH) {
      continue;
    }

    // Bonus if data rows right below have a value under maKHCol
    let nextRowBonus = 0;
    if (maKHCol !== -1) {
      for (let probe = 1; probe <= 3; probe++) {
        if (String(readCellAt(ws, dense, r + probe, maKHCol) ?? '').trim() !== '') {
          nextRowBonus += 15;
        }
      }
    }

    const score =
      (hasOverrideCol ? 250 : 0) +
      (hasExactMaKH ? 120 : hasAliasMaKH ? 50 : 0) +
      (hasExactMaDH ? 100 : hasAliasMaDH ? 40 : 0) +
      knownCount * 12 +
      Math.min(nonEmpty, 50) +
      nextRowBonus;

    if (score > bestScore) {
      bestScore = score;
      bestRow = r;
    }
  }

  if (bestRow === null) {
    return {
      headerRowNum: null,
      colIndices: [],
      colToKey: new Map(),
      colToRawHeader: new Map(),
      maKHColIdx: -1,
      detectedHeaders: [],
      availableColumns: sampleColumns,
      sampleHeaders,
      sampleColumns,
    };
  }

  const colIndices: number[] = [];
  const colToKey = new Map<number, string>();
  const colToRawHeader = new Map<number, string>();
  const detectedHeaders: string[] = [];
  const availableColumns: SheetColumnCandidate[] = [];
  let maKHColIdx = -1;
  let maKHExact = false;

  for (let c = 0; c <= maxCol; c++) {
    const val = readCellAt(ws, dense, bestRow, c);
    if (val === '') continue;
    const rawHeader = String(val).trim();
    const { canonical, token } = mapCanonicalHeader(rawHeader);
    if (!canonical) continue;

    colIndices.push(c);
    colToKey.set(c, canonical);
    colToRawHeader.set(c, rawHeader);
    detectedHeaders.push(canonical);
    availableColumns.push({ colIdx: c, rawHeader, canonicalKey: canonical });

    if (overrideToken && token === overrideToken) {
      maKHColIdx = c;
      maKHExact = true;
    } else if (!overrideToken && canonical === 'MaKH') {
      if (token === 'makh' && !maKHExact) {
        maKHColIdx = c;
        maKHExact = true;
      } else if (maKHColIdx === -1) {
        maKHColIdx = c;
      }
    }
  }

  return {
    headerRowNum: bestRow,
    colIndices,
    colToKey,
    colToRawHeader,
    maKHColIdx,
    detectedHeaders,
    availableColumns,
    sampleHeaders,
    sampleColumns,
  };
}

function getActualMaxRow(
  ws: XLSX.WorkSheet,
  dense: DenseMatrix | null,
  headerRowNum: number
): number {
  if (dense) {
    return Math.max(headerRowNum, dense.length - 1);
  }

  const ref = ws['!ref'];
  const refRange = ref ? XLSX.utils.decode_range(ref) : null;

  // Only trust !ref if it clearly spans beyond header and within reasonable bounds.
  // Never blindly trust truncated !ref (e.g. A1:AH1 from streaming BI .xlsb exporters).
  if (
    refRange &&
    refRange.e.r > headerRowNum + 1 &&
    refRange.e.r < 300000 &&
    refRange.e.c < 500
  ) {
    return refRange.e.r;
  }

  let maxPopulatedRow = headerRowNum;
  for (const key in ws) {
    if (key.charCodeAt(0) === 33) continue;
    let rowNum = 0;
    let hasDigit = false;
    for (let i = 0; i < key.length; i++) {
      const code = key.charCodeAt(i);
      if (code >= 48 && code <= 57) {
        hasDigit = true;
        rowNum = rowNum * 10 + (code - 48);
      }
    }
    if (hasDigit) {
      const zeroIdx = rowNum - 1;
      if (zeroIdx > maxPopulatedRow) maxPopulatedRow = zeroIdx;
    }
  }
  return maxPopulatedRow;
}

export function readWorkbookSheetNames(buffer: ArrayBuffer): string[] {
  const data = new Uint8Array(buffer);
  const metaWb = XLSX.read(data, { type: 'array', bookSheets: true });
  return metaWb.SheetNames || [];
}

export function detectBestSheetName(buffer: ArrayBuffer, sheetNames: string[]): string {
  if (sheetNames.length === 0) return '';
  if (sheetNames.length === 1) return sheetNames[0];

  const data = new Uint8Array(buffer);

  // Priority 1: Check 'DoiSoat' (case-insensitive) first using top 200 rows
  const doiSoatName = sheetNames.find((n) => normalizeHeaderToken(n) === 'doisoat');
  if (doiSoatName) {
    const previewWb = XLSX.read(data, {
      type: 'array',
      sheets: doiSoatName,
      sheetRows: 200,
      dense: true,
      cellStyles: false,
      cellHTML: false,
      cellFormula: false,
      cellNF: false,
    });
    const wsPreview = previewWb.Sheets[doiSoatName];
    if (wsPreview) {
      const dense = getDenseMatrix(wsPreview);
      const scan = scanSheetHeader(wsPreview, dense);
      if (scan.headerRowNum !== null && scan.maKHColIdx !== -1) {
        return doiSoatName;
      }
    }
  }

  // Priority 2: Scan top 200 rows of all sheets to find best match
  const previewAll = XLSX.read(data, {
    type: 'array',
    sheetRows: 200,
    dense: true,
    cellStyles: false,
    cellHTML: false,
    cellFormula: false,
    cellNF: false,
  });

  let bestName = '';
  let bestScore = -1;
  for (const name of sheetNames) {
    const ws = previewAll.Sheets[name];
    if (!ws) continue;
    const dense = getDenseMatrix(ws);
    const scan = scanSheetHeader(ws, dense);
    if (scan.headerRowNum === null || scan.maKHColIdx === -1) continue;

    const hasMaDH = scan.detectedHeaders.includes('MaDH');
    const score = (hasMaDH ? 1000 : 100) + scan.detectedHeaders.length;
    if (score > bestScore) {
      bestScore = score;
      bestName = name;
    }
  }

  return (
    bestName ||
    doiSoatName ||
    sheetNames.find((n) => /doisoat|data|raw|sheet1/i.test(n)) ||
    sheetNames[0]
  );
}

export function readAndParseSingleSheet(
  buffer: ArrayBuffer,
  sheetName: string,
  totalSheets?: number,
  overrideMaKHColName?: string
): ParsedSheetResult {
  const data = new Uint8Array(buffer);
  const readOpts: XLSX.ParsingOptions = {
    type: 'array',
    dense: true,
    cellStyles: false,
    cellHTML: false,
    cellFormula: false,
    cellNF: false,
  };
  if (totalSheets === undefined || totalSheets > 1) {
    readOpts.sheets = sheetName;
  }

  let wb = XLSX.read(data, readOpts);
  let ws = wb.Sheets[sheetName] || wb.Sheets[wb.SheetNames[0]];

  // Fallback if sheets filter missed due to special sheet name encoding
  if (!ws && readOpts.sheets) {
    wb = XLSX.read(data, {
      type: 'array',
      dense: true,
      cellStyles: false,
      cellHTML: false,
      cellFormula: false,
      cellNF: false,
    });
    ws = wb.Sheets[sheetName] || wb.Sheets[wb.SheetNames[0]];
  }
  if (!ws) {
    return {
      rows: [],
      totalSheetRows: 0,
      headerRowIdx: 0,
      detectedHeaders: [],
      availableColumns: [],
      hasMaKHColumn: false,
      sheetRef: '',
    };
  }

  const dense = getDenseMatrix(ws);
  const sheetRef = String(ws['!ref'] || '');
  const scan = scanSheetHeader(ws, dense, overrideMaKHColName);
  if (scan.headerRowNum === null || scan.maKHColIdx === -1) {
    return {
      rows: [],
      totalSheetRows: dense ? Math.max(0, dense.length - 1) : 0,
      headerRowIdx: 0,
      detectedHeaders: scan.sampleHeaders,
      availableColumns: scan.sampleColumns,
      hasMaKHColumn: false,
      sheetRef,
    };
  }

  // Build lookup for vertically merged cells on MaKH column (common in Pivot/grouped exports)
  const merges = (ws['!merges'] as XLSX.Range[] | undefined) || [];
  const maKHMerges = merges.filter(
    (m) => m.s.c <= scan.maKHColIdx && m.e.c >= scan.maKHColIdx && m.e.r > m.s.r
  );
  const getMergedMaKH = (r: number): unknown => {
    for (let i = 0; i < maKHMerges.length; i++) {
      const m = maKHMerges[i];
      if (r >= m.s.r && r <= m.e.r) {
        return readCellAt(ws, dense, m.s.r, scan.maKHColIdx);
      }
    }
    return '';
  };

  const maxRow = getActualMaxRow(ws, dense, scan.headerRowNum);
  const validRows: RawOrderRow[] = [];
  const totalSheetRows = Math.max(0, maxRow - scan.headerRowNum);
  const maKHHeaderToken = normalizeHeaderToken(
    scan.availableColumns.find((col) => col.colIdx === scan.maKHColIdx)?.rawHeader || 'MaKH'
  );

  for (let r = scan.headerRowNum + 1; r <= maxRow; r++) {
    let rawMaKH = readCellAt(ws, dense, r, scan.maKHColIdx);
    let maKHStr = String(rawMaKH ?? '').trim();

    if (!maKHStr && maKHMerges.length > 0) {
      rawMaKH = getMergedMaKH(r);
      maKHStr = String(rawMaKH ?? '').trim();
    }
    if (!maKHStr) continue;

    const maKHToken = normalizeHeaderToken(maKHStr);
    if (
      maKHToken === 'makh' ||
      maKHToken === maKHHeaderToken ||
      /^(tổng|tong|total|subtotal|grand\s*total)/i.test(maKHStr)
    ) {
      continue;
    }

    const obj: Record<string, unknown> = {};
    let populatedCount = 0;

    for (let i = 0; i < scan.colIndices.length; i++) {
      const c = scan.colIndices[i];
      const key = scan.colToKey.get(c);
      if (!key) continue;
      const val = readCellAt(ws, dense, r, c);
      if (val !== '') populatedCount++;
      if (obj[key] === undefined || obj[key] === '') {
        obj[key] = val;
      }
      const rawHeader = scan.colToRawHeader.get(c);
      if (rawHeader && rawHeader !== key && (obj[rawHeader] === undefined || obj[rawHeader] === '')) {
        obj[rawHeader] = val;
      }
      const colLetter = XLSX.utils.encode_col(c);
      obj[`__COL__${colLetter}`] = val;
      if (rawHeader) {
        obj[`__HDR__${colLetter}`] = rawHeader;
      }
    }

    if (populatedCount < 2) continue;

    obj.MaKH = typeof rawMaKH === 'number' ? rawMaKH : maKHStr;
    if (obj.MaDH === undefined || obj.MaDH === '') {
      obj.MaDH = obj.MaDHShop || `ROW-${r + 1}`;
    }

    validRows.push(obj as RawOrderRow);
  }

  return {
    rows: validRows,
    totalSheetRows,
    headerRowIdx: scan.headerRowNum,
    detectedHeaders: scan.detectedHeaders,
    availableColumns: scan.availableColumns,
    hasMaKHColumn: true,
    sheetRef,
  };
}
