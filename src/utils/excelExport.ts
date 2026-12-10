import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import {
  DEFAULT_CUSTOMERS,
  ICON_DENIM_DIRECT_ROUTES,
  STANDARD_ZONE_MAP,
  STANDARD_ZONE_ROUTES,
} from '../data/masterTables';
import { CustomerConfig, PriceTier, PricingMethod, RawOrderRow, RoutingMode } from '../types/billing';
import {
  calculateOrderCharges,
  parseFlexibleDate,
  resolveProvinceOrFromQuan,
} from './pricingEngine';

export function buildExportFilename(cfg: CustomerConfig, periodLabel: string): string {
  const period = (periodLabel || 'THÁNG 11-2026').trim();
  const m = period.match(/(\d{1,2})\s*[-/]\s*(\d{4})/);
  if (m) {
    return `${cfg.maKH} - ${cfg.shortName}_Bảng tính_Tháng ${m[1]}_Năm ${m[2]}.xlsx`;
  }
  const safePeriod = period.replace(/[\\/:*?"<>|]/g, '_');
  return `${cfg.maKH} - ${cfg.shortName}_Bảng tính_${safePeriod}.xlsx`;
}

function getDateSortTimestamp(val: unknown): number {
  if (val === null || val === undefined || val === '') return Number.MAX_SAFE_INTEGER;
  const parsed = parseFlexibleDate(val);
  if (parsed.excelSerial !== null) {
    return parsed.excelSerial;
  }
  const ms = Date.parse(String(val));
  return Number.isNaN(ms) ? Number.MAX_SAFE_INTEGER : ms / 86400000 + 25569;
}

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF9CA3AF' } },
  left: { style: 'thin', color: { argb: 'FF9CA3AF' } },
  bottom: { style: 'thin', color: { argb: 'FF9CA3AF' } },
  right: { style: 'thin', color: { argb: 'FF9CA3AF' } },
};

const SUMMARY_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF6B7280' } },
  left: { style: 'thin', color: { argb: 'FF6B7280' } },
  bottom: { style: 'thin', color: { argb: 'FF6B7280' } },
  right: { style: 'thin', color: { argb: 'FF6B7280' } },
};

const PEACH_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFCE4D6' },
};

export async function generateWorkbookForCustomer(
  cfg: CustomerConfig,
  rawRows: RawOrderRow[],
  periodLabel: string
): Promise<{ workbook: ExcelJS.Workbook; filename: string }> {
  const customerRows = rawRows.filter((r) => String(r.MaKH).trim() === cfg.maKH);
  if (customerRows.length === 0) {
    throw new Error(`Không có đơn hàng nào cho Mã KH ${cfg.maKH}`);
  }

  const WorkbookCtor =
    ExcelJS?.Workbook ??
    (ExcelJS as unknown as { default?: { Workbook: typeof ExcelJS.Workbook } })?.default?.Workbook;
  if (!WorkbookCtor) {
    throw new Error('Không thể khởi tạo trình tạo file Excel.');
  }

  const wb = new WorkbookCtor();
  wb.creator = 'GHN B2B';
  wb.created = new Date();

  const ws = wb.addWorksheet('BK', {
    views: [{ showGridLines: true }],
  });

  const periodTitle = (periodLabel || 'THÁNG 11-2026').trim().toUpperCase();
  const vatRate = (Number(cfg.surcharges.vatPct) || 8) / 100;

  // Prepare, calculate, and sort rows by Tuyến then LoadDate (Ngày GTTC)
  const prepared = customerRows.map((raw, idx) => {
    const calc = calculateOrderCharges(raw, cfg);
    const loadDateObj = parseFlexibleDate(raw.LoadDate);
    const sortTs = getDateSortTimestamp(raw.LoadDate);
    return {
      raw,
      calc,
      ngayGTTC: loadDateObj.text,
      sortTs,
      originalIndex: idx,
    };
  });

  prepared.sort((a, b) => {
    const routeCmp = String(a.calc.routeCode).localeCompare(String(b.calc.routeCode), 'vi', {
      numeric: true,
      sensitivity: 'base',
    });
    if (routeCmp !== 0) return routeCmp;
    if (a.sortTs !== b.sortTs) return a.sortTs - b.sortTs;
    return a.originalIndex - b.originalIndex;
  });

  let sumSubtotalBK = 0;
  for (const item of prepared) {
    sumSubtotalBK += item.calc.tongCuocBK;
  }
  const vatVal = Math.round(sumSubtotalBK * vatRate);
  const grandTotalVal = sumSubtotalBK + vatVal;

  // Company Header Block (Rows 1-3, Left)
  const r1 = ws.getRow(1);
  r1.getCell(1).value = 'Công Ty Cổ Phần Dịch Vụ Giao Hàng Nhanh';
  r1.getCell(1).font = { name: 'Arial', size: 10, bold: true };

  const r2 = ws.getRow(2);
  r2.getCell(1).value = '405/15 Xô Viết Nghệ Tĩnh, Phường Thạnh Mỹ Tây, Thành phố Hồ Chí Minh';
  r2.getCell(1).font = { name: 'Arial', size: 10 };

  const r3 = ws.getRow(3);
  r3.getCell(1).value = 'ĐT: (028) 7302 4111 Email: sale@giaohangnhanh.vn';
  r3.getCell(1).font = { name: 'Arial', size: 10 };

  // Title Block (Rows 4-6, Centered)
  ws.mergeCells('K4:X4');
  const titleCell = ws.getCell('K4');
  titleCell.value = `BẢNG KÊ CƯỚC GIAO HÀNG ${periodTitle}`;
  titleCell.font = { name: 'Arial', size: 11, bold: true };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

  ws.mergeCells('K5:X5');
  const invNoCell = ws.getCell('K5');
  invNoCell.value = 'Kèm theo hóa đơn số: ..............................';
  invNoCell.font = { name: 'Arial', size: 10, italic: true };
  invNoCell.alignment = { horizontal: 'center', vertical: 'middle' };

  ws.mergeCells('K6:X6');
  const invAttachCell = ws.getCell('K6');
  invAttachCell.value = 'Đính kèm hóa đơn: ..................................';
  invAttachCell.font = { name: 'Arial', size: 10, italic: true };
  invAttachCell.alignment = { horizontal: 'center', vertical: 'middle' };

  // Customer Details (Rows 8-12, Left)
  const c8 = ws.getCell('A8');
  c8.value = `Tên khách hàng: ${cfg.legalName || cfg.shortName}`;
  c8.font = { name: 'Arial', size: 10, bold: true };

  const c9 = ws.getCell('A9');
  c9.value = `Địa chỉ: ${cfg.address || ''}`;
  c9.font = { name: 'Arial', size: 10 };

  const c10 = ws.getCell('A10');
  c10.value = `Mã số thuế: ${cfg.taxCode || ''}`;
  c10.font = { name: 'Arial', size: 10 };

  const c11 = ws.getCell('A11');
  c11.value = `Người liên hệ: ${cfg.contact || ''}`;
  c11.font = { name: 'Arial', size: 10 };

  const c12 = ws.getCell('A12');
  c12.value = 'Số điện thoại: ';
  c12.font = { name: 'Arial', size: 10 };

  // Top-Right Summary Box (Rows 8-11, Columns AF..AH)
  const summaryRows: { rowNum: number; label: string; value: number; highlight: boolean }[] = [
    { rowNum: 8, label: 'Tổng Đơn', value: prepared.length, highlight: true },
    { rowNum: 9, label: 'Cước', value: sumSubtotalBK, highlight: false },
    { rowNum: 10, label: 'VAT', value: vatVal, highlight: false },
    { rowNum: 11, label: 'Tổng Cước', value: grandTotalVal, highlight: true },
  ];

  for (const s of summaryRows) {
    ws.mergeCells(`AF${s.rowNum}:AG${s.rowNum}`);
    const labelCell = ws.getCell(`AF${s.rowNum}`);
    const mergeExtraCell = ws.getCell(`AG${s.rowNum}`);
    const valCell = ws.getCell(`AH${s.rowNum}`);

    labelCell.value = s.label;
    labelCell.font = { name: 'Arial', size: 10, bold: true };
    labelCell.alignment = { horizontal: 'center', vertical: 'middle' };
    labelCell.border = SUMMARY_BORDER;
    mergeExtraCell.border = SUMMARY_BORDER;

    valCell.value = s.value;
    valCell.font = { name: 'Arial', size: 10, bold: true };
    valCell.alignment = { horizontal: 'right', vertical: 'middle' };
    valCell.numFmt = '#,##0';
    valCell.border = SUMMARY_BORDER;

    if (s.highlight) {
      labelCell.fill = PEACH_FILL;
      mergeExtraCell.fill = PEACH_FILL;
      valCell.fill = PEACH_FILL;
    }
  }

  ws.getRow(13).height = 10;

  // Table Headers (Row 14, 34 columns A..AH matching customer template)
  const headers = [
    'STT',
    'Ngày GTTC',
    'Mã KH',
    'Tên KH',
    'Mã ĐH',
    'Mã ĐH Shop',
    'Loại Đơn Hàng',
    'Tuyến',
    'Từ Quận',
    'Đến Quận',
    'Trạng Thái',
    'Gói Cước',
    'TL Thực Tế',
    'KL Quy Đổi',
    'KL Tính Cước',
    'COD Amount',
    'Giá Trị Khai Giá',
    'Phí DV Khai Giá',
    'Phí Giao Hàng',
    'Phí GT1P',
    'Phí Trả Hàng',
    'Phí Giao Lại',
    'Phí DropOff Station',
    'Phí PickUp Station',
    'Phí Thu Hộ',
    'Phí Thu Hồi Chứng Từ',
    'Phí Đồng Kiểm',
    'Khuyến Mãi',
    'Phí Vùng Sâu Vùng Xa',
    'Miễn Cước',
    'Lí Do Miễn Cước',
    'Tổng Cước',
    'Từ Tỉnh',
    'Đến Tỉnh',
  ];

  const headerRow = ws.getRow(14);
  headerRow.height = 28;
  headers.forEach((title, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = title;
    cell.font = { name: 'Arial', size: 10, bold: true };
    cell.fill = PEACH_FILL;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = THIN_BORDER;
  });

  ws.autoFilter = 'A14:AH14';

  const centerCols = new Set([1, 2, 3, 8]);
  const numericCols = new Set([
    13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 32,
  ]);

  // Write Static Data Rows (Row 15+)
  prepared.forEach((item, idx) => {
    const { raw, calc, ngayGTTC } = item;
    const row = ws.getRow(15 + idx);
    row.height = 18;

    const maKHVal = String(raw.MaKH || cfg.maKH).trim();
    const numericMaKH = /^\d+$/.test(maKHVal) ? Number(maKHVal) : maKHVal;

    const rowValues: (string | number)[] = [
      idx + 1,
      ngayGTTC,
      numericMaKH,
      String(raw.TenKH || cfg.shortName || ''),
      String(raw.MaDH || ''),
      String(raw.MaDHShop || ''),
      String(raw.LoaiDonHang || ''),
      String(calc.routeCode || ''),
      String(raw.TuQuan || ''),
      String(raw.DenQuan || ''),
      String(raw.TrangThai || ''),
      String(raw.GoiCuoc || ''),
      Number(raw.TLThucTe) || 0,
      Number(raw.KLQuyDoi) || 0,
      Number(raw.KLTinhCuoc) || 0,
      Number(raw.CODAmount) || 0,
      Number(raw.GiaTriKhaiGia) || 0,
      calc.phiKhaiGia,
      calc.phiGiaoHang,
      Number(raw.PhiGT1P) || 0,
      calc.phiTraHang,
      Number(raw.PhiGiaoLai) || 0,
      Number(raw.PhiDropOffStation) || 0,
      Number(raw.PhiPickUpStation) || 0,
      Number(raw.PhiThuHo) || 0,
      Number(raw.PhiThuHoiChungTu) || 0,
      Number(raw.PhiDongKiem) || 0,
      Number(raw.KhuyenMai) || 0,
      calc.phiVSVX,
      Number(raw.MienCuoc) || 0,
      String(raw.LiDoMienCuoc || ''),
      calc.tongCuocBK,
      resolveProvinceOrFromQuan(raw.TuTinh, raw.TuQuan, cfg),
      resolveProvinceOrFromQuan(raw.DenTinh, raw.DenQuan, cfg),
    ];

    rowValues.forEach((val, cIdx) => {
      const colNumber = cIdx + 1;
      const cell = row.getCell(colNumber);
      cell.value = val;
      cell.font = { name: 'Arial', size: 10 };
      cell.border = THIN_BORDER;

      if (numericCols.has(colNumber)) {
        cell.numFmt = '#,##0';
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else if (centerCols.has(colNumber)) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    });
  });

  // Column widths matching template density
  const colWidths = [
    6,  // STT
    13, // Ngày GTTC
    11, // Mã KH
    14, // Tên KH
    13, // Mã ĐH
    15, // Mã ĐH Shop
    14, // Loại Đơn Hàng
    12, // Tuyến
    26, // Từ Quận
    28, // Đến Quận
    18, // Trạng Thái
    24, // Gói Cước
    13, // TL Thực Tế
    13, // KL Quy Đổi
    13, // KL Tính Cước
    13, // COD Amount
    16, // Giá Trị Khai Giá
    15, // Phí DV Khai Giá
    15, // Phí Giao Hàng
    11, // Phí GT1P
    13, // Phí Trả Hàng
    12, // Phí Giao Lại
    16, // Phí DropOff Station
    15, // Phí PickUp Station
    12, // Phí Thu Hộ
    18, // Phí Thu Hồi Chứng Từ
    14, // Phí Đồng Kiểm
    13, // Khuyến Mãi
    18, // Phí Vùng Sâu Vùng Xa
    12, // Miễn Cước
    16, // Lí Do Miễn Cước
    15, // Tổng Cước
    16, // Từ Tỉnh
    16, // Đến Tỉnh
  ];

  colWidths.forEach((w, idx) => {
    ws.getColumn(idx + 1).width = w;
  });

  return {
    workbook: wb,
    filename: buildExportFilename(cfg, periodLabel),
  };
}

export async function exportCustomerBKExcel(
  cfg: CustomerConfig,
  rawRows: RawOrderRow[],
  periodLabel: string
): Promise<string> {
  const { workbook, filename } = await generateWorkbookForCustomer(cfg, rawRows, periodLabel);
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return filename;
}

export function downloadTariffTemplateFile(): void {
  const wb = XLSX.utils.book_new();

  const infoSheet = XLSX.utils.aoa_to_sheet([
    ['THÔNG TIN KHÁCH HÀNG & QUY TẮC PHỤ PHÍ (MẪU IMPORT GHN B2B)'],
    ['Trường thông tin', 'Giá trị', 'Ghi chú hướng dẫn'],
    ['MaKH', '5559999', 'Bắt buộc: Mã khách hàng duy nhất khớp với file Raw BI'],
    ['TenVietTat', 'Khách Hàng Mẫu', 'Tên thương hiệu hiển thị trên tên file xuất'],
    ['TenCongTy', 'CONG TY TNHH KHACH HANG MAU', 'Tên pháp nhân hiển thị trên Bảng Kê'],
    ['DiaChi', 'Số 1 Đường ABC, Quận 1, TP. Hồ Chí Minh', 'Địa chỉ xuất hóa đơn'],
    ['MaSoThue', '0319999999', 'Mã số thuế'],
    ['NguoiLienHe', 'Anh/Chị ...', 'Người phụ trách đối soát'],
    ['LoaiTuyen', 'zone', "Nhập 'zone' (6 tuyến theo vùng chuẩn) hoặc 'direct' (cặp tỉnh A..L)"],
    ['PhuongThucTinhCuoc', 'min20_plus_excess', "Nhập 'min20_plus_excess' (Min 20kg + vượt 1kg × giá) hoặc 'flat_tier' (Tổng kg × giá)"],
    ['PhiVSVX_Pct', 20, 'LƯU Ý: Nhập 20 cho 20% VSVX (Huyện/Thị xã), hoặc 0 nếu miễn VSVX'],
    ['PhiTraHang_Pct', 50, 'Nhập 50 cho 50% phí giao hàng, hoặc 100 cho 100%'],
    ['PhiKhaiGia_Pct', 0.15, 'Nhập 0.15 cho 0.15%, hoặc 1 cho 1%'],
    ['NguongMienKhaiGia', 3000000, 'Giá trị khai giá được miễn phí (VD: 3000000 hoặc 0)'],
    ['VAT_Pct', 8, 'Thuế suất VAT (%)'],
  ]);
  infoSheet['!cols'] = [{ wch: 24 }, { wch: 42 }, { wch: 52 }];
  XLSX.utils.book_append_sheet(wb, infoSheet, 'Info');

  const priceSheet = XLSX.utils.aoa_to_sheet([
    ['Tuyến', 'Mô tả tuyến', 'Min 20kg', '20kg - 100kg', '100kg - <300kg', 'Trên 300kg'],
    ...DEFAULT_CUSTOMERS['5325560'].prices.map((p) => [
      p.code,
      p.name,
      p.min20,
      p.t20_100,
      p.t100_300,
      p.t300,
    ]),
  ]);
  priceSheet['!cols'] = [{ wch: 20 }, { wch: 36 }, { wch: 14 }, { wch: 14 }, { wch: 16 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, priceSheet, 'Price');

  const routeSheet = XLSX.utils.aoa_to_sheet([
    ['Vùng đi', 'Vùng đến', 'Tuyến'],
    ...STANDARD_ZONE_ROUTES,
  ]);
  XLSX.utils.book_append_sheet(wb, routeSheet, 'Route');

  const zoneSheet = XLSX.utils.aoa_to_sheet([['Tỉnh', 'Vùng'], ...STANDARD_ZONE_MAP]);
  XLSX.utils.book_append_sheet(wb, zoneSheet, 'Zone');

  XLSX.writeFile(wb, 'Mau_Cau_Hinh_Bang_Gia_GHN_B2B.xlsx');
}

export function parseTariffExcelFile(
  buffer: ArrayBuffer,
  fileName: string
): CustomerConfig {
  const data = new Uint8Array(buffer);
  const wb = XLSX.read(data, { type: 'array' });

  if (!wb.Sheets['Price']) {
    throw new Error("File Excel phải có sheet 'Price' chứa bảng đơn giá các tuyến.");
  }

  const priceAOA = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Price'], {
    header: 1,
    defval: '',
  });
  const prices: PriceTier[] = [];
  for (let i = 1; i < priceAOA.length; i++) {
    const r = priceAOA[i];
    if (!r[0]) continue;
    const hasDesc = typeof r[1] === 'string' && isNaN(Number(r[1]));
    prices.push({
      code: String(r[0]).trim(),
      name: hasDesc ? String(r[1]).trim() : '',
      min20: Number(hasDesc ? r[2] : r[1]) || 0,
      t20_100: Number(hasDesc ? r[3] : r[2]) || 0,
      t100_300: Number(hasDesc ? r[4] : r[3]) || 0,
      t300: Number(hasDesc ? r[5] : r[4]) || 0,
    });
  }

  let customRoutes: [string, string, string][] | null = null;
  if (wb.Sheets['Route']) {
    const rAOA = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Route'], {
      header: 1,
      defval: '',
    });
    customRoutes = rAOA
      .slice(1)
      .filter((r) => r[0] && r[1] && r[2])
      .map((r) => [String(r[0]).trim(), String(r[1]).trim(), String(r[2]).trim()]);
  }

  let customZones: [string, string][] | null = null;
  if (wb.Sheets['Zone']) {
    const zAOA = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Zone'], {
      header: 1,
      defval: '',
    });
    customZones = zAOA
      .slice(1)
      .filter((r) => r[0] && r[1])
      .map((r) => [String(r[0]).trim(), String(r[1]).trim()]);
  }

  let maKH = '';
  let shortName = fileName.replace(/\.[^.]+$/, '');
  let legalName = '';
  let address = '';
  let taxCode = '';
  let contact = '';
  let routingMode: RoutingMode = customZones ? 'zone' : 'direct';
  let pricingMethod: PricingMethod = 'min20_plus_excess';
  let vsvxPct = 20;
  let returnPct = 50;
  let insPct = 0.15;
  let insThreshold = 3000000;
  let vatPct = 8;

  if (wb.Sheets['Info']) {
    const infoAOA = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Info'], {
      header: 1,
      defval: '',
    });
    const map: Record<string, unknown> = {};
    infoAOA.forEach((r) => {
      if (r[0]) map[String(r[0]).trim()] = r[1];
    });
    maKH = String(map.MaKH || '').trim();
    shortName = String(map.TenVietTat || shortName).trim();
    legalName = String(map.TenCongTy || '').trim();
    address = String(map.DiaChi || '').trim();
    taxCode = String(map.MaSoThue || '').trim();
    contact = String(map.NguoiLienHe || '').trim();
    routingMode = (String(map.LoaiTuyen || routingMode).trim() === 'direct' ? 'direct' : 'zone');
    const rawMethod = String(map.PhuongThucTinhCuoc || '').trim();
    pricingMethod =
      rawMethod === 'min20_plus_excess' || rawMethod === 'flat_tier'
        ? rawMethod
        : 'min20_plus_excess';
    vsvxPct = Number(map.PhiVSVX_Pct ?? 20);
    returnPct = Number(map.PhiTraHang_Pct ?? 50);
    insPct = Number(map.PhiKhaiGia_Pct ?? 0.15);
    insThreshold = Number(map.NguongMienKhaiGia ?? 3000000);
    vatPct = Number(map.VAT_Pct ?? 8);
  } else if (wb.Sheets['BK']) {
    const bkAOA = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['BK'], {
      header: 1,
      defval: '',
    });
    legalName = String(bkAOA[6]?.[2] || '').trim();
    address = String(bkAOA[7]?.[2] || '').trim();
    taxCode = String(bkAOA[8]?.[2] || '').trim();
    contact = String(bkAOA[9]?.[2] || '').trim();
    const mFile = fileName.match(/^(\d+)\s*-\s*([^_]+)/);
    if (mFile) {
      maKH = mFile[1];
      shortName = mFile[2].trim();
    }
    pricingMethod = 'min20_plus_excess';
  }

  return {
    maKH,
    shortName,
    legalName,
    address,
    taxCode,
    contact,
    routingMode,
    pricingMethod,
    prices,
    directRoutes:
      routingMode === 'direct' && customRoutes ? customRoutes : ICON_DENIM_DIRECT_ROUTES,
    zoneRoutes: routingMode === 'zone' && customRoutes ? customRoutes : STANDARD_ZONE_ROUTES,
    zoneMap: customZones || STANDARD_ZONE_MAP,
    surcharges: {
      vsvxPct,
      returnPct,
      insPct,
      insThreshold,
      vatPct,
    },
  };
}
