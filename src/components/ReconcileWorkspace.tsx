import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  BadgeCheck,
  Calculator,
  CheckCircle2,
  Database,
  FileCheck2,
  FileDown,
  FileUp,
  GitCompare,
  Inbox,
  Info,
  Layers,
  Loader2,
  Package,
  Percent,
  Plus,
  Search,
  Sparkles,
  UploadCloud,
} from 'lucide-react';
import {
  CustomerConfigMap,
  OrderFilterType,
  RawOrderRow,
  ReconciledOrder,
} from '../types/billing';
import {
  calculateOrderCharges,
  extractOrderWeightGrams,
  formatNum,
  formatVND,
  getEffectivePricingMethod,
  parseFlexibleDate,
  readConfiguredOrderValue,
  resolveProvinceOrFromQuan,
} from '../utils/pricingEngine';
import { buildExportFilename } from '../utils/excelExport';
import { ParsedSheetResult } from '../utils/rawWorkbookParser';

interface ReconcileWorkspaceProps {
  customerConfigs: CustomerConfigMap;
  rawRows: RawOrderRow[];
  fileName: string;
  sheetNames: string[];
  selectedSheet: string;
  isReadingFile: boolean;
  fileError: string;
  parseDiagnostic: Omit<ParsedSheetResult, 'rows'> | null;
  selectedMaKH: string;
  periodLabel: string;
  onUploadFile: (file: File) => void;
  onLoadDemo: () => void;
  onSheetChange: (sheetName: string) => void;
  onReparseWithMaKHColumn: (colHeader: string) => void;
  onSelectMaKH: (maKH: string) => void;
  onChangePeriod: (val: string) => void;
  onQuickCreateCustomer: (maKH: string, shortName: string) => void;
  onImportTariffExcel: (file: File) => void;
  onExportExcel: () => void;
  onBatchExport: () => void;
}

export const ReconcileWorkspace: React.FC<ReconcileWorkspaceProps> = ({
  customerConfigs,
  rawRows,
  fileName,
  sheetNames,
  selectedSheet,
  isReadingFile,
  fileError,
  parseDiagnostic,
  selectedMaKH,
  periodLabel,
  onUploadFile,
  onLoadDemo,
  onSheetChange,
  onReparseWithMaKHColumn,
  onSelectMaKH,
  onChangePeriod,
  onQuickCreateCustomer,
  onImportTariffExcel,
  onExportExcel,
  onBatchExport,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [orderFilter, setOrderFilter] = useState<OrderFilterType>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [customerSearch, setCustomerSearch] = useState('');
  const [manualMaKHCol, setManualMaKHCol] = useState('');

  // Group MaKH counts & names from ALL rows in Raw BI file (configured customers prioritized first)
  const maKHSummary = useMemo(() => {
    const counts: Record<string, number> = {};
    const names: Record<string, string> = {};
    for (const r of rawRows) {
      const id = String(r.MaKH ?? '').trim();
      if (!id) continue;
      counts[id] = (counts[id] || 0) + 1;
      if (!names[id] && r.TenKH) {
        names[id] = String(r.TenKH).trim();
      }
    }
    const ids = Object.keys(counts).sort((a, b) => {
      const aCfg = customerConfigs[a] ? 1 : 0;
      const bCfg = customerConfigs[b] ? 1 : 0;
      if (aCfg !== bCfg) return bCfg - aCfg;
      return counts[b] - counts[a];
    });
    const configuredCount = ids.filter((id) => Boolean(customerConfigs[id])).length;
    return { ids, counts, names, configuredCount };
  }, [rawRows, customerConfigs]);

  const filteredCustomerIds = useMemo(() => {
    const q = customerSearch.trim().toLowerCase();
    if (!q) return maKHSummary.ids;
    return maKHSummary.ids.filter((id) => {
      const cfg = customerConfigs[id];
      const name = cfg ? cfg.shortName : maKHSummary.names[id] || '';
      const legal = cfg?.legalName || '';
      return (
        id.toLowerCase().includes(q) ||
        name.toLowerCase().includes(q) ||
        legal.toLowerCase().includes(q)
      );
    });
  }, [maKHSummary, customerConfigs, customerSearch]);

  const activeConfig = selectedMaKH ? customerConfigs[selectedMaKH] : undefined;

  // Filter strictly by MaKH (no TrangThai filtering) and run calculations
  const customerRows = useMemo(() => {
    if (!selectedMaKH) return [];
    return rawRows.filter((r) => String(r.MaKH).trim() === selectedMaKH);
  }, [rawRows, selectedMaKH]);

  const reconciledOrders: ReconciledOrder[] = useMemo(() => {
    if (!activeConfig || customerRows.length === 0) return [];
    return customerRows.map((raw, idx) => ({
      stt: idx + 1,
      raw,
      calc: calculateOrderCharges(raw, activeConfig),
    }));
  }, [customerRows, activeConfig]);

  // Compute KPI totals
  const kpis = useMemo(() => {
    if (!activeConfig || reconciledOrders.length === 0) {
      return null;
    }
    let totalWeightKg = 0;
    let totalCalc = 0;
    let totalRaw = 0;
    let diffOrders = 0;

    for (const item of reconciledOrders) {
      totalWeightKg += item.calc.billedKg;
      totalCalc += item.calc.tongCuocBK;
      totalRaw += item.calc.tongCuocRaw;
      if (Math.abs(item.calc.chenhLech) >= 1) diffOrders++;
    }

    const diffTotal = totalCalc - totalRaw;
    const vatPct = Number(activeConfig.surcharges.vatPct) || 8;
    const vatAmount = Math.round(totalCalc * (vatPct / 100));
    const grandTotal = totalCalc + vatAmount;

    return {
      orderCount: reconciledOrders.length,
      totalWeightKg,
      totalCalc,
      totalRaw,
      diffTotal,
      diffOrders,
      vatPct,
      vatAmount,
      grandTotal,
    };
  }, [activeConfig, reconciledOrders]);

  // Filter counts & displayed slice
  const filterCounts = useMemo(() => {
    const returnStatuses =
      activeConfig?.surcharges?.returnStatuses &&
      activeConfig.surcharges.returnStatuses.length > 0
        ? activeConfig.surcharges.returnStatuses.map((s) => s.trim().toLowerCase())
        : ['trả thành công'];

    let diff = 0;
    let ret = 0;
    let surcharge = 0;
    for (const item of reconciledOrders) {
      if (Math.abs(item.calc.chenhLech) >= 1) diff++;
      const statusLower = String(item.raw.TrangThai || '').trim().toLowerCase();
      if (returnStatuses.includes(statusLower)) ret++;
      if (item.calc.phiVSVX > 0 || item.calc.phiKhaiGia > 0) surcharge++;
    }
    return {
      all: reconciledOrders.length,
      diff,
      return: ret,
      surcharge,
    };
  }, [reconciledOrders, activeConfig]);

  const filteredOrders = useMemo(() => {
    const returnStatuses =
      activeConfig?.surcharges?.returnStatuses &&
      activeConfig.surcharges.returnStatuses.length > 0
        ? activeConfig.surcharges.returnStatuses.map((s) => s.trim().toLowerCase())
        : ['trả thành công'];

    let list = reconciledOrders;
    if (orderFilter === 'diff') {
      list = list.filter((x) => Math.abs(x.calc.chenhLech) >= 1);
    } else if (orderFilter === 'return') {
      list = list.filter((x) =>
        returnStatuses.includes(String(x.raw.TrangThai || '').trim().toLowerCase())
      );
    } else if (orderFilter === 'surcharge') {
      list = list.filter((x) => x.calc.phiVSVX > 0 || x.calc.phiKhaiGia > 0);
    }

    const q = searchQuery.trim().toLowerCase();
    if (q) {
      list = list.filter((x) => {
        const tuTinh = String(readConfiguredOrderValue(x.raw, activeConfig, 'TuTinh') ?? '');
        const denTinh = String(readConfiguredOrderValue(x.raw, activeConfig, 'DenTinh') ?? '');
        return (
          String(x.raw.MaDH || '').toLowerCase().includes(q) ||
          String(x.raw.MaDHShop || '').toLowerCase().includes(q) ||
          tuTinh.toLowerCase().includes(q) ||
          denTinh.toLowerCase().includes(q) ||
          String(x.calc.routeCode || '').toLowerCase().includes(q)
        );
      });
    }
    return list;
  }, [reconciledOrders, orderFilter, searchQuery, activeConfig]);

  const displayedOrders = filteredOrders.slice(0, 300);

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      onUploadFile(e.dataTransfer.files[0]);
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) onUploadFile(file);
    e.target.value = '';
  };

  const unconfiguredRawName = customerRows[0]?.TenKH ? String(customerRows[0].TenKH) : '';

  return (
    <div className="space-y-6">
      {/* Top Control Grid: Step 1 (Upload) + Step 2 (Customer & Period) */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-stretch">
        {/* Step 1: Upload Raw Data */}
        <div className="lg:col-span-5 bg-white rounded-xl border border-slate-200 p-5 flex flex-col justify-between">
          <div>
            <div className="flex items-center justify-between gap-2 mb-3">
              <div className="flex items-center gap-2.5">
                <span className="w-6 h-6 rounded-md bg-ghn-orange text-white text-xs font-bold flex items-center justify-center shrink-0">
                  1
                </span>
                <h2 className="font-bold text-slate-900 text-sm sm:text-base">
                  Nạp Dữ Liệu Thô (Raw BI)
                </h2>
              </div>
              <button
                type="button"
                onClick={onLoadDemo}
                className="text-xs font-semibold text-ghn-navy hover:text-ghn-orange bg-slate-100 hover:bg-orange-50 px-3 py-1.5 rounded-lg transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Sparkles className="w-3.5 h-3.5" />
                <span>Nạp dữ liệu Demo</span>
              </button>
            </div>

            <div
              onClick={() => fileInputRef.current?.click()}
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragging(true);
              }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={handleDrop}
              className={`border-2 border-dashed rounded-xl p-5 text-center cursor-pointer transition-colors ${
                isDragging
                  ? 'border-ghn-orange bg-ghn-orange-light/60'
                  : 'border-slate-300 hover:border-ghn-orange bg-slate-50/70 hover:bg-ghn-orange-light/30'
              }`}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsb,.xlsx,.xls,.csv"
                className="hidden"
                onChange={handleFileChange}
              />
              <div className="w-10 h-10 rounded-lg bg-white border border-slate-200 flex items-center justify-center mx-auto mb-2.5">
                <UploadCloud className="w-5 h-5 text-ghn-orange" />
              </div>
              <p className="text-sm font-semibold text-slate-800">
                Kéo thả file <span className="text-ghn-orange">.xlsb, .xlsx, .csv</span> vào đây
              </p>
              <p className="text-xs text-slate-500 mt-1">
                Đọc trực tiếp file Raw_B2B lớn từ BI (không lọc trạng thái, lọc chuẩn theo MaKH)
              </p>
            </div>
          </div>

          <div className="mt-4 pt-3 border-t border-slate-100 space-y-2 text-xs">
            <div className="flex items-center justify-between gap-3">
              {isReadingFile ? (
                <span className="text-ghn-orange font-semibold flex items-center gap-1.5">
                  <Loader2 className="w-4 h-4 animate-spin shrink-0" />
                  <span>Đang đọc file {fileName} (vui lòng chờ với file lớn)...</span>
                </span>
              ) : fileError ? (
                <>
                  <span className="flex items-center gap-1.5 text-rose-700 font-semibold truncate">
                    <AlertTriangle className="w-4 h-4 shrink-0" />
                    <span className="truncate">{fileName}</span>
                  </span>
                  <span className="text-rose-700 font-semibold whitespace-nowrap shrink-0">
                    Lỗi đọc file
                  </span>
                </>
              ) : fileName && rawRows.length > 0 ? (
                <>
                  <span className="flex items-center gap-1.5 text-emerald-700 font-semibold truncate">
                    <CheckCircle2 className="w-4 h-4 shrink-0" />
                    <span className="truncate">
                      {fileName}
                      {selectedSheet ? ` · Sheet: ${selectedSheet}` : ''}
                    </span>
                  </span>
                  <span className="text-slate-700 font-mono font-semibold tabular-nums whitespace-nowrap shrink-0">
                    {rawRows.length.toLocaleString('vi-VN')} đơn ·{' '}
                    {maKHSummary.ids.length.toLocaleString('vi-VN')} KH
                  </span>
                </>
              ) : fileName ? (
                <>
                  <span className="flex items-center gap-1.5 text-amber-700 font-semibold truncate">
                    <AlertTriangle className="w-4 h-4 shrink-0" />
                    <span className="truncate">
                      {fileName}
                      {selectedSheet ? ` · Sheet: ${selectedSheet}` : ''}
                    </span>
                  </span>
                  <span className="text-amber-700 font-mono font-semibold tabular-nums whitespace-nowrap shrink-0">
                    0 dòng dữ liệu
                  </span>
                </>
              ) : (
                <span className="flex items-center gap-1.5 text-slate-500">
                  <Info className="w-4 h-4 text-slate-400 shrink-0" />
                  <span>Chưa có file raw nào được tải lên</span>
                </span>
              )}
            </div>

            {!isReadingFile && fileError && (
              <div className="bg-rose-50 border border-rose-200 rounded-lg p-2.5 text-[11px] text-rose-900">
                <p className="font-semibold">Không thể đọc tệp: {fileError}</p>
              </div>
            )}

            {!isReadingFile && fileName && rawRows.length === 0 && parseDiagnostic && (
              <div className="bg-amber-50 border border-amber-200 rounded-lg p-3 text-[11px] text-amber-900 space-y-2">
                <p className="font-semibold">
                  {parseDiagnostic.hasMaKHColumn
                    ? `Tìm thấy cột MaKH ở dòng ${parseDiagnostic.headerRowIdx + 1} (${parseDiagnostic.totalSheetRows.toLocaleString('vi-VN')} dòng), nhưng các dòng bên dưới đang trống giá trị MaKH.`
                    : `Chưa tự động khớp được cột "MaKH" trong 200 dòng đầu của sheet "${selectedSheet}".`}
                </p>
                {parseDiagnostic.detectedHeaders.length > 0 && (
                  <p className="text-amber-800 truncate">
                    Cột phát hiện ({parseDiagnostic.detectedHeaders.length}):{' '}
                    {parseDiagnostic.detectedHeaders.slice(0, 8).join(', ')}
                    {parseDiagnostic.detectedHeaders.length > 8 ? '…' : ''}
                  </p>
                )}
                {parseDiagnostic.availableColumns.length > 0 && (
                  <div className="flex flex-wrap items-center gap-2 pt-1">
                    <select
                      value={manualMaKHCol}
                      onChange={(e) => setManualMaKHCol(e.target.value)}
                      className="flex-1 min-w-[160px] border border-amber-300 bg-white rounded-md px-2 py-1 text-[11px] text-slate-800 font-medium focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="">-- Chọn cột chứa Mã KH thủ công --</option>
                      {parseDiagnostic.availableColumns.map((col) => (
                        <option key={`${col.colIdx}-${col.rawHeader}`} value={col.rawHeader}>
                          {col.rawHeader}
                        </option>
                      ))}
                    </select>
                    <button
                      type="button"
                      disabled={!manualMaKHCol}
                      onClick={() => onReparseWithMaKHColumn(manualMaKHCol)}
                      className="px-2.5 py-1 rounded-md bg-ghn-orange text-white font-semibold disabled:opacity-40 cursor-pointer whitespace-nowrap"
                    >
                      Đọc lại cột này
                    </button>
                  </div>
                )}
              </div>
            )}
          </div>
        </div>

        {/* Step 2: Select Customer & Period */}
        <div className="lg:col-span-7 bg-white rounded-xl border border-slate-200 p-5 flex flex-col justify-between">
          <div>
            <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
              <div className="flex items-center gap-2.5">
                <span className="w-6 h-6 rounded-md bg-ghn-orange text-white text-xs font-bold flex items-center justify-center shrink-0">
                  2
                </span>
                <h2 className="font-bold text-slate-900 text-sm sm:text-base">
                  Chọn Khách Hàng & Kỳ Đối Soát
                </h2>
              </div>

              {sheetNames.length >= 1 && (
                <div className="flex items-center gap-2">
                  <label htmlFor="raw-sheet-select" className="text-xs text-slate-500 font-medium">
                    Sheet dữ liệu ({sheetNames.length}):
                  </label>
                  <select
                    id="raw-sheet-select"
                    value={selectedSheet}
                    onChange={(e) => onSheetChange(e.target.value)}
                    className="text-xs border border-slate-300 rounded-lg px-2.5 py-1 bg-white font-medium text-slate-700 focus:outline-none focus:border-ghn-orange"
                  >
                    {sheetNames.map((name) => (
                      <option key={name} value={name}>
                        {name}
                      </option>
                    ))}
                  </select>
                </div>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-12 gap-4">
              <div className="sm:col-span-7">
                <div className="flex flex-wrap items-center justify-between gap-2 mb-1.5">
                  <label
                    htmlFor="selected-makh"
                    className="block text-xs font-semibold text-slate-600"
                  >
                    Mã Khách Hàng (MaKH)
                    {maKHSummary.ids.length > 0 && (
                      <span className="ml-1.5 font-normal text-slate-500 tabular-nums">
                        ({maKHSummary.ids.length.toLocaleString('vi-VN')} KH ·{' '}
                        {maKHSummary.configuredCount} đã có bảng giá)
                      </span>
                    )}
                  </label>
                </div>
                {maKHSummary.ids.length > 5 && (
                  <div className="relative mb-2">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={customerSearch}
                      onChange={(e) => {
                        const val = e.target.value;
                        setCustomerSearch(val);
                        const q = val.trim().toLowerCase();
                        if (q) {
                          const firstMatch = maKHSummary.ids.find((id) => {
                            const cfg = customerConfigs[id];
                            const name = cfg ? cfg.shortName : maKHSummary.names[id] || '';
                            const legal = cfg?.legalName || '';
                            return (
                              id.toLowerCase().includes(q) ||
                              name.toLowerCase().includes(q) ||
                              legal.toLowerCase().includes(q)
                            );
                          });
                          if (firstMatch && firstMatch !== selectedMaKH) {
                            onSelectMaKH(firstMatch);
                          }
                        }
                      }}
                      placeholder="Tìm nhanh Mã KH hoặc Tên khách hàng..."
                      className="w-full pl-8 pr-3 py-1.5 border border-slate-300 rounded-lg text-xs text-slate-800 focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                )}
                <select
                  id="selected-makh"
                  value={selectedMaKH}
                  onChange={(e) => onSelectMaKH(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg px-3 py-2.5 text-sm font-medium text-slate-900 bg-white focus:outline-none focus:ring-2 focus:ring-ghn-orange/20 focus:border-ghn-orange"
                >
                  {maKHSummary.ids.length === 0 ? (
                    <option value="">-- Vui lòng nạp file Raw hoặc Dữ liệu Demo --</option>
                  ) : filteredCustomerIds.length === 0 ? (
                    <option value={selectedMaKH}>
                      -- Không tìm thấy MaKH khớp &ldquo;{customerSearch}&rdquo; --
                    </option>
                  ) : (
                    filteredCustomerIds.map((id) => {
                      const cfg = customerConfigs[id];
                      const labelName = cfg ? cfg.shortName : maKHSummary.names[id] || 'Khách hàng mới';
                      const statusTag = cfg ? 'Đã có bảng giá' : 'Chưa có bảng giá';
                      return (
                        <option key={id} value={id}>
                          {id} — {labelName} ({maKHSummary.counts[id].toLocaleString('vi-VN')} đơn) [{statusTag}]
                        </option>
                      );
                    })
                  )}
                </select>

                {selectedMaKH && !activeConfig && rawRows.length > 0 && (
                  <div className="mt-2 bg-amber-50 border border-amber-200 rounded-lg p-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
                    <span className="text-amber-900">
                      Mã KH <b>{selectedMaKH}</b> {unconfiguredRawName ? `(${unconfiguredRawName})` : ''} chưa có bảng giá cấu hình.
                    </span>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <label className="bg-ghn-navy text-white font-semibold px-2.5 py-1 rounded-md hover:bg-ghn-navy-dark inline-flex items-center gap-1 cursor-pointer whitespace-nowrap">
                        <FileUp className="w-3.5 h-3.5" />
                        <span>Học từ File KH</span>
                        <input
                          type="file"
                          accept=".xlsx,.xls,.xlsb"
                          className="hidden"
                          onChange={(e) => {
                            const f = e.target.files?.[0];
                            if (f) onImportTariffExcel(f);
                            e.target.value = '';
                          }}
                        />
                      </label>
                      <button
                        type="button"
                        onClick={() => onQuickCreateCustomer(selectedMaKH, unconfiguredRawName)}
                        className="bg-ghn-orange text-white font-semibold px-2.5 py-1 rounded-md hover:bg-ghn-orange-dark inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
                      >
                        <Plus className="w-3.5 h-3.5" />
                        <span>Tạo tay</span>
                      </button>
                    </div>
                  </div>
                )}
              </div>

              <div className="sm:col-span-5">
                <label
                  htmlFor="period-label"
                  className="block text-xs font-semibold text-slate-600 mb-1.5"
                >
                  Tiêu đề Kỳ / Tháng Đối Soát
                </label>
                <input
                  id="period-label"
                  type="text"
                  value={periodLabel}
                  onChange={(e) => onChangePeriod(e.target.value)}
                  placeholder="VD: THÁNG 11-2026"
                  className="w-full border border-slate-300 rounded-lg px-3 py-2.5 text-sm font-semibold text-slate-900 focus:outline-none focus:ring-2 focus:ring-ghn-orange/20 focus:border-ghn-orange"
                />
                <p className="text-[11px] text-slate-400 mt-1">
                  Hiển thị tại tiêu đề Bảng Kê (Dòng 11)
                </p>
              </div>
            </div>
          </div>

          {/* Selected Customer Legal & Tariff Summary Strip */}
          <div className="mt-4 pt-3 border-t border-slate-100 grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs bg-slate-50 p-3 rounded-lg">
            {activeConfig ? (
              <>
                <div>
                  <span className="text-slate-500 block text-[11px]">Pháp nhân xuất HĐ</span>
                  <span className="font-bold text-slate-900 block truncate">
                    {activeConfig.legalName || activeConfig.shortName}
                  </span>
                  <span className="text-slate-500 font-mono text-[11px]">
                    MST: {activeConfig.taxCode || '—'}
                  </span>
                </div>
                <div>
                  <span className="text-slate-500 block text-[11px]">Cơ chế &amp; Công thức</span>
                  <span className="font-semibold text-ghn-navy block">
                    {activeConfig.routingMode === 'zone'
                      ? `Theo Vùng (${activeConfig.prices.length} tuyến)`
                      : 'Cặp Tỉnh Trực Tiếp (A → L)'}
                  </span>
                  <span className="text-slate-500 text-[11px] tabular-nums">
                    {(() => {
                      const method = getEffectivePricingMethod(activeConfig);
                      if (method === 'min20_plus_excess') return 'Min 20kg + Vượt 1kg';
                      if (method === 'flat_tier') return 'Tổng kg × Giá khung';
                      const count = activeConfig.weightBrackets?.length || 4;
                      const step = activeConfig.pricingFormula?.roundingStepKg ?? 1;
                      return `Khung động (${count} nấc · ${step === 0 ? 'kg thực' : `${step}kg`})`;
                    })()}{' '}
                    · VAT: <b>{activeConfig.surcharges.vatPct}%</b>
                    {activeConfig.learnedMeta?.verified100Pct && (
                      <span className="text-emerald-700 font-semibold"> · Khớp 100% mẫu</span>
                    )}
                  </span>
                  {activeConfig.learnedMeta?.selectedColumnSummary &&
                    activeConfig.learnedMeta.selectedColumnSummary.length > 0 && (
                      <span className="text-[11px] text-slate-600 block truncate mt-0.5">
                        {activeConfig.learnedMeta.selectedColumnSummary.join(' · ')}
                      </span>
                    )}
                  {activeConfig.learnedMeta?.learnedRuleSummary?.routeRule && (
                    <span
                      className="text-[11px] text-slate-500 block truncate mt-0.5"
                      title={`${activeConfig.learnedMeta.learnedRuleSummary.routeRule} · ${activeConfig.learnedMeta.learnedRuleSummary.weightRule}`}
                    >
                      Rule Tuyến: {activeConfig.learnedMeta.learnedRuleSummary.routeRule}
                    </span>
                  )}
                </div>
                <div>
                  <span className="text-slate-500 block text-[11px]">Quy tắc phụ phí</span>
                  <span className="font-semibold text-slate-800 block tabular-nums">
                    VSVX: <b className="text-ghn-orange">{activeConfig.surcharges.vsvxPct}%</b> · Trả hàng:{' '}
                    <b>{activeConfig.surcharges.returnPct}%</b>
                  </span>
                  <span className="text-slate-500 text-[11px] tabular-nums">
                    Khai giá: <b>{activeConfig.surcharges.insPct}%</b> (miễn ≤{' '}
                    {formatNum(activeConfig.surcharges.insThreshold)}đ)
                  </span>
                </div>
              </>
            ) : selectedMaKH && rawRows.length > 0 ? (
              <div className="sm:col-span-3 text-amber-800 font-medium">
                Chưa có thông tin pháp lý & bảng giá cho mã {selectedMaKH}. Nhấn &ldquo;Cấu hình ngay&rdquo; để thiết lập.
              </div>
            ) : (
              <div className="sm:col-span-3 text-slate-500">
                Chọn khách hàng để xem thông tin pháp lý & quy tắc tính cước.
              </div>
            )}
          </div>
        </div>
      </div>

      {/* KPI Summary Strip */}
      <div className="grid grid-cols-2 md:grid-cols-3 xl:grid-cols-6 gap-4">
        <div className="bg-white rounded-xl border border-slate-200 p-4">
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium mb-1">
            <span>Tổng Số Đơn</span>
            <Package className="w-4 h-4 text-slate-400" />
          </div>
          <div className="text-xl font-extrabold text-slate-900 font-mono tabular-nums">
            {kpis ? kpis.orderCount.toLocaleString('vi-VN') : '0'}
          </div>
          <div className="text-[11px] text-slate-500 mt-1 tabular-nums">
            Tổng KL: {kpis ? `${kpis.totalWeightKg.toLocaleString('vi-VN')} kg` : '0 kg'}
          </div>
        </div>

        <div className="bg-white rounded-xl border border-slate-200 p-4">
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium mb-1">
            <span>Cước Tính Lại</span>
            <Calculator className="w-4 h-4 text-ghn-orange" />
          </div>
          <div className="text-lg font-extrabold text-ghn-orange font-mono tabular-nums">
            {kpis ? formatVND(kpis.totalCalc) : '0 đ'}
          </div>
          <div className="text-[11px] text-slate-500 mt-1">Chưa VAT · Theo bảng giá</div>
        </div>

        <div className="bg-white rounded-xl border border-slate-200 p-4">
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium mb-1">
            <span>Cước Raw Hệ Thống</span>
            <Database className="w-4 h-4 text-slate-500" />
          </div>
          <div className="text-lg font-extrabold text-slate-800 font-mono tabular-nums">
            {kpis ? formatVND(kpis.totalRaw) : '0 đ'}
          </div>
          <div className="text-[11px] text-slate-500 mt-1">Cột TongCuoc trên BI</div>
        </div>

        <div className="bg-white rounded-xl border border-slate-200 p-4">
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium mb-1">
            <span>Chênh Lệch</span>
            <GitCompare className="w-4 h-4 text-amber-600" />
          </div>
          <div
            className={`text-lg font-extrabold font-mono tabular-nums ${
              !kpis
                ? 'text-slate-900'
                : kpis.diffTotal === 0
                  ? 'text-emerald-600'
                  : kpis.diffTotal > 0
                    ? 'text-amber-600'
                    : 'text-rose-600'
            }`}
          >
            {kpis ? `${kpis.diffTotal > 0 ? '+' : ''}${formatVND(kpis.diffTotal)}` : '0 đ'}
          </div>
          <div className="text-[11px] text-slate-500 mt-1 tabular-nums">
            {kpis ? `${kpis.diffOrders.toLocaleString('vi-VN')} đơn lệch cước` : '0 đơn lệch cước'}
          </div>
        </div>

        <div className="bg-white rounded-xl border border-slate-200 p-4">
          <div className="flex items-center justify-between text-slate-500 text-xs font-medium mb-1">
            <span>Thuế VAT ({activeConfig?.surcharges.vatPct ?? 8}%)</span>
            <Percent className="w-4 h-4 text-slate-400" />
          </div>
          <div className="text-lg font-extrabold text-slate-800 font-mono tabular-nums">
            {kpis ? formatVND(kpis.vatAmount) : '0 đ'}
          </div>
          <div className="text-[11px] text-slate-500 mt-1">Tính trên cước bảng kê</div>
        </div>

        <div className="bg-ghn-navy text-white rounded-xl border border-ghn-navy-dark p-4">
          <div className="flex items-center justify-between text-blue-100 text-xs font-medium mb-1">
            <span>Tổng Thanh Toán</span>
            <BadgeCheck className="w-4 h-4 text-emerald-300" />
          </div>
          <div className="text-lg font-extrabold text-white font-mono tabular-nums">
            {kpis ? formatVND(kpis.grandTotal) : '0 đ'}
          </div>
          <div className="text-[11px] text-blue-100 mt-1">Gồm VAT · Xuất hóa đơn</div>
        </div>
      </div>

      {/* Audit Table & Export Toolbar */}
      <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div className="p-4 sm:px-5 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          {/* Interactive Filter Controls */}
          <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg self-start">
            {(
              [
                { id: 'all', label: 'Tất cả đơn', count: filterCounts.all },
                { id: 'diff', label: 'Lệch vs Raw', count: filterCounts.diff },
                { id: 'return', label: 'Trả hàng', count: filterCounts.return },
                { id: 'surcharge', label: 'Có VSVX / Khai giá', count: filterCounts.surcharge },
              ] as const
            ).map((btn) => (
              <button
                key={btn.id}
                type="button"
                onClick={() => setOrderFilter(btn.id)}
                className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer tabular-nums ${
                  orderFilter === btn.id
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {btn.label} ({btn.count})
              </button>
            ))}
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <div className="relative flex-1 sm:flex-initial">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Tìm Mã ĐH, Mã Shop, Tỉnh..."
                className="pl-9 pr-3 py-2 border border-slate-300 rounded-lg text-xs w-full sm:w-56 focus:outline-none focus:border-ghn-orange"
              />
            </div>

            <button
              type="button"
              disabled={maKHSummary.configuredCount === 0}
              onClick={onBatchExport}
              title="Xuất riêng từng file Excel cho tất cả khách hàng đã có cấu hình trong file Raw"
              className="px-3.5 py-2 rounded-lg text-xs font-semibold border border-slate-300 text-slate-700 hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Layers className="w-4 h-4 text-ghn-navy" />
              <span>Xuất Hàng Loạt</span>
            </button>

            <button
              type="button"
              disabled={!activeConfig || customerRows.length === 0}
              onClick={onExportExcel}
              className="px-4 py-2 rounded-lg text-xs sm:text-sm font-bold bg-ghn-orange hover:bg-ghn-orange-dark text-white disabled:opacity-40 disabled:cursor-not-allowed flex items-center gap-2 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <FileDown className="w-4 h-4" />
              <span>Xuất Bảng Kê Excel (.xlsx)</span>
            </button>
          </div>
        </div>

        {/* Export Filename Preview Bar */}
        {activeConfig && customerRows.length > 0 && (
          <div className="bg-orange-50/70 px-5 py-2 border-b border-orange-100 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
            <div className="flex items-center gap-2">
              <FileCheck2 className="w-4 h-4 text-ghn-orange shrink-0" />
              <span>
                Tên file xuất dự kiến:{' '}
                <strong className="text-slate-900">
                  {buildExportFilename(activeConfig, periodLabel)}
                </strong>
              </span>
            </div>
            <span className="text-[11px] text-slate-500">
              Sheet duy nhất: <b>BK</b> (giá trị tĩnh · 34 cột chuẩn mẫu gửi khách, sắp xếp theo Tuyến &amp; Ngày GTTC)
            </span>
          </div>
        )}

        {/* Dense Financial Data Table */}
        <div className="overflow-x-auto max-h-[560px]">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-slate-100 text-slate-600 font-semibold sticky top-0 z-10 border-b border-slate-200">
              <tr>
                <th className="py-2.5 px-3 whitespace-nowrap">STT</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Mã ĐH</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Mã ĐH Shop</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Ngày Tạo</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Trạng Thái</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Hành Trình (Từ → Đến)</th>
                <th className="py-2.5 px-3 whitespace-nowrap">Tuyến</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">KL (g)</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Phí Giao Hàng</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Phí Trả Hàng</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Phí VSVX</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Phí Khai Giá</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Phí Khác</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap bg-orange-50/90 text-slate-900">
                  Tổng Cước BK
                </th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Cước Raw</th>
                <th className="py-2.5 px-3 text-right whitespace-nowrap">Chênh Lệch</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {reconciledOrders.length === 0 ? (
                <tr>
                  <td colSpan={16} className="py-16 text-center text-slate-400">
                    <div className="flex flex-col items-center gap-2.5 max-w-md mx-auto">
                      {rawRows.length > 0 && selectedMaKH && !activeConfig ? (
                        <>
                          <AlertTriangle className="w-9 h-9 text-amber-500" />
                          <p className="text-sm font-semibold text-slate-700">
                            Khách hàng {selectedMaKH} chưa có bảng giá
                          </p>
                          <p className="text-xs text-slate-500">
                            Chọn &ldquo;Học từ File KH&rdquo; ở mục 2 để hệ thống học từ file Excel hoàn chỉnh (BK, data bi, Price, Route, Zone) hoặc &ldquo;Tạo tay&rdquo; để nhập bảng giá.
                          </p>
                        </>
                      ) : (
                        <>
                          <Inbox className="w-9 h-9 text-slate-300" />
                          <p className="text-sm font-semibold text-slate-600">
                            Chưa có dữ liệu đối soát
                          </p>
                          <p className="text-xs text-slate-500">
                            Tải file Raw Excel/XLSB lên ở Bước 1 hoặc nhấn &ldquo;Nạp dữ liệu Demo&rdquo; để kiểm tra ngay.
                          </p>
                        </>
                      )}
                    </div>
                  </td>
                </tr>
              ) : filteredOrders.length === 0 ? (
                <tr>
                  <td colSpan={16} className="py-12 text-center text-slate-500">
                    Không tìm thấy đơn hàng nào khớp bộ lọc hiện tại.
                  </td>
                </tr>
              ) : (
                <>
                  {displayedOrders.map((item) => {
                    const r = item.raw;
                    const c = item.calc;
                    const dateStr = parseFlexibleDate(r.LoadDate).text;
                    const returnStatuses =
                      activeConfig?.surcharges?.returnStatuses &&
                      activeConfig.surcharges.returnStatuses.length > 0
                        ? activeConfig.surcharges.returnStatuses.map((s) => s.trim().toLowerCase())
                        : ['trả thành công'];
                    const isReturn = returnStatuses.includes(
                      String(r.TrangThai || '').trim().toLowerCase()
                    );
                    const diffClass =
                      Math.abs(c.chenhLech) < 1
                        ? 'text-slate-400'
                        : c.chenhLech > 0
                          ? 'text-amber-600 font-bold'
                          : 'text-rose-600 font-bold';

                    return (
                      <tr key={`${r.MaDH}-${item.stt}`} className="hover:bg-slate-50 transition-colors">
                        <td className="py-2.5 px-3 text-slate-500 font-mono tabular-nums">
                          {item.stt}
                        </td>
                        <td className="py-2.5 px-3 font-bold font-mono text-slate-900 whitespace-nowrap">
                          {r.MaDH}
                        </td>
                        <td className="py-2.5 px-3 text-slate-600 font-mono whitespace-nowrap">
                          {r.MaDHShop || '—'}
                        </td>
                        <td className="py-2.5 px-3 text-slate-600 font-mono tabular-nums whitespace-nowrap">
                          {dateStr}
                        </td>
                        <td className="py-2.5 px-3 whitespace-nowrap">
                          <span
                            className={`font-semibold ${
                              isReturn ? 'text-rose-700' : 'text-emerald-700'
                            }`}
                          >
                            {r.TrangThai || 'Giao thành công'}
                          </span>
                        </td>
                        <td className="py-2.5 px-3 whitespace-nowrap text-slate-700">
                          <span className="font-medium">
                            {resolveProvinceOrFromQuan(
                              readConfiguredOrderValue(r, activeConfig, 'TuTinh'),
                              readConfiguredOrderValue(r, activeConfig, 'TuQuan'),
                              activeConfig
                            )}
                          </span>
                          <span className="text-slate-400 mx-1">→</span>
                          <span className="font-medium">
                            {resolveProvinceOrFromQuan(
                              readConfiguredOrderValue(r, activeConfig, 'DenTinh'),
                              readConfiguredOrderValue(r, activeConfig, 'DenQuan'),
                              activeConfig
                            )}
                          </span>
                          {c.isVSVX && (
                            <span
                              className="ml-1.5 text-[11px] font-semibold text-ghn-orange"
                              title={String(readConfiguredOrderValue(r, activeConfig, 'DenQuan') || '')}
                            >
                              · VSVX
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-3 whitespace-nowrap font-semibold text-ghn-navy">
                          {c.routeCode}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-700">
                          {formatNum(
                            extractOrderWeightGrams(r, activeConfig?.pricingFormula, activeConfig)
                          )}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums font-semibold text-slate-800">
                          {formatNum(c.phiGiaoHang)}
                        </td>
                        <td
                          className={`py-2.5 px-3 text-right font-mono tabular-nums ${
                            c.phiTraHang > 0 ? 'text-rose-600 font-semibold' : 'text-slate-400'
                          }`}
                        >
                          {formatNum(c.phiTraHang)}
                        </td>
                        <td
                          className={`py-2.5 px-3 text-right font-mono tabular-nums ${
                            c.phiVSVX > 0 ? 'text-ghn-orange font-semibold' : 'text-slate-400'
                          }`}
                        >
                          {formatNum(c.phiVSVX)}
                        </td>
                        <td
                          className={`py-2.5 px-3 text-right font-mono tabular-nums ${
                            c.phiKhaiGia > 0 ? 'text-indigo-600 font-semibold' : 'text-slate-400'
                          }`}
                        >
                          {formatNum(c.phiKhaiGia)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-600">
                          {formatNum(c.phiKhacRaw)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums font-extrabold text-slate-900 bg-orange-50/40">
                          {formatNum(c.tongCuocBK)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-500">
                          {formatNum(c.tongCuocRaw)}
                        </td>
                        <td className={`py-2.5 px-3 text-right font-mono tabular-nums ${diffClass}`}>
                          {c.chenhLech > 0 ? '+' : ''}
                          {formatNum(c.chenhLech)}
                        </td>
                      </tr>
                    );
                  })}
                  {filteredOrders.length > 300 && (
                    <tr>
                      <td
                        colSpan={16}
                        className="py-3 px-4 text-center text-xs text-slate-600 bg-slate-50 font-medium"
                      >
                        Đang hiển thị 300 / {filteredOrders.length.toLocaleString('vi-VN')} đơn hàng
                        trên giao diện. File Excel xuất ra sẽ bao gồm đầy đủ 100% (
                        {filteredOrders.length.toLocaleString('vi-VN')} đơn).
                      </td>
                    </tr>
                  )}
                </>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
