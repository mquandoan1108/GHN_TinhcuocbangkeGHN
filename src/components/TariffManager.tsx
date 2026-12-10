import React from 'react';
import {
  Copy,
  Download,
  Edit3,
  FileUp,
  PlusCircle,
  ShieldCheck,
  Trash2,
} from 'lucide-react';
import { CustomerConfig, CustomerConfigMap } from '../types/billing';
import {
  formatNum,
  getBracketPrice,
  getDisplayWeightBrackets,
  getEffectivePricingMethod,
} from '../utils/pricingEngine';

interface TariffManagerProps {
  customerConfigs: CustomerConfigMap;
  onOpenNew: () => void;
  onEditCustomer: (maKH: string) => void;
  onDuplicateCustomer: (maKH: string) => void;
  onDeleteCustomer: (maKH: string) => void;
  onDownloadTemplate: () => void;
  onImportTariffExcel: (file: File) => void;
  onExportJson: () => void;
  onImportJson: (file: File) => void;
  onResetDefaults: () => void;
}

const FORMULA_MODE_LABELS: Record<string, string> = {
  base_plus_excess: 'Nền Min + Vượt',
  total_times_rate: 'Tổng kg × Giá khung',
  progressive_steps: 'Lũy tiến từng nấc',
  flat_bracket: 'Trọn gói theo khung',
};

function formatPricingSummary(c: CustomerConfig, bracketCount: number): string {
  const method = getEffectivePricingMethod(c);
  if (method === 'min20_plus_excess') return 'Min 20kg + Vượt 1kg';
  if (method === 'flat_tier') return 'Tổng kg × Giá khung';
  const modeLabel = c.pricingFormula?.mode
    ? FORMULA_MODE_LABELS[c.pricingFormula.mode] || 'Khung động'
    : 'Khung động';
  const step = c.pricingFormula?.roundingStepKg ?? 1;
  const roundLabel = step === 0 ? 'Không làm tròn' : `Làm tròn ${step}kg`;
  return `Khung động (${bracketCount} nấc) · ${modeLabel} · ${roundLabel}`;
}

export const TariffManager: React.FC<TariffManagerProps> = ({
  customerConfigs,
  onOpenNew,
  onEditCustomer,
  onDuplicateCustomer,
  onDeleteCustomer,
  onDownloadTemplate,
  onImportTariffExcel,
  onExportJson,
  onImportJson,
  onResetDefaults,
}) => {
  const customers = Object.values(customerConfigs);

  return (
    <div className="space-y-6">
      {/* Top Action Bar */}
      <div className="bg-white rounded-xl border border-slate-200 p-5 flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div>
          <h2 className="text-base sm:text-lg font-bold text-slate-900">
            Danh Sách Cấu Hình &amp; Bảng Giá Khách Hàng B2B
          </h2>
          <p className="text-xs text-slate-500 mt-1">
            Mỗi khách hàng có bảng giá và công thức riêng. Tải lên file Excel hoàn thiện (BK, data bi, Price, Route, Zone) để tự động ghép sheet, đọc nấc cân nặng và học công thức tính.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            onClick={onDownloadTemplate}
            className="px-3.5 py-2 rounded-lg text-xs font-semibold border border-slate-300 text-slate-700 hover:bg-slate-50 flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-4 h-4 text-ghn-navy" />
            <span>Tải File Mẫu Bảng Giá</span>
          </button>

          <label className="px-3.5 py-2 rounded-lg text-xs font-semibold border border-ghn-navy text-ghn-navy hover:bg-blue-50 cursor-pointer flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0">
            <FileUp className="w-4 h-4" />
            <span>Import &amp; Học từ File KH</span>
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
            onClick={onOpenNew}
            className="px-4 py-2 rounded-lg text-xs sm:text-sm font-bold bg-ghn-orange hover:bg-ghn-orange-dark text-white flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <PlusCircle className="w-4 h-4" />
            <span>Thêm Khách Hàng Mới</span>
          </button>
        </div>
      </div>

      {/* Customer Cards Grid */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        {customers.map((c) => {
          const brackets = getDisplayWeightBrackets(c);
          return (
            <div
              key={c.maKH}
              className="bg-white rounded-xl border border-slate-200 p-5 flex flex-col justify-between hover:border-slate-300 transition-colors"
            >
              <div>
                <div className="flex items-start justify-between gap-3 mb-3">
                  <div className="min-w-0">
                    <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-slate-500 mb-1">
                      <span className="font-mono font-bold text-slate-900">MaKH: {c.maKH}</span>
                      <span aria-hidden="true">·</span>
                      <span
                        className={`font-semibold ${
                          c.routingMode === 'zone' ? 'text-ghn-navy' : 'text-purple-700'
                        }`}
                      >
                        {c.routingMode === 'zone'
                          ? `Theo Vùng (${c.prices.length} tuyến)`
                          : `Cặp Tỉnh Trực Tiếp (${c.prices.length} tuyến)`}
                      </span>
                      <span aria-hidden="true">·</span>
                      <span className="text-slate-600 font-medium">
                        {formatPricingSummary(c, brackets.length)}
                      </span>
                    </div>
                    <h3 className="font-extrabold text-base text-slate-900 truncate">
                      {c.shortName}
                    </h3>
                    <p className="text-xs font-semibold text-slate-700 mt-1 truncate">
                      {c.legalName || '—'}
                    </p>
                    <p className="text-[11px] text-slate-500 mt-0.5 truncate">
                      MST: <span className="font-mono">{c.taxCode || '—'}</span> · ĐC:{' '}
                      {c.address || '—'}
                    </p>
                    {c.learnedMeta?.sourceFileName && (
                      <p className="text-[11px] text-emerald-700 font-medium mt-0.5 truncate tabular-nums">
                        Học từ file: {c.learnedMeta.sourceFileName}
                        {c.learnedMeta.sampleTotal > 0 &&
                          ` · ${c.learnedMeta.verified100Pct ? 'Đã kiểm chứng khớp 100%' : 'Khớp'} (${c.learnedMeta.sampleExactMatch}/${c.learnedMeta.sampleTotal} đơn mẫu)`}
                      </p>
                    )}
                  </div>

                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => onEditCustomer(c.maKH)}
                      className="p-2 rounded-lg text-slate-600 hover:text-ghn-orange hover:bg-orange-50 transition-colors cursor-pointer"
                      title="Chỉnh sửa bảng giá"
                    >
                      <Edit3 className="w-4 h-4" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onDuplicateCustomer(c.maKH)}
                      className="p-2 rounded-lg text-slate-600 hover:text-ghn-navy hover:bg-blue-50 transition-colors cursor-pointer"
                      title="Nhân bản bảng giá cho khách mới"
                    >
                      <Copy className="w-4 h-4" />
                    </button>
                    <button
                      type="button"
                      onClick={() => onDeleteCustomer(c.maKH)}
                      className="p-2 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors cursor-pointer"
                      title="Xóa cấu hình"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </div>

                {/* Clean unboxed surcharge metadata strip */}
                <div className="py-2.5 mb-3 border-y border-slate-100 flex flex-wrap items-center gap-x-4 gap-y-1 text-xs tabular-nums">
                  <span>
                    VSVX: <strong className="text-ghn-orange">{c.surcharges.vsvxPct}%</strong>
                  </span>
                  <span className="text-slate-300" aria-hidden="true">
                    |
                  </span>
                  <span>
                    Trả hàng: <strong className="text-slate-800">{c.surcharges.returnPct}%</strong>
                  </span>
                  <span className="text-slate-300" aria-hidden="true">
                    |
                  </span>
                  <span>
                    Khai giá: <strong className="text-slate-800">{c.surcharges.insPct}%</strong>{' '}
                    <span className="text-slate-500">
                      (miễn ≤ {formatNum(c.surcharges.insThreshold)}đ)
                    </span>
                  </span>
                  <span className="text-slate-300" aria-hidden="true">
                    |
                  </span>
                  <span>
                    VAT: <strong className="text-slate-800">{c.surcharges.vatPct}%</strong>
                  </span>
                </div>

                {/* Dynamic Price Preview Table */}
                <div className="overflow-x-auto border border-slate-200 rounded-lg">
                  <table className="w-full text-[11px] text-left">
                    <thead className="bg-slate-50 text-slate-600 font-semibold border-b border-slate-200">
                      <tr>
                        <th className="py-1.5 px-2.5 whitespace-nowrap">Tuyến</th>
                        {brackets.map((b) => (
                          <th key={b.id} className="py-1.5 px-2.5 text-right whitespace-nowrap">
                            {b.label}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {c.prices.slice(0, 6).map((p) => (
                        <tr key={p.code}>
                          <td className="py-1.5 px-2.5 font-bold text-slate-800 whitespace-nowrap">
                            {p.code}
                          </td>
                          {brackets.map((b) => (
                            <td
                              key={b.id}
                              className="py-1.5 px-2.5 text-right font-mono tabular-nums text-slate-700 whitespace-nowrap"
                            >
                              {formatNum(getBracketPrice(p, b.id))}
                            </td>
                          ))}
                        </tr>
                      ))}
                      {c.prices.length > 6 && (
                        <tr>
                          <td
                            colSpan={brackets.length + 1}
                            className="py-1.5 px-2.5 text-center text-slate-500 italic"
                          >
                            ... và {c.prices.length - 6} tuyến khác (nhấn Sửa để xem đủ)
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          );
        })}
      </div>

      {/* Backup / Restore Footer */}
      <div className="bg-slate-100 rounded-xl border border-slate-200 p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 text-xs text-slate-600">
        <div className="flex items-center gap-2">
          <ShieldCheck className="w-4 h-4 text-emerald-600 shrink-0" />
          <span>Sao lưu & đồng bộ cấu hình bảng giá sang máy tính khác bằng file JSON:</span>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={onExportJson}
            className="px-3 py-1.5 rounded-lg bg-white border border-slate-300 font-semibold hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
          >
            Xuất Backup JSON
          </button>
          <label className="px-3 py-1.5 rounded-lg bg-white border border-slate-300 font-semibold hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap">
            Khôi phục JSON
            <input
              type="file"
              accept=".json"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) onImportJson(f);
                e.target.value = '';
              }}
            />
          </label>
          <button
            type="button"
            onClick={onResetDefaults}
            className="px-3 py-1.5 rounded-lg text-rose-600 hover:bg-rose-50 font-medium transition-colors cursor-pointer whitespace-nowrap"
          >
            Khôi phục mặc định 2 KH mẫu
          </button>
        </div>
      </div>
    </div>
  );
};
