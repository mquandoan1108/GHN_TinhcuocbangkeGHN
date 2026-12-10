import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  FileSpreadsheet,
  GitMerge,
  Save,
  Sliders,
  X,
} from 'lucide-react';
import {
  BracketCalculationMode,
  CustomerConfig,
  WeightBracket,
  WeightRoundingStep,
} from '../types/billing';
import { formatNum } from '../utils/pricingEngine';
import {
  learnTariffFromWorkbook,
  SheetRole,
  SheetRoleMapping,
  verifyLearnedConfig,
  WorkbookInspection,
} from '../utils/tariffWorkbookLearner';

interface TariffImportWizardProps {
  inspection: WorkbookInspection | null;
  onClose: () => void;
  onSave: (config: CustomerConfig) => void;
  onWarn: (msg: string) => void;
}

const ROLE_LABELS: Record<SheetRole, string> = {
  bk: 'BK — Thông tin KH & Bảng kê mẫu',
  data_bi: 'Data BI — Dữ liệu & Công thức tính',
  price: 'Price — Bảng đơn giá & Khung kg',
  route: 'Route — Bảng tra Tuyến',
  zone: 'Zone — Bảng phân Vùng (Tỉnh → Vùng)',
  info: 'Info — Sheet thông tin cấu hình',
  ignore: 'Bỏ qua (Không dùng)',
};

function getSheetRole(name: string, mapping: SheetRoleMapping): SheetRole {
  if (mapping.bkSheet === name) return 'bk';
  if (mapping.dataBiSheet === name) return 'data_bi';
  if (mapping.priceSheet === name) return 'price';
  if (mapping.routeSheet === name) return 'route';
  if (mapping.zoneSheet === name) return 'zone';
  if (mapping.infoSheet === name) return 'info';
  return 'ignore';
}

export const TariffImportWizard: React.FC<TariffImportWizardProps> = ({
  inspection,
  onClose,
  onSave,
  onWarn,
}) => {
  const [step, setStep] = useState<1 | 2 | 3>(1);
  const [mapping, setMapping] = useState<SheetRoleMapping>(
    () =>
      inspection?.defaultMapping || {
        bkSheet: '',
        dataBiSheet: '',
        priceSheet: '',
        routeSheet: '',
        zoneSheet: '',
        infoSheet: '',
      }
  );

  const initialAnalysis = useMemo(() => {
    if (!inspection) return null;
    return learnTariffFromWorkbook(inspection, mapping);
  }, [inspection, mapping]);

  const [draftConfig, setDraftConfig] = useState<CustomerConfig | null>(
    () => initialAnalysis?.config || null
  );

  // Sync draftConfig whenever user updates sheet mapping
  const handleRoleChange = (sheetName: string, newRole: SheetRole) => {
    if (!inspection) return;
    const next: SheetRoleMapping = { ...mapping };
    // Remove sheetName from any previous role
    (Object.keys(next) as (keyof SheetRoleMapping)[]).forEach((k) => {
      if (next[k] === sheetName) next[k] = '';
    });
    if (newRole === 'bk') next.bkSheet = sheetName;
    if (newRole === 'data_bi') next.dataBiSheet = sheetName;
    if (newRole === 'price') next.priceSheet = sheetName;
    if (newRole === 'route') next.routeSheet = sheetName;
    if (newRole === 'zone') next.zoneSheet = sheetName;
    if (newRole === 'info') next.infoSheet = sheetName;

    setMapping(next);
    const relearned = learnTariffFromWorkbook(inspection, next);
    setDraftConfig(relearned.config);
  };

  const liveVerification = useMemo(() => {
    if (!draftConfig || !initialAnalysis) {
      return { sampleTotal: 0, sampleExactMatch: 0, sampleFeeOnlyMatch: 0, mismatches: [] };
    }
    return verifyLearnedConfig(draftConfig, initialAnalysis.sampleRows);
  }, [draftConfig, initialAnalysis]);

  if (!inspection || !initialAnalysis || !draftConfig) return null;

  const brackets = draftConfig.weightBrackets || [];
  const formula = draftConfig.pricingFormula || {
    mode: 'base_plus_excess' as BracketCalculationMode,
    roundingStepKg: 1 as WeightRoundingStep,
    baseMinKg: 20,
    weightField: 'KLTinhCuoc' as const,
  };

  const updateFormulaField = <K extends keyof typeof formula>(
    key: K,
    val: (typeof formula)[K]
  ) => {
    setDraftConfig((prev) =>
      prev
        ? {
            ...prev,
            pricingMethod: 'dynamic_brackets',
            pricingFormula: {
              ...(prev.pricingFormula || formula),
              [key]: val,
            },
          }
        : prev
    );
  };

  const updateBracket = (idx: number, patch: Partial<WeightBracket>) => {
    setDraftConfig((prev) => {
      if (!prev) return prev;
      const nextBrackets = (prev.weightBrackets || []).map((b, i) =>
        i === idx ? { ...b, ...patch } : b
      );
      return { ...prev, weightBrackets: nextBrackets };
    });
  };

  const updateTierRate = (tierIdx: number, bracketId: string, rawVal: string) => {
    const val = Number(rawVal) || 0;
    setDraftConfig((prev) => {
      if (!prev) return prev;
      const nextPrices = prev.prices.map((p, i) => {
        if (i !== tierIdx) return p;
        return {
          ...p,
          bracketPrices: {
            ...(p.bracketPrices || {}),
            [bracketId]: val,
          },
        };
      });
      return { ...prev, prices: nextPrices };
    });
  };

  const handleConfirmSave = () => {
    const maKH = draftConfig.maKH.trim();
    const shortName = draftConfig.shortName.trim();
    if (!maKH || !shortName) {
      onWarn('Vui lòng nhập đầy đủ Mã Khách Hàng (MaKH) và Tên Viết Tắt trước khi lưu.');
      setStep(2);
      return;
    }
    if (draftConfig.prices.length === 0) {
      onWarn('Bảng đơn giá đang trống. Hãy kiểm tra lại sheet Price ở Bước 1.');
      setStep(1);
      return;
    }

    const finalConfig: CustomerConfig = {
      ...draftConfig,
      maKH,
      shortName,
      pricingMethod: 'dynamic_brackets',
      learnedMeta: {
        sourceFileName: inspection.fileName,
        sheetMapping: {
          bkSheet: mapping.bkSheet || undefined,
          dataBiSheet: mapping.dataBiSheet || undefined,
          priceSheet: mapping.priceSheet || undefined,
          routeSheet: mapping.routeSheet || undefined,
          zoneSheet: mapping.zoneSheet || undefined,
        },
        sampleTotal: liveVerification.sampleTotal,
        sampleExactMatch: liveVerification.sampleExactMatch,
        warnings: initialAnalysis.questionsForUser,
        importedAt: new Date().toISOString(),
      },
    };
    onSave(finalConfig);
  };

  const unmappedExtra = inspection.sheets.filter(
    (s) => getSheetRole(s.name, mapping) === 'ignore'
  );

  return (
    <div
      className="fixed inset-0 bg-slate-900/65 backdrop-blur-xs z-40 flex items-center justify-center p-3 sm:p-5 overflow-y-auto"
      role="dialog"
      aria-modal="true"
      aria-labelledby="import-wizard-title"
    >
      <div className="bg-white rounded-xl border border-slate-200 w-full max-w-6xl max-h-[94vh] flex flex-col overflow-hidden my-auto shadow-xl">
        {/* Header */}
        <div className="px-6 py-4 bg-slate-900 text-white flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <div className="w-9 h-9 rounded-lg bg-ghn-orange flex items-center justify-center shrink-0">
              <GitMerge className="w-4 h-4 text-white" />
            </div>
            <div className="min-w-0">
              <h3 id="import-wizard-title" className="font-bold text-base truncate">
                Import &amp; Học Bảng Giá Từ File Khách Hàng
              </h3>
              <p className="text-xs text-slate-300 truncate">
                {inspection.fileName} · {inspection.sheets.length} sheet
                {liveVerification.sampleTotal > 0 &&
                  ` · Đối chiếu ${liveVerification.sampleExactMatch}/${liveVerification.sampleTotal} đơn mẫu khớp`}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="text-slate-300 hover:text-white p-1.5 rounded-lg transition-colors cursor-pointer"
            aria-label="Đóng"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Step Navigation Bar */}
        <div className="px-6 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg">
            {[
              { id: 1 as const, label: '1. Ghép các Sheet', icon: FileSpreadsheet },
              { id: 2 as const, label: '2. Công thức & Khung giá', icon: Sliders },
              {
                id: 3 as const,
                label: `3. Kiểm chứng mẫu (${liveVerification.sampleExactMatch}/${liveVerification.sampleTotal})`,
                icon: CheckCircle2,
              },
            ].map((tab) => {
              const Icon = tab.icon;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setStep(tab.id)}
                  className={`px-3 py-1.5 rounded-md text-xs font-semibold flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    step === tab.id
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <Icon className="w-3.5 h-3.5" />
                  <span>{tab.label}</span>
                </button>
              );
            })}
          </div>

          <div className="text-xs text-slate-600 tabular-nums">
            {draftConfig.prices.length} tuyến · {brackets.length} khung cân nặng ·{' '}
            {draftConfig.routingMode === 'zone'
              ? `${draftConfig.zoneRoutes.length} cặp Vùng`
              : `${draftConfig.directRoutes.length} cặp Tỉnh`}
          </div>
        </div>

        {/* Content Body */}
        <div className="p-6 overflow-y-auto flex-1 space-y-6">
          {/* Ambiguities / Questions Callout */}
          {initialAnalysis.questionsForUser.length > 0 && (
            <div className="bg-amber-50 border border-amber-200 rounded-xl p-4 text-xs text-amber-950 space-y-1.5">
              <div className="font-bold flex items-center gap-2 text-amber-900">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                <span>Điểm cần bạn kiểm tra / xác nhận trong file này</span>
              </div>
              <ul className="list-disc pl-5 space-y-1 text-amber-900">
                {initialAnalysis.questionsForUser.map((q, idx) => (
                  <li key={idx}>{q}</li>
                ))}
              </ul>
            </div>
          )}

          {/* STEP 1: Sheet Role Matching */}
          {step === 1 && (
            <div className="space-y-4">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                <div>
                  <h4 className="text-sm font-bold text-slate-900">
                    Ghép Vai Trò Từng Sheet Trong File Excel
                  </h4>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Hệ thống tự động nhận diện dựa trên tên sheet, tiêu đề cột và công thức Excel. Bạn có thể đổi lại vai trò nếu cần.
                  </p>
                </div>
                {unmappedExtra.length > 0 && (
                  <span className="text-xs font-medium text-amber-700">
                    {unmappedExtra.length} sheet đang để Bỏ qua
                  </span>
                )}
              </div>

              <div className="overflow-x-auto border border-slate-200 rounded-xl">
                <table className="w-full text-xs text-left">
                  <thead className="bg-slate-100 text-slate-700 font-semibold border-b border-slate-200">
                    <tr>
                      <th className="py-2.5 px-3">Tên Sheet</th>
                      <th className="py-2.5 px-3 text-right">Kích thước</th>
                      <th className="py-2.5 px-3">Cột / Công thức phát hiện</th>
                      <th className="py-2.5 px-3 w-72">Vai trò trong báo giá</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {inspection.sheets.map((s) => {
                      const currentRole = getSheetRole(s.name, mapping);
                      return (
                        <tr key={s.name} className="hover:bg-slate-50">
                          <td className="py-3 px-3 align-top">
                            <div className="font-bold text-slate-900">{s.name}</div>
                            <div className="text-[11px] text-slate-500 mt-0.5">{s.reason}</div>
                          </td>
                          <td className="py-3 px-3 text-right font-mono tabular-nums text-slate-600 align-top whitespace-nowrap">
                            {s.rowCount.toLocaleString('vi-VN')} dòng × {s.colCount} cột
                          </td>
                          <td className="py-3 px-3 align-top space-y-1">
                            <div className="text-slate-700">
                              {s.detectedHeaders.length > 0
                                ? s.detectedHeaders.slice(0, 7).join(' · ')
                                : '—'}
                              {s.detectedHeaders.length > 7 ? ' …' : ''}
                            </div>
                            {s.hasFormulas && (
                              <div className="text-[11px] font-mono text-ghn-navy truncate max-w-md">
                                Công thức mẫu: {s.sampleFormulas[0]}
                              </div>
                            )}
                          </td>
                          <td className="py-3 px-3 align-top">
                            <select
                              value={currentRole}
                              onChange={(e) =>
                                handleRoleChange(s.name, e.target.value as SheetRole)
                              }
                              className={`w-full border rounded-lg px-2.5 py-1.5 text-xs font-semibold focus:outline-none focus:border-ghn-orange ${
                                currentRole === 'ignore'
                                  ? 'border-slate-300 bg-slate-50 text-slate-600'
                                  : 'border-ghn-navy/40 bg-blue-50/40 text-ghn-navy'
                              }`}
                            >
                              {(Object.keys(ROLE_LABELS) as SheetRole[]).map((rKey) => (
                                <option key={rKey} value={rKey}>
                                  {ROLE_LABELS[rKey]}
                                </option>
                              ))}
                            </select>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              {initialAnalysis.learnedNotes.length > 0 && (
                <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 text-xs space-y-1.5">
                  <div className="font-bold text-slate-800">Tóm tắt kết quả đọc từ các sheet đã ghép:</div>
                  <ul className="list-disc pl-5 space-y-1 text-slate-700">
                    {initialAnalysis.learnedNotes.map((note, idx) => (
                      <li key={idx}>{note}</li>
                    ))}
                  </ul>
                </div>
              )}
            </div>
          )}

          {/* STEP 2: Learned Formula, Customer Metadata & Dynamic Brackets */}
          {step === 2 && (
            <div className="space-y-6">
              {/* Customer Metadata */}
              <div>
                <h4 className="text-sm font-bold text-slate-900 mb-3">
                  01. Thông Tin Khách Hàng (Rút trích từ BK / Data BI)
                </h4>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Mã Khách Hàng (MaKH) *
                    </label>
                    <input
                      type="text"
                      value={draftConfig.maKH}
                      onChange={(e) =>
                        setDraftConfig((prev) => (prev ? { ...prev, maKH: e.target.value } : prev))
                      }
                      placeholder="VD: 5552098"
                      className="w-full border border-slate-300 rounded-lg px-3 py-2 text-xs font-mono font-bold focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Tên Viết Tắt / Thương Hiệu *
                    </label>
                    <input
                      type="text"
                      value={draftConfig.shortName}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev ? { ...prev, shortName: e.target.value } : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-3 py-2 text-xs font-semibold focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Mã Số Thuế
                    </label>
                    <input
                      type="text"
                      value={draftConfig.taxCode}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev ? { ...prev, taxCode: e.target.value } : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-3 py-2 text-xs font-mono focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                  <div className="sm:col-span-2">
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Tên Công Ty Xuất Hóa Đơn
                    </label>
                    <input
                      type="text"
                      value={draftConfig.legalName}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev ? { ...prev, legalName: e.target.value } : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-3 py-2 text-xs focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Người Liên Hệ
                    </label>
                    <input
                      type="text"
                      value={draftConfig.contact}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev ? { ...prev, contact: e.target.value } : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-3 py-2 text-xs focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                  <div className="sm:col-span-3">
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Địa Chỉ
                    </label>
                    <input
                      type="text"
                      value={draftConfig.address}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev ? { ...prev, address: e.target.value } : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-3 py-2 text-xs focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                </div>
              </div>

              {/* Learned Formula Rules */}
              <div className="pt-5 border-t border-slate-200">
                <h4 className="text-sm font-bold text-slate-900 mb-3">
                  02. Công Thức Tính Tiền &amp; Tra Tuyến Học Từ Sheet Data BI
                </h4>

                {initialAnalysis.formulaSamples.deliveryFormula && (
                  <div className="mb-3 bg-slate-900 text-slate-100 rounded-lg p-3 text-[11px] font-mono overflow-x-auto">
                    <span className="text-slate-400">Công thức gốc trong Data BI: </span>
                    <span className="text-emerald-300">
                      {initialAnalysis.formulaSamples.deliveryFormula}
                    </span>
                  </div>
                )}

                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Kiểu tính cước theo khung
                    </label>
                    <select
                      value={formula.mode}
                      onChange={(e) =>
                        updateFormulaField('mode', e.target.value as BracketCalculationMode)
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="base_plus_excess">Phí Min + Phần vượt × Đơn giá</option>
                      <option value="total_times_rate">Tổng kg làm tròn × Đơn giá khung</option>
                      <option value="progressive_steps">Lũy tiến từng nấc cân nặng</option>
                      <option value="flat_bracket">Trọn gói cố định theo từng khung</option>
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Bước làm tròn cân nặng
                    </label>
                    <select
                      value={String(formula.roundingStepKg)}
                      onChange={(e) =>
                        updateFormulaField(
                          'roundingStepKg',
                          Number(e.target.value) as WeightRoundingStep
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="1">Làm tròn lên từng 1 kg</option>
                      <option value="0.5">Làm tròn lên từng 0.5 kg</option>
                      <option value="0.1">Làm tròn lên từng 0.1 kg</option>
                      <option value="0">Không làm tròn (tính chính xác)</option>
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Mốc Min cơ sở (kg)
                    </label>
                    <input
                      type="number"
                      step="0.5"
                      min="0"
                      value={formula.baseMinKg ?? 0}
                      onChange={(e) =>
                        updateFormulaField('baseMinKg', Number(e.target.value) || 0)
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-mono font-bold tabular-nums focus:outline-none focus:border-ghn-orange"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Nguồn tra Vùng / Tuyến
                    </label>
                    <select
                      value={
                        draftConfig.routingMode === 'direct'
                          ? 'direct'
                          : draftConfig.zoneSourceField || 'quan_then_tinh'
                      }
                      onChange={(e) => {
                        const val = e.target.value;
                        if (val === 'direct') {
                          setDraftConfig((prev) =>
                            prev ? { ...prev, routingMode: 'direct' } : prev
                          );
                        } else {
                          setDraftConfig((prev) =>
                            prev
                              ? {
                                  ...prev,
                                  routingMode: 'zone',
                                  zoneSourceField: val as 'quan_then_tinh' | 'tinh_only',
                                }
                              : prev
                          );
                        }
                      }}
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="quan_then_tinh">Theo Vùng (lấy Tỉnh từ TuQuan/DenQuan)</option>
                      <option value="tinh_only">Theo Vùng (tra trực tiếp TuTinh/DenTinh)</option>
                      <option value="direct">Cặp Tỉnh Trực Tiếp (TuTinh → DenTinh)</option>
                    </select>
                  </div>
                </div>
              </div>

              {/* Dynamic Weight Brackets & Rates Table */}
              <div className="pt-5 border-t border-slate-200">
                <h4 className="text-sm font-bold text-slate-900 mb-2">
                  03. Khung Cân Nặng &amp; Đơn Giá Đọc Trực Tiếp Từ Sheet Price ({brackets.length} khung)
                </h4>
                <p className="text-xs text-slate-500 mb-3">
                  Mỗi cột cân nặng giữ nguyên tên mốc đọc từ file. Bạn có thể chỉnh kiểu tính từng cột (Trọn gói hay Đơn giá/kg) hoặc sửa số tiền trực tiếp.
                </p>

                <div className="overflow-x-auto border border-slate-200 rounded-xl">
                  <table className="w-full text-xs text-left">
                    <thead className="bg-slate-100 text-slate-700 border-b border-slate-200">
                      <tr>
                        <th className="py-2.5 px-3 min-w-[130px]">Tuyến</th>
                        {brackets.map((b, bIdx) => (
                          <th key={b.id} className="py-2 px-2.5 min-w-[155px] align-top">
                            <div className="font-bold text-slate-900 mb-1">{b.label}</div>
                            <div className="flex items-center gap-1 font-normal text-[11px]">
                              <select
                                value={b.rateType}
                                onChange={(e) =>
                                  updateBracket(bIdx, {
                                    rateType: e.target.value as 'flat' | 'per_kg',
                                  })
                                }
                                className="border border-slate-300 bg-white rounded px-1.5 py-0.5 text-[11px] font-medium text-slate-700"
                              >
                                <option value="flat">Trọn gói</option>
                                <option value="per_kg">Đơn giá/kg</option>
                              </select>
                              <span className="text-slate-500 font-mono tabular-nums">
                                ({b.minKg}–{b.maxKg === null ? '∞' : `${b.maxInclusive === false ? '<' : ''}${b.maxKg}`}kg)
                              </span>
                            </div>
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {draftConfig.prices.map((p, tIdx) => (
                        <tr key={`${p.code}-${tIdx}`} className="hover:bg-slate-50">
                          <td className="py-2 px-3 font-bold text-slate-900 whitespace-nowrap">
                            {p.code}
                          </td>
                          {brackets.map((b) => {
                            const val = p.bracketPrices?.[b.id] ?? 0;
                            return (
                              <td key={b.id} className="py-1.5 px-2.5">
                                <input
                                  type="number"
                                  value={val}
                                  onChange={(e) => updateTierRate(tIdx, b.id, e.target.value)}
                                  className="w-full border border-slate-200 rounded px-2 py-1 text-right font-mono tabular-nums font-semibold text-slate-800 focus:outline-none focus:border-ghn-orange"
                                />
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Surcharge Rules */}
              <div className="pt-5 border-t border-slate-200">
                <h4 className="text-sm font-bold text-slate-900 mb-3">
                  04. Phụ Phí Học Từ File (VSVX, Trả Hàng, Khai Giá, VAT)
                </h4>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      VSVX (%)
                    </label>
                    <input
                      type="number"
                      step="1"
                      value={draftConfig.surcharges.vsvxPct}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev
                            ? {
                                ...prev,
                                surcharges: {
                                  ...prev.surcharges,
                                  vsvxPct: Number(e.target.value) || 0,
                                },
                              }
                            : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-mono font-bold tabular-nums focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Từ khóa VSVX (DenQuan)
                    </label>
                    <input
                      type="text"
                      value={(draftConfig.surcharges.vsvxKeywords || ['Huyện', 'Thị xã']).join(', ')}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev
                            ? {
                                ...prev,
                                surcharges: {
                                  ...prev.surcharges,
                                  vsvxKeywords: e.target.value
                                    .split(',')
                                    .map((s) => s.trim())
                                    .filter(Boolean),
                                },
                              }
                            : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Trả hàng (%)
                    </label>
                    <input
                      type="number"
                      step="5"
                      value={draftConfig.surcharges.returnPct}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev
                            ? {
                                ...prev,
                                surcharges: {
                                  ...prev.surcharges,
                                  returnPct: Number(e.target.value) || 0,
                                },
                              }
                            : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-mono font-bold tabular-nums focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Khai giá (%) / Miễn ≤ (đ)
                    </label>
                    <div className="grid grid-cols-2 gap-1.5">
                      <input
                        type="number"
                        step="0.05"
                        value={draftConfig.surcharges.insPct}
                        onChange={(e) =>
                          setDraftConfig((prev) =>
                            prev
                              ? {
                                  ...prev,
                                  surcharges: {
                                    ...prev.surcharges,
                                    insPct: Number(e.target.value) || 0,
                                  },
                                }
                              : prev
                          )
                        }
                        className="w-full border border-slate-300 rounded-lg px-2 py-2 text-xs font-mono font-bold tabular-nums focus:outline-none focus:border-ghn-orange"
                      />
                      <input
                        type="number"
                        step="500000"
                        value={draftConfig.surcharges.insThreshold}
                        onChange={(e) =>
                          setDraftConfig((prev) =>
                            prev
                              ? {
                                  ...prev,
                                  surcharges: {
                                    ...prev.surcharges,
                                    insThreshold: Number(e.target.value) || 0,
                                  },
                                }
                              : prev
                          )
                        }
                        className="w-full border border-slate-300 rounded-lg px-2 py-2 text-xs font-mono font-bold tabular-nums focus:outline-none focus:border-ghn-orange"
                      />
                    </div>
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      VAT (%)
                    </label>
                    <input
                      type="number"
                      step="1"
                      value={draftConfig.surcharges.vatPct}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev
                            ? {
                                ...prev,
                                surcharges: {
                                  ...prev.surcharges,
                                  vatPct: Number(e.target.value) || 8,
                                },
                              }
                            : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-mono font-bold tabular-nums focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* STEP 3: Sample Verification */}
          {step === 3 && (
            <div className="space-y-4">
              {liveVerification.sampleTotal === 0 ? (
                <div className="bg-slate-50 border border-slate-200 rounded-xl p-6 text-center text-xs text-slate-600">
                  Không tìm thấy dòng đơn hàng mẫu có sẵn cước trong sheet Data BI / BK để kiểm chứng tự động. Bạn vẫn có thể lưu cấu hình và thử ngay ở màn hình Đối Soát.
                </div>
              ) : (
                <>
                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                    <div className="bg-slate-50 border border-slate-200 rounded-xl p-4">
                      <div className="text-xs text-slate-500">Tổng đơn mẫu kiểm chứng</div>
                      <div className="text-xl font-extrabold font-mono tabular-nums text-slate-900 mt-1">
                        {liveVerification.sampleTotal.toLocaleString('vi-VN')}
                      </div>
                    </div>
                    <div className="bg-slate-50 border border-slate-200 rounded-xl p-4">
                      <div className="text-xs text-slate-500">Khớp Phí Giao Hàng chính</div>
                      <div className="text-xl font-extrabold font-mono tabular-nums text-ghn-navy mt-1">
                        {liveVerification.sampleFeeOnlyMatch.toLocaleString('vi-VN')} /{' '}
                        {liveVerification.sampleTotal.toLocaleString('vi-VN')}
                      </div>
                    </div>
                    <div
                      className={`border rounded-xl p-4 ${
                        liveVerification.sampleExactMatch === liveVerification.sampleTotal
                          ? 'bg-emerald-50 border-emerald-200'
                          : 'bg-amber-50 border-amber-200'
                      }`}
                    >
                      <div className="text-xs text-slate-600">Khớp Tổng Cước (≤2đ)</div>
                      <div
                        className={`text-xl font-extrabold font-mono tabular-nums mt-1 ${
                          liveVerification.sampleExactMatch === liveVerification.sampleTotal
                            ? 'text-emerald-700'
                            : 'text-amber-700'
                        }`}
                      >
                        {liveVerification.sampleExactMatch.toLocaleString('vi-VN')} /{' '}
                        {liveVerification.sampleTotal.toLocaleString('vi-VN')}
                      </div>
                    </div>
                  </div>

                  {liveVerification.sampleExactMatch === liveVerification.sampleTotal ? (
                    <div className="bg-emerald-50 border border-emerald-200 rounded-xl p-4 flex items-center gap-3 text-xs text-emerald-900">
                      <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                      <span>
                        Quy tắc tuyến, khung cân nặng, công thức làm tròn và phụ phí vừa học đã{' '}
                        <strong>khớp 100%</strong> với toàn bộ đơn hàng mẫu trong file của khách!
                      </span>
                    </div>
                  ) : (
                    <div className="space-y-2">
                      <p className="text-xs font-semibold text-amber-800">
                        Chi tiết các đơn mẫu đang lệch (bạn có thể quay lại Bước 2 chỉnh công thức hoặc phụ phí và xem kết quả cập nhật ngay):
                      </p>
                      <div className="overflow-x-auto border border-slate-200 rounded-xl">
                        <table className="w-full text-xs text-left">
                          <thead className="bg-slate-100 text-slate-700 font-semibold border-b border-slate-200">
                            <tr>
                              <th className="py-2 px-3">Mã ĐH</th>
                              <th className="py-2 px-3">Tuyến học được</th>
                              <th className="py-2 px-3">Tuyến trên file</th>
                              <th className="py-2 px-3 text-right">KL (g)</th>
                              <th className="py-2 px-3 text-right">Phí Giao học được</th>
                              <th className="py-2 px-3 text-right">Phí Giao file</th>
                              <th className="py-2 px-3 text-right">Tổng cước học được</th>
                              <th className="py-2 px-3 text-right">Tổng cước file</th>
                              <th className="py-2 px-3 text-right">Lệch</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {liveVerification.mismatches.map((m) => (
                              <tr key={m.maDH}>
                                <td className="py-2 px-3 font-mono font-bold text-slate-900">
                                  {m.maDH}
                                </td>
                                <td className="py-2 px-3 text-ghn-navy font-semibold">
                                  {m.routeLearned}
                                </td>
                                <td className="py-2 px-3 text-slate-600">{m.routeInFile || '—'}</td>
                                <td className="py-2 px-3 text-right font-mono tabular-nums">
                                  {formatNum(m.weightGrams)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono tabular-nums">
                                  {formatNum(m.phiGiaoLearned)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono tabular-nums">
                                  {formatNum(m.phiGiaoInFile)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono tabular-nums font-bold">
                                  {formatNum(m.tongCuocLearned)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono tabular-nums">
                                  {formatNum(m.tongCuocInFile)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono tabular-nums font-bold text-rose-600">
                                  {m.diff > 0 ? `+${formatNum(m.diff)}` : formatNum(m.diff)}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                </>
              )}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-6 py-4 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 rounded-lg text-xs font-semibold border border-slate-300 text-slate-700 hover:bg-white transition-colors cursor-pointer"
          >
            Hủy bỏ
          </button>

          <div className="flex items-center gap-2.5">
            {step > 1 && (
              <button
                type="button"
                onClick={() => setStep((s) => (s === 3 ? 2 : 1))}
                className="px-4 py-2 rounded-lg text-xs font-semibold border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 transition-colors cursor-pointer"
              >
                Quay lại
              </button>
            )}
            {step < 3 ? (
              <button
                type="button"
                onClick={() => setStep((s) => (s === 1 ? 2 : 3))}
                className="px-4 py-2 rounded-lg text-xs font-bold bg-ghn-navy hover:bg-ghn-navy-dark text-white flex items-center gap-1.5 transition-colors cursor-pointer"
              >
                <span>{step === 1 ? 'Tiếp tục: Xem công thức học được' : 'Tiếp tục: Kiểm chứng mẫu'}</span>
                <ArrowRight className="w-4 h-4" />
              </button>
            ) : (
              <button
                type="button"
                onClick={handleConfirmSave}
                className="px-5 py-2 rounded-lg text-xs sm:text-sm font-bold bg-ghn-orange hover:bg-ghn-orange-dark text-white flex items-center gap-1.5 transition-colors cursor-pointer"
              >
                <Save className="w-4 h-4" />
                <span>Lưu Báo Giá Hoàn Chỉnh</span>
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
