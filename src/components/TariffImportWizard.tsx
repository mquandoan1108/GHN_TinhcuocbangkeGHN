import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  FileSpreadsheet,
  GitMerge,
  Lock,
  RefreshCw,
  Save,
  Search,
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
  calibrateConfigAgainstSamples,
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
  bk: 'BK — Kết quả Bảng kê mẫu',
  data_bi: 'Data BI — Dữ liệu & Công thức tính',
  price: 'Price — Bảng đơn giá & Khung kg',
  route: 'Route — Bảng tra Tuyến (2D / 3 cột)',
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

  const [colRoleOverrides, setColRoleOverrides] = useState<Record<string, string>>({});

  const initialAnalysis = useMemo(() => {
    if (!inspection) return null;
    return learnTariffFromWorkbook(inspection, mapping, colRoleOverrides);
  }, [inspection, mapping, colRoleOverrides]);

  const [draftConfig, setDraftConfig] = useState<CustomerConfig | null>(
    () => initialAnalysis?.config || null
  );

  const [matrixOrientation, setMatrixOrientation] = useState<'row_to_col' | 'col_to_row'>(
    () => initialAnalysis?.config.learnedMeta?.routeMatrixOrientation || 'row_to_col'
  );
  const [verifyFilter, setVerifyFilter] = useState<'all' | 'matched' | 'mismatch'>('all');
  const [verifySearch, setVerifySearch] = useState('');

  const handleRoleChange = (sheetName: string, newRole: SheetRole) => {
    if (!inspection) return;
    const next: SheetRoleMapping = { ...mapping };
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
    const nextOverrides = newRole === 'data_bi' ? {} : colRoleOverrides;
    if (newRole === 'data_bi') setColRoleOverrides({});
    const relearned = learnTariffFromWorkbook(inspection, next, nextOverrides);
    setDraftConfig(relearned.config);
    setMatrixOrientation(relearned.config.learnedMeta?.routeMatrixOrientation || 'row_to_col');
  };

  const handleFormulaColRoleChange = (colLetter: string, newRole: string) => {
    if (!inspection) return;
    const nextOverrides: Record<string, string> = { ...colRoleOverrides };
    if (newRole !== 'Khac') {
      delete nextOverrides[`__SKIP__:${newRole}`];
      Object.keys(nextOverrides).forEach((k) => {
        if (k !== colLetter && nextOverrides[k] === newRole) {
          delete nextOverrides[k];
        }
      });
    }
    nextOverrides[colLetter] = newRole;
    setColRoleOverrides(nextOverrides);
    const relearned = learnTariffFromWorkbook(inspection, mapping, nextOverrides);
    setDraftConfig(relearned.config);
    setMatrixOrientation(relearned.config.learnedMeta?.routeMatrixOrientation || 'row_to_col');
  };

  const handleAssignRoleColumn = (roleKey: string, newColLetter: string) => {
    if (!inspection) return;
    const nextOverrides: Record<string, string> = { ...colRoleOverrides };
    delete nextOverrides[`__SKIP__:${roleKey}`];
    Object.keys(nextOverrides).forEach((k) => {
      if (nextOverrides[k] === roleKey) {
        delete nextOverrides[k];
      }
    });

    if (newColLetter === '__SKIP__') {
      nextOverrides[`__SKIP__:${roleKey}`] = '1';
    } else if (!newColLetter) {
      const avail = initialAnalysis?.dataBiDiagnostic?.availableColumns || [];
      avail.forEach((ac) => {
        if (ac.canonicalKey === roleKey) {
          nextOverrides[ac.colLetter] = 'Khac';
        }
      });
      const currentCol = initialAnalysis?.dataBiDiagnostic?.columns.find((c) => c.key === roleKey);
      if (currentCol?.colLetter) {
        nextOverrides[currentCol.colLetter] = 'Khac';
      }
    } else {
      nextOverrides[newColLetter] = roleKey;
    }

    setColRoleOverrides(nextOverrides);
    const relearned = learnTariffFromWorkbook(inspection, mapping, nextOverrides);
    setDraftConfig(relearned.config);
    setMatrixOrientation(relearned.config.learnedMeta?.routeMatrixOrientation || 'row_to_col');
  };

  const handleResetColOverrides = () => {
    if (!inspection) return;
    setColRoleOverrides({});
    const relearned = learnTariffFromWorkbook(inspection, mapping, {});
    setDraftConfig(relearned.config);
    setMatrixOrientation(relearned.config.learnedMeta?.routeMatrixOrientation || 'row_to_col');
  };

  const liveVerification = useMemo(() => {
    if (!draftConfig || !initialAnalysis) {
      return {
        sampleTotal: 0,
        sampleExactMatch: 0,
        sampleFeeOnlyMatch: 0,
        sampleRouteTotal: 0,
        sampleRouteMatch: 0,
        sampleZoneTotal: 0,
        sampleZoneMatch: 0,
        sampleSurchargeMatch: 0,
        verificationTarget: 'fee' as const,
        mismatches: [],
        samples: [],
      };
    }
    return verifyLearnedConfig(draftConfig, initialAnalysis.sampleRows);
  }, [draftConfig, initialAnalysis]);

  if (!inspection || !initialAnalysis || !draftConfig) return null;

  const isVerified100 =
    liveVerification.sampleTotal > 0 &&
    liveVerification.sampleExactMatch === liveVerification.sampleTotal;

  const brackets = draftConfig.weightBrackets || [];
  const formula = draftConfig.pricingFormula || {
    mode: 'base_plus_excess' as BracketCalculationMode,
    roundingStepKg: 1 as WeightRoundingStep,
    baseMinKg: 20,
    weightField: 'KLTinhCuoc' as const,
    weightUnit: 'g' as const,
    excessRounding: 'round_excess' as const,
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

  const handleMatrixOrientationChange = (orient: 'row_to_col' | 'col_to_row') => {
    setMatrixOrientation(orient);
    if (!initialAnalysis.matrixOrientations) return;
    const routes =
      orient === 'col_to_row'
        ? initialAnalysis.matrixOrientations.colToRowRoutes
        : initialAnalysis.matrixOrientations.rowToColRoutes;

    setDraftConfig((prev) => {
      if (!prev) return prev;
      return prev.routingMode === 'zone'
        ? { ...prev, zoneRoutes: routes }
        : { ...prev, directRoutes: routes };
    });
  };

  const handleAutoRecalibrate = () => {
    if (!draftConfig || initialAnalysis.sampleRows.length === 0) return;
    const res = calibrateConfigAgainstSamples(
      draftConfig,
      initialAnalysis.sampleRows,
      initialAnalysis.matrixOrientations
    );
    setDraftConfig(res.config);
    setMatrixOrientation(res.orientationUsed);
    const v = verifyLearnedConfig(res.config, initialAnalysis.sampleRows);
    if (v.sampleTotal > 0 && v.sampleExactMatch === v.sampleTotal) {
      // No warning needed; Step 3 banner immediately turns green
    } else {
      onWarn(
        `Đã tự động thử tất cả tổ hợp công thức: khớp ${v.sampleExactMatch}/${v.sampleTotal} đơn. Hãy kiểm tra cột lệch chi tiết bên dưới.`
      );
    }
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
    if (!isVerified100) {
      onWarn(
        'Chưa khớp 100% với kết quả bảng kê mẫu trong file. Hãy kiểm tra lại Bước 2 & 3 trước khi lưu chính thức.'
      );
      setStep(3);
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
        routeMatchCount: liveVerification.sampleRouteMatch,
        feeMatchCount: liveVerification.sampleFeeOnlyMatch,
        verified100Pct: true,
        routeStructure: initialAnalysis.routeStructure,
        routeMatrixOrientation:
          initialAnalysis.routeStructure === 'matrix_2d' ? matrixOrientation : undefined,
        ...(draftConfig.learnedMeta?.skippedVerifyFields?.length
          ? { skippedVerifyFields: draftConfig.learnedMeta.skippedVerifyFields }
          : {}),
        ...(draftConfig.learnedMeta?.selectedColumnSummary?.length
          ? { selectedColumnSummary: draftConfig.learnedMeta.selectedColumnSummary }
          : {}),
        ...(initialAnalysis.learnedRuleSummary || draftConfig.learnedMeta?.learnedRuleSummary
          ? {
              learnedRuleSummary:
                initialAnalysis.learnedRuleSummary || draftConfig.learnedMeta?.learnedRuleSummary,
            }
          : {}),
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
              <p className="text-xs text-slate-300 truncate tabular-nums">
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
                label: `3. Kiểm chứng 100% (${liveVerification.sampleExactMatch}/${liveVerification.sampleTotal})`,
                icon: CheckCircle2,
              },
            ].map((tab) => {
              const Icon = tab.icon;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setStep(tab.id)}
                  className={`px-3 py-1.5 rounded-md text-xs font-semibold flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0 cursor-pointer tabular-nums ${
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
            {initialAnalysis.routeStructure === 'matrix_2d' ? ' (Ma trận 2D)' : ''}
          </div>
        </div>

        {/* Content Body */}
        <div className="p-6 overflow-y-auto flex-1 space-y-6">
          {/* Ambiguities / Warnings Callout */}
          {initialAnalysis.questionsForUser.length > 0 && !isVerified100 && (
            <div className="bg-amber-50 border border-amber-200 rounded-xl p-4 text-xs text-amber-950 space-y-1.5">
              <div className="font-bold flex items-center gap-2 text-amber-900">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                <span>Điểm cần kiểm tra / xác nhận trong file này</span>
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
                    Hệ thống tự nhận diện bảng ma trận tuyến 2 chiều, bảng giá ngang theo mốc kg, công thức từ data bi và kết quả đối chiếu từ BK.
                  </p>
                </div>
                {unmappedExtra.length > 0 && (
                  <span className="text-xs font-medium text-amber-700 tabular-nums">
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
                            <div className="text-[11px] text-slate-500 mt-0.5">
                              {s.reason}
                              {s.structureHint ? ` · ${s.structureHint}` : ''}
                            </div>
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
                      placeholder="VD: 3749646"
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
              <div className="pt-5 border-t border-slate-200 space-y-4">
                <h4 className="text-sm font-bold text-slate-900">
                  02. Cột Đang Học &amp; Công Thức Tính Tiền (Sheet Data BI)
                </h4>

                {/* Interactive Learned Columns Selector */}
                {initialAnalysis.dataBiDiagnostic && (() => {
                  const cols = initialAnalysis.dataBiDiagnostic.columns;
                  const formulaCount = cols.filter((c) => c.hasFormula && !c.skipped).length;
                  const dataCount = cols.filter((c) => c.found && !c.hasFormula && !c.skipped).length;
                  const avail = initialAnalysis.dataBiDiagnostic.availableColumns || [];
                  const formulaCols = avail.filter((ac) => ac.hasFormula);
                  const dataCols = avail.filter((ac) => !ac.hasFormula);

                  return (
                    <div className="bg-slate-50 border border-slate-200 rounded-xl p-3.5">
                      <div className="flex flex-wrap items-center justify-between gap-2 mb-2.5">
                        <div>
                          <div className="text-xs font-bold text-slate-800">
                            Chọn cột đang học từ sheet {initialAnalysis.dataBiDiagnostic.sheetName || 'Data BI'}
                            <span className="font-medium text-slate-500 tabular-nums">
                              {' '}· {formulaCount} cột công thức · {dataCount} cột dữ liệu
                            </span>
                          </div>
                          {inspection.isBinaryXlsb && formulaCols.length === 0 && (
                            <div className="text-[11px] text-amber-800 mt-0.5">
                              File nhị phân .xlsb không giữ chuỗi công thức Excel đầy đủ khi đọc trên trình duyệt — hãy Save As sang .xlsx để nhận diện toàn bộ cột [Hàm].
                            </div>
                          )}
                        </div>
                        {Object.keys(colRoleOverrides).length > 0 && (
                          <button
                            type="button"
                            onClick={handleResetColOverrides}
                            className="text-[11px] font-semibold text-ghn-navy hover:text-ghn-orange cursor-pointer"
                          >
                            Đặt lại tự động
                          </button>
                        )}
                      </div>
                      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
                        {cols.map((c) => {
                          const selectedVal = c.skipped
                            ? '__SKIP__'
                            : c.found && c.colLetter
                              ? c.colLetter
                              : '';
                          return (
                            <div
                              key={c.key}
                              className={`border rounded-lg px-2.5 py-2 text-[11px] space-y-1 ${
                                c.skipped
                                  ? 'bg-slate-100/70 border-slate-200'
                                  : c.found
                                    ? 'bg-white border-slate-200'
                                    : 'bg-amber-50/50 border-amber-200'
                              }`}
                            >
                              <div className="flex items-center justify-between gap-1.5">
                                <span className="font-semibold text-slate-700 truncate">
                                  {c.label}
                                </span>
                                {c.skipped ? (
                                  <span className="text-[10px] font-medium text-slate-500 shrink-0">
                                    Bỏ qua đối chiếu
                                  </span>
                                ) : c.hasFormula ? (
                                  <span className="text-[10px] font-semibold text-emerald-700 shrink-0">
                                    Công thức
                                  </span>
                                ) : c.found ? (
                                  <span className="text-[10px] text-slate-500 shrink-0">
                                    Dữ liệu
                                  </span>
                                ) : (
                                  <span className="text-[10px] font-semibold text-amber-700 shrink-0">
                                    Chưa thấy
                                  </span>
                                )}
                              </div>
                              <select
                                value={selectedVal}
                                onChange={(e) => handleAssignRoleColumn(c.key, e.target.value)}
                                className="w-full border border-slate-300 rounded px-1.5 py-1 text-[11px] font-medium bg-white text-slate-900 focus:outline-none focus:border-ghn-orange"
                              >
                                <option value="">-- Chưa chọn --</option>
                                <option value="__SKIP__">Trống (Bỏ qua đối chiếu)</option>
                                {formulaCols.length > 0 && (
                                  <optgroup label="Cột có công thức Excel">
                                    {formulaCols.map((ac) => (
                                      <option key={`f-${ac.colLetter}`} value={ac.colLetter}>
                                        [Hàm] {ac.colLetter} · {ac.rawHeader}
                                      </option>
                                    ))}
                                  </optgroup>
                                )}
                                {dataCols.length > 0 && (
                                  <optgroup label="Cột dữ liệu trong sheet">
                                    {dataCols.map((ac) => (
                                      <option key={`d-${ac.colLetter}`} value={ac.colLetter}>
                                        [Tĩnh] {ac.colLetter} · {ac.rawHeader}
                                      </option>
                                    ))}
                                  </optgroup>
                                )}
                              </select>
                              {c.hasFormula && c.sampleFormula && !c.skipped && (
                                <div
                                  className="text-[10px] font-mono text-emerald-800/80 truncate tabular-nums"
                                  title={c.sampleFormula}
                                >
                                  {c.sampleFormula}
                                </div>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  );
                })()}

                {initialAnalysis.detectedFormulaColumns.length > 0 && (
                  <div className="border border-slate-200 rounded-xl overflow-hidden">
                    <div className="px-3.5 py-2 bg-slate-100 border-b border-slate-200 flex items-center justify-between gap-2 text-xs">
                      <span className="font-bold text-slate-800">
                        Các cột có công thức Excel ({initialAnalysis.detectedFormulaColumns.length} cột)
                      </span>
                    </div>
                    <div className="overflow-x-auto max-h-60 overflow-y-auto">
                      <table className="w-full text-[11px] text-left">
                        <thead className="bg-slate-50 text-slate-600 font-semibold border-b border-slate-200">
                          <tr>
                            <th className="py-1.5 px-3 w-16">Cột</th>
                            <th className="py-1.5 px-3 w-44">Tên cột trong file</th>
                            <th className="py-1.5 px-3 w-48 whitespace-nowrap">Vai trò ánh xạ</th>
                            <th className="py-1.5 px-3">Công thức Excel</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {initialAnalysis.detectedFormulaColumns.map((fc) => (
                            <tr
                              key={`${fc.colLetter}-${fc.colIdx}`}
                              className={fc.isActiveSelected ? 'bg-emerald-50/35 hover:bg-emerald-50/60' : 'hover:bg-slate-50'}
                            >
                              <td className="py-1.5 px-3 font-mono font-bold text-ghn-navy whitespace-nowrap align-top">
                                {fc.colLetter}
                              </td>
                              <td className="py-1.5 px-3 font-semibold text-slate-900 align-top">
                                {fc.rawHeader}
                              </td>
                              <td className="py-1.5 px-3 align-top">
                                <select
                                  value={fc.canonicalKey}
                                  onChange={(e) =>
                                    handleFormulaColRoleChange(fc.colLetter, e.target.value)
                                  }
                                  className="w-full border border-slate-300 rounded px-1.5 py-1 text-[11px] font-medium bg-white text-slate-800 focus:outline-none focus:border-ghn-orange"
                                >
                                  <option value="VungDi">Vùng đi</option>
                                  <option value="VungDen">Vùng đến</option>
                                  <option value="Tuyen">Tuyến</option>
                                  <option value="KLTinhCuoc">KL tính cước</option>
                                  <option value="KLLamTron">KL làm tròn</option>
                                  <option value="KLVuot">KL vượt</option>
                                  <option value="PhiGiaoHang">Phí Giao hàng</option>
                                  <option value="PhiVSVX">Phí VSVX</option>
                                  <option value="PhiTraHang">Phí Trả hàng</option>
                                  <option value="PhiDVKhiaGia">Phí Khai giá</option>
                                  <option value="TongCuoc">Tổng cước</option>
                                  <option value="Khac">Không dùng</option>
                                </select>
                                {fc.overrodeColLetter ? (
                                  <div className="text-[10px] text-emerald-700 font-semibold mt-0.5 whitespace-nowrap">
                                    Đang học (thay cột {fc.overrodeColLetter})
                                  </div>
                                ) : fc.isActiveSelected ? (
                                  <div className="text-[10px] text-emerald-700 font-semibold mt-0.5 whitespace-nowrap">
                                    Đang học
                                  </div>
                                ) : null}
                                {fc.uncachedFormula && (
                                  <div className="text-[10px] text-amber-700 mt-0.5 whitespace-nowrap">
                                    Chưa cache giá trị
                                  </div>
                                )}
                              </td>
                              <td className="py-1.5 px-3 font-mono text-slate-600 break-all align-top">
                                {fc.sampleFormula}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                {(initialAnalysis.learnedRuleSummary || draftConfig.learnedMeta?.learnedRuleSummary) && (
                  <div className="border border-slate-200 rounded-xl overflow-hidden bg-slate-50/70">
                    <div className="px-3.5 py-2 bg-slate-100 border-b border-slate-200 text-xs font-bold text-slate-800">
                      Rule tính Phí giao hàng đã học (áp dụng tự động khi nạp Raw BI)
                    </div>
                    {(() => {
                      const summary =
                        initialAnalysis.learnedRuleSummary ||
                        draftConfig.learnedMeta?.learnedRuleSummary;
                      if (!summary) return null;
                      return (
                        <div className="divide-y divide-slate-200/80 text-xs">
                          <div className="px-3.5 py-2 flex flex-col sm:flex-row sm:items-baseline gap-1 sm:gap-3">
                            <span className="font-semibold text-slate-700 sm:w-40 shrink-0">
                              1. Xác định Tuyến
                            </span>
                            <span className="text-slate-700 tabular-nums">{summary.routeRule}</span>
                          </div>
                          <div className="px-3.5 py-2 flex flex-col sm:flex-row sm:items-baseline gap-1 sm:gap-3">
                            <span className="font-semibold text-slate-700 sm:w-40 shrink-0">
                              2. Quy đổi Trọng lượng
                            </span>
                            <span className="text-slate-700 tabular-nums">{summary.weightRule}</span>
                          </div>
                          <div className="px-3.5 py-2 flex flex-col sm:flex-row sm:items-baseline gap-1 sm:gap-3">
                            <span className="font-semibold text-slate-700 sm:w-40 shrink-0">
                              3. Dò Bảng giá
                            </span>
                            <span className="text-slate-700 tabular-nums">{summary.priceRule}</span>
                          </div>
                        </div>
                      );
                    })()}
                  </div>
                )}

                {(initialAnalysis.formulaSamples.vungFormula ||
                  initialAnalysis.formulaSamples.routeFormula ||
                  initialAnalysis.formulaSamples.weightFormula ||
                  initialAnalysis.formulaSamples.deliveryFormula ||
                  initialAnalysis.formulaSamples.vsvxFormula ||
                  initialAnalysis.formulaSamples.totalFormula) && (
                  <details className="border border-slate-200 rounded-lg bg-slate-50 text-xs">
                    <summary className="px-3.5 py-2 font-semibold text-slate-700 cursor-pointer select-none">
                      Xem công thức gốc đã trích xuất
                    </summary>
                    <div className="px-3.5 pb-3 pt-1 font-mono text-[11px] text-slate-700 space-y-1 border-t border-slate-200">
                      {initialAnalysis.formulaSamples.vungFormula && (
                        <div>
                          <span className="font-semibold text-slate-900">Vùng: </span>
                          <span>{initialAnalysis.formulaSamples.vungFormula}</span>
                        </div>
                      )}
                      {initialAnalysis.formulaSamples.routeFormula && (
                        <div>
                          <span className="font-semibold text-slate-900">Tuyến: </span>
                          <span>{initialAnalysis.formulaSamples.routeFormula}</span>
                        </div>
                      )}
                      {initialAnalysis.formulaSamples.weightFormula && (
                        <div>
                          <span className="font-semibold text-slate-900">Cân nặng: </span>
                          <span>{initialAnalysis.formulaSamples.weightFormula}</span>
                        </div>
                      )}
                      {initialAnalysis.formulaSamples.deliveryFormula && (
                        <div>
                          <span className="font-semibold text-slate-900">Phí giao: </span>
                          <span>{initialAnalysis.formulaSamples.deliveryFormula}</span>
                        </div>
                      )}
                      {initialAnalysis.formulaSamples.vsvxFormula && (
                        <div>
                          <span className="font-semibold text-slate-900">VSVX: </span>
                          <span>{initialAnalysis.formulaSamples.vsvxFormula}</span>
                        </div>
                      )}
                      {initialAnalysis.formulaSamples.totalFormula && (
                        <div>
                          <span className="font-semibold text-slate-900">Tổng cước: </span>
                          <span>{initialAnalysis.formulaSamples.totalFormula}</span>
                        </div>
                      )}
                    </div>
                  </details>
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
                      Cách làm tròn phần vượt
                    </label>
                    <select
                      value={formula.excessRounding || 'round_excess'}
                      onChange={(e) =>
                        updateFormulaField(
                          'excessRounding',
                          e.target.value as 'round_excess' | 'round_total_first'
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="round_excess">Làm tròn phần vượt (kg - Min)</option>
                      <option value="round_total_first">Làm tròn tổng kg trước rồi trừ Min</option>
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
                      Trường khối lượng
                    </label>
                    <select
                      value={formula.weightField || 'KLTinhCuoc'}
                      onChange={(e) =>
                        updateFormulaField(
                          'weightField',
                          e.target.value as 'KLTinhCuoc' | 'TLThucTe' | 'KLQuyDoi' | 'MAX_TL_KL'
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="KLTinhCuoc">KLTinhCuoc (mặc định BI)</option>
                      <option value="MAX_TL_KL">MAX(TLThucTe, KLQuyDoi)</option>
                      <option value="TLThucTe">TLThucTe (Trọng lượng thực)</option>
                      <option value="KLQuyDoi">KLQuyDoi (Khối lượng quy đổi)</option>
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Đơn vị cân nặng trong file
                    </label>
                    <select
                      value={formula.weightUnit || 'g'}
                      onChange={(e) =>
                        updateFormulaField('weightUnit', e.target.value as 'g' | 'kg')
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="g">Gram (g — chia 1000 ra kg)</option>
                      <option value="kg">Kilogram (kg — giữ nguyên)</option>
                    </select>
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

                  {initialAnalysis.routeStructure === 'matrix_2d' &&
                    initialAnalysis.matrixOrientations && (
                      <div>
                        <label className="block text-xs font-semibold text-slate-700 mb-1">
                          Chiều Ma Trận Tuyến 2D
                        </label>
                        <select
                          value={matrixOrientation}
                          onChange={(e) =>
                            handleMatrixOrientationChange(
                              e.target.value as 'row_to_col' | 'col_to_row'
                            )
                          }
                          className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                        >
                          <option value="row_to_col">Dòng (Đi) → Cột (Đến)</option>
                          <option value="col_to_row">Cột (Đi) → Dòng (Đến)</option>
                        </select>
                      </div>
                    )}
                </div>
              </div>

              {/* Dynamic Weight Brackets & Rates Table */}
              <div className="pt-5 border-t border-slate-200">
                <h4 className="text-sm font-bold text-slate-900 mb-2">
                  03. Khung Cân Nặng &amp; Đơn Giá Đọc Từ Sheet Price ({brackets.length} khung)
                </h4>
                <p className="text-xs text-slate-500 mb-3">
                  Tuyến nằm theo dòng, mốc kg nằm theo cột ngang. Bạn có thể chỉnh kiểu tính từng cột (Trọn gói hay Đơn giá/kg) hoặc sửa số tiền trực tiếp.
                </p>

                <div className="overflow-x-auto border border-slate-200 rounded-xl">
                  <table className="w-full text-xs text-left">
                    <thead className="bg-slate-100 text-slate-700 border-b border-slate-200">
                      <tr>
                        <th className="py-2.5 px-3 min-w-[140px]">Tuyến</th>
                        {brackets.map((b, bIdx) => {
                          const baseB = b.baseBracketId
                            ? brackets.find((x) => x.id === b.baseBracketId)
                            : undefined;
                          return (
                            <th key={b.id} className="py-2 px-2.5 min-w-[160px] align-top">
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
                              {b.rateType === 'per_kg' && (baseB || b.baseWeightKg !== undefined) && (
                                <div className="text-[10px] font-medium text-ghn-navy mt-1">
                                  Nền: {baseB ? baseB.label : `${b.baseWeightKg}kg`}
                                  {b.baseWeightKg !== undefined ? ` (${b.baseWeightKg}kg)` : ''}
                                </div>
                              )}
                            </th>
                          );
                        })}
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
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-3">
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
                      Cột kiểm tra VSVX
                    </label>
                    <select
                      value={draftConfig.surcharges.vsvxSourceField || 'DenQuan'}
                      onChange={(e) =>
                        setDraftConfig((prev) =>
                          prev
                            ? {
                                ...prev,
                                surcharges: {
                                  ...prev.surcharges,
                                  vsvxSourceField: e.target.value as 'DenQuan' | 'DenTinh' | 'both',
                                },
                              }
                            : prev
                        )
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="DenQuan">DenQuan</option>
                      <option value="DenTinh">DenTinh</option>
                      <option value="both">Cả DenQuan &amp; DenTinh</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      Từ khóa VSVX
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

          {/* STEP 3: Sample Verification & 100% Gate */}
          {step === 3 && (
            <div className="space-y-4">
              {liveVerification.sampleTotal === 0 ? (
                <div className="bg-rose-50 border border-rose-200 rounded-xl p-6 space-y-4 text-xs text-rose-900">
                  <div className="text-center space-y-2">
                    <div className="flex items-center justify-center gap-2 font-bold text-sm">
                      <Lock className="w-4 h-4 text-rose-600 shrink-0" />
                      <span>Chưa thể lưu: Không có đơn hàng mẫu để kiểm chứng 100%</span>
                    </div>
                    <p className="max-w-2xl mx-auto text-rose-800">
                      Hệ thống yêu cầu đối chiếu khớp 100% với kết quả bảng kê trong file khách hàng trước khi lưu. Vui lòng kiểm tra thông tin đọc sheet <strong>data bi</strong> và <strong>BK</strong> bên dưới hoặc quay lại Bước 1 để ghép lại sheet.
                    </p>
                  </div>

                  {initialAnalysis?.dataBiDiagnostic && (
                    <div className="bg-white border border-rose-200 rounded-lg p-4 space-y-3 text-slate-800">
                      {initialAnalysis.dataBiDiagnostic.uncachedFormulaColumns.length > 0 && (
                        <div className="bg-amber-50 border border-amber-200 rounded-lg px-3 py-2 text-amber-900 flex items-start gap-2">
                          <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                          <div>
                            <span className="font-bold">Công thức Excel chưa có giá trị lưu kèm (cached value): </span>
                            <span>
                              {initialAnalysis.dataBiDiagnostic.uncachedFormulaColumns.join(', ')}. Hãy mở file trong Excel, đợi tính toán xong và bấm Lưu (Ctrl+S) rồi import lại để đọc được số liệu từ các cột công thức này.
                            </span>
                          </div>
                        </div>
                      )}

                      <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2 text-[11px]">
                        <div className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-2">
                          <div className="text-slate-500">Sheet Data BI</div>
                          <div className="font-bold text-slate-900 truncate mt-0.5">
                            {initialAnalysis.dataBiDiagnostic.sheetName || 'Chưa ghép'}
                          </div>
                        </div>
                        <div className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-2">
                          <div className="text-slate-500">Dòng tiêu đề</div>
                          <div className="font-bold font-mono tabular-nums text-slate-900 mt-0.5">
                            {initialAnalysis.dataBiDiagnostic.headerRowExcel > 0
                              ? `Dòng ${initialAnalysis.dataBiDiagnostic.headerRowExcel}`
                              : 'Không thấy'}
                          </div>
                        </div>
                        <div className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-2">
                          <div className="text-slate-500">Dòng đã quét</div>
                          <div className="font-bold font-mono tabular-nums text-slate-900 mt-0.5">
                            {initialAnalysis.dataBiDiagnostic.totalDataRowsScanned.toLocaleString('vi-VN')}
                          </div>
                        </div>
                        <div className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-2">
                          <div className="text-slate-500">Đơn đọc được</div>
                          <div className="font-bold font-mono tabular-nums text-slate-900 mt-0.5">
                            {initialAnalysis.dataBiDiagnostic.validOrderRowsExtracted.toLocaleString('vi-VN')}
                          </div>
                        </div>
                        <div className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-2">
                          <div className="text-slate-500">Dòng có Phí/Tổng &gt; 0</div>
                          <div className="font-bold font-mono tabular-nums text-rose-700 mt-0.5">
                            {initialAnalysis.dataBiDiagnostic.rowsWithFeeOrTotal.toLocaleString('vi-VN')}
                          </div>
                        </div>
                        <div className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-2">
                          <div className="text-slate-500">Sheet BK / Ghép mã</div>
                          <div className="font-bold font-mono tabular-nums text-slate-900 mt-0.5">
                            {initialAnalysis.dataBiDiagnostic.bkRowsCount.toLocaleString('vi-VN')} /{' '}
                            {initialAnalysis.dataBiDiagnostic.joinedCount.toLocaleString('vi-VN')}
                          </div>
                        </div>
                      </div>

                      <div className="overflow-x-auto border border-slate-200 rounded-lg">
                        <table className="w-full text-left border-collapse text-[11px]">
                          <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                            <tr>
                              <th className="py-1.5 px-2.5 font-semibold whitespace-nowrap">Cột chuẩn</th>
                              <th className="py-1.5 px-2.5 font-semibold whitespace-nowrap">Trạng thái</th>
                              <th className="py-1.5 px-2.5 font-semibold whitespace-nowrap">Vị trí</th>
                              <th className="py-1.5 px-2.5 font-semibold">Tiêu đề trong file</th>
                              <th className="py-1.5 px-2.5 font-semibold text-right whitespace-nowrap">Có dữ liệu (40 dòng đầu)</th>
                              <th className="py-1.5 px-2.5 font-semibold whitespace-nowrap">Ghi chú</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {initialAnalysis.dataBiDiagnostic.columns.map((col) => (
                              <tr key={col.key} className="hover:bg-slate-50">
                                <td className="py-1.5 px-2.5 font-semibold text-slate-800 whitespace-nowrap">
                                  {col.label}
                                </td>
                                <td className="py-1.5 px-2.5 whitespace-nowrap font-semibold">
                                  {col.skipped ? (
                                    <span className="text-slate-500">Bỏ qua (Trống)</span>
                                  ) : col.found ? (
                                    <span className="text-emerald-700">Đã nhận</span>
                                  ) : (
                                    <span className="text-rose-600">Chưa thấy</span>
                                  )}
                                </td>
                                <td className="py-1.5 px-2.5 font-mono tabular-nums text-slate-700 whitespace-nowrap">
                                  {col.skipped ? '—' : col.colLetter || '—'}
                                </td>
                                <td className="py-1.5 px-2.5 text-slate-700">
                                  {col.skipped ? 'Trống (Bỏ qua đối chiếu)' : col.rawHeader || '—'}
                                </td>
                                <td className="py-1.5 px-2.5 text-right font-mono tabular-nums text-slate-700 whitespace-nowrap">
                                  {col.found && !col.skipped
                                    ? `${col.nonZeroSampleCount} khác 0 / ${col.nonEmptySampleCount} có giá trị`
                                    : '—'}
                                </td>
                                <td className="py-1.5 px-2.5 text-slate-600 whitespace-nowrap">
                                  {col.skipped
                                    ? 'Không đối chiếu cột này'
                                    : col.uncachedFormula
                                      ? 'Có công thức nhưng chưa lưu cached value'
                                      : col.hasFormula
                                        ? 'Cột công thức'
                                        : col.found
                                          ? 'Cột dữ liệu'
                                          : 'Kiểm tra tên cột ở Bước 1'}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                </div>
              ) : (
                <>
                  {(() => {
                    const skippedSet = new Set(draftConfig.learnedMeta?.skippedVerifyFields || []);
                    return (
                      <div
                        className={`grid grid-cols-2 ${
                          liveVerification.sampleZoneTotal > 0 ? 'lg:grid-cols-5' : 'lg:grid-cols-4'
                        } gap-4`}
                      >
                        {liveVerification.sampleZoneTotal > 0 && (
                          <div className="bg-slate-50 border border-slate-200 rounded-xl p-4">
                            <div className="text-xs text-slate-500">Khớp Vùng (Zone)</div>
                            <div className="text-xl font-extrabold font-mono tabular-nums text-slate-900 mt-1">
                              {liveVerification.sampleZoneMatch.toLocaleString('vi-VN')} /{' '}
                              {liveVerification.sampleZoneTotal.toLocaleString('vi-VN')}
                            </div>
                          </div>
                        )}

                        <div className="bg-slate-50 border border-slate-200 rounded-xl p-4">
                          <div className="text-xs text-slate-500">Khớp Tuyến (Route)</div>
                          <div className="text-xl font-extrabold font-mono tabular-nums text-slate-900 mt-1">
                            {skippedSet.has('Tuyen')
                              ? 'Bỏ qua'
                              : liveVerification.sampleRouteTotal > 0
                                ? `${liveVerification.sampleRouteMatch.toLocaleString('vi-VN')} / ${liveVerification.sampleRouteTotal.toLocaleString('vi-VN')}`
                                : '—'}
                          </div>
                        </div>

                        <div className="bg-slate-50 border border-slate-200 rounded-xl p-4">
                          <div className="text-xs text-slate-500">Khớp Phí Giao Hàng</div>
                          <div className="text-xl font-extrabold font-mono tabular-nums text-ghn-navy mt-1">
                            {skippedSet.has('PhiGiaoHang')
                              ? 'Bỏ qua'
                              : `${liveVerification.sampleFeeOnlyMatch.toLocaleString('vi-VN')} / ${liveVerification.sampleTotal.toLocaleString('vi-VN')}`}
                          </div>
                        </div>

                        <div className="bg-slate-50 border border-slate-200 rounded-xl p-4">
                          <div className="text-xs text-slate-500">Khớp Phụ Phí (VSVX/Trả/KG)</div>
                          <div className="text-xl font-extrabold font-mono tabular-nums text-slate-900 mt-1">
                            {skippedSet.has('PhiVSVX') &&
                            skippedSet.has('PhiTraHang') &&
                            skippedSet.has('PhiDVKhiaGia')
                              ? 'Bỏ qua'
                              : `${liveVerification.sampleSurchargeMatch.toLocaleString('vi-VN')} / ${liveVerification.sampleTotal.toLocaleString('vi-VN')}`}
                          </div>
                        </div>

                        <div
                          className={`border rounded-xl p-4 ${
                            isVerified100
                              ? 'bg-emerald-50 border-emerald-200'
                              : 'bg-rose-50 border-rose-200'
                          }`}
                        >
                          <div className="text-xs text-slate-600">
                            {liveVerification.verificationTarget === 'skipped'
                              ? 'Kiểm chứng mẫu (Bỏ qua)'
                              : liveVerification.verificationTarget === 'total'
                                ? 'Khớp Tổng Cước (≤2đ)'
                                : 'Khớp Phí Giao Hàng (≤2đ)'}
                          </div>
                          <div
                            className={`text-xl font-extrabold font-mono tabular-nums mt-1 ${
                              isVerified100 ? 'text-emerald-700' : 'text-rose-700'
                            }`}
                          >
                            {liveVerification.sampleExactMatch.toLocaleString('vi-VN')} /{' '}
                            {liveVerification.sampleTotal.toLocaleString('vi-VN')}
                          </div>
                        </div>
                      </div>
                    );
                  })()}

                  {isVerified100 ? (
                    <div className="bg-emerald-50 border border-emerald-200 rounded-xl p-4 flex items-center gap-3 text-xs text-emerald-900">
                      <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                      <span>
                        Thuật toán tính tuyến, khung cân nặng, bước làm tròn và phụ phí đã{' '}
                        <strong>khớp 100% ({liveVerification.sampleTotal} / {liveVerification.sampleTotal} đơn mẫu)</strong>{' '}
                        với bảng kê gốc! Kiểm tra bảng chi tiết tuyến và số liệu bên dưới trước khi lưu.
                      </span>
                    </div>
                  ) : (
                    <div className="bg-rose-50 border border-rose-200 rounded-xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 text-xs text-rose-950">
                      <div className="flex items-start gap-2.5">
                        <Lock className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                        <div>
                          <div className="font-bold text-rose-900">
                            Chưa mở khóa lưu: Còn{' '}
                            {(
                              liveVerification.sampleTotal - liveVerification.sampleExactMatch
                            ).toLocaleString('vi-VN')}{' '}
                            đơn lệch so với file mẫu
                          </div>
                          <p className="text-rose-800 mt-0.5">
                            Cần khớp 100% đơn mẫu mới được lưu chính thức. Hãy nhấn Tự Động Dò &amp; Khớp Lại hoặc quay lại Bước 2 điều chỉnh cột / công thức / phụ phí.
                          </p>
                        </div>
                      </div>

                      <button
                        type="button"
                        onClick={handleAutoRecalibrate}
                        className="px-3.5 py-2 rounded-lg text-xs font-bold bg-ghn-navy hover:bg-ghn-navy-dark text-white flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        <RefreshCw className="w-3.5 h-3.5" />
                        <span>Tự Động Dò &amp; Khớp Lại</span>
                      </button>
                    </div>
                  )}

                  {/* Learned Route & Column Mapping Verification Strip */}
                  {(() => {
                    const routeCounts = new Map<string, { count: number; matched: number }>();
                    for (const row of liveVerification.samples) {
                      const key = row.routeLearned || '—';
                      const cur = routeCounts.get(key) || { count: 0, matched: 0 };
                      cur.count++;
                      if (row.routeMatched) cur.matched++;
                      routeCounts.set(key, cur);
                    }
                    const routeEntries = Array.from(routeCounts.entries()).sort(
                      (a, b) => b[1].count - a[1].count
                    );
                    const activeRoutesList =
                      draftConfig.routingMode === 'zone'
                        ? draftConfig.zoneRoutes
                        : draftConfig.directRoutes;
                    const urbanMap = draftConfig.routeFormulaRules?.urbanAreaMap || [];

                    return (
                      <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 space-y-3 text-xs">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <div className="font-bold text-slate-900">
                            Thông tin Tuyến &amp; Cột đang áp dụng (dùng cho Raw BI sau khi lưu)
                          </div>
                          <div className="text-[11px] text-slate-600">
                            {draftConfig.learnedColumns?.routeRawHeader ? (
                              <span>
                                Cột Tuyến:{' '}
                                <strong className="text-ghn-navy">
                                  {draftConfig.learnedColumns.routeColLetter
                                    ? `${draftConfig.learnedColumns.routeColLetter} (${draftConfig.learnedColumns.routeRawHeader})`
                                    : draftConfig.learnedColumns.routeRawHeader}
                                </strong>{' '}
                                (
                                {draftConfig.learnedColumns.routeSourceMode === 'raw_column'
                                  ? 'Đọc trực tiếp từ cột Raw'
                                  : 'Tính theo công thức Route/Zone'}
                                )
                              </span>
                            ) : (
                              <span>
                                Cơ chế tuyến:{' '}
                                <strong className="text-ghn-navy">
                                  {draftConfig.routingMode === 'zone'
                                    ? 'Tra Vùng → Tuyến'
                                    : 'Cặp Tỉnh trực tiếp'}
                                </strong>
                              </span>
                            )}
                          </div>
                        </div>

                        {routeEntries.length > 0 && (
                          <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-[11px] text-slate-700 pt-1 border-t border-slate-200/80">
                            <span className="font-semibold text-slate-600">
                              Phân bổ Tuyến mẫu ({routeEntries.length} tuyến):
                            </span>
                            {routeEntries.map(([rCode, stats]) => (
                              <span key={rCode} className="tabular-nums">
                                <strong
                                  className={
                                    stats.matched === stats.count
                                      ? 'text-emerald-700'
                                      : 'text-rose-700'
                                  }
                                >
                                  {rCode}
                                </strong>
                                : {stats.count} đơn
                              </span>
                            ))}
                          </div>
                        )}

                        <details className="bg-white border border-slate-200 rounded-lg">
                          <summary className="px-3 py-2 font-semibold text-slate-700 cursor-pointer select-none text-[11px]">
                            Xem bảng tra Tuyến đã học ({activeRoutesList.length} cặp
                            {urbanMap.length > 0 ? ` · ${urbanMap.length} Quận/Huyện Nội-Ngoại thành` : ''})
                          </summary>
                          <div className="px-3 pb-3 pt-2 border-t border-slate-100 grid grid-cols-1 md:grid-cols-2 gap-3 text-[11px]">
                            <div className="max-h-40 overflow-y-auto border border-slate-100 rounded">
                              <table className="w-full text-left">
                                <thead className="bg-slate-50 text-slate-600 border-b border-slate-200 sticky top-0">
                                  <tr>
                                    <th className="py-1 px-2">Đi</th>
                                    <th className="py-1 px-2">Đến</th>
                                    <th className="py-1 px-2">Tuyến</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-100">
                                  {activeRoutesList.slice(0, 40).map((rt, idx) => (
                                    <tr key={idx}>
                                      <td className="py-1 px-2 text-slate-700">{rt[0]}</td>
                                      <td className="py-1 px-2 text-slate-700">{rt[1]}</td>
                                      <td className="py-1 px-2 font-semibold text-ghn-navy">{rt[2]}</td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                            {urbanMap.length > 0 && (
                              <div className="max-h-40 overflow-y-auto border border-slate-100 rounded">
                                <table className="w-full text-left">
                                  <thead className="bg-slate-50 text-slate-600 border-b border-slate-200 sticky top-0">
                                    <tr>
                                      <th className="py-1 px-2">Quận/Huyện (Zone)</th>
                                      <th className="py-1 px-2">Phân loại</th>
                                    </tr>
                                  </thead>
                                  <tbody className="divide-y divide-slate-100">
                                    {urbanMap.slice(0, 40).map((um, idx) => (
                                      <tr key={idx}>
                                        <td className="py-1 px-2 text-slate-700">{um[0]}</td>
                                        <td className="py-1 px-2 font-semibold text-slate-900">{um[1]}</td>
                                      </tr>
                                    ))}
                                  </tbody>
                                </table>
                              </div>
                            )}
                          </div>
                        </details>
                      </div>
                    );
                  })()}

                  {/* Detailed Sample Verification Table (Always Visible — Matched + Mismatched Numbers & Routes) */}
                  {liveVerification.samples.length > 0 && (() => {
                    const allSamples = liveVerification.samples;
                    const matchedCount = allSamples.filter((s) => s.isMatched).length;
                    const mismatchCount = allSamples.length - matchedCount;
                    const q = verifySearch.trim().toLowerCase();

                    const filteredSamples = allSamples.filter((s) => {
                      if (verifyFilter === 'matched' && !s.isMatched) return false;
                      if (verifyFilter === 'mismatch' && s.isMatched) return false;
                      if (!q) return true;
                      return (
                        s.maDH.toLowerCase().includes(q) ||
                        s.routeLearned.toLowerCase().includes(q) ||
                        s.routeInFile.toLowerCase().includes(q) ||
                        s.tuTinh.toLowerCase().includes(q) ||
                        s.denTinh.toLowerCase().includes(q) ||
                        s.denQuan.toLowerCase().includes(q)
                      );
                    });
                    const hasZoneCols = allSamples.some(
                      (s) => s.vungDiInFile || s.vungDenInFile || s.vungDiLearned || s.vungDenLearned
                    );

                    return (
                      <div className="border border-slate-200 rounded-xl overflow-hidden bg-white">
                        <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2.5">
                          <div className="flex flex-wrap items-center gap-1 p-0.5 bg-slate-200/70 rounded-lg text-[11px]">
                            {(
                              [
                                { id: 'all', label: `Tất cả (${allSamples.length})` },
                                { id: 'matched', label: `Đã khớp (${matchedCount})` },
                                { id: 'mismatch', label: `Còn lệch (${mismatchCount})` },
                              ] as const
                            ).map((tab) => (
                              <button
                                key={tab.id}
                                type="button"
                                onClick={() => setVerifyFilter(tab.id)}
                                className={`px-2.5 py-1 rounded-md font-semibold cursor-pointer transition-colors tabular-nums ${
                                  verifyFilter === tab.id
                                    ? 'bg-white text-slate-900 shadow-xs'
                                    : 'text-slate-600 hover:text-slate-900'
                                }`}
                              >
                                {tab.label}
                              </button>
                            ))}
                          </div>

                          <div className="relative">
                            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                            <input
                              type="text"
                              value={verifySearch}
                              onChange={(e) => setVerifySearch(e.target.value)}
                              placeholder="Tìm Mã ĐH, Tuyến, Tỉnh..."
                              className="pl-8 pr-3 py-1.5 border border-slate-300 rounded-lg text-xs w-56 bg-white focus:outline-none focus:border-ghn-orange"
                            />
                          </div>
                        </div>

                        <div className="overflow-x-auto max-h-96 overflow-y-auto">
                          <table className="w-full text-xs text-left">
                            <thead className="bg-slate-100 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                              <tr>
                                <th className="py-2 px-3">Mã ĐH &amp; Hành trình</th>
                                <th className="py-2 px-3 text-right whitespace-nowrap">KL (g / kg)</th>
                                {hasZoneCols && <th className="py-2 px-3 whitespace-nowrap">Vùng (Học / File)</th>}
                                <th className="py-2 px-3 whitespace-nowrap">Tuyến (Học / File)</th>
                                <th className="py-2 px-3 text-right whitespace-nowrap">Phí Giao (Học / File)</th>
                                <th className="py-2 px-3 text-right whitespace-nowrap">VSVX (Học / File)</th>
                                <th className="py-2 px-3 text-right whitespace-nowrap">Tổng (Học / File)</th>
                                <th className="py-2 px-3 text-right whitespace-nowrap">Kết quả / Lệch</th>
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-100">
                              {filteredSamples.length === 0 ? (
                                <tr>
                                  <td
                                    colSpan={hasZoneCols ? 8 : 7}
                                    className="py-8 text-center text-slate-500"
                                  >
                                    Không có đơn hàng nào khớp bộ lọc hiện tại.
                                  </td>
                                </tr>
                              ) : (
                                filteredSamples.map((s) => (
                                  <tr
                                    key={s.maDH}
                                    className={
                                      s.isMatched ? 'hover:bg-slate-50' : 'bg-rose-50/40 hover:bg-rose-50/70'
                                    }
                                  >
                                    <td className="py-2 px-3 align-top">
                                      <div className="font-mono font-bold text-slate-900 whitespace-nowrap">
                                        {s.maDH}
                                      </div>
                                      {(s.tuTinh || s.denTinh || s.denQuan) && (
                                        <div className="text-[11px] text-slate-500 truncate max-w-[220px]">
                                          {s.tuTinh || '?'} → {s.denTinh || '?'}
                                          {s.denQuan ? ` (${s.denQuan})` : ''}
                                        </div>
                                      )}
                                    </td>
                                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap align-top">
                                      <div className="text-slate-900">{formatNum(s.weightGrams)}g</div>
                                      <div className="text-[11px] text-slate-500">{s.billedKg}kg</div>
                                    </td>
                                    {hasZoneCols && (
                                      <td className="py-2 px-3 text-[11px] whitespace-nowrap align-top text-slate-700">
                                        <div>
                                          {s.vungDiLearned || '?'} → {s.vungDenLearned || '?'}
                                        </div>
                                        {(s.vungDiInFile || s.vungDenInFile) && (
                                          <div className="text-slate-500">
                                            File: {s.vungDiInFile || '?'} → {s.vungDenInFile || '?'}
                                          </div>
                                        )}
                                      </td>
                                    )}
                                    <td className="py-2 px-3 whitespace-nowrap align-top">
                                      <div
                                        className={`font-semibold ${
                                          s.routeMatched ? 'text-ghn-navy' : 'text-rose-700'
                                        }`}
                                      >
                                        {s.routeLearned || '—'}
                                      </div>
                                      {s.routeInFile && (
                                        <div className="text-[11px] text-slate-500">
                                          File: {s.routeInFile}
                                        </div>
                                      )}
                                    </td>
                                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap align-top">
                                      <span className="font-semibold text-slate-900">
                                        {formatNum(s.phiGiaoLearned)}
                                      </span>
                                      <span className="text-slate-400 mx-1">/</span>
                                      <span className="text-slate-600">{formatNum(s.phiGiaoInFile)}</span>
                                    </td>
                                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap align-top text-slate-700">
                                      {formatNum(s.phiVsvxLearned)} / {formatNum(s.phiVsvxInFile)}
                                    </td>
                                    <td className="py-2 px-3 text-right font-mono tabular-nums whitespace-nowrap align-top">
                                      <span className="font-bold text-slate-900">
                                        {formatNum(s.tongCuocLearned)}
                                      </span>
                                      <span className="text-slate-400 mx-1">/</span>
                                      <span className="text-slate-600">{formatNum(s.tongCuocInFile)}</span>
                                    </td>
                                    <td className="py-2 px-3 text-right align-top whitespace-nowrap">
                                      {s.isMatched ? (
                                        <span className="text-emerald-700 font-bold">Khớp</span>
                                      ) : (
                                        <div>
                                          <div className="font-mono tabular-nums font-bold text-rose-600">
                                            {s.diff > 0 ? `+${formatNum(s.diff)}` : formatNum(s.diff)}
                                          </div>
                                          <div className="text-[11px] text-rose-700">
                                            {s.reasons.join(' · ')}
                                          </div>
                                        </div>
                                      )}
                                    </td>
                                  </tr>
                                ))
                              )}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    );
                  })()}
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
                <span>{step === 1 ? 'Tiếp tục: Xem công thức học được' : 'Tiếp tục: Kiểm chứng 100%'}</span>
                <ArrowRight className="w-4 h-4" />
              </button>
            ) : (
              <button
                type="button"
                disabled={!isVerified100}
                onClick={handleConfirmSave}
                title={
                  isVerified100
                    ? 'Lưu cấu hình đã kiểm chứng khớp 100%'
                    : 'Cần khớp 100% đơn mẫu mới được phép lưu chính thức'
                }
                className="px-5 py-2 rounded-lg text-xs sm:text-sm font-bold bg-ghn-orange hover:bg-ghn-orange-dark text-white disabled:bg-slate-300 disabled:text-slate-500 disabled:cursor-not-allowed flex items-center gap-1.5 transition-colors cursor-pointer"
              >
                {isVerified100 ? <Save className="w-4 h-4" /> : <Lock className="w-4 h-4" />}
                <span>Lưu Báo Giá Hoàn Chỉnh</span>
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
