import React, { useEffect, useState } from 'react';
import { AlertTriangle, MapPin, Plus, Save, Trash2, UserPlus, X } from 'lucide-react';
import {
  DEFAULT_CUSTOMERS,
  ICON_DENIM_DIRECT_ROUTES,
  STANDARD_ZONE_MAP,
  STANDARD_ZONE_ROUTES,
} from '../data/masterTables';
import {
  BracketCalculationMode,
  CustomerConfig,
  PriceTier,
  PricingFormulaConfig,
  PricingMethod,
  RoutingMode,
  WeightBracket,
  WeightRoundingStep,
} from '../types/billing';
import {
  DEFAULT_FOUR_BRACKETS,
  getBracketPrice,
  getEffectivePricingMethod,
} from '../utils/pricingEngine';

export interface CustomerModalInitialState {
  mode: 'create' | 'edit' | 'duplicate' | 'import';
  title: string;
  lockMaKH: boolean;
  config: CustomerConfig;
}

interface CustomerModalProps {
  initialState: CustomerModalInitialState | null;
  onClose: () => void;
  onSave: (config: CustomerConfig) => void;
  onWarn: (msg: string) => void;
}

export const CustomerModal: React.FC<CustomerModalProps> = ({
  initialState,
  onClose,
  onSave,
  onWarn,
}) => {
  const [maKH, setMaKH] = useState('');
  const [shortName, setShortName] = useState('');
  const [legalName, setLegalName] = useState('');
  const [address, setAddress] = useState('');
  const [taxCode, setTaxCode] = useState('');
  const [contact, setContact] = useState('');
  const [routingMode, setRoutingMode] = useState<RoutingMode>('zone');
  const [zoneSourceField, setZoneSourceField] = useState<'quan_then_tinh' | 'tinh_only'>(
    'quan_then_tinh'
  );
  const [pricingMethod, setPricingMethod] = useState<PricingMethod>('min20_plus_excess');
  const [weightBrackets, setWeightBrackets] = useState<WeightBracket[]>(
    () => JSON.parse(JSON.stringify(DEFAULT_FOUR_BRACKETS))
  );
  const [pricingFormula, setPricingFormula] = useState<PricingFormulaConfig>({
    mode: 'base_plus_excess',
    roundingStepKg: 1,
    baseMinKg: 20,
    weightField: 'KLTinhCuoc',
  });
  const [prices, setPrices] = useState<PriceTier[]>([]);
  const [vsvxPct, setVsvxPct] = useState<number>(20);
  const [vsvxKeywordsText, setVsvxKeywordsText] = useState<string>('Huyện, Thị xã');
  const [returnPct, setReturnPct] = useState<number>(50);
  const [returnStatusesText, setReturnStatusesText] = useState<string>('Trả thành công');
  const [insPct, setInsPct] = useState<number>(0.5);
  const [insThreshold, setInsThreshold] = useState<number>(3000000);
  const [vatPct, setVatPct] = useState<number>(8);

  useEffect(() => {
    if (!initialState) return;
    const c = initialState.config;
    setMaKH(c.maKH || '');
    setShortName(c.shortName || '');
    setLegalName(c.legalName || '');
    setAddress(c.address || '');
    setTaxCode(c.taxCode || '');
    setContact(c.contact || '');
    setRoutingMode(c.routingMode || 'zone');
    setZoneSourceField(c.zoneSourceField || 'quan_then_tinh');
    const effMethod = getEffectivePricingMethod(c);
    setPricingMethod(effMethod);
    setWeightBrackets(
      c.weightBrackets && c.weightBrackets.length > 0
        ? JSON.parse(JSON.stringify(c.weightBrackets))
        : JSON.parse(JSON.stringify(DEFAULT_FOUR_BRACKETS))
    );
    setPricingFormula(
      c.pricingFormula
        ? { ...c.pricingFormula }
        : {
            mode: effMethod === 'flat_tier' ? 'total_times_rate' : 'base_plus_excess',
            roundingStepKg: 1,
            baseMinKg: 20,
            weightField: 'KLTinhCuoc',
          }
    );
    setPrices(JSON.parse(JSON.stringify(c.prices || [])));
    setVsvxPct(c.surcharges?.vsvxPct ?? 20);
    setVsvxKeywordsText(
      c.surcharges?.vsvxKeywords && c.surcharges.vsvxKeywords.length > 0
        ? c.surcharges.vsvxKeywords.join(', ')
        : 'Huyện, Thị xã'
    );
    setReturnPct(c.surcharges?.returnPct ?? 50);
    setReturnStatusesText(
      c.surcharges?.returnStatuses && c.surcharges.returnStatuses.length > 0
        ? c.surcharges.returnStatuses.join(', ')
        : 'Trả thành công'
    );
    setInsPct(c.surcharges?.insPct ?? 0.5);
    setInsThreshold(c.surcharges?.insThreshold ?? 3000000);
    setVatPct(c.surcharges?.vatPct ?? 8);
  }, [initialState]);

  if (!initialState) return null;

  const isDynamicMode = pricingMethod === 'dynamic_brackets';

  const handleRoutingModeChange = (mode: RoutingMode) => {
    setRoutingMode(mode);
    if (!isDynamicMode) {
      setPricingMethod('min20_plus_excess');
    }
    const templatePrices =
      mode === 'zone'
        ? DEFAULT_CUSTOMERS['5325560'].prices
        : DEFAULT_CUSTOMERS['5552098'].prices;
    setPrices(JSON.parse(JSON.stringify(templatePrices)));
  };

  const handlePricingMethodChange = (nextMethod: PricingMethod) => {
    setPricingMethod(nextMethod);
    if (nextMethod === 'dynamic_brackets') {
      const brackets =
        weightBrackets.length > 0
          ? weightBrackets
          : JSON.parse(JSON.stringify(DEFAULT_FOUR_BRACKETS));
      setWeightBrackets(brackets);
      setPrices((prev) =>
        prev.map((row) => {
          const bp: Record<string, number> = { ...(row.bracketPrices || {}) };
          brackets.forEach((b: WeightBracket, idx: number) => {
            if (!(b.id in bp)) {
              bp[b.id] =
                idx === 0
                  ? row.min20 || 0
                  : idx === 1
                    ? row.t20_100 || 0
                    : idx === 2
                      ? row.t100_300 || 0
                      : row.t300 || 0;
            }
          });
          return { ...row, bracketPrices: bp };
        })
      );
    }
  };

  const updatePriceField = (idx: number, field: keyof PriceTier, value: string) => {
    setPrices((prev) =>
      prev.map((row, i) => {
        if (i !== idx) return row;
        if (field === 'code' || field === 'name') {
          return { ...row, [field]: value };
        }
        return { ...row, [field]: Number(value) || 0 };
      })
    );
  };

  const updateDynamicBracketPrice = (rowIdx: number, bracketId: string, value: string) => {
    const num = Number(value) || 0;
    setPrices((prev) =>
      prev.map((row, i) => {
        if (i !== rowIdx) return row;
        return {
          ...row,
          bracketPrices: {
            ...(row.bracketPrices || {}),
            [bracketId]: num,
          },
        };
      })
    );
  };

  const updateBracketMeta = (bIdx: number, patch: Partial<WeightBracket>) => {
    setWeightBrackets((prev) => prev.map((b, i) => (i === bIdx ? { ...b, ...patch } : b)));
  };

  const handleAddBracket = () => {
    const last = weightBrackets[weightBrackets.length - 1];
    const nextMin = last?.maxKg ?? (last ? last.minKg + 100 : 0);
    const id = `b_${Date.now().toString(36)}`;
    const nextBracket: WeightBracket = {
      id,
      label: `>${nextMin}kg`,
      minKg: nextMin,
      maxKg: null,
      maxInclusive: true,
      rateType: 'per_kg',
    };
    setWeightBrackets((prev) => {
      const updated = prev.map((b, idx) =>
        idx === prev.length - 1 && b.maxKg === null ? { ...b, maxKg: nextMin } : b
      );
      return [...updated, nextBracket];
    });
    setPrices((prev) =>
      prev.map((p) => ({
        ...p,
        bracketPrices: {
          ...(p.bracketPrices || {}),
          [id]: 0,
        },
      }))
    );
  };

  const handleRemoveBracket = (bIdx: number) => {
    if (weightBrackets.length <= 1) return;
    const removed = weightBrackets[bIdx];
    setWeightBrackets((prev) => prev.filter((_, i) => i !== bIdx));
    if (removed) {
      setPrices((prev) =>
        prev.map((p) => {
          const bp = { ...(p.bracketPrices || {}) };
          delete bp[removed.id];
          return { ...p, bracketPrices: bp };
        })
      );
    }
  };

  const handleAddRouteRow = () => {
    const bp: Record<string, number> = {};
    weightBrackets.forEach((b) => {
      bp[b.id] = 0;
    });
    setPrices((prev) => [
      ...prev,
      {
        code: '',
        name: '',
        min20: 0,
        t20_100: 0,
        t100_300: 0,
        t300: 0,
        bracketPrices: bp,
      },
    ]);
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmedMaKH = maKH.trim();
    const trimmedShortName = shortName.trim();
    if (!trimmedMaKH || !trimmedShortName) {
      onWarn('Vui lòng nhập đầy đủ Mã Khách Hàng (MaKH) và Tên Viết Tắt!');
      return;
    }

    const cleanedPrices: PriceTier[] = prices
      .map((p) => {
        if (isDynamicMode) {
          const bp: Record<string, number> = {};
          weightBrackets.forEach((b) => {
            bp[b.id] = Number(getBracketPrice(p, b.id)) || 0;
          });
          return {
            code: p.code.trim(),
            name: p.name.trim(),
            min20: weightBrackets[0] ? bp[weightBrackets[0].id] || 0 : Number(p.min20) || 0,
            t20_100: weightBrackets[1] ? bp[weightBrackets[1].id] || 0 : Number(p.t20_100) || 0,
            t100_300: weightBrackets[2] ? bp[weightBrackets[2].id] || 0 : Number(p.t100_300) || 0,
            t300: weightBrackets[3] ? bp[weightBrackets[3].id] || 0 : Number(p.t300) || 0,
            bracketPrices: bp,
          };
        }
        return {
          code: p.code.trim(),
          name: p.name.trim(),
          min20: Number(p.min20) || 0,
          t20_100: Number(p.t20_100) || 0,
          t100_300: Number(p.t100_300) || 0,
          t300: Number(p.t300) || 0,
        };
      })
      .filter((p) => p.code !== '');

    const vsvxKeywords = vsvxKeywordsText
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean);
    const returnStatuses = returnStatusesText
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean);

    const config: CustomerConfig = {
      maKH: trimmedMaKH,
      shortName: trimmedShortName,
      legalName: legalName.trim(),
      address: address.trim(),
      taxCode: taxCode.trim(),
      contact: contact.trim(),
      routingMode,
      zoneSourceField,
      pricingMethod,
      weightBrackets: isDynamicMode ? weightBrackets : undefined,
      pricingFormula: isDynamicMode ? pricingFormula : undefined,
      prices: cleanedPrices,
      directRoutes: initialState.config.directRoutes || ICON_DENIM_DIRECT_ROUTES,
      zoneMap: initialState.config.zoneMap || STANDARD_ZONE_MAP,
      zoneRoutes: initialState.config.zoneRoutes || STANDARD_ZONE_ROUTES,
      surcharges: {
        vsvxPct: Number(vsvxPct) || 0,
        returnPct: Number(returnPct) || 0,
        insPct: Number(insPct) || 0,
        insThreshold: Number(insThreshold) || 0,
        vatPct: Number(vatPct) || 8,
        vsvxKeywords: vsvxKeywords.length > 0 ? vsvxKeywords : undefined,
        returnStatuses: returnStatuses.length > 0 ? returnStatuses : undefined,
      },
      learnedMeta: initialState.config.learnedMeta,
    };

    onSave(config);
  };

  return (
    <div
      className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs z-40 flex items-center justify-center p-3 sm:p-5 overflow-y-auto"
      role="dialog"
      aria-modal="true"
      aria-labelledby="modal-title"
    >
      <form
        onSubmit={handleSubmit}
        className="bg-white rounded-xl border border-slate-200 w-full max-w-6xl max-h-[92vh] flex flex-col overflow-hidden my-auto shadow-xl"
      >
        {/* Modal Header */}
        <div className="px-6 py-4 bg-slate-900 text-white flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-ghn-orange flex items-center justify-center shrink-0">
              <UserPlus className="w-4 h-4 text-white" />
            </div>
            <div className="min-w-0">
              <h3 id="modal-title" className="font-bold text-base truncate">
                {initialState.title}
              </h3>
              <p className="text-[11px] text-slate-300 truncate">
                Thiết lập thông tin xuất hóa đơn, cơ chế tra tuyến, khung cân nặng và phụ phí
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="text-slate-300 hover:text-white p-1.5 rounded-lg transition-colors cursor-pointer"
            aria-label="Đóng cửa sổ"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Modal Body */}
        <div className="p-6 overflow-y-auto space-y-6 flex-1">
          {/* VSVX & Surcharge Verification Banner */}
          <div className="bg-amber-50 border border-amber-200 p-4 rounded-xl flex items-start gap-3">
            <AlertTriangle className="w-5 h-5 text-amber-600 shrink-0 mt-0.5" />
            <div className="text-xs text-amber-950 space-y-1">
              <p className="font-bold text-sm">
                Lưu ý kiểm tra quy tắc Vùng Sâu Vùng Xa (VSVX) &amp; Phụ phí khi lưu khách hàng
              </p>
              <p className="text-amber-900 leading-relaxed">
                Mặc định bảng giá GHN B2B tính phụ phí <strong>VSVX = 20% Phí giao hàng</strong>{' '}
                cho đơn giao đến <em>Huyện / Thị xã</em>. Tuy nhiên quy tắc này{' '}
                <strong>tùy thuộc vào thỏa thuận từng khách hàng</strong> (có khách 20%, có khách
                15% hoặc miễn VSVX 0%). Vui lòng xác nhận kỹ mục{' '}
                <strong>03. Quy tắc Phụ phí &amp; VSVX</strong> trước khi lưu.
              </p>
            </div>
          </div>

          {/* Section 01: Legal & Contact Info */}
          <div>
            <h4 className="text-sm font-bold text-ghn-navy mb-3">
              01. Thông Tin Khách Hàng &amp; Hóa Đơn
            </h4>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Mã Khách Hàng (MaKH) *
                </label>
                <input
                  type="text"
                  value={maKH}
                  disabled={initialState.lockMaKH}
                  onChange={(e) => setMaKH(e.target.value)}
                  placeholder="VD: 5552098"
                  className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm font-semibold font-mono disabled:bg-slate-100 disabled:text-slate-600 focus:outline-none focus:border-ghn-orange"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Tên Viết Tắt / Thương Hiệu *
                </label>
                <input
                  type="text"
                  value={shortName}
                  onChange={(e) => setShortName(e.target.value)}
                  placeholder="VD: Icon Denim"
                  className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:border-ghn-orange"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Mã Số Thuế
                </label>
                <input
                  type="text"
                  value={taxCode}
                  onChange={(e) => setTaxCode(e.target.value)}
                  placeholder="VD: 0318569687"
                  className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm font-mono focus:outline-none focus:border-ghn-orange"
                />
              </div>
              <div className="sm:col-span-2">
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Tên Công Ty Xuất Hóa Đơn (Trên Bảng Kê)
                </label>
                <input
                  type="text"
                  value={legalName}
                  onChange={(e) => setLegalName(e.target.value)}
                  placeholder="VD: CONG TY CO PHAN MENHUB RETAIL"
                  className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:border-ghn-orange"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Người Liên Hệ / SĐT
                </label>
                <input
                  type="text"
                  value={contact}
                  onChange={(e) => setContact(e.target.value)}
                  placeholder="VD: Chị Đan Thanh"
                  className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:border-ghn-orange"
                />
              </div>
              <div className="sm:col-span-3">
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Địa Chỉ Công Ty
                </label>
                <input
                  type="text"
                  value={address}
                  onChange={(e) => setAddress(e.target.value)}
                  placeholder="VD: 160 Khuông Việt, Phường Tân Phú, TP Hồ Chí Minh"
                  className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:border-ghn-orange"
                />
              </div>
            </div>
          </div>

          {/* Section 02: Routing Mode & Price Matrix */}
          <div className="pt-5 border-t border-slate-200 space-y-3">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <h4 className="text-sm font-bold text-ghn-navy">
                02. Cơ Chế Tra Tuyến &amp; Bảng Đơn Giá (Chưa VAT)
              </h4>
              <div className="flex flex-wrap items-center gap-3">
                <div className="flex items-center gap-1.5">
                  <label className="text-xs font-semibold text-slate-600">Loại bảng giá:</label>
                  <select
                    value={routingMode}
                    onChange={(e) => handleRoutingModeChange(e.target.value as RoutingMode)}
                    className="text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 font-semibold bg-slate-50 text-slate-800 focus:outline-none focus:border-ghn-orange"
                  >
                    <option value="zone">Theo Vùng ({prices.length || 6} tuyến)</option>
                    <option value="direct">Theo Cặp Tỉnh Trực Tiếp (A → L)</option>
                  </select>
                </div>
                <div className="flex items-center gap-1.5">
                  <label className="text-xs font-semibold text-slate-600">Kiểu khung:</label>
                  <select
                    value={pricingMethod}
                    onChange={(e) => handlePricingMethodChange(e.target.value as PricingMethod)}
                    className="text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 font-semibold bg-slate-50 text-slate-800 focus:outline-none focus:border-ghn-orange"
                  >
                    <option value="min20_plus_excess">Min 20kg + Phần vượt 1kg × Giá</option>
                    <option value="flat_tier">Tổng kg làm tròn 1kg × Giá khung</option>
                    <option value="dynamic_brackets">
                      Khung động tùy chỉnh ({weightBrackets.length} nấc)
                    </option>
                  </select>
                </div>
                {routingMode === 'zone' && (
                  <div className="flex items-center gap-1.5">
                    <label className="text-xs font-semibold text-slate-600">Nguồn tỉnh:</label>
                    <select
                      value={zoneSourceField}
                      onChange={(e) =>
                        setZoneSourceField(e.target.value as 'quan_then_tinh' | 'tinh_only')
                      }
                      className="text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 font-semibold bg-slate-50 text-slate-800 focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="quan_then_tinh">TuQuan/DenQuan → TuTinh/DenTinh</option>
                      <option value="tinh_only">Chỉ TuTinh/DenTinh</option>
                    </select>
                  </div>
                )}
              </div>
            </div>

            {isDynamicMode && (
              <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5 space-y-3">
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Công thức tính khung động
                    </label>
                    <select
                      value={pricingFormula.mode}
                      onChange={(e) =>
                        setPricingFormula((prev) => ({
                          ...prev,
                          mode: e.target.value as BracketCalculationMode,
                        }))
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    >
                      <option value="base_plus_excess">Giá nền Min + Phần vượt × Đơn giá</option>
                      <option value="total_times_rate">Tổng kg làm tròn × Đơn giá khung</option>
                      <option value="progressive_steps">Lũy tiến từng nấc cân nặng</option>
                      <option value="flat_bracket">Giá trọn gói cố định theo khung</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Làm tròn cân nặng
                    </label>
                    <select
                      value={pricingFormula.roundingStepKg}
                      onChange={(e) =>
                        setPricingFormula((prev) => ({
                          ...prev,
                          roundingStepKg: Number(e.target.value) as WeightRoundingStep,
                        }))
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 text-xs font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    >
                      <option value={1}>Làm tròn lên 1 kg</option>
                      <option value={0.5}>Làm tròn lên 0.5 kg</option>
                      <option value={0.1}>Làm tròn lên 0.1 kg</option>
                      <option value={0}>Không làm tròn (kg thực)</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Mốc Min nền (kg)
                    </label>
                    <input
                      type="number"
                      min="0"
                      step="0.5"
                      value={pricingFormula.baseMinKg ?? weightBrackets[0]?.maxKg ?? 20}
                      onChange={(e) =>
                        setPricingFormula((prev) => ({
                          ...prev,
                          baseMinKg: Number(e.target.value) || 0,
                        }))
                      }
                      className="w-full border border-slate-300 rounded-lg px-2.5 py-1.5 text-xs font-mono tabular-nums font-semibold bg-white focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                </div>

                {/* Editable weight bracket definitions */}
                <div className="space-y-2">
                  <div className="flex items-center justify-between">
                    <span className="text-[11px] font-bold text-slate-700">
                      Cấu hình các nấc cân nặng ({weightBrackets.length} nấc)
                    </span>
                    <button
                      type="button"
                      onClick={handleAddBracket}
                      className="text-[11px] font-semibold text-ghn-navy hover:text-ghn-orange inline-flex items-center gap-1 cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Thêm nấc kg</span>
                    </button>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2">
                    {weightBrackets.map((b, bIdx) => (
                      <div
                        key={b.id}
                        className="bg-white border border-slate-200 rounded-lg p-2 space-y-1.5 text-[11px]"
                      >
                        <div className="flex items-center justify-between gap-1">
                          <input
                            type="text"
                            value={b.label}
                            onChange={(e) => updateBracketMeta(bIdx, { label: e.target.value })}
                            className="font-bold text-slate-800 border-b border-slate-200 focus:border-ghn-orange focus:outline-none w-full py-0.5"
                          />
                          {weightBrackets.length > 1 && (
                            <button
                              type="button"
                              onClick={() => handleRemoveBracket(bIdx)}
                              className="text-slate-400 hover:text-rose-600 p-0.5 cursor-pointer"
                              title="Xóa nấc"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                        <div className="grid grid-cols-3 gap-1">
                          <input
                            type="number"
                            step="0.5"
                            value={b.minKg}
                            onChange={(e) =>
                              updateBracketMeta(bIdx, { minKg: Number(e.target.value) || 0 })
                            }
                            title="Từ kg"
                            className="border border-slate-200 rounded px-1.5 py-0.5 font-mono tabular-nums text-right"
                          />
                          <input
                            type="number"
                            step="0.5"
                            value={b.maxKg ?? ''}
                            placeholder="∞"
                            onChange={(e) =>
                              updateBracketMeta(bIdx, {
                                maxKg: e.target.value === '' ? null : Number(e.target.value),
                              })
                            }
                            title="Đến kg (để trống = không giới hạn)"
                            className="border border-slate-200 rounded px-1.5 py-0.5 font-mono tabular-nums text-right"
                          />
                          <select
                            value={b.rateType}
                            onChange={(e) =>
                              updateBracketMeta(bIdx, {
                                rateType: e.target.value as 'flat' | 'per_kg',
                              })
                            }
                            className="border border-slate-200 rounded px-1 py-0.5 font-semibold text-slate-700"
                          >
                            <option value="flat">Gói</option>
                            <option value="per_kg">đ/kg</option>
                          </select>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            )}

            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full text-xs text-left">
                <thead className="bg-slate-100 text-slate-700 font-semibold border-b border-slate-200">
                  <tr>
                    <th className="py-2.5 px-3">Mã Tuyến</th>
                    <th className="py-2.5 px-3">Tên / Mô Tả Tuyến</th>
                    {isDynamicMode ? (
                      weightBrackets.map((b) => (
                        <th key={b.id} className="py-2.5 px-3 text-right whitespace-nowrap">
                          {b.label} ({b.rateType === 'flat' ? 'gói' : 'đ/kg'})
                        </th>
                      ))
                    ) : (
                      <>
                        <th className="py-2.5 px-3 text-right">Mức Min ≤ 20kg (đ)</th>
                        <th className="py-2.5 px-3 text-right">20kg - 100kg (đ/kg)</th>
                        <th className="py-2.5 px-3 text-right">100kg - &lt;300kg (đ/kg)</th>
                        <th className="py-2.5 px-3 text-right">≥ 300kg (đ/kg)</th>
                      </>
                    )}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {prices.map((p, idx) => (
                    <tr key={idx}>
                      <td className="py-2 px-3">
                        <input
                          type="text"
                          value={p.code}
                          onChange={(e) => updatePriceField(idx, 'code', e.target.value)}
                          className="w-full min-w-[100px] border border-slate-200 rounded-md px-2 py-1 font-bold text-slate-800 bg-slate-50 focus:outline-none focus:border-ghn-orange"
                        />
                      </td>
                      <td className="py-2 px-3">
                        <input
                          type="text"
                          value={p.name}
                          onChange={(e) => updatePriceField(idx, 'name', e.target.value)}
                          className="w-full min-w-[140px] border border-slate-200 rounded-md px-2 py-1 text-slate-700 focus:outline-none focus:border-ghn-orange"
                        />
                      </td>
                      {isDynamicMode ? (
                        weightBrackets.map((b) => (
                          <td key={b.id} className="py-2 px-3">
                            <input
                              type="number"
                              value={getBracketPrice(p, b.id)}
                              onChange={(e) =>
                                updateDynamicBracketPrice(idx, b.id, e.target.value)
                              }
                              className="w-full min-w-[85px] border border-slate-200 rounded-md px-2 py-1 text-right font-mono tabular-nums font-semibold focus:outline-none focus:border-ghn-orange"
                            />
                          </td>
                        ))
                      ) : (
                        <>
                          <td className="py-2 px-3">
                            <input
                              type="number"
                              value={p.min20}
                              onChange={(e) => updatePriceField(idx, 'min20', e.target.value)}
                              className="w-full border border-slate-200 rounded-md px-2 py-1 text-right font-mono tabular-nums font-semibold focus:outline-none focus:border-ghn-orange"
                            />
                          </td>
                          <td className="py-2 px-3">
                            <input
                              type="number"
                              value={p.t20_100}
                              onChange={(e) => updatePriceField(idx, 't20_100', e.target.value)}
                              className="w-full border border-slate-200 rounded-md px-2 py-1 text-right font-mono tabular-nums font-semibold focus:outline-none focus:border-ghn-orange"
                            />
                          </td>
                          <td className="py-2 px-3">
                            <input
                              type="number"
                              value={p.t100_300}
                              onChange={(e) => updatePriceField(idx, 't100_300', e.target.value)}
                              className="w-full border border-slate-200 rounded-md px-2 py-1 text-right font-mono tabular-nums font-semibold focus:outline-none focus:border-ghn-orange"
                            />
                          </td>
                          <td className="py-2 px-3">
                            <input
                              type="number"
                              value={p.t300}
                              onChange={(e) => updatePriceField(idx, 't300', e.target.value)}
                              className="w-full border border-slate-200 rounded-md px-2 py-1 text-right font-mono tabular-nums font-semibold focus:outline-none focus:border-ghn-orange"
                            />
                          </td>
                        </>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
              <span>
                {isDynamicMode
                  ? pricingFormula.learnedFormulaPreview
                    ? `Công thức mẫu từ file: ${pricingFormula.learnedFormulaPreview}`
                    : `Khung động ${weightBrackets.length} nấc (${pricingFormula.mode}, làm tròn ${pricingFormula.roundingStepKg}kg)`
                  : pricingMethod === 'min20_plus_excess'
                    ? 'Công thức áp dụng: Đơn ≤ 20kg tính giá Min 20kg; đơn > 20kg tính Min 20kg + CEILING((KLTinhCuoc - 20000)/1000, 1) × Đơn giá khung.'
                    : 'Công thức áp dụng: Làm tròn lên từng 1kg, tối thiểu 20kg tính giá Min; trên 20kg lấy tổng kg làm tròn × đơn giá khung tương ứng.'}
              </span>
              <button
                type="button"
                onClick={handleAddRouteRow}
                className="font-semibold text-ghn-navy hover:text-ghn-orange inline-flex items-center gap-1 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Thêm dòng tuyến</span>
              </button>
            </div>
          </div>

          {/* Section 03: Surcharge & VSVX Rules */}
          <div className="pt-5 border-t border-slate-200">
            <h4 className="text-sm font-bold text-ghn-navy mb-3">
              03. Quy Tắc Phụ Phí (VSVX, Trả Hàng, Khai Giá, VAT)
            </h4>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="bg-orange-50/70 border border-orange-200 rounded-lg p-3.5 space-y-2">
                <div className="flex items-center justify-between">
                  <label className="text-xs font-bold text-ghn-orange-dark flex items-center gap-1">
                    <MapPin className="w-3.5 h-3.5" />
                    <span>Phụ phí VSVX (%)</span>
                  </label>
                  <span className="text-[11px] text-amber-800 font-semibold">Kiểm tra kỹ</span>
                </div>
                <input
                  type="number"
                  step="1"
                  min="0"
                  max="100"
                  value={vsvxPct}
                  onChange={(e) => setVsvxPct(Number(e.target.value))}
                  className="w-full border border-orange-300 bg-white rounded-lg px-3 py-1.5 text-sm font-mono tabular-nums font-bold text-slate-900 focus:outline-none focus:border-ghn-orange"
                />
                <div>
                  <label className="block text-[10px] text-slate-600 mb-0.5">
                    Từ khóa nhận diện DenQuan
                  </label>
                  <input
                    type="text"
                    value={vsvxKeywordsText}
                    onChange={(e) => setVsvxKeywordsText(e.target.value)}
                    placeholder="Huyện, Thị xã"
                    className="w-full border border-orange-200 bg-white rounded-md px-2 py-1 text-[11px] text-slate-800 focus:outline-none focus:border-ghn-orange"
                  />
                </div>
              </div>

              <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5 space-y-2">
                <label className="block text-xs font-bold text-slate-700">
                  Phí Trả Hàng (% Phí Giao)
                </label>
                <input
                  type="number"
                  step="5"
                  min="0"
                  max="200"
                  value={returnPct}
                  onChange={(e) => setReturnPct(Number(e.target.value))}
                  className="w-full border border-slate-300 bg-white rounded-lg px-3 py-1.5 text-sm font-mono tabular-nums font-bold text-slate-900 focus:outline-none focus:border-ghn-orange"
                />
                <div>
                  <label className="block text-[10px] text-slate-500 mb-0.5">
                    Trạng thái áp dụng (cách nhau dấu phẩy)
                  </label>
                  <input
                    type="text"
                    value={returnStatusesText}
                    onChange={(e) => setReturnStatusesText(e.target.value)}
                    placeholder="Trả thành công"
                    className="w-full border border-slate-200 bg-white rounded-md px-2 py-1 text-[11px] text-slate-800 focus:outline-none focus:border-ghn-orange"
                  />
                </div>
              </div>

              <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5">
                <label className="block text-xs font-bold text-slate-700 mb-1.5">
                  Phí Khai Giá (% &amp; Ngưỡng miễn)
                </label>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <span className="text-[10px] text-slate-500 block">Tỷ lệ (%)</span>
                    <input
                      type="number"
                      step="0.05"
                      min="0"
                      max="10"
                      value={insPct}
                      onChange={(e) => setInsPct(Number(e.target.value))}
                      className="w-full border border-slate-300 bg-white rounded-lg px-2 py-1.5 text-sm font-mono tabular-nums font-bold text-slate-900 focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                  <div>
                    <span className="text-[10px] text-slate-500 block">Miễn nếu ≤ (đ)</span>
                    <input
                      type="number"
                      step="500000"
                      min="0"
                      value={insThreshold}
                      onChange={(e) => setInsThreshold(Number(e.target.value))}
                      className="w-full border border-slate-300 bg-white rounded-lg px-2 py-1.5 text-sm font-mono tabular-nums font-bold text-slate-900 focus:outline-none focus:border-ghn-orange"
                    />
                  </div>
                </div>
                <p className="text-[11px] text-slate-500 mt-1.5">
                  VD: 0.15% nếu &gt; 3.000.000đ, hoặc 1% với ngưỡng 0đ.
                </p>
              </div>

              <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5">
                <label className="block text-xs font-bold text-slate-700 mb-1.5">
                  Thuế Suất VAT (%)
                </label>
                <input
                  type="number"
                  step="1"
                  min="0"
                  max="20"
                  value={vatPct}
                  onChange={(e) => setVatPct(Number(e.target.value))}
                  className="w-full border border-slate-300 bg-white rounded-lg px-3 py-1.5 text-sm font-mono tabular-nums font-bold text-slate-900 focus:outline-none focus:border-ghn-orange"
                />
                <p className="text-[11px] text-slate-500 mt-1.5">
                  Thuế suất GTGT áp dụng cho dịch vụ vận chuyển (mặc định 8%).
                </p>
              </div>
            </div>
          </div>
        </div>

        {/* Modal Footer */}
        <div className="px-6 py-4 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-3">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 rounded-lg text-xs font-semibold border border-slate-300 text-slate-700 hover:bg-white transition-colors cursor-pointer"
          >
            Hủy bỏ
          </button>
          <button
            type="submit"
            className="px-5 py-2 rounded-lg text-xs sm:text-sm font-bold bg-ghn-orange hover:bg-ghn-orange-dark text-white flex items-center gap-1.5 transition-colors cursor-pointer"
          >
            <Save className="w-4 h-4" />
            <span>Lưu Cấu Hình Khách Hàng</span>
          </button>
        </div>
      </form>
    </div>
  );
};

