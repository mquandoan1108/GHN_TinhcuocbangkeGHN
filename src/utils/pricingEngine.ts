import { STANDARD_ZONE_MAP, STANDARD_ZONE_ROUTES } from '../data/masterTables';
import {
  CustomerConfig,
  OrderChargeCalculation,
  PriceTier,
  PricingFormulaConfig,
  PricingMethod,
  RawOrderRow,
  WeightBracket,
  WeightRoundingStep,
} from '../types/billing';

export function formatVND(num: number | undefined | null): string {
  const val = Math.round(Number(num) || 0);
  return `${val.toLocaleString('vi-VN')} đ`;
}

export function formatNum(num: number | undefined | null): string {
  const val = Math.round(Number(num) || 0);
  return val.toLocaleString('vi-VN');
}

export function normalizeProvince(name: unknown): string {
  if (!name) return '';
  let s = String(name).trim().replace(/\s+/g, ' ');
  s = s.replace(/^(?:Thành phố\s+|TP\.?\s*|Tỉnh\s+)/i, '').trim();
  const lower = s.toLowerCase();
  if (lower === 'hcm' || lower === 'tp.hcm' || lower === 'tp hcm' || lower === 'tp hồ chí minh' || lower === 'hồ chí minh') {
    return 'Hồ Chí Minh';
  }
  if (lower === 'hn' || lower === 'tp.hn' || lower === 'tp hn' || lower === 'tp hà nội' || lower === 'hà nội') {
    return 'Hà Nội';
  }
  if (lower === 'thừa thiên - huế' || lower === 'thừa thiên huế' || lower === 'huế') {
    return 'Thừa Thiên Huế';
  }
  return s;
}

const PROVINCE_ALIAS_KEYS: Record<string, string> = {
  'hồ chí minh': 'ho chi minh',
  'hcm': 'ho chi minh',
  'tp.hcm': 'ho chi minh',
  'tp hcm': 'ho chi minh',
  'sài gòn': 'ho chi minh',
  'hà nội': 'ha noi',
  'hn': 'ha noi',
  'vũng tàu': 'vung tau',
  'bà rịa - vũng tàu': 'vung tau',
  'bà rịa vũng tàu': 'vung tau',
  'br-vt': 'vung tau',
  'kontum': 'kon tum',
  'kon tum': 'kon tum',
  'bắc cạn': 'bac kan',
  'bắc kạn': 'bac kan',
  'khánh hoà': 'khanh hoa',
  'khánh hòa': 'khanh hoa',
  'hoà bình': 'hoa binh',
  'hòa bình': 'hoa binh',
  'thừa thiên huế': 'thua thien hue',
  'thừa thiên - huế': 'thua thien hue',
  'huế': 'thua thien hue',
  'đắk lắk': 'dak lak',
  'đăk lăk': 'dak lak',
  'đắc lắc': 'dak lak',
  'đắk nông': 'dak nong',
  'đăk nông': 'dak nong',
  'đắc nông': 'dak nong',
  'quảng bình': 'quang binh',
  'quảng trị': 'quang tri',
  'quảng nam': 'quang nam',
  'quảng ngãi': 'quang ngai',
  'quảng ninh': 'quang ninh',
  'thanh hoá': 'thanh hoa',
  'thanh hóa': 'thanh hoa',
};

export function getProvinceCanonicalKey(name: unknown): string {
  const cleaned = normalizeProvince(name).toLowerCase();
  if (!cleaned) return '';
  if (PROVINCE_ALIAS_KEYS[cleaned]) {
    return PROVINCE_ALIAS_KEYS[cleaned];
  }
  return cleaned
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[-–_]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function extractProvinceFromQuan(
  quan: unknown,
  zoneMap: [string, string][] = STANDARD_ZONE_MAP
): string {
  const s = String(quan || '').trim();
  if (!s) return '';

  const zoneKeyToProvince = new Map<string, string>();
  for (const [province] of zoneMap) {
    const key = getProvinceCanonicalKey(province);
    if (key && !zoneKeyToProvince.has(key)) {
      zoneKeyToProvince.set(key, province);
    }
  }

  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === '-' || ch === '–' || ch === '—') {
      const candidate = s.slice(i + 1).trim();
      if (!candidate) continue;
      const candidateKey = getProvinceCanonicalKey(candidate);
      if (candidateKey && zoneKeyToProvince.has(candidateKey)) {
        return zoneKeyToProvince.get(candidateKey)!;
      }
    }
  }

  return '';
}

export function resolveProvinceForConfig(name: unknown, cfg?: CustomerConfig): string {
  const normalized = normalizeProvince(name);
  if (!cfg) return normalized;
  const key = getProvinceCanonicalKey(normalized);
  if (!key) return normalized;

  if (cfg.routingMode === 'direct') {
    for (const row of cfg.directRoutes || []) {
      if (getProvinceCanonicalKey(row[0]) === key) return row[0];
      if (getProvinceCanonicalKey(row[1]) === key) return row[1];
    }
  } else {
    for (const row of cfg.zoneMap || STANDARD_ZONE_MAP) {
      if (getProvinceCanonicalKey(row[0]) === key) return row[0];
    }
  }
  return normalized;
}

export function resolveProvinceOrFromQuan(
  provinceName: unknown,
  quanName: unknown,
  cfg?: CustomerConfig
): string {
  const fromTinh = resolveProvinceForConfig(provinceName, cfg);
  if (fromTinh) return fromTinh;
  if (!cfg || cfg.routingMode !== 'direct') {
    const fromQuan = extractProvinceFromQuan(quanName, cfg?.zoneMap || STANDARD_ZONE_MAP);
    if (fromQuan) return fromQuan;
  }
  return '';
}

export const DEFAULT_FOUR_BRACKETS: WeightBracket[] = [
  { id: 'min20', label: 'Min ≤20kg', minKg: 0, maxKg: 20, maxInclusive: true, rateType: 'flat' },
  { id: 't20_100', label: '20 - 100kg', minKg: 20, maxKg: 100, maxInclusive: true, rateType: 'per_kg' },
  { id: 't100_300', label: '100 - <300kg', minKg: 100, maxKg: 300, maxInclusive: false, rateType: 'per_kg' },
  { id: 't300', label: '≥300kg', minKg: 300, maxKg: null, maxInclusive: true, rateType: 'per_kg' },
];

export function getDisplayWeightBrackets(cfg?: CustomerConfig): WeightBracket[] {
  if (cfg?.weightBrackets && cfg.weightBrackets.length > 0) {
    return cfg.weightBrackets;
  }
  return DEFAULT_FOUR_BRACKETS;
}

export function getBracketPrice(tier: PriceTier, bracketId: string): number {
  if (tier.bracketPrices && bracketId in tier.bracketPrices) {
    return Number(tier.bracketPrices[bracketId]) || 0;
  }
  if (bracketId === 'min20') return Number(tier.min20) || 0;
  if (bracketId === 't20_100') return Number(tier.t20_100) || 0;
  if (bracketId === 't100_300') return Number(tier.t100_300) || 0;
  if (bracketId === 't300') return Number(tier.t300) || 0;
  return 0;
}

export function roundWeightByStep(kg: number, step: WeightRoundingStep = 1): number {
  if (kg <= 0) return 0;
  if (step === 0) return kg;
  if (step === 1) return Math.ceil(kg - 1e-9);
  if (step === 0.5) return Math.ceil((kg - 1e-9) * 2) / 2;
  if (step === 0.1) return Math.ceil((kg - 1e-9) * 10) / 10;
  return Math.ceil((kg - 1e-9) / step) * step;
}

export function getEffectivePricingMethod(cfg: CustomerConfig): PricingMethod {
  if (
    cfg.pricingMethod === 'dynamic_brackets' ||
    cfg.pricingMethod === 'min20_plus_excess' ||
    cfg.pricingMethod === 'flat_tier'
  ) {
    return cfg.pricingMethod;
  }
  if (cfg.weightBrackets && cfg.weightBrackets.length > 0) {
    return 'dynamic_brackets';
  }
  return cfg.maKH === '5552098' || cfg.maKH === '5325560' ? 'min20_plus_excess' : 'flat_tier';
}

export function parseFlexibleNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const s = String(val ?? '').trim();
  if (!s) return 0;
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

export function getZoneOrRouteKey(val: unknown): string {
  const s = String(val ?? '').trim();
  if (!s) return '';
  const cleaned = s
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/^(?:tp\.?\s*|(?:thanh pho|tinh)\s+)/i, '')
    .replace(/[-–_/(),*]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (cleaned === 'hcm' || cleaned === 'tp hcm' || cleaned === 'sai gon') return 'ho chi minh';
  if (cleaned === 'hn' || cleaned === 'tp hn') return 'ha noi';
  return cleaned;
}

function stripUrbanRuralSuffixKey(routeKey: string): string {
  return routeKey
    .replace(/\s+(?:urban|rural|noi thanh|ngoai thanh|inner|outer|nt|ngt)$/i, '')
    .trim();
}

export function readConfiguredOrderValue(
  row: RawOrderRow,
  cfg: CustomerConfig | undefined,
  canonicalKey: string
): unknown {
  if (canonicalKey === 'Tuyen' && cfg?.learnedColumns?.routeColLetter) {
    const colLetter = cfg.learnedColumns.routeColLetter;
    const hdrKey = `__HDR__${colLetter}`;
    const valKey = `__COL__${colLetter}`;
    const expectedHdr = cfg.learnedColumns.routeRawHeader;
    if (
      row[valKey] !== undefined &&
      (!expectedHdr || row[hdrKey] === expectedHdr)
    ) {
      return row[valKey];
    }
  }
  const customHeader = cfg?.learnedColumns?.selectedHeaders?.[canonicalKey];
  if (customHeader) {
    if (customHeader in row && row[customHeader] !== undefined && row[customHeader] !== '') {
      return row[customHeader];
    }
    // When the user explicitly mapped a distinct column header for Tuyen and that column is absent in Raw BI,
    // do not silently fall back to an unmapped/rejected default 'Tuyen' column.
    if (canonicalKey === 'Tuyen' && customHeader !== 'Tuyen') {
      return '';
    }
  }
  return row[canonicalKey];
}

export function extractOrderWeightGrams(
  row: RawOrderRow,
  formula?: PricingFormulaConfig,
  cfg?: CustomerConfig
): number {
  const field = formula?.weightField || 'KLTinhCuoc';
  let rawVal = 0;
  let usedFallbackStaticUnit: 'g' | 'kg' | undefined;
  const tl = parseFlexibleNumber(readConfiguredOrderValue(row, cfg, 'TLThucTe'));
  const klqd = parseFlexibleNumber(readConfiguredOrderValue(row, cfg, 'KLQuyDoi'));
  const kltc = parseFlexibleNumber(readConfiguredOrderValue(row, cfg, 'KLTinhCuoc'));

  if (field === 'MAX_TL_KL') {
    rawVal = Math.max(tl, klqd) || kltc;
  } else {
    const customWeightHeader = cfg?.learnedColumns?.weightSourceRawHeader;
    if (
      field === 'KLTinhCuoc' &&
      customWeightHeader &&
      row[customWeightHeader] !== undefined &&
      row[customWeightHeader] !== ''
    ) {
      rawVal = parseFlexibleNumber(row[customWeightHeader]);
      if (/\((?:kg)\)|\bkg\b/i.test(customWeightHeader) && !/\((?:g)\)|\bgram/i.test(customWeightHeader)) {
        usedFallbackStaticUnit = 'kg';
      } else if (/\((?:g)\)|\bgram/i.test(customWeightHeader)) {
        usedFallbackStaticUnit = 'g';
      }
    }
    if (rawVal <= 0) {
      rawVal = parseFlexibleNumber(readConfiguredOrderValue(row, cfg, field));
    }
    if (rawVal <= 0 && field !== 'KLTinhCuoc') {
      rawVal = kltc;
    }
    if (rawVal <= 0) {
      rawVal = Math.max(tl, klqd);
      if (rawVal > 0 && formula?.weightUnit === 'kg') {
        // Raw BI TLThucTe / KLQuyDoi are normally grams when KLTinhCuoc header from Data BI was in kg and absent in Raw BI
        const customHdr = cfg?.learnedColumns?.selectedHeaders?.[field];
        if (customHdr && !(customHdr in row)) {
          usedFallbackStaticUnit = 'g';
        }
      }
    }
  }
  if (rawVal <= 0) return 0;
  const effectiveUnit = usedFallbackStaticUnit || formula?.weightUnit || 'g';
  return effectiveUnit === 'kg' ? rawVal * 1000 : rawVal;
}

function findMatchingBracket(
  weightKg: number,
  brackets: WeightBracket[]
): WeightBracket | undefined {
  for (let i = 0; i < brackets.length; i++) {
    const b = brackets[i];
    if (b.maxKg === null || b.maxKg === undefined) {
      return b;
    }
    const inclusive = b.maxInclusive !== false;
    if (inclusive ? weightKg <= b.maxKg : weightKg < b.maxKg) {
      return b;
    }
  }
  return brackets[brackets.length - 1];
}

function resolveBaseForBracket(
  matched: WeightBracket,
  brackets: WeightBracket[],
  tier: PriceTier,
  formula: PricingFormulaConfig
): { baseKg: number; basePrice: number } {
  if (matched.baseBracketId) {
    const baseB = brackets.find((b) => b.id === matched.baseBracketId);
    const basePrice = getBracketPrice(tier, matched.baseBracketId);
    const baseKg = matched.baseWeightKg ?? baseB?.maxKg ?? baseB?.minKg ?? formula.baseMinKg ?? 0;
    return { baseKg, basePrice };
  }

  const matchedIdx = brackets.findIndex((b) => b.id === matched.id);
  let prevFlat: WeightBracket | undefined;
  for (let i = matchedIdx - 1; i >= 0; i--) {
    if (brackets[i].rateType === 'flat') {
      prevFlat = brackets[i];
      break;
    }
  }
  if (!prevFlat) {
    const allFlats = brackets.filter((b) => b.rateType === 'flat');
    prevFlat = allFlats.length > 0 ? allFlats[allFlats.length - 1] : undefined;
  }

  const baseKg = matched.baseWeightKg ?? prevFlat?.maxKg ?? prevFlat?.minKg ?? formula.baseMinKg ?? 0;
  const basePrice = prevFlat ? getBracketPrice(tier, prevFlat.id) : 0;
  return { baseKg, basePrice };
}

function calculateDynamicBracketFee(
  weightGrams: number,
  tier: PriceTier,
  brackets: WeightBracket[],
  formula: PricingFormulaConfig
): { fee: number; billedKg: number } {
  const step = formula.roundingStepKg ?? 1;
  const rawKg = weightGrams / 1000;
  const roundedKg = roundWeightByStep(rawKg, step);
  if (rawKg <= 0 || brackets.length === 0) {
    return { fee: 0, billedKg: 0 };
  }

  // Compare rawKg for Excel IF(AS<=X, ...) branches unless formula rounds total kg before comparison
  const matchKg =
    step === 0 || formula.excessRounding !== 'round_total_first' ? rawKg : roundedKg;
  const matched = findMatchingBracket(matchKg, brackets);
  if (!matched) return { fee: 0, billedKg: roundedKg };

  const flatBrackets = brackets.filter((b) => b.rateType === 'flat');
  const lastFlatBracket = flatBrackets.length > 0 ? flatBrackets[flatBrackets.length - 1] : undefined;

  if (formula.mode === 'flat_bracket') {
    return {
      fee: Math.round(getBracketPrice(tier, matched.id)),
      billedKg: roundedKg,
    };
  }

  if (formula.mode === 'progressive_steps') {
    if (matched.rateType === 'flat') {
      return { fee: Math.round(getBracketPrice(tier, matched.id)), billedKg: roundedKg };
    }
    let total = lastFlatBracket ? getBracketPrice(tier, lastFlatBracket.id) : 0;
    const baseBoundary = formula.baseMinKg ?? lastFlatBracket?.maxKg ?? 0;
    const effectiveKg =
      formula.excessRounding === 'round_excess'
        ? baseBoundary + roundWeightByStep(Math.max(0, rawKg - baseBoundary), step)
        : roundedKg;
    for (const b of brackets) {
      if (b.rateType !== 'per_kg') continue;
      const lower = Math.max(b.minKg, baseBoundary);
      const upper = b.maxKg ?? Infinity;
      const slice = Math.max(0, Math.min(effectiveKg, upper) - lower);
      if (slice > 0) {
        total += slice * getBracketPrice(tier, b.id);
      }
    }
    return { fee: Math.round(total), billedKg: roundedKg };
  }

  if (formula.mode === 'total_times_rate') {
    if (matched.rateType === 'flat') {
      return { fee: Math.round(getBracketPrice(tier, matched.id)), billedKg: roundedKg };
    }
    return {
      fee: Math.round(roundedKg * getBracketPrice(tier, matched.id)),
      billedKg: roundedKg,
    };
  }

  // Default: 'base_plus_excess' (supports single or multiple flat-base segments)
  if (matched.rateType === 'flat') {
    return { fee: Math.round(getBracketPrice(tier, matched.id)), billedKg: roundedKg };
  }

  const { baseKg, basePrice } = resolveBaseForBracket(matched, brackets, tier, formula);
  const excessRoundedKg =
    formula.excessRounding === 'round_total_first'
      ? Math.max(0, roundedKg - baseKg)
      : roundWeightByStep(Math.max(0, rawKg - baseKg), step);
  return {
    fee: Math.round(basePrice + excessRoundedKg * getBracketPrice(tier, matched.id)),
    billedKg: roundedKg,
  };
}

export function parseFlexibleDate(val: unknown): { text: string; excelSerial: number | null } {
  if (val === null || val === undefined || val === '') {
    return { text: '', excelSerial: null };
  }
  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const utcDays = Math.floor(val - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    const dd = String(d.getUTCDate()).padStart(2, '0');
    const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
    const yyyy = d.getUTCFullYear();
    return { text: `${dd}/${mm}/${yyyy}`, excelSerial: val };
  }
  const str = String(val).trim();
  const m = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (m) {
    const dd = m[1].padStart(2, '0');
    const mm = m[2].padStart(2, '0');
    const yyyy = m[3];
    const dt = Date.UTC(Number(yyyy), Number(mm) - 1, Number(dd));
    const serial = Math.round(dt / 86400000) + 25569;
    return { text: `${dd}/${mm}/${yyyy}`, excelSerial: serial };
  }
  return { text: str, excelSerial: null };
}

function normalizeDistrictKeyVariants(text: unknown): string[] {
  const raw = String(text ?? '').trim();
  if (!raw) return [];
  const primary = getZoneOrRouteKey(raw);
  const variants = new Set<string>();
  if (primary) variants.add(primary);

  const expanded = primary
    .replace(/\bq\.\s*/g, 'quan ')
    .replace(/\bh\.\s*/g, 'huyen ')
    .replace(/\btx\.\s*/g, 'thi xa ')
    .replace(/\btt\.\s*/g, 'thi tran ')
    .replace(/\btp\.\s*/g, 'thanh pho ')
    .replace(/\s+/g, ' ')
    .trim();
  if (expanded) variants.add(expanded);

  const strippedPrefix = expanded
    .replace(/^(quan|huyen|thi xa|thanh pho)\s+/i, '')
    .trim();
  if (strippedPrefix) variants.add(strippedPrefix);

  return Array.from(variants);
}

function findInZoneOrAreaTable(
  table: [string, string][],
  text: unknown
): [string, string] | undefined {
  const variants = normalizeDistrictKeyVariants(text);
  if (variants.length === 0 || table.length === 0) return undefined;
  const stripAdminTokens = (s: string) =>
    getZoneOrRouteKey(s)
      .replace(/\b(tp|thanh pho|tinh)\s+/g, '')
      .replace(/\s+/g, ' ')
      .trim();

  for (const v of variants) {
    const hit = table.find((entry) => getZoneOrRouteKey(entry[0]) === v);
    if (hit) return hit;
  }

  const normalizedTargets = new Set(variants.map(stripAdminTokens).filter(Boolean));
  for (const entry of table) {
    const entryNorm = stripAdminTokens(entry[0]);
    if (entryNorm && normalizedTargets.has(entryNorm)) {
      return entry;
    }
  }

  // Fallback: compare district prefix before dash only when province part also matches (if present on both)
  const rawStr = String(text ?? '').trim();
  const dashIdx = rawStr.search(/[-–—]/);
  if (dashIdx > 0) {
    const distPart = rawStr.slice(0, dashIdx).trim();
    const provPart = getProvinceCanonicalKey(rawStr.slice(dashIdx + 1).trim());
    const distVariants = new Set(normalizeDistrictKeyVariants(distPart));
    for (const entry of table) {
      const eStr = String(entry[0] || '').trim();
      const eDash = eStr.search(/[-–—]/);
      const eDist = eDash > 0 ? eStr.slice(0, eDash).trim() : eStr;
      const eProv = eDash > 0 ? getProvinceCanonicalKey(eStr.slice(eDash + 1).trim()) : '';
      if (eProv && provPart && eProv !== provPart) continue;
      const eDistVariants = normalizeDistrictKeyVariants(eDist);
      if (eDistVariants.some((dv) => distVariants.has(dv))) {
        return entry;
      }
    }
  }

  return undefined;
}

export function calculateOrderCharges(row: RawOrderRow, cfg: CustomerConfig): OrderChargeCalculation {
  const rawTuTinh = readConfiguredOrderValue(row, cfg, 'TuTinh');
  const rawDenTinh = readConfiguredOrderValue(row, cfg, 'DenTinh');
  const rawTuQuan = readConfiguredOrderValue(row, cfg, 'TuQuan');
  const rawDenQuan = readConfiguredOrderValue(row, cfg, 'DenQuan');
  const rawTrangThai = readConfiguredOrderValue(row, cfg, 'TrangThai');
  const rawGiaTriKhaiGia = readConfiguredOrderValue(row, cfg, 'GiaTriKhaiGia');
  const rawTuyenCol = String(readConfiguredOrderValue(row, cfg, 'Tuyen') ?? '').trim();

  const tuTinhDisplay = resolveProvinceOrFromQuan(rawTuTinh, rawTuQuan, cfg);
  const denTinhDisplay = resolveProvinceOrFromQuan(rawDenTinh, rawDenQuan, cfg);
  const tuTinhKey = getProvinceCanonicalKey(tuTinhDisplay || rawTuTinh);
  const denTinhKey = getProvinceCanonicalKey(denTinhDisplay || rawDenTinh);
  // Keep DenQuan completely intact (including "Huyện" / "Thị xã") for VSVX detection
  const denQuan = String(rawDenQuan || '').trim();
  const denTinhStr = String(rawDenTinh || '').trim();
  const trangThai = String(rawTrangThai || '').trim();
  const klTinhCuoc = extractOrderWeightGrams(row, cfg.pricingFormula, cfg);
  const giaTriKhaiGia = parseFlexibleNumber(rawGiaTriKhaiGia);

  let vungDi = '';
  let vungDen = '';
  let routeCode = '';
  let usedDirectRule = false;
  const rRules = cfg.routeFormulaRules;

  // If user explicitly chose a non-formula Raw column as Tuyen in Step 2 and Raw BI provides it, honor it first
  const preferRawTuyen =
    cfg.learnedColumns?.routeSourceMode === 'raw_column' &&
    Boolean(rawTuyenCol) &&
    (cfg.prices || []).some(
      (p) =>
        String(p.code).trim().toLowerCase() === rawTuyenCol.toLowerCase() ||
        getZoneOrRouteKey(p.code) === getZoneOrRouteKey(rawTuyenCol)
    );

  if (preferRawTuyen) {
    routeCode = rawTuyenCol;
    usedDirectRule = true;
  } else if (cfg.routingMode === 'direct') {
    const isSameProvince = Boolean(
      rRules?.sameProvincePrefix && tuTinhKey && denTinhKey && tuTinhKey === denTinhKey
    );
    if (isSameProvince && rRules?.sameProvincePrefix) {
      routeCode = rRules.sameProvincePrefix;
      if (rRules.sameProvinceDirect) {
        usedDirectRule = true;
      }
    } else {
      const found = (cfg.directRoutes || []).find(
        (r) => getProvinceCanonicalKey(r[0]) === tuTinhKey && getProvinceCanonicalKey(r[1]) === denTinhKey
      );
      const empFound =
        !found && rRules?.empiricalProvinceRoutes
          ? rRules.empiricalProvinceRoutes.find(
              (r) =>
                getProvinceCanonicalKey(r[0]) === tuTinhKey &&
                getProvinceCanonicalKey(r[1]) === denTinhKey
            )
          : undefined;
      routeCode = found
        ? found[2]
        : empFound
          ? empFound[2]
          : tuTinhKey && tuTinhKey === denTinhKey
            ? cfg.prices[0]?.code || 'A'
            : 'KHÔNG TÌM THẤY TUYẾN';
    }
  } else {
    const zoneMap = cfg.zoneMap || STANDARD_ZONE_MAP;
    const useQuanFirst = cfg.zoneSourceField !== 'tinh_only';
    const zDirectTu = useQuanFirst ? findInZoneOrAreaTable(zoneMap, rawTuQuan) : undefined;
    const zDirectDen = useQuanFirst ? findInZoneOrAreaTable(zoneMap, rawDenQuan) : undefined;

    const tuFromQuan = useQuanFirst ? extractProvinceFromQuan(rawTuQuan, zoneMap) : '';
    const denFromQuan = useQuanFirst ? extractProvinceFromQuan(rawDenQuan, zoneMap) : '';
    const lookupTuKey = tuFromQuan ? getProvinceCanonicalKey(tuFromQuan) : tuTinhKey;
    const lookupDenKey = denFromQuan ? getProvinceCanonicalKey(denFromQuan) : denTinhKey;

    const z1 = zDirectTu || zoneMap.find((z) => getProvinceCanonicalKey(z[0]) === lookupTuKey);
    const z2 = zDirectDen || zoneMap.find((z) => getProvinceCanonicalKey(z[0]) === lookupDenKey);
    vungDi = z1 ? z1[1] : tuFromQuan || tuTinhDisplay;
    vungDen = z2 ? z2[1] : denFromQuan || denTinhDisplay;

    const isSameProvince = Boolean(
      rRules?.sameProvincePrefix && tuTinhKey && denTinhKey && tuTinhKey === denTinhKey
    );

    if (isSameProvince && rRules?.sameProvincePrefix) {
      routeCode = rRules.sameProvincePrefix;
      if (rRules.sameProvinceDirect) {
        usedDirectRule = true;
      }
    } else {
      const vungDiKey = getZoneOrRouteKey(vungDi);
      const vungDenKey = getZoneOrRouteKey(vungDen);
      const rt = (cfg.zoneRoutes || STANDARD_ZONE_ROUTES).find(
        (r) => getZoneOrRouteKey(r[0]) === vungDiKey && getZoneOrRouteKey(r[1]) === vungDenKey
      );
      if (rt) {
        routeCode = rt[2];
      } else if (rRules?.empiricalProvinceRoutes) {
        const emp = rRules.empiricalProvinceRoutes.find(
          (r) =>
            getProvinceCanonicalKey(r[0]) === tuTinhKey &&
            getProvinceCanonicalKey(r[1]) === denTinhKey
        );
        if (emp) {
          routeCode = emp[2];
        } else {
          routeCode = 'Liên vùng';
        }
      } else {
        routeCode = 'Liên vùng';
      }
    }
  }

  const resolveIsUrbanDestination = (): boolean => {
    const urbanLbl = rRules?.urbanLabel || 'Urban';
    const areaText =
      rRules?.urbanLookupField === 'DenTinh'
        ? String(rawDenTinh || '').trim()
        : String(rawDenQuan || rawDenTinh || '').trim();
    const areaMap = rRules?.urbanAreaMap || [];
    const matchedArea = areaText ? findInZoneOrAreaTable(areaMap, areaText) : undefined;

    const matchTargetKey = getZoneOrRouteKey(rRules?.urbanMatchValue || 'Noi Thanh');
    const urbanLblKey = getZoneOrRouteKey(urbanLbl);
    const ruralMatchKey = rRules?.ruralMatchValue
      ? getZoneOrRouteKey(rRules.ruralMatchValue)
      : '';

    if (matchedArea) {
      const areaValKey = getZoneOrRouteKey(matchedArea[1]);
      if (ruralMatchKey) {
        return areaValKey !== ruralMatchKey;
      }
      return (
        areaValKey === matchTargetKey ||
        (Boolean(urbanLblKey) && areaValKey === urbanLblKey)
      );
    }
    const hasMixedAreaEntries =
      areaMap.length === 0 ||
      (areaMap.some((e) => getZoneOrRouteKey(e[1]) === matchTargetKey) &&
        areaMap.some((e) => getZoneOrRouteKey(e[1]) !== matchTargetKey));
    if (hasMixedAreaEntries) {
      return (
        /^(quận|q\.|thành phố|tp\.|tx\.|thị xã\s+tỉnh)/i.test(areaText) &&
        !/huyện|thị xã/i.test(areaText)
      );
    }
    return false;
  };

  if (
    rRules?.appendUrbanRural &&
    !usedDirectRule &&
    routeCode &&
    routeCode !== 'KHÔNG TÌM THẤY TUYẾN'
  ) {
    const urbanLbl = rRules.urbanLabel || 'Urban';
    const ruralLbl = rRules.ruralLabel || 'Rural';
    const sep = rRules.urbanRuralSeparator ?? '-';
    const alreadyTagged =
      routeCode.toLowerCase().endsWith(`${sep.toLowerCase()}${urbanLbl.toLowerCase()}`) ||
      routeCode.toLowerCase().endsWith(`${sep.toLowerCase()}${ruralLbl.toLowerCase()}`) ||
      routeCode.toLowerCase().endsWith(`-${urbanLbl.toLowerCase()}`) ||
      routeCode.toLowerCase().endsWith(`-${ruralLbl.toLowerCase()}`);

    if (!alreadyTagged) {
      const isUrban = resolveIsUrbanDestination();
      routeCode = `${routeCode}${sep}${isUrban ? urbanLbl : ruralLbl}`;
    }
  }

  let billedKg = klTinhCuoc > 0 ? Math.ceil(klTinhCuoc / 1000) : 0;
  const priceList = cfg.prices || [];
  const routeCodeKey = getZoneOrRouteKey(routeCode);
  let tier = priceList.find(
    (p) =>
      String(p.code).trim().toLowerCase() === String(routeCode).trim().toLowerCase() ||
      getZoneOrRouteKey(p.code) === routeCodeKey
  );
  if (!tier && routeCodeKey) {
    const baseRouteKey = stripUrbanRuralSuffixKey(routeCodeKey);
    if (baseRouteKey && baseRouteKey !== routeCodeKey) {
      // Case 1: routeCode got "-Urban/-Rural" suffix, while Price table keeps this route bare (e.g. "Nội tỉnh")
      tier = priceList.find((p) => getZoneOrRouteKey(p.code) === baseRouteKey);
    } else {
      // Case 2: routeCode is bare (e.g. "Nội tỉnh" or "Liên vùng"), while Price table only has suffixed tiers
      const suffixedMatches = priceList.filter(
        (p) => stripUrbanRuralSuffixKey(getZoneOrRouteKey(p.code)) === routeCodeKey
      );
      if (suffixedMatches.length === 1) {
        tier = suffixedMatches[0];
      } else if (suffixedMatches.length > 1) {
        const isUrban = resolveIsUrbanDestination();
        const uKey = getZoneOrRouteKey(rRules?.urbanLabel || 'Urban');
        const rKey = getZoneOrRouteKey(rRules?.ruralLabel || 'Rural');
        tier =
          suffixedMatches.find((p) => {
            const pk = getZoneOrRouteKey(p.code);
            return isUrban
              ? pk.endsWith(` ${uKey}`) || pk.endsWith(' noi thanh') || pk.endsWith(' urban')
              : pk.endsWith(` ${rKey}`) || pk.endsWith(' ngoai thanh') || pk.endsWith(' rural');
          }) || suffixedMatches[0];
        if (tier) routeCode = tier.code;
      }
    }
  }
  const pricingMethod = getEffectivePricingMethod(cfg);
  let phiGiaoHang = 0;

  if (tier && klTinhCuoc > 0) {
    if (
      pricingMethod === 'dynamic_brackets' &&
      cfg.weightBrackets &&
      cfg.weightBrackets.length > 0
    ) {
      const dynResult = calculateDynamicBracketFee(
        klTinhCuoc,
        tier,
        cfg.weightBrackets,
        cfg.pricingFormula || { mode: 'base_plus_excess', roundingStepKg: 1 }
      );
      phiGiaoHang = dynResult.fee;
      billedKg = dynResult.billedKg;
    } else if (billedKg <= 20) {
      phiGiaoHang = Number(tier.min20) || 0;
    } else {
      let unitRate = 0;
      if (billedKg <= 100) {
        unitRate = Number(tier.t20_100) || 0;
      } else if (billedKg < 300) {
        unitRate = Number(tier.t100_300) || 0;
      } else {
        unitRate = Number(tier.t300) || 0;
      }

      if (pricingMethod === 'min20_plus_excess') {
        const excessKg = Math.ceil((klTinhCuoc - 20000) / 1000);
        phiGiaoHang = (Number(tier.min20) || 0) + excessKg * unitRate;
      } else {
        phiGiaoHang = billedKg * unitRate;
      }
    }
  }

  const returnPct = Number(cfg.surcharges?.returnPct) || 0;
  const returnStatuses = cfg.surcharges?.returnStatuses?.length
    ? cfg.surcharges.returnStatuses
    : ['Trả thành công'];
  const isReturnStatus = returnStatuses.some(
    (st) => st.trim().toLowerCase() === trangThai.toLowerCase()
  );
  const phiTraHang =
    returnPct > 0 && isReturnStatus ? Math.round(phiGiaoHang * (returnPct / 100)) : 0;

  const vsvxPct = Number(cfg.surcharges?.vsvxPct) || 0;
  const vsvxKeywords = cfg.surcharges?.vsvxKeywords;
  const vsvxSource = cfg.surcharges?.vsvxSourceField || 'DenQuan';
  const vsvxText =
    vsvxSource === 'DenTinh'
      ? denTinhStr
      : vsvxSource === 'both'
        ? `${denQuan} ${denTinhStr}`.trim()
        : denQuan;
  const isVSVX =
    vsvxKeywords && vsvxKeywords.length > 0
      ? vsvxKeywords.some((kw) => vsvxText.toLowerCase().includes(kw.toLowerCase()))
      : /huyện|thị xã/i.test(vsvxText);
  const phiVSVX = vsvxPct > 0 && isVSVX ? Math.round(phiGiaoHang * (vsvxPct / 100)) : 0;

  const insPct = Number(cfg.surcharges?.insPct) || 0;
  const insThreshold = Number(cfg.surcharges?.insThreshold) || 0;
  const phiKhaiGia =
    insPct > 0 && giaTriKhaiGia > insThreshold
      ? Math.round(giaTriKhaiGia * (insPct / 100))
      : 0;

  const phiGT1P = parseFlexibleNumber(row.PhiGT1P);
  const phiGiaoLai = parseFlexibleNumber(row.PhiGiaoLai);
  const phiDropOff = parseFlexibleNumber(row.PhiDropOffStation);
  const phiPickUp = parseFlexibleNumber(row.PhiPickUpStation);
  const phiThuHo = parseFlexibleNumber(row.PhiThuHo);
  const phiThuHoiCT = parseFlexibleNumber(row.PhiThuHoiChungTu);
  const phiDongKiem = parseFlexibleNumber(row.PhiDongKiem);
  const khuyenMai = parseFlexibleNumber(row.KhuyenMai);
  const mienCuoc = parseFlexibleNumber(row.MienCuoc);

  const phiKhacRaw =
    phiGT1P +
    phiGiaoLai +
    phiDropOff +
    phiPickUp +
    phiThuHo +
    phiThuHoiCT +
    phiDongKiem -
    khuyenMai -
    mienCuoc;

  const tongCuocBK = Math.round(phiGiaoHang + phiTraHang + phiVSVX + phiKhaiGia + phiKhacRaw);
  const tongCuocRaw = Math.round(parseFlexibleNumber(row.TongCuoc));
  const chenhLech = tongCuocBK - tongCuocRaw;

  return {
    vungDi,
    vungDen,
    routeCode,
    billedKg,
    phiGiaoHang: Math.round(phiGiaoHang),
    phiTraHang,
    phiVSVX,
    isVSVX,
    phiKhaiGia,
    phiKhacRaw,
    tongCuocBK,
    tongCuocRaw,
    chenhLech,
  };
}
