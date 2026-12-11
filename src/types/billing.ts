export type RoutingMode = 'zone' | 'direct';
export type PricingMethod = 'min20_plus_excess' | 'flat_tier' | 'dynamic_brackets';
export type WeightRoundingStep = 1 | 0.5 | 0.1 | 0;
export type BracketCalculationMode =
  | 'base_plus_excess'
  | 'total_times_rate'
  | 'progressive_steps'
  | 'flat_bracket';

export interface WeightBracket {
  id: string;
  label: string;
  minKg: number;
  maxKg: number | null;
  maxInclusive?: boolean;
  rateType: 'flat' | 'per_kg';
  baseBracketId?: string;
  baseWeightKg?: number;
}

export interface PricingFormulaConfig {
  mode: BracketCalculationMode;
  roundingStepKg: WeightRoundingStep;
  baseMinKg?: number;
  weightField?: 'KLTinhCuoc' | 'TLThucTe' | 'KLQuyDoi' | 'MAX_TL_KL';
  weightUnit?: 'g' | 'kg';
  excessRounding?: 'round_excess' | 'round_total_first';
  learnedFormulaPreview?: string;
}

export interface PriceTier {
  code: string;
  name: string;
  min20: number;
  t20_100: number;
  t100_300: number;
  t300: number;
  bracketPrices?: Record<string, number>;
}

export interface SurchargeConfig {
  vsvxPct: number;
  returnPct: number;
  insPct: number;
  insThreshold: number;
  vatPct: number;
  vsvxKeywords?: string[];
  vsvxSourceField?: 'DenQuan' | 'DenTinh' | 'both';
  returnStatuses?: string[];
}

export interface LearnedColumnMapping {
  colRoleOverrides?: Record<string, string>;
  selectedHeaders?: Record<string, string>;
  routeSourceMode?: 'formula_rules' | 'raw_column';
  routeColLetter?: string;
  routeRawHeader?: string;
  weightSourceRawHeader?: string;
}

export interface LearnedTariffMetadata {
  sourceFileName: string;
  sheetMapping: {
    bkSheet?: string;
    dataBiSheet?: string;
    priceSheet?: string;
    routeSheet?: string;
    zoneSheet?: string;
  };
  sampleTotal: number;
  sampleExactMatch: number;
  routeMatchCount?: number;
  feeMatchCount?: number;
  verified100Pct?: boolean;
  routeStructure?: 'matrix_2d' | 'list_3col';
  routeMatrixOrientation?: 'row_to_col' | 'col_to_row';
  skippedVerifyFields?: string[];
  selectedColumnSummary?: string[];
  learnedRuleSummary?: {
    routeRule: string;
    weightRule: string;
    priceRule: string;
  };
  warnings: string[];
  importedAt: string;
}

export interface RouteFormulaRules {
  sameProvincePrefix?: string;
  sameProvinceDirect?: boolean;
  appendUrbanRural?: boolean;
  urbanRuralSeparator?: string;
  urbanMatchValue?: string;
  ruralMatchValue?: string;
  urbanLabel?: string;
  ruralLabel?: string;
  urbanLookupField?: 'DenQuan' | 'DenTinh';
  urbanAreaMap?: [string, string][];
  empiricalProvinceRoutes?: [string, string, string][];
}

export interface CustomerConfig {
  maKH: string;
  shortName: string;
  legalName: string;
  address: string;
  taxCode: string;
  contact: string;
  routingMode: RoutingMode;
  zoneSourceField?: 'quan_then_tinh' | 'tinh_only';
  routeFormulaRules?: RouteFormulaRules;
  learnedColumns?: LearnedColumnMapping;
  pricingMethod?: PricingMethod;
  weightBrackets?: WeightBracket[];
  pricingFormula?: PricingFormulaConfig;
  prices: PriceTier[];
  directRoutes: [string, string, string][];
  zoneMap: [string, string][];
  zoneRoutes: [string, string, string][];
  surcharges: SurchargeConfig;
  learnedMeta?: LearnedTariffMetadata;
}

export type CustomerConfigMap = Record<string, CustomerConfig>;

export interface RawOrderRow {
  ExportDate?: string | number;
  LoadDate?: string | number;
  MaKH: string | number;
  TenKH?: string;
  MaDH: string;
  MaDHShop?: string;
  TuQuan?: string;
  DenQuan?: string;
  TrangThai?: string;
  GoiCuoc?: string;
  TLThucTe?: number;
  KLQuyDoi?: number;
  KLTinhCuoc?: number;
  CODAmount?: number;
  GiaTriKhaiGia?: number;
  PhiDVKhiaGia?: number;
  PhiDVKhaiGia?: number;
  PhiGiaoHang?: number;
  PhiGT1P?: number;
  PhiTraHang?: number;
  PhiGiaoLai?: number;
  PhiDropOffStation?: number;
  PhiPickUpStation?: number;
  PhiThuHo?: number;
  PhiThuHoiChungTu?: number;
  PhiDongKiem?: number;
  PhiDoiDiaChiGiao?: number;
  PhiDoiDiaChiTra?: number;
  KhuyenMai?: number;
  MienCuoc?: number;
  LiDoMienCuoc?: string;
  TongCuoc?: number;
  LoaiDonHang?: string;
  Tuyen?: string;
  TuTinh?: string;
  DenTinh?: string;
  LoaiDichVu?: string;
  so_kien?: number;
  total_quantity?: number;
  Goi_dich_vu?: string;
  MaShop?: string;
  ThangDoiSoat?: string | number;
  [key: string]: unknown;
}

export interface OrderChargeCalculation {
  vungDi: string;
  vungDen: string;
  routeCode: string;
  billedKg: number;
  phiGiaoHang: number;
  phiTraHang: number;
  phiVSVX: number;
  isVSVX: boolean;
  phiKhaiGia: number;
  phiKhacRaw: number;
  tongCuocBK: number;
  tongCuocRaw: number;
  chenhLech: number;
}

export interface ReconciledOrder {
  stt: number;
  raw: RawOrderRow;
  calc: OrderChargeCalculation;
}

export type OrderFilterType = 'all' | 'diff' | 'return' | 'surcharge';

export interface ToastMessage {
  id: string;
  message: string;
  type: 'success' | 'error' | 'warning' | 'info';
}
