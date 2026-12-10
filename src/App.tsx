import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  AlertOctagon,
  AlertTriangle,
  CheckCircle2,
  FileSpreadsheet,
  Info,
  SlidersHorizontal,
} from 'lucide-react';
import { CustomerModal, CustomerModalInitialState } from './components/CustomerModal';
import { ReconcileWorkspace } from './components/ReconcileWorkspace';
import { TariffImportWizard } from './components/TariffImportWizard';
import { TariffManager } from './components/TariffManager';
import {
  DEFAULT_CUSTOMERS,
  DEMO_RAW_ROWS,
  ICON_DENIM_DIRECT_ROUTES,
  STANDARD_ZONE_MAP,
  STANDARD_ZONE_ROUTES,
} from './data/masterTables';
import {
  CustomerConfig,
  CustomerConfigMap,
  RawOrderRow,
  ToastMessage,
} from './types/billing';
import {
  downloadTariffTemplateFile,
  exportCustomerBKExcel,
} from './utils/excelExport';
import { parseFlexibleDate } from './utils/pricingEngine';
import { inspectTariffWorkbook, WorkbookInspection } from './utils/tariffWorkbookLearner';
import {
  detectBestSheetName,
  ParsedSheetResult,
  readAndParseSingleSheet,
  readWorkbookSheetNames,
} from './utils/rawWorkbookParser';

const STORAGE_KEY = 'ghn_b2b_customer_configs_v1';
const ICON_DENIM_SYNC_KEY = 'ghn_b2b_icon_denim_sync_v2';
const TRAM_VO_SYNC_KEY = 'ghn_b2b_tram_vo_sync_v2';

function loadInitialConfigs(): CustomerConfigMap {
  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      const parsed = JSON.parse(saved) as CustomerConfigMap;
      if (parsed && typeof parsed === 'object' && Object.keys(parsed).length > 0) {
        const needsIconDenimSync = localStorage.getItem(ICON_DENIM_SYNC_KEY) !== '1';
        const needsTramVoSync = localStorage.getItem(TRAM_VO_SYNC_KEY) !== '1';
        const migrated: CustomerConfigMap = {};

        for (const [key, cfg] of Object.entries(parsed)) {
          if (!cfg || typeof cfg !== 'object') continue;
          if (key === '5552098' && needsIconDenimSync) {
            const seed = DEFAULT_CUSTOMERS['5552098'];
            migrated[key] = {
              ...cfg,
              routingMode: 'direct',
              pricingMethod: 'min20_plus_excess',
              directRoutes: JSON.parse(JSON.stringify(ICON_DENIM_DIRECT_ROUTES)),
              prices: JSON.parse(JSON.stringify(seed.prices)),
            };
          } else if (key === '5325560' && needsTramVoSync) {
            const seed = DEFAULT_CUSTOMERS['5325560'];
            migrated[key] = {
              ...cfg,
              routingMode: 'zone',
              pricingMethod: 'min20_plus_excess',
              zoneMap: JSON.parse(JSON.stringify(STANDARD_ZONE_MAP)),
              zoneRoutes: JSON.parse(JSON.stringify(STANDARD_ZONE_ROUTES)),
              prices: JSON.parse(JSON.stringify(seed.prices)),
              surcharges: cfg.surcharges || JSON.parse(JSON.stringify(seed.surcharges)),
            };
          } else {
            migrated[key] = {
              ...cfg,
              pricingMethod:
                cfg.pricingMethod ||
                (cfg.weightBrackets && cfg.weightBrackets.length > 0
                  ? 'dynamic_brackets'
                  : key === '5552098' || key === '5325560' || cfg.routingMode === 'direct'
                    ? 'min20_plus_excess'
                    : 'flat_tier'),
            };
          }
        }

        if (needsIconDenimSync) {
          localStorage.setItem(ICON_DENIM_SYNC_KEY, '1');
        }
        if (needsTramVoSync) {
          localStorage.setItem(TRAM_VO_SYNC_KEY, '1');
        }
        return migrated;
      }
    }
  } catch {
    // Fallback to default seeded customers
  }
  try {
    localStorage.setItem(ICON_DENIM_SYNC_KEY, '1');
    localStorage.setItem(TRAM_VO_SYNC_KEY, '1');
  } catch {
    // Ignore storage quota errors
  }
  return JSON.parse(JSON.stringify(DEFAULT_CUSTOMERS));
}

export default function App() {
  const [activeTab, setActiveTab] = useState<'reconcile' | 'tariffs'>('reconcile');
  const [customerConfigs, setCustomerConfigs] = useState<CustomerConfigMap>(loadInitialConfigs);

  // Raw BI File Buffer & State
  const rawBufferRef = useRef<ArrayBuffer | null>(null);
  const [sheetNames, setSheetNames] = useState<string[]>([]);
  const [selectedSheet, setSelectedSheet] = useState<string>('');
  const [rawRows, setRawRows] = useState<RawOrderRow[]>([]);
  const [fileName, setFileName] = useState<string>('');
  const [isReadingFile, setIsReadingFile] = useState<boolean>(false);
  const [fileError, setFileError] = useState<string>('');
  const [parseDiagnostic, setParseDiagnostic] = useState<Omit<ParsedSheetResult, 'rows'> | null>(null);

  // Selection & Period State
  const [selectedMaKH, setSelectedMaKH] = useState<string>('');
  const [periodLabel, setPeriodLabel] = useState<string>('THÁNG 11-2026');

  // Modal, Import Wizard & Toast State
  const [modalState, setModalState] = useState<CustomerModalInitialState | null>(null);
  const [importInspectionState, setImportInspectionState] = useState<{
    inspection: WorkbookInspection;
    key: number;
  } | null>(null);
  const [toasts, setToasts] = useState<ToastMessage[]>([]);

  const addToast = useCallback((message: string, type: ToastMessage['type'] = 'info') => {
    const id = `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
    setToasts((prev) => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 4200);
  }, []);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(customerConfigs));
    } catch {
      addToast('Không thể lưu cấu hình vào localStorage trình duyệt.', 'error');
    }
  }, [customerConfigs, addToast]);

  const applyParsedRows = useCallback(
    (rows: RawOrderRow[]) => {
      setRawRows(rows);

      // Compute MaKH counts across ALL customers in the uploaded file
      const counts: Record<string, number> = {};
      for (const r of rows) {
        const id = String(r.MaKH ?? '').trim();
        if (id) counts[id] = (counts[id] || 0) + 1;
      }
      const ids = Object.keys(counts).sort((a, b) => {
        const aCfg = customerConfigs[a] ? 1 : 0;
        const bCfg = customerConfigs[b] ? 1 : 0;
        if (aCfg !== bCfg) return bCfg - aCfg;
        return counts[b] - counts[a];
      });
      setSelectedMaKH((prev) => (prev && counts[prev] ? prev : ids[0] || ''));

      // Auto-detect period from ThangDoiSoat or ExportDate
      const sampleRow = rows[0];
      if (sampleRow) {
        const dObj = parseFlexibleDate(sampleRow.ThangDoiSoat || sampleRow.ExportDate);
        const m = dObj.text.match(/\d{2}\/(\d{2})\/(\d{4})/);
        if (m) {
          setPeriodLabel(`THÁNG ${m[1]}-${m[2]}`);
        }
      }
      return ids.length;
    },
    [customerConfigs]
  );

  const handleParseResult = useCallback(
    (result: ParsedSheetResult, targetFileName: string, targetSheet: string) => {
      setParseDiagnostic({
        totalSheetRows: result.totalSheetRows,
        headerRowIdx: result.headerRowIdx,
        detectedHeaders: result.detectedHeaders,
        availableColumns: result.availableColumns,
        hasMaKHColumn: result.hasMaKHColumn,
        sheetRef: result.sheetRef,
      });
      const uniqueCustomerCount = applyParsedRows(result.rows);

      if (result.rows.length > 0) {
        addToast(
          `Đã đọc ${targetFileName} · "${targetSheet}" (${result.rows.length.toLocaleString('vi-VN')} đơn · ${uniqueCustomerCount.toLocaleString('vi-VN')} khách hàng)`,
          'success'
        );
      } else {
        addToast(
          `Đã mở file ${targetFileName} nhưng sheet "${targetSheet}" có 0 dòng khớp cột MaKH. Xem chi tiết ở Bước 1 hoặc chọn cột MaKH thủ công.`,
          'warning'
        );
      }
    },
    [addToast, applyParsedRows]
  );

  const handleUploadRawFile = useCallback(
    (file: File) => {
      setFileName(file.name);
      setIsReadingFile(true);
      setFileError('');
      setParseDiagnostic(null);

      const reader = new FileReader();
      reader.onload = (e) => {
        const buffer = e.target?.result as ArrayBuffer;
        rawBufferRef.current = buffer;

        setTimeout(() => {
          try {
            const names = readWorkbookSheetNames(buffer);
            setSheetNames(names);

            const preferredSheet = detectBestSheetName(buffer, names);
            setSelectedSheet(preferredSheet);

            const result = readAndParseSingleSheet(buffer, preferredSheet, names.length);
            handleParseResult(result, file.name, preferredSheet);
          } catch (err) {
            const msg = err instanceof Error ? err.message : 'Lỗi không xác định';
            setSheetNames([]);
            setSelectedSheet('');
            setRawRows([]);
            setParseDiagnostic(null);
            setFileError(msg);
            addToast(`Không thể đọc file Excel/XLSB: ${msg}`, 'error');
          } finally {
            setIsReadingFile(false);
          }
        }, 20);
      };
      reader.onerror = () => {
        setIsReadingFile(false);
        const msg = `Không thể đọc tệp ${file.name} từ trình duyệt.`;
        setFileError(msg);
        addToast(msg, 'error');
      };
      reader.readAsArrayBuffer(file);
    },
    [addToast, handleParseResult]
  );

  const handleSheetChange = (sheetName: string) => {
    setSelectedSheet(sheetName);
    const buffer = rawBufferRef.current;
    if (!buffer) return;
    setIsReadingFile(true);
    setFileError('');
    setTimeout(() => {
      try {
        const result = readAndParseSingleSheet(buffer, sheetName, sheetNames.length);
        handleParseResult(result, fileName, sheetName);
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Lỗi không xác định';
        setFileError(msg);
        addToast(`Lỗi đọc sheet "${sheetName}": ${msg}`, 'error');
      } finally {
        setIsReadingFile(false);
      }
    }, 16);
  };

  const handleReparseWithMaKHColumn = (maKHColHeader: string) => {
    const buffer = rawBufferRef.current;
    if (!buffer || !selectedSheet || !maKHColHeader) return;
    setIsReadingFile(true);
    setFileError('');
    setTimeout(() => {
      try {
        const result = readAndParseSingleSheet(
          buffer,
          selectedSheet,
          sheetNames.length,
          maKHColHeader
        );
        handleParseResult(result, fileName, selectedSheet);
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Lỗi không xác định';
        setFileError(msg);
        addToast(`Lỗi đọc lại cột "${maKHColHeader}": ${msg}`, 'error');
      } finally {
        setIsReadingFile(false);
      }
    }, 16);
  };

  const handleLoadDemo = () => {
    rawBufferRef.current = null;
    setSheetNames([]);
    setSelectedSheet('');
    setFileError('');
    setParseDiagnostic(null);
    setFileName('Demo_Raw_B2B_Thang_11_2026.xlsb');
    applyParsedRows(DEMO_RAW_ROWS);
    setActiveTab('reconcile');
    addToast('Đã nạp dữ liệu Demo cho Icon Denim (5552098) & Trạm Vớ (5325560)!', 'success');
  };

  const handleExportExcel = async () => {
    const cfg = selectedMaKH ? customerConfigs[selectedMaKH] : undefined;
    if (!cfg) {
      addToast('Vui lòng chọn khách hàng đã có cấu hình bảng giá.', 'warning');
      return;
    }
    try {
      const filename = await exportCustomerBKExcel(cfg, rawRows, periodLabel);
      addToast(`Đã xuất file bảng kê: ${filename}`, 'success');
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Lỗi không xác định';
      addToast(`Lỗi xuất Excel: ${msg}`, 'error');
    }
  };

  const handleBatchExport = async () => {
    const maKHsInRaw = [...new Set(rawRows.map((r) => String(r.MaKH).trim()))];
    const configuredIds = maKHsInRaw.filter((id) => Boolean(customerConfigs[id]));

    if (configuredIds.length === 0) {
      addToast('Không có khách hàng nào đã cấu hình trong file Raw hiện tại.', 'warning');
      return;
    }

    let count = 0;
    for (const id of configuredIds) {
      try {
        const cfg = customerConfigs[id];
        await exportCustomerBKExcel(cfg, rawRows, periodLabel);
        count++;
        await new Promise((resolve) => setTimeout(resolve, 250));
      } catch (err) {
        console.error(err);
      }
    }
    if (count > 0) {
      addToast(`Hoàn tất xuất hàng loạt ${count} file bảng kê Excel!`, 'success');
    }
  };

  // Modal Triggers
  const openCreateModal = (prefill?: { maKH: string; shortName: string }) => {
    const templateBase = JSON.parse(JSON.stringify(DEFAULT_CUSTOMERS['5325560'])) as CustomerConfig;
    setModalState({
      mode: 'create',
      title: 'Thêm Khách Hàng & Bảng Giá Mới',
      lockMaKH: false,
      config: {
        ...templateBase,
        maKH: prefill?.maKH || '',
        shortName: prefill?.shortName || '',
        legalName: '',
        address: '',
        taxCode: '',
        contact: '',
        routingMode: 'zone',
        pricingMethod: 'min20_plus_excess',
        surcharges: {
          vsvxPct: 20,
          returnPct: 50,
          insPct: 0.5,
          insThreshold: 3000000,
          vatPct: 8,
        },
      },
    });
  };

  const openEditModal = (maKH: string) => {
    const existing = customerConfigs[maKH];
    if (!existing) return;
    setModalState({
      mode: 'edit',
      title: `Chỉnh Sửa Bảng Giá — ${existing.shortName} (${maKH})`,
      lockMaKH: true,
      config: JSON.parse(JSON.stringify(existing)),
    });
  };

  const openDuplicateModal = (sourceMaKH: string) => {
    const src = customerConfigs[sourceMaKH];
    if (!src) return;
    const cloned = JSON.parse(JSON.stringify(src)) as CustomerConfig;
    cloned.maKH = '';
    cloned.shortName = '';
    cloned.legalName = '';
    cloned.address = '';
    cloned.taxCode = '';
    cloned.contact = '';
    setModalState({
      mode: 'duplicate',
      title: `Nhân Bản Bảng Giá Từ ${src.shortName}`,
      lockMaKH: false,
      config: cloned,
    });
  };

  const handleSaveModalConfig = (savedCfg: CustomerConfig) => {
    setCustomerConfigs((prev) => ({
      ...prev,
      [savedCfg.maKH]: savedCfg,
    }));
    setModalState(null);
    if (rawRows.length > 0) {
      setSelectedMaKH(savedCfg.maKH);
    }
    addToast(`Đã lưu cấu hình bảng giá cho ${savedCfg.shortName} (${savedCfg.maKH})!`, 'success');
  };

  const handleDeleteCustomer = (maKH: string) => {
    if (Object.keys(customerConfigs).length <= 1) {
      addToast('Cần giữ lại ít nhất 1 cấu hình khách hàng trong hệ thống.', 'warning');
      return;
    }
    setCustomerConfigs((prev) => {
      const next = { ...prev };
      delete next[maKH];
      return next;
    });
    addToast(`Đã xóa cấu hình khách hàng ${maKH}.`, 'info');
  };

  const handleDownloadTemplate = () => {
    downloadTariffTemplateFile();
    addToast(
      'Đã tải file mẫu bảng giá chuẩn! Bạn có thể điền và Import lại vào hệ thống.',
      'success'
    );
  };

  const handleImportTariffExcel = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const buffer = e.target?.result as ArrayBuffer;
        const inspection = inspectTariffWorkbook(buffer, file.name);
        setImportInspectionState({
          inspection,
          key: Date.now(),
        });
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Lỗi không xác định';
        addToast(`Lỗi đọc file bảng giá: ${msg}`, 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleExportJson = () => {
    const blob = new Blob([JSON.stringify(customerConfigs, null, 2)], {
      type: 'application/json',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `GHN_B2B_Backup_BangGia_${new Date().toISOString().slice(0, 10)}.json`;
    a.click();
    URL.revokeObjectURL(url);
    addToast('Đã xuất file sao lưu JSON!', 'success');
  };

  const handleImportJson = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const parsed = JSON.parse(String(e.target?.result || '{}'));
        if (!parsed || typeof parsed !== 'object') throw new Error('Invalid JSON');
        setCustomerConfigs((prev) => ({ ...prev, ...parsed }));
        addToast('Đã khôi phục cấu hình bảng giá từ file JSON!', 'success');
      } catch {
        addToast('File JSON không hợp lệ.', 'error');
      }
    };
    reader.readAsText(file);
  };

  const handleResetDefaults = () => {
    setCustomerConfigs(JSON.parse(JSON.stringify(DEFAULT_CUSTOMERS)));
    addToast('Đã khôi phục 2 khách hàng mẫu mặc định (Icon Denim & Trạm Vớ).', 'info');
  };

  const customerCount = Object.keys(customerConfigs).length;

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900">
      {/* Toast Notifications */}
      <div className="fixed bottom-5 right-5 z-50 flex flex-col gap-2 max-w-md pointer-events-none">
        {toasts.map((t) => {
          const styleMap = {
            success: 'bg-emerald-900 text-white border-emerald-700',
            error: 'bg-rose-900 text-white border-rose-700',
            warning: 'bg-amber-900 text-white border-amber-700',
            info: 'bg-slate-900 text-white border-slate-700',
          };
          const IconComponent =
            t.type === 'success'
              ? CheckCircle2
              : t.type === 'error'
                ? AlertOctagon
                : t.type === 'warning'
                  ? AlertTriangle
                  : Info;

          return (
            <div
              key={t.id}
              className={`${styleMap[t.type]} border px-4 py-3 rounded-xl shadow-lg text-xs font-medium flex items-center gap-2.5 pointer-events-auto`}
            >
              <IconComponent className="w-4 h-4 shrink-0" />
              <span>{t.message}</span>
            </div>
          );
        })}
      </div>

      {/* Top Navigation Bar (Clean 3-zone contract) */}
      <header className="bg-slate-900 text-white border-b border-slate-800 sticky top-0 z-30">
        <div className="max-w-[1600px] mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-8">
          {/* Zone 1: Single-line Brand Wordmark */}
          <span className="text-lg font-extrabold tracking-tight text-white whitespace-nowrap shrink-0">
            GHN <span className="text-ghn-orange">B2B</span>
          </span>

          {/* Zone 2: Clean single-line navigation links */}
          <nav className="flex items-center gap-6 overflow-x-auto">
            <button
              type="button"
              onClick={() => setActiveTab('reconcile')}
              className={`h-16 flex items-center gap-2 text-xs sm:text-sm font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                activeTab === 'reconcile'
                  ? 'border-ghn-orange text-white'
                  : 'border-transparent text-slate-300 hover:text-white'
              }`}
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>Đối Soát &amp; Xuất Bảng Kê</span>
            </button>

            <button
              type="button"
              onClick={() => setActiveTab('tariffs')}
              className={`h-16 flex items-center gap-2 text-xs sm:text-sm font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                activeTab === 'tariffs'
                  ? 'border-ghn-orange text-white'
                  : 'border-transparent text-slate-300 hover:text-white'
              }`}
            >
              <SlidersHorizontal className="w-4 h-4" />
              <span>Quản Lý Bảng Giá ({customerCount})</span>
            </button>
          </nav>

          {/* Zone 3: 1 Primary Action */}
          <div className="hidden sm:flex items-center shrink-0">
            {activeTab === 'reconcile' ? (
              <button
                type="button"
                onClick={handleLoadDemo}
                className="px-4 py-2 rounded-lg text-xs font-bold bg-ghn-orange hover:bg-ghn-orange-dark text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                Nạp Dữ Liệu Demo
              </button>
            ) : (
              <button
                type="button"
                onClick={() => openCreateModal()}
                className="px-4 py-2 rounded-lg text-xs font-bold bg-ghn-orange hover:bg-ghn-orange-dark text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                Thêm Khách Hàng
              </button>
            )}
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex-1 max-w-[1600px] w-full mx-auto px-4 sm:px-6 py-6">
        {activeTab === 'reconcile' ? (
          <ReconcileWorkspace
            customerConfigs={customerConfigs}
            rawRows={rawRows}
            fileName={fileName}
            sheetNames={sheetNames}
            selectedSheet={selectedSheet}
            isReadingFile={isReadingFile}
            fileError={fileError}
            parseDiagnostic={parseDiagnostic}
            selectedMaKH={selectedMaKH}
            periodLabel={periodLabel}
            onUploadFile={handleUploadRawFile}
            onLoadDemo={handleLoadDemo}
            onSheetChange={handleSheetChange}
            onReparseWithMaKHColumn={handleReparseWithMaKHColumn}
            onSelectMaKH={setSelectedMaKH}
            onChangePeriod={setPeriodLabel}
            onQuickCreateCustomer={(maKH, shortName) =>
              openCreateModal({ maKH, shortName })
            }
            onImportTariffExcel={handleImportTariffExcel}
            onExportExcel={handleExportExcel}
            onBatchExport={handleBatchExport}
          />
        ) : (
          <TariffManager
            customerConfigs={customerConfigs}
            onOpenNew={() => openCreateModal()}
            onEditCustomer={openEditModal}
            onDuplicateCustomer={openDuplicateModal}
            onDeleteCustomer={handleDeleteCustomer}
            onDownloadTemplate={handleDownloadTemplate}
            onImportTariffExcel={handleImportTariffExcel}
            onExportJson={handleExportJson}
            onImportJson={handleImportJson}
            onResetDefaults={handleResetDefaults}
          />
        )}
      </main>

      {/* Customer & Tariff Modal */}
      <CustomerModal
        initialState={modalState}
        onClose={() => setModalState(null)}
        onSave={handleSaveModalConfig}
        onWarn={(msg) => addToast(msg, 'warning')}
      />

      {/* Multi-sheet Workbook Learner & Matcher Wizard */}
      <TariffImportWizard
        key={importInspectionState?.key}
        inspection={importInspectionState?.inspection ?? null}
        onClose={() => setImportInspectionState(null)}
        onSave={(cfg) => {
          handleSaveModalConfig(cfg);
          setImportInspectionState(null);
        }}
        onWarn={(msg) => addToast(msg, 'warning')}
      />
    </div>
  );
}
