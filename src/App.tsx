/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef, useCallback } from 'react';
import { Html5Qrcode, Html5QrcodeCameraScanConfig } from 'html5-qrcode';
import type { User } from 'firebase/auth';
import {
  Camera,
  CameraOff,
  QrCode,
  Settings,
  History,
  CheckCircle2,
  AlertCircle,
  RefreshCw,
  Download,
  Trash2,
  Send,
  Database,
  Sparkles,
  UserCheck,
  X,
  Check,
  Volume2,
  VolumeX,
  Edit3,
  Search,
  ExternalLink,
  FileSpreadsheet,
  Plus,
  LogOut,
  CloudUpload,
  FolderOpen,
  Users,
  Columns3,
} from 'lucide-react';
import { initAuth, googleSignIn, logout, getAccessToken } from './services/googleAuth';
import {
  listSpreadsheets,
  getSpreadsheetMeta,
  readFullSheetGrid,
  extractRosterFromGrid,
  parseQrCodeIdentity,
  computeWritePlan,
  writeCheckInsToSheet,
  createSpreadsheet,
  stripYearAndSeconds,
  type DriveSpreadsheetFile,
  type SpreadsheetMetadata,
  type RosterEntry,
  type SheetWriteMode,
} from './services/googleSheets';
import { GoogleSignInButton } from './components/GoogleSignInButton';
import { ConfirmMutationModal, type PendingMutation } from './components/ConfirmMutationModal';

declare global {
  interface Window {
    gapi?: {
      load: (api: string, options: { callback: () => void; onerror?: () => void }) => void;
    };
    google?: {
      picker?: {
        PickerBuilder: new () => {
          addView: (view: unknown) => unknown;
          setOAuthToken: (token: string) => unknown;
          setCallback: (cb: (data: { action: string; docs?: Array<{ id: string; name: string }> }) => void) => unknown;
          setOrigin: (origin: string) => unknown;
          build: () => { setVisible: (visible: boolean) => void };
        };
        DocsView: new (viewId: string) => {
          setMimeTypes?: (mimeTypes: string) => unknown;
        };
        ViewId: {
          SPREADSHEETS: string;
          DOCS: string;
        };
        Action: {
          PICKED: string;
        };
      };
    };
  }
}

interface CheckInRecord {
  id: string;
  code: string;
  personId: string;
  personName: string;
  matchedFromRoster: boolean;
  timestamp: string;
  status: 'success' | 'pending' | 'error';
  message: string;
  syncedToSheets: boolean;
}

const WRITE_MODE_OPTIONS: Array<{
  id: SheetWriteMode;
  title: string;
  subtitle: string;
}> = [
  {
    id: 'next_column_vertical',
    title: '右側下一空白欄（依序往下儲存）',
    subtitle: '自動偵測現有資料右側第一個空白欄，依序往下填入「編號、姓名、報到時間」。',
  },
  {
    id: 'next_column_horizontal',
    title: '右側下一空白直欄（橫向逐欄儲存）',
    subtitle: '每掃描一筆就佔用右側下一個空白直欄（第 1 列編號、第 2 列姓名、第 3 列時間）。',
  },
  {
    id: 'roster_row_next_cell',
    title: '名單同列右側下一空白格',
    subtitle: '依編號在名單中找到對應列，將報到時間寫入該列右側下一個空白儲存格。',
  },
];

export default function App() {
  // Navigation & Tabs
  const [activeTab, setActiveTab] = useState<'scanner' | 'history' | 'manual' | 'settings'>('scanner');

  // Google Auth state (access token is stored strictly in memory)
  const [needsAuth, setNeedsAuth] = useState<boolean>(true);
  const [user, setUser] = useState<User | null>(null);
  const [isLoggingIn, setIsLoggingIn] = useState<boolean>(false);
  const [authError, setAuthError] = useState<string>('');

  // Selected Google Spreadsheet & Roster state
  const [spreadsheets, setSpreadsheets] = useState<DriveSpreadsheetFile[]>([]);
  const [sheetsLoading, setSheetsLoading] = useState<boolean>(false);
  const [sheetSearch, setSheetSearch] = useState<string>('');
  const [selectedSpreadsheet, setSelectedSpreadsheet] = useState<SpreadsheetMetadata | null>(() => {
    try {
      const saved = localStorage.getItem('m3_selected_spreadsheet');
      return saved ? JSON.parse(saved) : null;
    } catch {
      return null;
    }
  });
  const [selectedSheetTab, setSelectedSheetTab] = useState<string>(() => {
    return localStorage.getItem('m3_selected_sheet_tab') || '';
  });
  const [writeMode, setWriteMode] = useState<SheetWriteMode>(() => {
    const saved = localStorage.getItem('m3_sheet_write_mode') as SheetWriteMode | null;
    return saved || 'next_column_vertical';
  });
  const [fixedStartColumn, setFixedStartColumn] = useState<string>(() => {
    return localStorage.getItem('m3_fixed_start_column') || '';
  });
  const [sheetGrid, setSheetGrid] = useState<string[][]>([]);
  const [rosterMap, setRosterMap] = useState<Map<string, RosterEntry>>(new Map());
  const [previewLoading, setPreviewLoading] = useState<boolean>(false);
  const [newSpreadsheetTitle, setNewSpreadsheetTitle] = useState<string>(
    `QR Code 報到紀錄 (${new Date().toISOString().slice(0, 10)})`
  );
  const [sheetsError, setSheetsError] = useState<string>('');
  const [sheetsNotice, setSheetsNotice] = useState<string>('');

  // Explicit confirmation modal for any Google Sheets write/create mutation
  const [pendingMutation, setPendingMutation] = useState<PendingMutation | null>(null);
  const [mutationLoading, setMutationLoading] = useState<boolean>(false);
  const [mutationError, setMutationError] = useState<string>('');

  // Scanner states
  const [isScanning, setIsScanning] = useState(false);
  const [cameras, setCameras] = useState<{ id: string; label: string }[]>([]);
  const [selectedCameraId, setSelectedCameraId] = useState<string>('');
  const [camError, setCamError] = useState<string>('');
  const [soundEnabled, setSoundEnabled] = useState(true);

  // Results & History
  const [lastResult, setLastResult] = useState<CheckInRecord | null>(null);
  const [records, setRecords] = useState<CheckInRecord[]>(() => {
    try {
      const saved = localStorage.getItem('m3_checkin_records');
      if (!saved) return [];
      const parsed = JSON.parse(saved) as Partial<CheckInRecord>[];
      return parsed.map((r) => ({
        id: r.id || Math.random().toString(36).substring(2, 9),
        code: r.code || '',
        personId: r.personId || r.code || '',
        personName: r.personName || '',
        matchedFromRoster: Boolean(r.matchedFromRoster),
        timestamp: r.timestamp || '',
        status: r.status || 'success',
        message: r.message || '報到成功',
        syncedToSheets: Boolean(r.syncedToSheets),
      }));
    } catch {
      return [];
    }
  });
  const [searchQuery, setSearchQuery] = useState('');

  // Manual input & Test QR Generator
  const [manualCode, setManualCode] = useState('');
  const [manualName, setManualName] = useState('');
  const [manualLoading, setManualLoading] = useState(false);
  const [testText, setTestText] = useState('VIP-2026-001 (王小明)');

  const html5QrCodeRef = useRef<Html5Qrcode | null>(null);
  const scannerContainerId = 'reader-container';
  const lastScanRef = useRef<{ code: string; time: number } | null>(null);
  const pendingModalOpenRef = useRef<boolean>(false);

  useEffect(() => {
    pendingModalOpenRef.current = pendingMutation !== null;
  }, [pendingMutation]);

  useEffect(() => {
    localStorage.setItem('m3_checkin_records', JSON.stringify(records));
  }, [records]);

  useEffect(() => {
    localStorage.setItem('m3_sheet_write_mode', writeMode);
  }, [writeMode]);

  useEffect(() => {
    if (fixedStartColumn) {
      localStorage.setItem('m3_fixed_start_column', fixedStartColumn);
    } else {
      localStorage.removeItem('m3_fixed_start_column');
    }
  }, [fixedStartColumn]);

  useEffect(() => {
    if (selectedSpreadsheet) {
      localStorage.setItem('m3_selected_spreadsheet', JSON.stringify(selectedSpreadsheet));
    } else {
      localStorage.removeItem('m3_selected_spreadsheet');
    }
  }, [selectedSpreadsheet]);

  useEffect(() => {
    if (selectedSheetTab) {
      localStorage.setItem('m3_selected_sheet_tab', selectedSheetTab);
    } else {
      localStorage.removeItem('m3_selected_sheet_tab');
    }
  }, [selectedSheetTab]);

  // Refresh full sheet grid + roster lookup map
  const refreshSheetData = useCallback(async (spreadsheetId: string, tabTitle: string) => {
    const token = await getAccessToken();
    if (!token || !tabTitle) return;
    setPreviewLoading(true);
    try {
      const grid = await readFullSheetGrid(token, spreadsheetId, tabTitle);
      setSheetGrid(grid);
      const { roster } = extractRosterFromGrid(grid);
      setRosterMap(roster);
    } catch {
      // keep existing grid if transient error
    } finally {
      setPreviewLoading(false);
    }
  }, []);

  // Load spreadsheet list
  const fetchSpreadsheetsList = useCallback(async (query?: string) => {
    const token = await getAccessToken();
    if (!token) {
      setNeedsAuth(true);
      return;
    }
    setSheetsLoading(true);
    setSheetsError('');
    try {
      const files = await listSpreadsheets(token, query);
      setSpreadsheets(files);
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      setSheetsError(msg);
      if (msg.includes('401') || msg.toLowerCase().includes('invalid credentials')) {
        setNeedsAuth(true);
      }
    } finally {
      setSheetsLoading(false);
    }
  }, []);

  // Load metadata & grid for a selected spreadsheet ID
  const selectSpreadsheetById = useCallback(
    async (spreadsheetId: string) => {
      const token = await getAccessToken();
      if (!token) {
        setNeedsAuth(true);
        return;
      }
      setPreviewLoading(true);
      setSheetsError('');
      try {
        const meta = await getSpreadsheetMeta(token, spreadsheetId);
        setSelectedSpreadsheet(meta);
        const firstTab = meta.sheets[0]?.title || '';
        const targetTab = meta.sheets.some((s) => s.title === selectedSheetTab)
          ? selectedSheetTab
          : firstTab;
        setSelectedSheetTab(targetTab);
        if (targetTab) {
          const grid = await readFullSheetGrid(token, meta.spreadsheetId, targetTab);
          setSheetGrid(grid);
          const { roster } = extractRosterFromGrid(grid);
          setRosterMap(roster);
        } else {
          setSheetGrid([]);
          setRosterMap(new Map());
        }
        setSheetsNotice(`已連結試算表「${meta.title}」`);
        setTimeout(() => setSheetsNotice(''), 3000);
      } catch (err: unknown) {
        const msg = err instanceof Error ? err.message : String(err);
        setSheetsError(msg);
      } finally {
        setPreviewLoading(false);
      }
    },
    [selectedSheetTab]
  );

  // Initialize Firebase Google Auth listener
  useEffect(() => {
    const unsubscribe = initAuth(
      (authUser) => {
        setUser(authUser);
        setNeedsAuth(false);
        setAuthError('');
      },
      (authUser) => {
        setUser(authUser);
        setNeedsAuth(true);
      }
    );
    return () => unsubscribe();
  }, []);

  // Handle Google Login
  const handleGoogleLogin = async () => {
    setIsLoggingIn(true);
    setAuthError('');
    setSheetsError('');
    try {
      const result = await googleSignIn();
      if (result) {
        setUser(result.user);
        setNeedsAuth(false);
        await fetchSpreadsheetsList();
        if (selectedSpreadsheet?.spreadsheetId) {
          await selectSpreadsheetById(selectedSpreadsheet.spreadsheetId);
        }
      }
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      if (!msg.includes('popup-closed-by-user')) {
        setAuthError(msg);
      }
    } finally {
      setIsLoggingIn(false);
    }
  };

  // Handle Logout
  const handleGoogleLogout = async () => {
    await logout();
    setUser(null);
    setNeedsAuth(true);
    setSpreadsheets([]);
    setSheetGrid([]);
    setRosterMap(new Map());
  };

  // Open Google Picker UI
  const handleOpenGooglePicker = async () => {
    const token = await getAccessToken();
    if (!token) {
      setNeedsAuth(true);
      return;
    }

    if (!window.gapi) {
      setSheetsError('Google Picker 元件仍在載入中，請稍候再試或直接從下方清單選取試算表。');
      return;
    }

    window.gapi.load('picker', {
      callback: () => {
        if (!window.google?.picker) {
          setSheetsError('無法初始化 Google Picker，請改用下方清單選取試算表。');
          return;
        }
        const pickerOrigin =
          window.location.ancestorOrigins && window.location.ancestorOrigins.length > 0
            ? window.location.ancestorOrigins[window.location.ancestorOrigins.length - 1]
            : window.location.origin;

        const view = new window.google.picker.DocsView(window.google.picker.ViewId.SPREADSHEETS);
        const builder = new window.google.picker.PickerBuilder();
        builder.addView(view);
        builder.setOAuthToken(token);
        builder.setOrigin(pickerOrigin);
        builder.setCallback((data) => {
          if (data.action === window.google?.picker?.Action.PICKED && data.docs?.[0]) {
            void selectSpreadsheetById(data.docs[0].id);
          }
        });
        const picker = builder.build();
        picker.setVisible(true);
      },
      onerror: () => {
        setSheetsError('無法載入 Google Picker，請改用下方清單選取試算表。');
      },
    });
  };

  // Prompt confirmation before creating a new spreadsheet
  const requestCreateSpreadsheet = () => {
    const title = newSpreadsheetTitle.trim() || 'QR Code 報到紀錄';
    setPendingMutation({
      type: 'create_spreadsheet',
      title: '建立新的 Google 試算表',
      description:
        '將在您的 Google 雲端硬碟建立一份新的試算表，並自動建立「報到紀錄」工作表與「報到編號、報到姓名、報到時間」欄位。',
      targetName: title,
      sheetTab: '報到紀錄',
      targetRange: '報到紀錄!A1:C1',
      itemsPreview: ['欄位：報到編號 | 報到姓名 | 報到時間'],
      onConfirm: async () => {
        const token = await getAccessToken();
        if (!token) {
          setNeedsAuth(true);
          throw new Error('登入憑證已過期，請重新登入 Google 帳戶。');
        }
        const created = await createSpreadsheet(token, title);
        setSelectedSpreadsheet(created);
        setSelectedSheetTab(created.sheets[0]?.title || '報到紀錄');
        setSheetGrid([['報到編號', '報到姓名', '報到時間']]);
        setRosterMap(new Map());
        setSheetsNotice(`已建立並連結試算表「${created.title}」`);
        setTimeout(() => setSheetsNotice(''), 3500);
        await fetchSpreadsheetsList(sheetSearch);
      },
    });
  };

  // Prompt confirmation before writing ID + Name to the next empty column in Google Sheets
  const requestSyncRecordsToSheet = useCallback(
    async (recordsToSync: CheckInRecord[]) => {
      if (recordsToSync.length === 0) return;

      const token = await getAccessToken();
      if (!token) {
        setNeedsAuth(true);
        setActiveTab('settings');
        setAuthError('請先登入 Google 帳戶並授權試算表權限，再進行同步。');
        return;
      }

      if (!selectedSpreadsheet || !selectedSheetTab) {
        setActiveTab('settings');
        setSheetsError('請先選取或建立目標 Google 試算表。');
        return;
      }

      // Compute live target cell/column preview based on current grid
      let latestGrid = sheetGrid;
      try {
        latestGrid = await readFullSheetGrid(
          token,
          selectedSpreadsheet.spreadsheetId,
          selectedSheetTab
        );
        setSheetGrid(latestGrid);
        const { roster } = extractRosterFromGrid(latestGrid);
        setRosterMap(roster);
      } catch {
        // fallback to cached sheetGrid
      }

      const plan = computeWritePlan(
        latestGrid,
        selectedSheetTab,
        writeMode,
        recordsToSync.length,
        recordsToSync[0]?.personId,
        fixedStartColumn || undefined
      );

      setPendingMutation({
        type: 'append_rows',
        title:
          recordsToSync.length === 1
            ? '儲存編號與姓名至試算表下一空白處'
            : `批次儲存 ${recordsToSync.length} 筆編號與姓名`,
        description: plan.description,
        targetName: selectedSpreadsheet.title,
        sheetTab: selectedSheetTab,
        targetRange: plan.targetRange,
        itemsPreview: recordsToSync.map(
          (r) =>
            `編號：${r.personId}  |  姓名：${r.personName || '（無姓名）'}  •  ${stripYearAndSeconds(r.timestamp)}`
        ),
        onConfirm: async () => {
          const activeToken = await getAccessToken();
          if (!activeToken) {
            setNeedsAuth(true);
            throw new Error('Google 登入憑證已失效，請重新登入。');
          }
          const result = await writeCheckInsToSheet(
            activeToken,
            selectedSpreadsheet.spreadsheetId,
            selectedSheetTab,
            writeMode,
            recordsToSync.map((r) => ({
              personId: r.personId,
              personName: r.personName,
              timestamp: r.timestamp,
            })),
            fixedStartColumn || undefined
          );
          const syncedIds = new Set(recordsToSync.map((r) => r.id));
          setRecords((prev) =>
            prev.map((r) => (syncedIds.has(r.id) ? { ...r, syncedToSheets: true } : r))
          );
          setLastResult((prev) =>
            prev && syncedIds.has(prev.id) ? { ...prev, syncedToSheets: true } : prev
          );
          setSheetsNotice(
            `已依序儲存 ${recordsToSync.length} 筆編號與姓名至「${result.targetRange}」`
          );
          setTimeout(() => setSheetsNotice(''), 3500);
          await refreshSheetData(selectedSpreadsheet.spreadsheetId, selectedSheetTab);
        },
      });
    },
    [selectedSpreadsheet, selectedSheetTab, sheetGrid, writeMode, fixedStartColumn, refreshSheetData]
  );

  // Audio beep generator using Web Audio API
  const playBeep = useCallback(() => {
    if (!soundEnabled) return;
    try {
      const AudioCtx =
        window.AudioContext ||
        (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext;
      const ctx = new AudioCtx();
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = 'sine';
      osc.frequency.setValueAtTime(880, ctx.currentTime);
      gain.gain.setValueAtTime(0.1, ctx.currentTime);
      gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + 0.15);
      osc.connect(gain);
      gain.connect(ctx.destination);
      osc.start();
      osc.stop(ctx.currentTime + 0.15);
    } catch {
      // Audio context might be restricted before user gesture
    }
  }, [soundEnabled]);

  const triggerVibration = () => {
    if (navigator.vibrate) {
      try {
        navigator.vibrate([100, 50, 100]);
      } catch {
        // ignore
      }
    }
  };

  // Stop Camera helper
  const stopCamera = useCallback(async () => {
    if (html5QrCodeRef.current) {
      try {
        if (html5QrCodeRef.current.isScanning) {
          await html5QrCodeRef.current.stop();
        }
      } catch (e) {
        console.warn('Stop camera error:', e);
      }
    }
    setIsScanning(false);
  }, []);

  // Get available cameras on mount & clean up on unmount
  useEffect(() => {
    Html5Qrcode.getCameras()
      .then((devices) => {
        if (devices && devices.length > 0) {
          const cams = devices.map((d) => ({ id: d.id, label: d.label || `相機 ${d.id}` }));
          setCameras(cams);
          const backCam = cams.find((c) => /back|rear|environment|後/i.test(c.label));
          setSelectedCameraId(backCam ? backCam.id : cams[0].id);
        }
      })
      .catch((err) => {
        console.warn('無法自動取得相機清單:', err);
      });

    return () => {
      void stopCamera();
    };
  }, [stopCamera]);

  // Process a scanned or manually entered code
  const handleCheckInCode = useCallback(
    async (rawCode: string, explicitName?: string) => {
      const trimmed = rawCode.trim();
      if (!trimmed) return;
      playBeep();
      triggerVibration();

      const parsed = parseQrCodeIdentity(trimmed, rosterMap);
      const finalName = explicitName?.trim() || parsed.personName;

      const now = new Date();
      const shortTimestamp = `${String(now.getMonth() + 1).padStart(2, '0')}/${String(
        now.getDate()
      ).padStart(2, '0')} ${String(now.getHours()).padStart(2, '0')}:${String(
        now.getMinutes()
      ).padStart(2, '0')}`;

      const newRecord: CheckInRecord = {
        id: Math.random().toString(36).substring(2, 9),
        code: trimmed,
        personId: parsed.personId || trimmed,
        personName: finalName,
        matchedFromRoster: parsed.matchedFromRoster,
        timestamp: shortTimestamp,
        status: 'success',
        message: '報到成功',
        syncedToSheets: false,
      };

      setLastResult(newRecord);
      setRecords((prev) => [newRecord, ...prev]);

      // If Google account is authenticated and a spreadsheet tab is selected, prompt explicit confirmation
      const token = await getAccessToken();
      if (token && selectedSpreadsheet && selectedSheetTab) {
        void requestSyncRecordsToSheet([newRecord]);
      } else if (!token && selectedSpreadsheet) {
        setSheetsError('頁面更新或重新整理後需重新登入 Google 帳戶，此筆資料已先暫存於本機，請登入後再存入試算表。');
      }
    },
    [playBeep, rosterMap, selectedSpreadsheet, selectedSheetTab, requestSyncRecordsToSheet]
  );

  // Start Camera
  const startCamera = async () => {
    setCamError('');
    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      setCamError('此瀏覽器不支援相機存取 (getUserMedia)，請改用 Chrome、Safari 或 Edge 開啟。');
      return;
    }

    try {
      if (!html5QrCodeRef.current) {
        html5QrCodeRef.current = new Html5Qrcode(scannerContainerId);
      }

      if (html5QrCodeRef.current.isScanning) {
        await html5QrCodeRef.current.stop();
      }

      const config: Html5QrcodeCameraScanConfig = {
        fps: 15,
        qrbox: { width: 250, height: 250 },
        aspectRatio: 1.0,
      };

      const qrCodeSuccessCallback = (decodedText: string) => {
        if (pendingModalOpenRef.current) return;
        const now = Date.now();
        if (
          lastScanRef.current &&
          lastScanRef.current.code === decodedText &&
          now - lastScanRef.current.time < 3000
        ) {
          return;
        }
        lastScanRef.current = { code: decodedText, time: now };
        void handleCheckInCode(decodedText);
      };

      const cameraConstraint = selectedCameraId
        ? { deviceId: { exact: selectedCameraId } }
        : { facingMode: 'environment' };

      await html5QrCodeRef.current.start(
        cameraConstraint,
        config,
        qrCodeSuccessCallback,
        () => {}
      );

      if (cameras.length === 0) {
        Html5Qrcode.getCameras()
          .then((devices) => {
            if (devices && devices.length > 0) {
              const cams = devices.map((d) => ({ id: d.id, label: d.label || `相機 ${d.id}` }));
              setCameras(cams);
            }
          })
          .catch(() => {});
      }

      setIsScanning(true);
    } catch (err: unknown) {
      console.error('Start camera error:', err);
      try {
        if (html5QrCodeRef.current && !html5QrCodeRef.current.isScanning) {
          await html5QrCodeRef.current.start(
            { facingMode: 'environment' },
            { fps: 10, qrbox: { width: 250, height: 250 } },
            (text) => {
              if (pendingModalOpenRef.current) return;
              const now = Date.now();
              if (
                lastScanRef.current &&
                lastScanRef.current.code === text &&
                now - lastScanRef.current.time < 3000
              ) {
                return;
              }
              lastScanRef.current = { code: text, time: now };
              void handleCheckInCode(text);
            },
            () => {}
          );
          setIsScanning(true);
          return;
        }
      } catch (retryErr) {
        console.error('Retry camera error:', retryErr);
      }

      const errMsg = err instanceof Error ? err.message : String(err);
      setCamError(
        `無法開啟相機：${errMsg}。請確認瀏覽器已授予相機權限，且無其他應用程式佔用鏡頭。`
      );
      setIsScanning(false);
    }
  };

  // Auto-lookup roster name when manualCode changes
  const manualRosterMatch = manualCode.trim()
    ? parseQrCodeIdentity(manualCode.trim(), rosterMap)
    : null;

  // Handle manual submit
  const handleManualSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!manualCode.trim()) return;
    setManualLoading(true);
    setTimeout(() => {
      void handleCheckInCode(manualCode, manualName);
      setManualCode('');
      setManualName('');
      setManualLoading(false);
    }, 150);
  };

  // Export records to CSV
  const exportToCSV = () => {
    if (records.length === 0) return;
    const headers = ['編號', '姓名', '原始 QR 內容', '報到時間', '狀態', '已同步試算表'];
    const rows = records.map((r) => [
      `"${r.personId.replace(/"/g, '""')}"`,
      `"${(r.personName || '').replace(/"/g, '""')}"`,
      `"${r.code.replace(/"/g, '""')}"`,
      `"${r.timestamp}"`,
      `"${r.message}"`,
      `"${r.syncedToSheets ? '是' : '否'}"`,
    ]);
    const csvContent = '\uFEFF' + [headers.join(','), ...rows.map((e) => e.join(','))].join('\n');
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.setAttribute('href', url);
    link.setAttribute('download', `checkin_records_${new Date().toISOString().slice(0, 10)}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const handleConfirmModalExecute = async () => {
    if (!pendingMutation) return;
    setMutationLoading(true);
    setMutationError('');
    setSheetsError('');
    try {
      await pendingMutation.onConfirm();
      setPendingMutation(null);
      setMutationError('');
      lastScanRef.current = null;
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      setMutationError(msg);
      setSheetsError(msg);
    } finally {
      setMutationLoading(false);
    }
  };

  const unsyncedRecords = records.filter((r) => !r.syncedToSheets);
  const filteredRecords = records.filter(
    (r) =>
      r.personId.toLowerCase().includes(searchQuery.toLowerCase()) ||
      r.personName.toLowerCase().includes(searchQuery.toLowerCase()) ||
      r.code.toLowerCase().includes(searchQuery.toLowerCase()) ||
      r.timestamp.includes(searchQuery)
  );

  const isSheetReady = !needsAuth && Boolean(selectedSpreadsheet && selectedSheetTab);
  const liveWritePlan = isSheetReady
    ? computeWritePlan(
        sheetGrid,
        selectedSheetTab,
        writeMode,
        1,
        undefined,
        fixedStartColumn || undefined
      )
    : null;
  const maxPreviewCols = Math.min(
    Math.max(3, ...sheetGrid.slice(0, 10).map((r) => r.length)),
    8
  );

  return (
    <div className="min-h-screen bg-stone-100 text-stone-900 pb-24">
      {/* Material 3 Expressive Header */}
      <header className="sticky top-0 z-30 bg-white/85 backdrop-blur-xl border-b border-stone-200/80 px-4 lg:px-8 py-3 flex items-center justify-between gap-3 shadow-xs">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-11 h-11 rounded-2xl bg-gradient-to-tr from-indigo-600 via-violet-600 to-purple-600 flex items-center justify-center text-white shadow-md shadow-indigo-500/20 shrink-0">
            <QrCode className="w-6 h-6" />
          </div>
          <div className="min-w-0">
            <h1 className="text-base sm:text-lg font-bold bg-gradient-to-r from-indigo-950 via-violet-900 to-stone-900 bg-clip-text text-transparent truncate">
              智慧 QR 報到系統
            </h1>
            <p className="text-[11px] text-stone-500 font-medium truncate">
              {isSheetReady
                ? `已連結：${selectedSpreadsheet?.title} (${selectedSheetTab})`
                : needsAuth
                ? '尚未登入 Google 試算表'
                : '請選取目標試算表'}
            </p>
          </div>
        </div>

        {/* Top actions */}
        <div className="flex items-center gap-2 shrink-0">
          {needsAuth ? (
            <GoogleSignInButton
              onClick={handleGoogleLogin}
              disabled={isLoggingIn}
              label={isLoggingIn ? '登入中...' : 'Google 登入'}
              className="hidden sm:inline-block"
            />
          ) : (
            <button
              type="button"
              onClick={() => setActiveTab('settings')}
              className="hidden sm:flex items-center gap-2 px-3 py-1.5 rounded-full bg-emerald-50 border border-emerald-200/80 text-emerald-800 text-xs font-bold hover:bg-emerald-100 transition-colors"
              title="檢視已連結的 Google 帳戶與試算表"
            >
              {user?.photoURL ? (
                <img
                  src={user.photoURL}
                  alt={user.displayName || 'Google 使用者'}
                  className="w-5 h-5 rounded-full"
                />
              ) : (
                <span className="w-2 h-2 rounded-full bg-emerald-500"></span>
              )}
              <span className="max-w-[120px] truncate">{user?.displayName || user?.email}</span>
            </button>
          )}

          <button
            type="button"
            onClick={() => setSoundEnabled(!soundEnabled)}
            className={`p-2.5 rounded-xl transition-all ${
              soundEnabled
                ? 'bg-indigo-50 text-indigo-600 hover:bg-indigo-100'
                : 'bg-stone-100 text-stone-400 hover:bg-stone-200'
            }`}
            title={soundEnabled ? '音效已開啟' : '音效已關閉'}
          >
            {soundEnabled ? <Volume2 className="w-5 h-5" /> : <VolumeX className="w-5 h-5" />}
          </button>

          <button
            type="button"
            onClick={() => setActiveTab('settings')}
            className={`p-2.5 rounded-xl transition-all ${
              activeTab === 'settings'
                ? 'bg-indigo-600 text-white shadow-md shadow-indigo-600/30'
                : 'bg-stone-100 text-stone-600 hover:bg-stone-200'
            }`}
            title="Google 帳戶與試算表設定"
          >
            <Settings className="w-5 h-5" />
          </button>
        </div>
      </header>

      {/* Main Content Container */}
      <main className="max-w-4xl mx-auto px-4 pt-5 pb-12">
        {/* Global notices / errors */}
        {sheetsNotice && (
          <div className="mb-4 bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3 rounded-2xl text-xs font-bold flex items-center justify-between gap-2 shadow-xs">
            <span className="flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
              {sheetsNotice}
            </span>
            <button type="button" onClick={() => setSheetsNotice('')}>
              <X className="w-4 h-4 text-emerald-600" />
            </button>
          </div>
        )}

        {(authError || sheetsError) && (
          <div className="mb-4 bg-rose-50 border border-rose-200 text-rose-800 px-4 py-3 rounded-2xl text-xs font-medium flex items-start justify-between gap-2 shadow-xs">
            <span className="flex items-start gap-2">
              <AlertCircle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
              <span>{authError || sheetsError}</span>
            </span>
            <button
              type="button"
              onClick={() => {
                setAuthError('');
                setSheetsError('');
              }}
            >
              <X className="w-4 h-4 text-rose-500" />
            </button>
          </div>
        )}

        {/* Quick Connect Banner when not logged in or no spreadsheet selected */}
        {activeTab !== 'settings' && (needsAuth || !selectedSpreadsheet) && (
          <div className="mb-5 bg-gradient-to-r from-indigo-50 via-violet-50 to-white border border-indigo-200/70 rounded-3xl p-4 sm:p-5 flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4 shadow-xs">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-2xl bg-indigo-600 text-white flex items-center justify-center shrink-0 shadow-sm">
                <FileSpreadsheet className="w-5 h-5" />
              </div>
              <div>
                <h2 className="text-sm font-extrabold text-stone-900">
                  {needsAuth ? '登入 Google 帳戶即可直連試算表' : '尚未選取目標試算表'}
                </h2>
                <p className="text-xs text-stone-600 mt-0.5">
                  {needsAuth
                    ? '登入後系統會自動比對試算表名單，將掃描到的編號與姓名依序寫入下一空白欄。'
                    : '您已登入 Google 帳戶，請前往選取要寫入編號與姓名的試算表。'}
                </p>
              </div>
            </div>
            {needsAuth ? (
              <GoogleSignInButton
                onClick={handleGoogleLogin}
                disabled={isLoggingIn}
                label={isLoggingIn ? '登入中...' : 'Sign in with Google'}
              />
            ) : (
              <button
                type="button"
                onClick={() => {
                  setActiveTab('settings');
                  void fetchSpreadsheetsList(sheetSearch);
                }}
                className="px-4 py-2.5 rounded-2xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-bold shadow-sm transition-all shrink-0"
              >
                前往選取試算表
              </button>
            )}
          </div>
        )}

        {/* Quick Stats Pill Bar */}
        <div className="grid grid-cols-3 gap-3 mb-6">
          <div className="bg-white p-4 rounded-3xl border border-stone-200/60 shadow-xs flex flex-col justify-between">
            <span className="text-xs font-semibold text-stone-400 uppercase tracking-wider">今日報到</span>
            <div className="flex items-baseline gap-1.5 mt-2">
              <span className="text-2xl lg:text-3xl font-extrabold text-indigo-600">
                {records.length}
              </span>
              <span className="text-xs text-stone-500 font-medium">人次</span>
            </div>
          </div>
          <div className="bg-white p-4 rounded-3xl border border-stone-200/60 shadow-xs flex flex-col justify-between">
            <span className="text-xs font-semibold text-stone-400 uppercase tracking-wider">名單對照</span>
            <div className="flex items-center gap-1.5 mt-2">
              <Users
                className={`w-4 h-4 shrink-0 ${
                  rosterMap.size > 0 ? 'text-indigo-600' : 'text-stone-400'
                }`}
              />
              <span className="text-xs sm:text-sm font-bold text-stone-700 truncate">
                {rosterMap.size > 0 ? `${rosterMap.size} 筆名單` : '直接解析 QR'}
              </span>
            </div>
          </div>
          <button
            type="button"
            onClick={() => {
              setActiveTab('settings');
              if (!needsAuth && spreadsheets.length === 0) {
                void fetchSpreadsheetsList();
              }
            }}
            className="bg-white p-4 rounded-3xl border border-stone-200/60 shadow-xs flex flex-col justify-between text-left hover:border-indigo-300 transition-colors"
          >
            <span className="text-xs font-semibold text-stone-400 uppercase tracking-wider">
              下一空白處
            </span>
            <div className="flex items-center gap-1.5 mt-2 min-w-0">
              <Database
                className={`w-4 h-4 shrink-0 ${
                  isSheetReady ? 'text-emerald-600' : 'text-stone-400'
                }`}
              />
              <span
                className={`text-xs font-bold truncate ${
                  isSheetReady ? 'text-emerald-700' : 'text-stone-500'
                }`}
              >
                {liveWritePlan
                  ? liveWritePlan.targetRange
                  : needsAuth
                  ? '尚未登入'
                  : '選取試算表'}
              </span>
            </div>
          </button>
        </div>

        {/* Tab 1: Camera Scanner */}
        {activeTab === 'scanner' && (
          <div className="space-y-6">
            <div className="bg-white p-6 rounded-3xl border border-stone-200/80 shadow-sm flex flex-col items-center">
              <div className="w-full flex flex-wrap items-center justify-between gap-2 mb-4">
                <h2 className="text-base font-bold text-stone-800 flex items-center gap-2">
                  <Camera className="w-5 h-5 text-indigo-600" />
                  相機 QR Code 掃描器
                </h2>
                {cameras.length > 0 && (
                  <select
                    value={selectedCameraId}
                    onChange={(e) => {
                      setSelectedCameraId(e.target.value);
                      if (isScanning) {
                        void stopCamera().then(() => setTimeout(startCamera, 300));
                      }
                    }}
                    className="text-xs bg-stone-100 border border-stone-200 rounded-xl px-3 py-1.5 font-medium text-stone-700 focus:outline-hidden focus:ring-2 focus:ring-indigo-500 max-w-[220px]"
                  >
                    {cameras.map((cam) => (
                      <option key={cam.id} value={cam.id}>
                        {cam.label}
                      </option>
                    ))}
                  </select>
                )}
              </div>

              {camError && (
                <div className="w-full bg-rose-50 border border-rose-200 text-rose-700 p-4 rounded-2xl mb-4 text-sm flex items-start gap-3">
                  <AlertCircle className="w-5 h-5 text-rose-600 shrink-0 mt-0.5" />
                  <div className="flex-1">
                    <p className="font-bold">相機啟動提示</p>
                    <p className="text-xs mt-1 leading-relaxed">{camError}</p>
                  </div>
                  <button
                    type="button"
                    onClick={() => setCamError('')}
                    className="text-rose-400 hover:text-rose-600"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>
              )}

              <div className="relative w-full max-w-sm aspect-square bg-stone-900 rounded-3xl overflow-hidden shadow-inner flex items-center justify-center border-4 border-stone-100">
                <div id={scannerContainerId} className="w-full h-full object-cover"></div>

                {!isScanning && (
                  <div className="absolute inset-0 bg-stone-900/90 flex flex-col items-center justify-center p-6 text-center text-white">
                    <div className="w-16 h-16 rounded-3xl bg-indigo-600/30 border border-indigo-500/50 flex items-center justify-center mb-3 animate-pulse-ring">
                      <QrCode className="w-8 h-8 text-indigo-400" />
                    </div>
                    <p className="font-bold text-base mb-1">準備就緒</p>
                    <p className="text-xs text-stone-400 max-w-xs">
                      支援掃描含「編號、姓名」的 QR Code，或透過試算表名單自動對應姓名
                    </p>
                  </div>
                )}
              </div>

              <div className="flex items-center gap-3 mt-6 w-full max-w-sm">
                {!isScanning ? (
                  <button
                    type="button"
                    onClick={startCamera}
                    className="flex-1 bg-indigo-600 hover:bg-indigo-700 text-white font-bold py-3.5 px-6 rounded-2xl shadow-lg shadow-indigo-600/30 flex items-center justify-center gap-2 transition-all transform active:scale-95"
                  >
                    <Camera className="w-5 h-5" />
                    開啟鏡頭掃碼
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={() => void stopCamera()}
                    className="flex-1 bg-rose-600 hover:bg-rose-700 text-white font-bold py-3.5 px-6 rounded-2xl shadow-lg shadow-rose-600/30 flex items-center justify-center gap-2 transition-all transform active:scale-95"
                  >
                    <CameraOff className="w-5 h-5" />
                    關閉鏡頭
                  </button>
                )}
              </div>
            </div>

            {lastResult && (
              <div className="bg-gradient-to-r from-emerald-500 to-teal-600 text-white p-6 rounded-3xl shadow-lg shadow-emerald-500/20 relative overflow-hidden">
                <div className="absolute right-4 -bottom-4 opacity-15">
                  <CheckCircle2 className="w-32 h-32" />
                </div>
                <div className="flex items-start justify-between gap-3 relative z-10">
                  <div className="min-w-0 space-y-1.5">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-white/20 backdrop-blur-md text-xs font-bold">
                        <CheckCircle2 className="w-3.5 h-3.5" />
                        最近一次報到成功
                      </span>
                      {lastResult.matchedFromRoster && (
                        <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-emerald-900/30 text-[11px] font-bold">
                          已比對試算表名單
                        </span>
                      )}
                    </div>
                    <div className="flex flex-wrap items-baseline gap-x-4 gap-y-1 pt-1">
                      <div>
                        <span className="text-[11px] text-emerald-100 block">編號</span>
                        <span className="text-xl font-black tracking-tight break-all">
                          {lastResult.personId}
                        </span>
                      </div>
                      <div>
                        <span className="text-[11px] text-emerald-100 block">姓名</span>
                        <span className="text-xl font-black tracking-tight">
                          {lastResult.personName || '—'}
                        </span>
                      </div>
                    </div>
                    <p className="text-xs text-emerald-100">時間：{lastResult.timestamp}</p>
                  </div>
                  <div className="text-right shrink-0 flex flex-col items-end gap-2">
                    <span className="text-xs px-2.5 py-1 rounded-lg bg-emerald-800/40 font-semibold">
                      {lastResult.syncedToSheets ? '已儲存至試算表' : '暫存於本機'}
                    </span>
                    {!lastResult.syncedToSheets && (
                      needsAuth ? (
                        <button
                          type="button"
                          onClick={async () => {
                            await handleGoogleLogin();
                            const token = await getAccessToken();
                            if (token) {
                              void requestSyncRecordsToSheet([lastResult]);
                            }
                          }}
                          className="px-3 py-1.5 rounded-xl bg-white text-indigo-700 hover:bg-indigo-50 text-xs font-bold flex items-center gap-1.5 shadow-sm transition-colors"
                        >
                          <CloudUpload className="w-3.5 h-3.5" />
                          登入並存入試算表
                        </button>
                      ) : (
                        <button
                          type="button"
                          onClick={() => void requestSyncRecordsToSheet([lastResult])}
                          className="px-3 py-1.5 rounded-xl bg-white text-emerald-700 hover:bg-emerald-50 text-xs font-bold flex items-center gap-1.5 shadow-sm transition-colors"
                        >
                          <CloudUpload className="w-3.5 h-3.5" />
                          存到下一空白欄
                        </button>
                      )
                    )}
                  </div>
                </div>
              </div>
            )}
          </div>
        )}

        {/* Tab 2: Check-In History */}
        {activeTab === 'history' && (
          <div className="space-y-4">
            <div className="bg-white p-6 rounded-3xl border border-stone-200/80 shadow-sm">
              <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4 mb-6">
                <div>
                  <h2 className="text-lg font-bold text-stone-800 flex items-center gap-2">
                    <History className="w-5 h-5 text-indigo-600" />
                    報到歷程記錄 ({records.length})
                  </h2>
                  <p className="text-xs text-stone-500 mt-0.5">
                    顯示解析與比對後的編號、姓名與試算表同步狀態
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2 w-full sm:w-auto">
                  {unsyncedRecords.length > 0 && (
                    <button
                      type="button"
                      onClick={() => void requestSyncRecordsToSheet(unsyncedRecords)}
                      className="px-3.5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl text-xs font-bold flex items-center gap-1.5 shadow-xs transition-all"
                    >
                      <CloudUpload className="w-4 h-4" />
                      依序同步未上傳 ({unsyncedRecords.length})
                    </button>
                  )}
                  <div className="relative flex-1 sm:w-52">
                    <Search className="absolute left-3.5 top-1/2 -translate-y-1/2 w-4 h-4 text-stone-400" />
                    <input
                      type="text"
                      placeholder="搜尋編號、姓名或時間..."
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      className="w-full pl-10 pr-4 py-2 bg-stone-100 border border-stone-200 rounded-xl text-xs font-medium focus:outline-hidden focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  {records.length > 0 && (
                    <>
                      <button
                        type="button"
                        onClick={exportToCSV}
                        className="p-2.5 bg-stone-100 hover:bg-stone-200 text-stone-700 rounded-xl transition-all"
                        title="匯出 CSV"
                      >
                        <Download className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setRecords([]);
                          setLastResult(null);
                        }}
                        className="p-2.5 bg-rose-50 hover:bg-rose-100 text-rose-600 rounded-xl transition-all"
                        title="清除本機記錄"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </>
                  )}
                </div>
              </div>

              {filteredRecords.length === 0 ? (
                <div className="text-center py-16">
                  <UserCheck className="w-12 h-12 text-stone-300 mx-auto mb-3" />
                  <p className="font-bold text-stone-600">尚無報到記錄</p>
                  <p className="text-xs text-stone-400 mt-1">
                    開始掃描 QR Code 或使用手動報到來新增記錄
                  </p>
                </div>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="border-b border-stone-200 text-xs font-bold text-stone-400 uppercase tracking-wider">
                        <th className="py-3 px-4">#</th>
                        <th className="py-3 px-4">編號</th>
                        <th className="py-3 px-4">姓名</th>
                        <th className="py-3 px-4">報到時間</th>
                        <th className="py-3 px-4 text-right">試算表</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-stone-100 text-xs font-medium text-stone-700">
                      {filteredRecords.map((r, idx) => (
                        <tr key={r.id} className="hover:bg-stone-50/80 transition-colors">
                          <td className="py-3.5 px-4 text-stone-400 font-bold">
                            {filteredRecords.length - idx}
                          </td>
                          <td className="py-3.5 px-4 font-bold text-stone-900">{r.personId}</td>
                          <td className="py-3.5 px-4 font-bold text-indigo-700">
                            {r.personName || <span className="text-stone-400 font-normal">—</span>}
                          </td>
                          <td className="py-3.5 px-4 text-stone-500">{r.timestamp}</td>
                          <td className="py-3.5 px-4 text-right">
                            {r.syncedToSheets ? (
                              <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-[11px] font-bold bg-emerald-100 text-emerald-800">
                                <Check className="w-3 h-3" />
                                已儲存
                              </span>
                            ) : (
                              <button
                                type="button"
                                onClick={() => void requestSyncRecordsToSheet([r])}
                                className="px-2.5 py-1 rounded-full text-[11px] font-bold bg-indigo-50 text-indigo-700 hover:bg-indigo-100 transition-colors"
                              >
                                存到空白欄
                              </button>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          </div>
        )}

        {/* Tab 3: Manual Entry & Test Generator */}
        {activeTab === 'manual' && (
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
            <div className="bg-white p-6 rounded-3xl border border-stone-200/80 shadow-sm flex flex-col justify-between">
              <div>
                <h2 className="text-base font-bold text-stone-800 flex items-center gap-2 mb-2">
                  <Edit3 className="w-5 h-5 text-indigo-600" />
                  手動輸入報到（編號與姓名）
                </h2>
                <p className="text-xs text-stone-500 mb-5">
                  輸入編號時若試算表名單內有對應資料，系統會自動帶出姓名；也可自行填入姓名。
                </p>

                <form onSubmit={handleManualSubmit} className="space-y-4">
                  <div>
                    <label className="block text-xs font-bold text-stone-700 mb-1.5">
                      編號 / 學號 / 會員代碼
                    </label>
                    <input
                      type="text"
                      placeholder="例：VIP-2026-001"
                      value={manualCode}
                      onChange={(e) => setManualCode(e.target.value)}
                      className="w-full px-4 py-3 bg-stone-100 border border-stone-200 rounded-2xl text-sm font-bold text-stone-900 focus:outline-hidden focus:ring-2 focus:ring-indigo-500"
                    />
                    {manualRosterMatch?.matchedFromRoster && (
                      <p className="text-xs text-emerald-700 font-bold mt-1.5">
                        已從試算表名單對應到姓名：{manualRosterMatch.personName}
                      </p>
                    )}
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-stone-700 mb-1.5">
                      姓名（選填，留空則自動從試算表或代碼解析）
                    </label>
                    <input
                      type="text"
                      placeholder={
                        manualRosterMatch?.personName
                          ? `自動帶入：${manualRosterMatch.personName}`
                          : '例：王小明'
                      }
                      value={manualName}
                      onChange={(e) => setManualName(e.target.value)}
                      className="w-full px-4 py-3 bg-stone-100 border border-stone-200 rounded-2xl text-sm font-medium text-stone-900 focus:outline-hidden focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <button
                    type="submit"
                    disabled={manualLoading || !manualCode.trim()}
                    className="w-full bg-indigo-600 hover:bg-indigo-700 disabled:bg-stone-300 text-white font-bold py-3.5 px-6 rounded-2xl shadow-md shadow-indigo-600/20 flex items-center justify-center gap-2 transition-all"
                  >
                    <Send className="w-4 h-4" />
                    確認送出報到
                  </button>
                </form>
              </div>
            </div>

            <div className="bg-white p-6 rounded-3xl border border-stone-200/80 shadow-sm flex flex-col justify-between">
              <div>
                <h2 className="text-base font-bold text-stone-800 flex items-center gap-2 mb-2">
                  <Sparkles className="w-5 h-5 text-indigo-600" />
                  測試 QR Code 產生器
                </h2>
                <p className="text-xs text-stone-500 mb-4">
                  支援「編號 (姓名)」、「編號,姓名」或純「編號」格式來測試自動辨識與試算表寫入。
                </p>

                <div className="space-y-3">
                  <input
                    type="text"
                    value={testText}
                    onChange={(e) => setTestText(e.target.value)}
                    className="w-full px-4 py-2.5 bg-stone-100 border border-stone-200 rounded-xl text-xs font-medium text-stone-800 focus:outline-hidden focus:ring-2 focus:ring-indigo-500"
                  />

                  <div className="flex justify-center p-4 bg-stone-50 rounded-2xl border border-stone-200/60">
                    <img
                      src={`https://api.qrserver.com/v1/create-qr-code/?size=180x180&data=${encodeURIComponent(
                        testText
                      )}`}
                      alt="Test QR Code"
                      className="w-36 h-36 rounded-xl shadow-xs"
                    />
                  </div>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* Tab 4: Google Account & Spreadsheet Picker */}
        {activeTab === 'settings' && (
          <div className="space-y-6 max-w-2xl mx-auto">
            {/* Google Account Card */}
            <div className="bg-white p-6 rounded-3xl border border-stone-200/80 shadow-sm space-y-4">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                <div>
                  <h2 className="text-lg font-extrabold text-stone-900 flex items-center gap-2">
                    <FileSpreadsheet className="w-5 h-5 text-indigo-600" />
                    Google 帳戶與試算表連線
                  </h2>
                  <p className="text-xs text-stone-500 mt-1">
                    登入 Google 帳戶後即可直接選取試算表，將掃描到的編號與姓名依序存到下一空白欄。
                  </p>
                </div>

                {needsAuth ? (
                  <GoogleSignInButton
                    onClick={handleGoogleLogin}
                    disabled={isLoggingIn}
                    label={isLoggingIn ? '登入中...' : 'Sign in with Google'}
                  />
                ) : (
                  <button
                    type="button"
                    onClick={() => void handleGoogleLogout()}
                    className="px-4 py-2 rounded-2xl bg-stone-100 hover:bg-stone-200 text-stone-700 text-xs font-bold flex items-center gap-1.5 self-start sm:self-center transition-colors"
                  >
                    <LogOut className="w-4 h-4" />
                    登出帳戶
                  </button>
                )}
              </div>

              {!needsAuth && user && (
                <div className="flex items-center gap-3 p-3.5 rounded-2xl bg-emerald-50/70 border border-emerald-200/70">
                  {user.photoURL ? (
                    <img
                      src={user.photoURL}
                      alt={user.displayName || '使用者頭像'}
                      className="w-10 h-10 rounded-full border border-emerald-200"
                    />
                  ) : (
                    <div className="w-10 h-10 rounded-full bg-emerald-600 text-white flex items-center justify-center font-bold">
                      {(user.displayName || user.email || 'G')[0]}
                    </div>
                  )}
                  <div className="min-w-0 flex-1">
                    <p className="text-sm font-bold text-stone-900 truncate">
                      {user.displayName || 'Google 使用者'}
                    </p>
                    <p className="text-xs text-stone-600 truncate">{user.email}</p>
                  </div>
                  <span className="px-2.5 py-1 rounded-full bg-emerald-600 text-white text-[11px] font-bold">
                    已連線
                  </span>
                </div>
              )}

              {needsAuth && user && (
                <div className="p-3.5 rounded-2xl bg-amber-50 border border-amber-200 text-xs text-amber-900">
                  偵測到先前登入的帳戶（{user.email}），為保護您的試算表資料安全，請重新點擊「Sign in with Google」以取得本次連線授權。
                </div>
              )}
            </div>

            {/* Active Spreadsheet, Write Mode & Preview Card */}
            {!needsAuth && selectedSpreadsheet && (
              <div className="bg-white p-6 rounded-3xl border border-indigo-200/80 shadow-sm space-y-5">
                <div className="flex items-start justify-between gap-3">
                  <div className="min-w-0">
                    <div className="flex flex-wrap items-center gap-2 mb-1.5">
                      <span className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700 text-[11px] font-bold">
                        目前選取的試算表
                      </span>
                      {rosterMap.size > 0 && (
                        <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-emerald-50 text-emerald-700 text-[11px] font-bold">
                          <Users className="w-3 h-3" />
                          偵測到 {rosterMap.size} 筆名單對照
                        </span>
                      )}
                    </div>
                    <h3 className="text-base font-extrabold text-stone-900 truncate">
                      {selectedSpreadsheet.title}
                    </h3>
                  </div>
                  {selectedSpreadsheet.spreadsheetUrl && (
                    <a
                      href={selectedSpreadsheet.spreadsheetUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="px-3 py-1.5 rounded-xl bg-stone-100 hover:bg-stone-200 text-stone-700 text-xs font-bold flex items-center gap-1.5 shrink-0 transition-colors"
                    >
                      開啟試算表
                      <ExternalLink className="w-3.5 h-3.5" />
                    </a>
                  )}
                </div>

                {/* Sheet Tab Selector */}
                <div className="flex flex-col sm:flex-row sm:items-center gap-3">
                  <div className="flex-1">
                    <label className="block text-xs font-bold text-stone-600 mb-1">
                      選擇寫入的工作表分頁
                    </label>
                    <select
                      value={selectedSheetTab}
                      onChange={(e) => {
                        const newTab = e.target.value;
                        setSelectedSheetTab(newTab);
                        void refreshSheetData(selectedSpreadsheet.spreadsheetId, newTab);
                      }}
                      className="w-full px-3.5 py-2.5 bg-stone-100 border border-stone-200 rounded-2xl text-xs font-bold text-stone-800 focus:outline-hidden focus:ring-2 focus:ring-indigo-500"
                    >
                      {selectedSpreadsheet.sheets.map((sheet) => (
                        <option key={sheet.sheetId} value={sheet.title}>
                          {sheet.title}
                        </option>
                      ))}
                    </select>
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      void refreshSheetData(selectedSpreadsheet.spreadsheetId, selectedSheetTab)
                    }
                    disabled={previewLoading}
                    className="sm:mt-5 px-4 py-2.5 rounded-2xl bg-stone-100 hover:bg-stone-200 text-stone-700 text-xs font-bold flex items-center justify-center gap-1.5 transition-colors"
                  >
                    <RefreshCw className={`w-3.5 h-3.5 ${previewLoading ? 'animate-spin' : ''}`} />
                    重新讀取試算表
                  </button>
                </div>

                {/* Write Mode Selector (Next Empty Column Strategy) */}
                <div className="space-y-2">
                  <label className="flex items-center gap-1.5 text-xs font-bold text-stone-700">
                    <Columns3 className="w-4 h-4 text-indigo-600" />
                    試算表「下一欄空白處」寫入方式
                  </label>
                  <div className="grid grid-cols-1 gap-2">
                    {WRITE_MODE_OPTIONS.map((opt) => {
                      const active = writeMode === opt.id;
                      return (
                        <button
                          key={opt.id}
                          type="button"
                          onClick={() => setWriteMode(opt.id)}
                          className={`p-3 rounded-2xl border text-left transition-all ${
                            active
                              ? 'bg-indigo-50/70 border-indigo-400 shadow-xs'
                              : 'bg-stone-50/60 border-stone-200/80 hover:bg-stone-100/70'
                          }`}
                        >
                          <div className="flex items-center justify-between gap-2">
                            <span
                              className={`text-xs font-bold ${
                                active ? 'text-indigo-900' : 'text-stone-800'
                              }`}
                            >
                              {opt.title}
                            </span>
                            <span
                              className={`w-4 h-4 rounded-full border flex items-center justify-center shrink-0 ${
                                active
                                  ? 'border-indigo-600 bg-indigo-600 text-white'
                                  : 'border-stone-300 bg-white'
                              }`}
                            >
                              {active && <Check className="w-2.5 h-2.5" />}
                            </span>
                          </div>
                          <p className="text-[11px] text-stone-500 mt-1">{opt.subtitle}</p>
                        </button>
                      );
                    })}
                  </div>
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 pt-1">
                    <label className="text-xs font-bold text-stone-600">
                      寫入起始欄位（選填）
                    </label>
                    <select
                      value={fixedStartColumn}
                      onChange={(e) => setFixedStartColumn(e.target.value)}
                      className="px-3.5 py-2 bg-stone-100 border border-stone-200 rounded-xl text-xs font-bold text-stone-800 focus:outline-hidden focus:ring-2 focus:ring-indigo-500"
                    >
                      <option value="">自動偵測第一個空白欄</option>
                      {['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'].map((col) => (
                        <option key={col} value={col}>
                          從 {col} 欄開始寫入
                        </option>
                      ))}
                    </select>
                  </div>
                  {liveWritePlan && (
                    <div className="px-3.5 py-2.5 rounded-xl bg-emerald-50 border border-emerald-200/70 text-[11px] text-emerald-900 flex flex-wrap items-center justify-between gap-2">
                      <span className="font-medium">下一筆預計寫入位置：</span>
                      <span className="font-mono font-bold text-emerald-800">
                        {liveWritePlan.targetRange}
                      </span>
                    </div>
                  )}
                </div>

                {/* Sheet Content Preview */}
                <div className="border border-stone-200/80 rounded-2xl overflow-hidden">
                  <div className="bg-stone-50 px-3.5 py-2 border-b border-stone-200/70 flex items-center justify-between">
                    <span className="text-[11px] font-bold text-stone-500">
                      工作表內容預覽（前 10 列）
                    </span>
                    <span className="text-[11px] text-stone-400">
                      共 {sheetGrid.length} 列資料
                    </span>
                  </div>
                  {previewLoading ? (
                    <div className="p-6 text-center text-xs text-stone-400">載入試算表預覽中...</div>
                  ) : sheetGrid.length === 0 ? (
                    <div className="p-6 text-center text-xs text-stone-400">
                      此工作表目前為空白，掃描後將依您選擇的模式開始寫入。
                    </div>
                  ) : (
                    <div className="overflow-x-auto">
                      <table className="w-full text-left text-xs">
                        <tbody className="divide-y divide-stone-100">
                          {sheetGrid.slice(0, 10).map((row, rowIdx) => (
                            <tr key={rowIdx} className={rowIdx === 0 ? 'bg-indigo-50/40 font-bold' : ''}>
                              {Array.from({ length: maxPreviewCols }).map((_, colIdx) => (
                                <td
                                  key={colIdx}
                                  className="px-3 py-2 text-stone-700 truncate max-w-[140px] border-r border-stone-100 last:border-r-0"
                                >
                                  {row[colIdx] || ''}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* Browse Drive Spreadsheets / Google Picker / Create New */}
            {!needsAuth && (
              <div className="bg-white p-6 rounded-3xl border border-stone-200/80 shadow-sm space-y-5">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h3 className="text-base font-bold text-stone-900">從 Google 雲端硬碟選取試算表</h3>
                    <p className="text-xs text-stone-500 mt-0.5">
                      直接點選下方試算表，或開啟 Google Picker 挑選檔案
                    </p>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => void handleOpenGooglePicker()}
                      className="px-3.5 py-2 rounded-2xl bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-bold flex items-center gap-1.5 transition-colors"
                    >
                      <FolderOpen className="w-4 h-4" />
                      Google 挑檔器
                    </button>
                    <button
                      type="button"
                      onClick={() => void fetchSpreadsheetsList(sheetSearch)}
                      disabled={sheetsLoading}
                      className="p-2 rounded-xl bg-stone-100 hover:bg-stone-200 text-stone-700 transition-colors"
                      title="重新載入清單"
                    >
                      <RefreshCw className={`w-4 h-4 ${sheetsLoading ? 'animate-spin' : ''}`} />
                    </button>
                  </div>
                </div>

                {/* Search Input */}
                <form
                  onSubmit={(e) => {
                    e.preventDefault();
                    void fetchSpreadsheetsList(sheetSearch);
                  }}
                  className="flex gap-2"
                >
                  <div className="relative flex-1">
                    <Search className="absolute left-3.5 top-1/2 -translate-y-1/2 w-4 h-4 text-stone-400" />
                    <input
                      type="text"
                      placeholder="輸入關鍵字搜尋試算表名稱..."
                      value={sheetSearch}
                      onChange={(e) => setSheetSearch(e.target.value)}
                      className="w-full pl-10 pr-4 py-2.5 bg-stone-100 border border-stone-200 rounded-2xl text-xs font-medium focus:outline-hidden focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>
                  <button
                    type="submit"
                    disabled={sheetsLoading}
                    className="px-4 py-2.5 rounded-2xl bg-stone-900 hover:bg-stone-800 text-white text-xs font-bold transition-colors"
                  >
                    搜尋
                  </button>
                </form>

                {/* Spreadsheets List */}
                <div className="border border-stone-200/80 rounded-2xl divide-y divide-stone-100 max-h-64 overflow-y-auto">
                  {sheetsLoading ? (
                    <div className="p-8 text-center text-xs text-stone-400">
                      正在載入您的 Google 試算表清單...
                    </div>
                  ) : spreadsheets.length === 0 ? (
                    <div className="p-8 text-center space-y-2">
                      <p className="text-xs font-bold text-stone-600">
                        {sheetSearch ? '找不到符合條件的試算表' : '點擊「搜尋」或下方按鈕載入雲端試算表'}
                      </p>
                      <button
                        type="button"
                        onClick={() => void fetchSpreadsheetsList(sheetSearch)}
                        className="px-4 py-2 rounded-xl bg-indigo-50 text-indigo-700 text-xs font-bold hover:bg-indigo-100 transition-colors"
                      >
                        載入我的試算表
                      </button>
                    </div>
                  ) : (
                    spreadsheets.map((file) => {
                      const isSelected = selectedSpreadsheet?.spreadsheetId === file.id;
                      return (
                        <button
                          key={file.id}
                          type="button"
                          onClick={() => void selectSpreadsheetById(file.id)}
                          className={`w-full px-4 py-3 flex items-center justify-between gap-3 text-left transition-colors ${
                            isSelected ? 'bg-indigo-50/70' : 'hover:bg-stone-50'
                          }`}
                        >
                          <div className="flex items-center gap-3 min-w-0">
                            <div
                              className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 ${
                                isSelected
                                  ? 'bg-indigo-600 text-white'
                                  : 'bg-emerald-50 text-emerald-600'
                              }`}
                            >
                              <FileSpreadsheet className="w-4 h-4" />
                            </div>
                            <div className="min-w-0">
                              <p className="text-xs font-bold text-stone-900 truncate">{file.name}</p>
                              {file.modifiedTime && (
                                <p className="text-[11px] text-stone-400 mt-0.5">
                                  更新：{new Date(file.modifiedTime).toLocaleString('zh-TW', { hour12: false })}
                                </p>
                              )}
                            </div>
                          </div>
                          <span
                            className={`px-2.5 py-1 rounded-full text-[11px] font-bold shrink-0 ${
                              isSelected
                                ? 'bg-indigo-600 text-white'
                                : 'bg-stone-100 text-stone-600'
                            }`}
                          >
                            {isSelected ? '使用中' : '選取'}
                          </span>
                        </button>
                      );
                    })
                  )}
                </div>

                {/* Create New Spreadsheet */}
                <div className="pt-4 border-t border-stone-200/70 space-y-2.5">
                  <label className="block text-xs font-bold text-stone-700">
                    或快速建立全新的報到專用試算表
                  </label>
                  <div className="flex flex-col sm:flex-row gap-2">
                    <input
                      type="text"
                      value={newSpreadsheetTitle}
                      onChange={(e) => setNewSpreadsheetTitle(e.target.value)}
                      placeholder="輸入新試算表名稱..."
                      className="flex-1 px-4 py-2.5 bg-stone-100 border border-stone-200 rounded-2xl text-xs font-medium text-stone-800 focus:outline-hidden focus:ring-2 focus:ring-indigo-500"
                    />
                    <button
                      type="button"
                      onClick={requestCreateSpreadsheet}
                      className="px-4 py-2.5 rounded-2xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold flex items-center justify-center gap-1.5 shadow-sm transition-colors shrink-0"
                    >
                      <Plus className="w-4 h-4" />
                      建立新試算表
                    </button>
                  </div>
                </div>
              </div>
            )}
          </div>
        )}
      </main>

      {/* Material 3 Expressive Bottom Navigation Bar */}
      <nav
        aria-label="底部導覽列"
        className="fixed bottom-4 left-1/2 -translate-x-1/2 z-40 bg-white/90 backdrop-blur-2xl border border-stone-200/80 shadow-2xl rounded-full px-2.5 py-2 flex items-center gap-1.5 max-w-[95vw]"
      >
        <button
          type="button"
          onClick={() => setActiveTab('scanner')}
          className={`flex items-center gap-1.5 px-4 py-2.5 rounded-full text-xs font-bold transition-all whitespace-nowrap ${
            activeTab === 'scanner'
              ? 'bg-indigo-600 text-white shadow-md shadow-indigo-600/30'
              : 'text-stone-600 hover:bg-stone-100'
          }`}
        >
          <Camera className="w-4 h-4" />
          <span>掃描</span>
        </button>

        <button
          type="button"
          onClick={() => setActiveTab('history')}
          className={`flex items-center gap-1.5 px-4 py-2.5 rounded-full text-xs font-bold transition-all whitespace-nowrap ${
            activeTab === 'history'
              ? 'bg-indigo-600 text-white shadow-md shadow-indigo-600/30'
              : 'text-stone-600 hover:bg-stone-100'
          }`}
        >
          <History className="w-4 h-4" />
          <span>記錄</span>
          {records.length > 0 && (
            <span
              className={`px-1.5 py-0.5 rounded-full text-[10px] ${
                activeTab === 'history'
                  ? 'bg-indigo-700 text-white'
                  : 'bg-stone-200 text-stone-700'
              }`}
            >
              {records.length}
            </span>
          )}
        </button>

        <button
          type="button"
          onClick={() => setActiveTab('manual')}
          className={`flex items-center gap-1.5 px-4 py-2.5 rounded-full text-xs font-bold transition-all whitespace-nowrap ${
            activeTab === 'manual'
              ? 'bg-indigo-600 text-white shadow-md shadow-indigo-600/30'
              : 'text-stone-600 hover:bg-stone-100'
          }`}
        >
          <Edit3 className="w-4 h-4" />
          <span>手動</span>
        </button>

        <button
          type="button"
          onClick={() => {
            setActiveTab('settings');
            if (!needsAuth && spreadsheets.length === 0) {
              void fetchSpreadsheetsList();
            }
          }}
          className={`flex items-center gap-1.5 px-4 py-2.5 rounded-full text-xs font-bold transition-all whitespace-nowrap ${
            activeTab === 'settings'
              ? 'bg-indigo-600 text-white shadow-md shadow-indigo-600/30'
              : 'text-stone-600 hover:bg-stone-100'
          }`}
        >
          <FileSpreadsheet className="w-4 h-4" />
          <span>試算表</span>
        </button>
      </nav>

      {/* Confirmation Dialog for all Google Sheets / Drive Mutations */}
      <ConfirmMutationModal
        mutation={pendingMutation}
        loading={mutationLoading}
        error={mutationError}
        onCancel={() => {
          setPendingMutation(null);
          setMutationError('');
          lastScanRef.current = null;
        }}
        onConfirm={() => void handleConfirmModalExecute()}
      />
    </div>
  );
}
