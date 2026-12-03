/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useRef, useEffect } from 'react';
import {
  FileSpreadsheet, Upload, Download,
  Trash2, FolderOpen, Layers, Settings,
  AlertCircle, ChevronLeft, ChevronRight, MoreVertical, X, Loader2,
  CheckCircle2, ArrowRight, ArrowLeft, ShieldBan, PhoneCall, ChevronDown, Eye,
  Pencil, RefreshCw, Plus, Calendar, Link2, Check, RotateCcw, Play, Lock
} from 'lucide-react';
import * as XLSX from 'xlsx';

interface MappingRule {
  id: string;
  keyword: string;
  status: string;
  priority: number;
}

interface ProcessedRecord {
  msisdn: string;
  status: string;
  priority: number;
  fileName: string;
}

interface CohortCallRow {
  dayUTC: number | null;
  dateStr: string;
  msisdn: string;
  status: string;
  sheetSource: 'Sheet1' | 'Sheet2';
  segHint: 'aqn' | 'rtn' | 'any';
}

interface FilteredCohortRow extends CohortCallRow {
  matchedSegment: string;
}

interface MainCohortRow {
  rowIndex: number;
  msisdn: string;
  clmMapping: string;
  lastServedYear: number | null;
  isFemale: boolean;
  hasSecondSbu: boolean;
  hasThirdSbu: boolean;
  hasFourthSbu: boolean;
  isHeader: boolean;
}

interface MainCohortEnrichedRow {
  rowIndex: number;
  msisdn: string;
  clmMapping: string;
  lastServedYear: number | null;
  isFemale: boolean;
  hasSecondSbu: boolean;
  hasThirdSbu: boolean;
  hasFourthSbu: boolean;
  isHeader: boolean;
  aa: string;
  ab: string;
  ac: string;
  ad: string;
}

type UploadSlot = 'lead' | 'acq' | 'dnd' | 'call';

interface StoredFile {
  fileName: string;
  uploadSlot?: UploadSlot;
  isCohort: boolean;
  isMainCohort?: boolean;
  isAcquisitionLead?: boolean;
  acqSpecKey?: SegmentLocalKey;
  acqLabel?: string;
  msisdns?: string[];
  cohortRows?: CohortCallRow[];
  mainCohortSheetName?: string;
  mainCohortRows?: MainCohortRow[];
  mainCohortBuffer?: ArrayBuffer;
  mainCohortFileObj?: File;
  rawFileObj?: File;
}

interface CohortSegmentConfig {
  id: string;
  group: 'Acquisition' | 'Retention';
  typeLabel: 'Dial' | 'Answer';
  label: string;
  sheet: 'Sheet1' | 'Sheet2';
  days: number;
  startDate: string;
  endDate: string;
  useCustomDates: boolean;
}

interface SlotFilePaths {
  lead: string[];
  acq: string[];
  dnd: string[];
  call: string[];
}

const SLOT_PATHS_STORAGE_KEY = 'telesales_slot_file_paths';
const FS_HANDLE_DB_NAME = 'telesales_fs_handles';
const FS_HANDLE_STORE_NAME = 'handles';
const FS_HANDLE_KEY = 'root_directory';

const fileRelativePathMap = new WeakMap<File, string>();

const parseConfiguredPathEntries = (raw: string): string[] =>
  raw
    .split(/[\n,;]+/)
    .map(s => s.trim().replace(/^["']+|["']+$/g, ''))
    .filter(Boolean);

const normalizeSlotPathList = (val: unknown): string[] => {
  if (Array.isArray(val)) {
    const cleaned = val.map(v => (typeof v === 'string' ? v : ''));
    return cleaned.length > 0 ? cleaned : [''];
  }
  if (typeof val === 'string') {
    const parsed = parseConfiguredPathEntries(val);
    return parsed.length > 0 ? parsed : [''];
  }
  return [''];
};

const DEFAULT_SLOT_FILE_PATHS: SlotFilePaths = {
  lead: [''],
  acq: [''],
  dnd: [''],
  call: [''],
};

const hydrateSlotFilePaths = (): SlotFilePaths => {
  try {
    const saved = localStorage.getItem(SLOT_PATHS_STORAGE_KEY);
    if (saved) {
      const parsed = JSON.parse(saved) as Partial<Record<UploadSlot, unknown>>;
      return {
        lead: normalizeSlotPathList(parsed.lead),
        acq: normalizeSlotPathList(parsed.acq),
        dnd: normalizeSlotPathList(parsed.dnd),
        call: normalizeSlotPathList(parsed.call),
      };
    }
  } catch { /* fallback */ }
  return {
    lead: [...DEFAULT_SLOT_FILE_PATHS.lead],
    acq: [...DEFAULT_SLOT_FILE_PATHS.acq],
    dnd: [...DEFAULT_SLOT_FILE_PATHS.dnd],
    call: [...DEFAULT_SLOT_FILE_PATHS.call],
  };
};

const openFsHandleDb = (): Promise<IDBDatabase | null> =>
  new Promise((resolve) => {
    try {
      if (typeof indexedDB === 'undefined') {
        resolve(null);
        return;
      }
      const req = indexedDB.open(FS_HANDLE_DB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(FS_HANDLE_STORE_NAME)) {
          db.createObjectStore(FS_HANDLE_STORE_NAME);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });

const saveDirectoryHandleToIdb = async (handle: any): Promise<void> => {
  const db = await openFsHandleDb();
  if (!db) return;
  await new Promise<void>((resolve) => {
    try {
      const tx = db.transaction(FS_HANDLE_STORE_NAME, 'readwrite');
      tx.objectStore(FS_HANDLE_STORE_NAME).put(handle, FS_HANDLE_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    } catch {
      resolve();
    }
  });
};

const loadDirectoryHandleFromIdb = async (): Promise<any | null> => {
  const db = await openFsHandleDb();
  if (!db) return null;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(FS_HANDLE_STORE_NAME, 'readonly');
      const req = tx.objectStore(FS_HANDLE_STORE_NAME).get(FS_HANDLE_KEY);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
};

const DEFAULT_MAPPING_RULES: MappingRule[] = [
  { id: '1', keyword: 'kam tagged customer list', status: 'KAM Tagged Customer', priority: 1 },
  { id: '2', keyword: 'metabase dnd list', status: 'Metabase DND', priority: 2 },
  { id: '3', keyword: 'manual exclude list', status: 'Manual Exclude List', priority: 3 },
  { id: '4', keyword: 'recent_ordered_customer', status: 'Recent Ordered Customer', priority: 4 },
  { id: '5', keyword: 'extra_dnd_list_lead', status: 'Extra DND List Lead', priority: 5 },
  { id: '6', keyword: 'partner ordered customer list', status: 'Ordered Customer', priority: 6 },
];

const MS_PER_DAY = 86400000;

const formatYMD = (y: number, m: number, d: number): string =>
  `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;

const getTodayYMD = (): string => {
  const now = new Date();
  return formatYMD(now.getFullYear(), now.getMonth() + 1, now.getDate());
};

const ymdToUTC = (ymd: string): number => {
  const parts = ymd.split('-');
  return Date.UTC(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
};

const shiftYMD = (ymd: string, deltaDays: number): string => {
  const dt = new Date(ymdToUTC(ymd) + deltaDays * MS_PER_DAY);
  return formatYMD(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
};

const createDefaultSegments = (todayYMD: string): CohortSegmentConfig[] => {
  const defaultStart = shiftYMD(todayYMD, -7);
  return [
    { id: 'seg1', group: 'Acquisition', typeLabel: 'Dial', label: 'Acquisition Dial', sheet: 'Sheet1', days: 7, startDate: defaultStart, endDate: todayYMD, useCustomDates: false },
    { id: 'seg2', group: 'Acquisition', typeLabel: 'Answer', label: 'Acquisition Ans', sheet: 'Sheet2', days: 7, startDate: defaultStart, endDate: todayYMD, useCustomDates: false },
    { id: 'seg3', group: 'Retention', typeLabel: 'Dial', label: 'Retention Dial', sheet: 'Sheet1', days: 7, startDate: defaultStart, endDate: todayYMD, useCustomDates: false },
    { id: 'seg4', group: 'Retention', typeLabel: 'Answer', label: 'Retention Ans', sheet: 'Sheet2', days: 7, startDate: defaultStart, endDate: todayYMD, useCustomDates: false },
  ];
};

const hydrateSegmentsFromStorage = (today: string): CohortSegmentConfig[] => {
  const defaults = createDefaultSegments(today);
  const saved = localStorage.getItem('ts_cohort_submitted_segments');
  if (saved) {
    try {
      const parsed = JSON.parse(saved) as Partial<CohortSegmentConfig>[];
      if (Array.isArray(parsed) && parsed.length === 4) {
        return defaults.map((def, idx) => {
          const item = parsed.find(p => p.id === def.id) || parsed[idx];
          if (!item) return def;
          const days = typeof item.days === 'number' && Number.isFinite(item.days) ? Math.max(0, item.days) : def.days;
          const hasValidDates =
            typeof item.startDate === 'string' &&
            /^\d{4}-\d{2}-\d{2}$/.test(item.startDate) &&
            typeof item.endDate === 'string' &&
            /^\d{4}-\d{2}-\d{2}$/.test(item.endDate);
          const useCustomDates = Boolean(item.useCustomDates) && hasValidDates;
          return {
            ...def,
            days,
            useCustomDates,
            startDate: useCustomDates ? item.startDate! : shiftYMD(today, -days),
            endDate: useCustomDates ? item.endDate! : today,
          };
        });
      }
    } catch { /* fallback */ }
  }
  return defaults;
};

const MONTH_MAP: Record<string, number> = {
  jan: 1, january: 1,
  feb: 2, february: 2,
  mar: 3, march: 3,
  apr: 4, april: 4,
  may: 5,
  jun: 6, june: 6,
  jul: 7, july: 7,
  aug: 8, august: 8,
  sep: 9, sept: 9, september: 9,
  oct: 10, october: 10,
  nov: 11, november: 11,
  dec: 12, december: 12,
};

const FULL_MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];

const formatYMDToDDMMMMYYYY = (ymd: string): string => {
  const parts = ymd.split('-');
  if (parts.length !== 3) return ymd;
  const [y, m, d] = parts;
  const monthIdx = Number(m) - 1;
  const monthName = FULL_MONTH_NAMES[monthIdx] || m;
  return `${d.padStart(2, '0')}-${monthName}-${y}`;
};

const DEFAULT_BASE_FOLDER = 'H:\\My Drive\\Python\\Telesales_Lead';
const DEFAULT_TARGET_DATE_YMD = '2026-12-02';
const DEFAULT_MANUAL_EXCLUDE_URL =
  'https://docs.google.com/spreadsheets/d/1CHppcj1IU6oI2H35_P74GmJMag70e85lx3mYatAXpUE/export?format=csv';
const PATH_CONFIG_STORAGE_KEY = 'telesales_path_mapping_config_v1';

type SegmentGroupId =
  | 'main_cohort'
  | 'system_exclude'
  | 'called_customers';

type SegmentLocalKey =
  | 'main_cohort'
  | 'metabase_DND'
  | 'kam'
  | 'recent_ordered_customer'
  | 'manual_exclude_xlsx'
  | 'ordered_customer'
  | 'previous_month';

interface PathMappingConfig {
  baseFolder: string;
  targetDateYMD: string;
  overrides: Partial<Record<SegmentLocalKey, string>>;
  manualExcludeUrl: string;
}

interface SegmentLocalSpec {
  key: SegmentLocalKey;
  variableName: string;
  segmentId: SegmentGroupId;
  segmentNumber: 1 | 2 | 3;
  segmentLabel: string;
  slot: UploadSlot;
  label: string;
  typeTag: 'XLSX' | 'CSV';
  sheetHint?: string;
  subfolder?: string;
  getFileName: (targetDateYMD: string) => string;
  getDefaultPath: (baseFolder: string, targetDateYMD: string) => string;
  readPrefix: string;
}

const SEGMENT_GROUP_META: Array<{
  id: SegmentGroupId;
  number: 1 | 2 | 3;
  pillTitle: string;
  modalTitle: string;
  totalPaths: number;
  description: string;
}> = [
  {
    id: 'main_cohort',
    number: 1,
    pillTitle: 'Main Cohort',
    modalTitle: 'Main Cohort',
    totalPaths: 1,
    description: 'Dynamic Main Cohort workbook resolved by Base Folder & Target Date.',
  },
  {
    id: 'system_exclude',
    number: 2,
    pillTitle: 'Exclude File',
    modalTitle: 'Exclude File',
    totalPaths: 6,
    description: '5 local exclude files plus 1 fixed/editable Auto Google Sheet CSV source.',
  },
  {
    id: 'called_customers',
    number: 3,
    pillTitle: 'Telesales Called Customers File',
    modalTitle: 'Telesales Called Customers File',
    totalPaths: 1,
    description: 'Call history workbook containing Sheet1 (Dialed) and Sheet2 (Answered).',
  },
];

const trimTrailingPathSep = (p: string): string => p.trim().replace(/[\\/]+$/, '');

const resolveMainCohortPath = (baseFolder: string, targetDateYMD: string): string => {
  const cleanBase = trimTrailingPathSep(baseFolder || DEFAULT_BASE_FOLDER);
  const formattedDate = formatYMDToDDMMMMYYYY(targetDateYMD);
  return `${cleanBase}\\Output_All_File\\Main Cohort On (${formattedDate}).xlsx`;
};

const resolveFolderSubPath = (baseFolder: string, relativePath: string): string => {
  const cleanBase = trimTrailingPathSep(baseFolder || DEFAULT_BASE_FOLDER);
  return `${cleanBase}/${relativePath}`;
};

const SEGMENT_LOCAL_SPECS: SegmentLocalSpec[] = [
  // Main Cohort (1 path)
  {
    key: 'main_cohort',
    variableName: 'Main Cohort',
    segmentId: 'main_cohort',
    segmentNumber: 1,
    segmentLabel: 'Main Cohort',
    slot: 'lead',
    label: 'Main Cohort',
    typeTag: 'XLSX',
    subfolder: 'Output_All_File',
    getFileName: (targetDateYMD: string) => `Main Cohort On (${formatYMDToDDMMMMYYYY(targetDateYMD)}).xlsx`,
    getDefaultPath: (baseFolder: string, targetDateYMD: string) => resolveMainCohortPath(baseFolder, targetDateYMD),
    readPrefix: 'pd.read_excel',
  },
  // Exclude File (5 local + 1 auto Google Sheet = 6 paths)
  {
    key: 'metabase_DND',
    variableName: 'metabase_DND',
    segmentId: 'system_exclude',
    segmentNumber: 2,
    segmentLabel: 'Exclude File',
    slot: 'dnd',
    label: 'metabase_DND',
    typeTag: 'XLSX',
    getFileName: () => 'metabase dnd list.xlsx',
    getDefaultPath: (baseFolder: string) => resolveFolderSubPath(baseFolder, 'metabase dnd list.xlsx'),
    readPrefix: 'pd.read_excel',
  },
  {
    key: 'kam',
    variableName: 'kam',
    segmentId: 'system_exclude',
    segmentNumber: 2,
    segmentLabel: 'Exclude File',
    slot: 'dnd',
    label: 'kam',
    typeTag: 'XLSX',
    getFileName: () => 'KAM Tagged Customer List.xlsx',
    getDefaultPath: (baseFolder: string) => resolveFolderSubPath(baseFolder, 'KAM Tagged Customer List.xlsx'),
    readPrefix: 'pd.read_excel',
  },
  {
    key: 'recent_ordered_customer',
    variableName: 'recent_ordered_customer',
    segmentId: 'system_exclude',
    segmentNumber: 2,
    segmentLabel: 'Exclude File',
    slot: 'dnd',
    label: 'recent_ordered_customer',
    typeTag: 'XLSX',
    getFileName: () => 'recent_ordered_customer.xlsx',
    getDefaultPath: (baseFolder: string) => resolveFolderSubPath(baseFolder, 'recent_ordered_customer.xlsx'),
    readPrefix: 'pd.read_excel',
  },
  {
    key: 'manual_exclude_xlsx',
    variableName: 'manual_exclude_xlsx',
    segmentId: 'system_exclude',
    segmentNumber: 2,
    segmentLabel: 'Exclude File',
    slot: 'dnd',
    label: 'manual_exclude_xlsx',
    typeTag: 'XLSX',
    getFileName: () => 'Manual Exclude list.xlsx',
    getDefaultPath: (baseFolder: string) => resolveFolderSubPath(baseFolder, 'Manual Exclude list.xlsx'),
    readPrefix: 'pd.read_excel',
  },
  {
    key: 'ordered_customer',
    variableName: 'ordered_customer',
    segmentId: 'system_exclude',
    segmentNumber: 2,
    segmentLabel: 'Exclude File',
    slot: 'dnd',
    label: 'ordered_customer',
    typeTag: 'XLSX',
    getFileName: () => 'Partner Ordered Customer list.xlsx',
    getDefaultPath: (baseFolder: string) => resolveFolderSubPath(baseFolder, 'Partner Ordered Customer list.xlsx'),
    readPrefix: 'pd.read_excel',
  },
  // Telesales Called Customers File (1 path)
  {
    key: 'previous_month',
    variableName: 'Call_Details_For_TS_Cohort',
    segmentId: 'called_customers',
    segmentNumber: 3,
    segmentLabel: 'Telesales Called Customers File',
    slot: 'call',
    label: 'Call_Details_For_TS_Cohort',
    typeTag: 'XLSX',
    sheetHint: 'Sheet1 = Dialed | Sheet2 = Answered',
    subfolder: 'Extra_File',
    getFileName: () => 'Call_Details_For_TS_Cohort.xlsx',
    getDefaultPath: (baseFolder: string) => resolveFolderSubPath(baseFolder, 'Extra_File/Call_Details_For_TS_Cohort.xlsx'),
    readPrefix: 'pd.read_excel',
  },
];

const hydratePathConfig = (fallbackDateYMD: string): PathMappingConfig => {
  try {
    const raw = localStorage.getItem(PATH_CONFIG_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<PathMappingConfig>;
      const validDate =
        typeof parsed.targetDateYMD === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(parsed.targetDateYMD)
          ? parsed.targetDateYMD
          : fallbackDateYMD;
      return {
        baseFolder: typeof parsed.baseFolder === 'string' && parsed.baseFolder.trim()
          ? parsed.baseFolder
          : DEFAULT_BASE_FOLDER,
        targetDateYMD: validDate,
        overrides: parsed.overrides && typeof parsed.overrides === 'object' ? parsed.overrides : {},
        manualExcludeUrl:
          typeof parsed.manualExcludeUrl === 'string' && parsed.manualExcludeUrl.trim()
            ? parsed.manualExcludeUrl
            : DEFAULT_MANUAL_EXCLUDE_URL,
      };
    }
  } catch { /* fallback */ }
  return {
    baseFolder: DEFAULT_BASE_FOLDER,
    targetDateYMD: fallbackDateYMD,
    overrides: {},
    manualExcludeUrl: DEFAULT_MANUAL_EXCLUDE_URL,
  };
};

const isValidHttpUrl = (val: string): boolean => {
  const trimmed = val.trim();
  if (!trimmed) return false;
  try {
    const parsed = new URL(trimmed);
    return parsed.protocol === 'http:' || parsed.protocol === 'https:';
  } catch {
    return false;
  }
};

const resolveGoogleSheetCsvUrls = (rawUrl: string): string[] => {
  const trimmed = rawUrl.trim();
  if (!trimmed) return [];
  const candidates: string[] = [];

  const pubMatch = trimmed.match(/^(https:\/\/docs\.google\.com\/spreadsheets\/d\/e\/[^/?#]+)\//i);
  if (pubMatch) {
    if (/output=csv/i.test(trimmed)) {
      candidates.push(trimmed);
    } else {
      candidates.push(`${pubMatch[1]}/pub?output=csv`);
      candidates.push(trimmed);
    }
    return Array.from(new Set(candidates));
  }

  const sheetIdMatch = trimmed.match(/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/i);
  if (sheetIdMatch) {
    const sheetId = sheetIdMatch[1];
    const gidMatch = trimmed.match(/[?&#]gid=(\d+)/i);
    const gidParam = gidMatch ? `&gid=${gidMatch[1]}` : '';
    if (/format=csv|tqx=out:csv|output=csv/i.test(trimmed)) {
      candidates.push(trimmed);
    }
    candidates.push(`https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv${gidParam}`);
    candidates.push(`https://docs.google.com/spreadsheets/d/${sheetId}/export?format=csv${gidParam}`);
    return Array.from(new Set(candidates));
  }

  candidates.push(trimmed);
  return candidates;
};

const extractFileNameFromPath = (pathStr: string): string => {
  const normalized = pathStr.trim().replace(/\\/g, '/');
  const idx = normalized.lastIndexOf('/');
  return (idx >= 0 ? normalized.slice(idx + 1) : normalized).trim();
};

const formatFileSize = (bytes?: number): string => {
  if (!bytes || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
};

interface QueueRowProgress {
  status: 'idle' | 'processing' | 'done' | 'error' | 'cancelled';
  pct: number;
  doneRatio: number;
  totalRatio: number;
  detail?: string;
}

interface LiveQueueRowState {
  status: QueueRowProgress['status'];
  targetPct: number;
  displayPct: number;
  doneRatio: number;
  totalRatio: number;
  detail: string;
}

interface ActiveProcessBanner {
  isRunning: boolean;
  activeLabel: string;
  stageText: string;
  completedCount: number;
  totalCount: number;
  overallPct: number;
  elapsedMs: number;
}

const DND_LIST_KEYS = [
  'kam',
  'metabase_DND',
  'manual_exclude_xlsx',
  'manual_exclude',
  'recent_ordered_customer',
  'extra_dnd_list_lead',
  'out_of_area',
  'ordered_customer',
  'never_ans_list',
  'acquisition_dial',
  'acquisition_ans',
  'retention_dial',
  'retention_ans',
] as const;

const LEAD_MSISDN_LIST_KEYS = [
  'main_cohort',
  'second_main_sbu',
  'new_reg',
  'internal_cold',
  'external_cold',
  'plus_45',
  'ib_call',
  'info_call',
] as const;

const DND_MAPPING_TARGETS = [
  'retention_lead',
  'main_cohort',
  'second_main_sbu',
  'new_reg',
  'internal_cold',
  'external_cold',
  'plus_45',
  'ib_call',
  'info_call',
] as const;

type DndMappingTargetKey = (typeof DND_MAPPING_TARGETS)[number];

interface DndMappingRule {
  dndLists: string[];
  leadLists: string[];
}

type DndMappingConfig = Record<DndMappingTargetKey, DndMappingRule>;

const DND_MAPPING_STORAGE_KEY = 'telesales_dnd_mapping_v1';

const DEFAULT_DND_MAPPING_CONFIG: DndMappingConfig = {
  retention_lead: {
    dndLists: [
      'kam',
      'metabase_DND',
      'manual_exclude_xlsx',
      'manual_exclude',
      'recent_ordered_customer',
      'retention_dial',
      'retention_ans',
    ],
    leadLists: [],
  },
  main_cohort: {
    dndLists: [
      'kam',
      'metabase_DND',
      'manual_exclude_xlsx',
      'manual_exclude',
      'recent_ordered_customer',
      'extra_dnd_list_lead',
      'ordered_customer',
      'acquisition_dial',
      'acquisition_ans',
      'retention_dial',
      'retention_ans',
    ],
    leadLists: [],
  },
  second_main_sbu: {
    dndLists: [
      'kam',
      'metabase_DND',
      'manual_exclude_xlsx',
      'manual_exclude',
      'recent_ordered_customer',
      'retention_dial',
      'retention_ans',
    ],
    leadLists: [],
  },
  new_reg: {
    dndLists: [
      'kam',
      'metabase_DND',
      'manual_exclude_xlsx',
      'manual_exclude',
      'recent_ordered_customer',
      'extra_dnd_list_lead',
      'ordered_customer',
      'acquisition_dial',
      'acquisition_ans',
    ],
    leadLists: [],
  },
  internal_cold: {
    dndLists: [
      'kam',
      'metabase_DND',
      'manual_exclude_xlsx',
      'manual_exclude',
      'recent_ordered_customer',
      'extra_dnd_list_lead',
      'ordered_customer',
      'acquisition_dial',
      'acquisition_ans',
    ],
    leadLists: [],
  },
  external_cold: {
    dndLists: [
      'kam',
      'metabase_DND',
      'manual_exclude_xlsx',
      'manual_exclude',
      'recent_ordered_customer',
      'extra_dnd_list_lead',
      'ordered_customer',
      'acquisition_dial',
      'acquisition_ans',
    ],
    leadLists: [],
  },
  plus_45: {
    dndLists: [
      'kam',
      'metabase_DND',
      'manual_exclude_xlsx',
      'manual_exclude',
      'recent_ordered_customer',
      'extra_dnd_list_lead',
      'ordered_customer',
      'acquisition_dial',
      'acquisition_ans',
    ],
    leadLists: [],
  },
  ib_call: {
    dndLists: [
      'kam',
      'metabase_DND',
      'manual_exclude_xlsx',
      'manual_exclude',
      'recent_ordered_customer',
      'extra_dnd_list_lead',
      'ordered_customer',
      'acquisition_dial',
      'acquisition_ans',
    ],
    leadLists: [],
  },
  info_call: {
    dndLists: [
      'kam',
      'metabase_DND',
      'manual_exclude_xlsx',
      'manual_exclude',
      'recent_ordered_customer',
      'extra_dnd_list_lead',
      'ordered_customer',
      'acquisition_dial',
      'acquisition_ans',
    ],
    leadLists: [],
  },
};

const cloneDefaultDndMappingConfig = (): DndMappingConfig => ({
  retention_lead: { dndLists: [...DEFAULT_DND_MAPPING_CONFIG.retention_lead.dndLists], leadLists: [...DEFAULT_DND_MAPPING_CONFIG.retention_lead.leadLists] },
  main_cohort: { dndLists: [...DEFAULT_DND_MAPPING_CONFIG.main_cohort.dndLists], leadLists: [...DEFAULT_DND_MAPPING_CONFIG.main_cohort.leadLists] },
  second_main_sbu: { dndLists: [...DEFAULT_DND_MAPPING_CONFIG.second_main_sbu.dndLists], leadLists: [...DEFAULT_DND_MAPPING_CONFIG.second_main_sbu.leadLists] },
  new_reg: { dndLists: [...DEFAULT_DND_MAPPING_CONFIG.new_reg.dndLists], leadLists: [...DEFAULT_DND_MAPPING_CONFIG.new_reg.leadLists] },
  internal_cold: { dndLists: [...DEFAULT_DND_MAPPING_CONFIG.internal_cold.dndLists], leadLists: [...DEFAULT_DND_MAPPING_CONFIG.internal_cold.leadLists] },
  external_cold: { dndLists: [...DEFAULT_DND_MAPPING_CONFIG.external_cold.dndLists], leadLists: [...DEFAULT_DND_MAPPING_CONFIG.external_cold.leadLists] },
  plus_45: { dndLists: [...DEFAULT_DND_MAPPING_CONFIG.plus_45.dndLists], leadLists: [...DEFAULT_DND_MAPPING_CONFIG.plus_45.leadLists] },
  ib_call: { dndLists: [...DEFAULT_DND_MAPPING_CONFIG.ib_call.dndLists], leadLists: [...DEFAULT_DND_MAPPING_CONFIG.ib_call.leadLists] },
  info_call: { dndLists: [...DEFAULT_DND_MAPPING_CONFIG.info_call.dndLists], leadLists: [...DEFAULT_DND_MAPPING_CONFIG.info_call.leadLists] },
});

const hydrateDndMappingConfig = (): DndMappingConfig => {
  const defaults = cloneDefaultDndMappingConfig();
  try {
    const raw = localStorage.getItem(DND_MAPPING_STORAGE_KEY);
    if (!raw) return defaults;
    const parsed = JSON.parse(raw) as Partial<Record<DndMappingTargetKey, Partial<DndMappingRule>>>;
    for (const target of DND_MAPPING_TARGETS) {
      const entry = parsed?.[target];
      if (entry && typeof entry === 'object') {
        defaults[target] = {
          dndLists: Array.isArray(entry.dndLists) ? entry.dndLists.filter((v): v is string => typeof v === 'string') : defaults[target].dndLists,
          leadLists: Array.isArray(entry.leadLists) ? entry.leadLists.filter((v): v is string => typeof v === 'string') : defaults[target].leadLists,
        };
      }
    }
  } catch { /* fallback */ }
  return defaults;
};

export default function App() {
  const [mappingRules, setMappingRules] = useState<MappingRule[]>(() => {
    const saved = localStorage.getItem('msisdn_mapping_rules');
    if (saved) {
      try {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed)) {
          const hasPartnerOrdered = parsed.some(
            (r: MappingRule) => r.keyword?.toLowerCase() === 'partner ordered customer list' && r.status === 'Ordered Customer'
          );
          if (hasPartnerOrdered) {
            return parsed.filter(
              (r: MappingRule) => !(r.keyword?.toLowerCase() === 'ordered_customer' && r.status === 'Ordered Customer')
            );
          }
          return parsed;
        }
      } catch { /* fallback */ }
    }
    return DEFAULT_MAPPING_RULES;
  });

  const [showMappingModal, setShowMappingModal] = useState<boolean>(false);
  const [showRemovedRowsModal, setShowRemovedRowsModal] = useState<boolean>(false);
  const [mappingModalTab, setMappingModalTab] = useState<'segments' | 'rules' | 'dndMapping'>('segments');
  const [dndMappingConfig, setDndMappingConfig] = useState<DndMappingConfig>(() => hydrateDndMappingConfig());
  const [activeDndMappingTarget, setActiveDndMappingTarget] = useState<DndMappingTargetKey>('retention_lead');
  const [dndMappingDraft, setDndMappingDraft] = useState<DndMappingRule>(() => ({
    dndLists: [...hydrateDndMappingConfig().retention_lead.dndLists],
    leadLists: [...hydrateDndMappingConfig().retention_lead.leadLists],
  }));
  const [dndMappingSavedFeedback, setDndMappingSavedFeedback] = useState<boolean>(false);
  const [modalSegmentFocus, setModalSegmentFocus] = useState<SegmentGroupId | 'all'>('all');
  const [showExportDropdown, setShowExportDropdown] = useState<boolean>(false);
  const [newKeyword, setNewKeyword] = useState<string>('');
  const [newStatus, setNewStatus] = useState<string>('');
  const [newPriority, setNewPriority] = useState<number>(7);

  const [activeStep, setActiveStep] = useState<1 | 2>(1);
  const [hasSubmitted, setHasSubmitted] = useState<boolean>(false);
  const [hasCalculatedFilters, setHasCalculatedFilters] = useState<boolean>(false);

  const [todayYMD, setTodayYMD] = useState<string>(() => getTodayYMD());
  const [pathConfig, setPathConfig] = useState<PathMappingConfig>(() => hydratePathConfig(DEFAULT_TARGET_DATE_YMD));
  const [manualOverrideFiles, setManualOverrideFiles] = useState<Partial<Record<SegmentLocalKey, File>>>({});
  const [gsheetFetchState, setGsheetFetchState] = useState<{
    status: 'idle' | 'fetching' | 'loaded' | 'error';
    fileName?: string;
    message?: string;
  }>({ status: 'idle' });

  const [slotFilePaths, setSlotFilePaths] = useState<SlotFilePaths>(() => hydrateSlotFilePaths());
  const [cachedFolderFiles, setCachedFolderFiles] = useState<File[]>([]);
  const [cachedFolderRootName, setCachedFolderRootName] = useState<string>('');
  const [folderScanMeta, setFolderScanMeta] = useState<{ totalFiles: number; durationMs: number; rootName: string } | null>(null);
  const [isLoadingFromPath, setIsLoadingFromPath] = useState<UploadSlot | 'all' | 'base' | null>(null);
  const [isQueueProcessing, setIsQueueProcessing] = useState<boolean>(false);
  const [queueProgressMap, setQueueProgressMap] = useState<Record<string, QueueRowProgress>>({});
  const [activeProcessBanner, setActiveProcessBanner] = useState<ActiveProcessBanner | null>(null);

  const [uploadedFilesMap, setUploadedFilesMap] = useState<Map<string, StoredFile>>(new Map());
  const [pendingSlotFiles, setPendingSlotFiles] = useState<Record<UploadSlot, File[]>>({
    lead: [],
    acq: [],
    dnd: [],
    call: [],
  });

  useEffect(() => {
    const checkDateRollover = () => {
      const current = getTodayYMD();
      setTodayYMD(prev => (prev !== current ? current : prev));
    };
    const interval = setInterval(checkDateRollover, 30000);
    window.addEventListener('focus', checkDateRollover);
    return () => {
      clearInterval(interval);
      window.removeEventListener('focus', checkDateRollover);
    };
  }, []);

  const [cohortSegments, setCohortSegments] = useState<CohortSegmentConfig[]>(() =>
    hydrateSegmentsFromStorage(getTodayYMD())
  );

  const [submittedCohortSegments, setSubmittedCohortSegments] = useState<CohortSegmentConfig[]>(() =>
    hydrateSegmentsFromStorage(getTodayYMD())
  );

  // Sync non-custom date ranges automatically when calendar day changes
  useEffect(() => {
    setCohortSegments(prev =>
      prev.map(seg =>
        seg.useCustomDates
          ? seg
          : { ...seg, startDate: shiftYMD(todayYMD, -Math.max(0, seg.days)), endDate: todayYMD }
      )
    );
    setSubmittedCohortSegments(prev =>
      prev.map(seg =>
        seg.useCustomDates
          ? seg
          : { ...seg, startDate: shiftYMD(todayYMD, -Math.max(0, seg.days)), endDate: todayYMD }
      )
    );
  }, [todayYMD]);

  const [activePreviewTab, setActivePreviewTab] = useState<'main' | 'cohort' | 'dndTab' | 'mainCohort' | 'sbuSummary' | 'acqLeads' | 'uploadedFiles'>('main');
  const [segmentFilter, setSegmentFilter] = useState<string>('ALL');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [rowsPerPage] = useState<number>(25);

  interface PreviewModalTarget {
    title: string;
    slotLabel: string;
    file?: File;
    stored?: StoredFile;
    sizeBytes?: number;
  }
  const [previewModalTarget, setPreviewModalTarget] = useState<PreviewModalTarget | null>(null);
  const [selectedRawPreviewKey, setSelectedRawPreviewKey] = useState<string>('');
  const [previewState, setPreviewState] = useState<{
    loading: boolean;
    error: string | null;
    sheetNames: string[];
    activeSheetName: string;
    rows: string[][];
    maxCols: number;
    truncated: boolean;
  }>({
    loading: false,
    error: null,
    sheetNames: [],
    activeSheetName: '',
    rows: [],
    maxCols: 0,
    truncated: false,
  });
  const previewReqIdRef = useRef<number>(0);

  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [loadingProgress, setLoadingProgress] = useState<string>('');
  const [uploadProgress, setUploadProgress] = useState<number | null>(null);
  const [isCalculating, setIsCalculating] = useState<boolean>(false);
  const [calcProgress, setCalcProgress] = useState<number>(0);
  const [calcStatus, setCalcStatus] = useState<string>('');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [noticeMsg, setNoticeMsg] = useState<{ type: 'info' | 'warning' | 'success'; text: string } | null>(null);

  const leadInputRef = useRef<HTMLInputElement>(null);
  const dndInputRef = useRef<HTMLInputElement>(null);
  const callInputRef = useRef<HTMLInputElement>(null);
  const folderInputRef = useRef<HTMLInputElement>(null);
  const folderTargetSlotRef = useRef<UploadSlot | 'all' | 'base'>('all');
  const rowBrowseInputRef = useRef<HTMLInputElement>(null);
  const rowBrowseKeyRef = useRef<SegmentLocalKey | null>(null);
  const exportMenuRef = useRef<HTMLDivElement>(null);
  const queueCancelRequestedRef = useRef<boolean>(false);
  const queueAbortControllerRef = useRef<AbortController | null>(null);
  const queueRafIdRef = useRef<number | null>(null);
  const liveQueueStateRef = useRef<{
    active: boolean;
    startedAt: number;
    totalCount: number;
    activeItemId: string | null;
    activeLabel: string;
    stageText: string;
    completedCount: number;
    itemOrder: string[];
    rows: Record<string, LiveQueueRowState>;
  } | null>(null);

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (exportMenuRef.current && !exportMenuRef.current.contains(event.target as Node)) {
        setShowExportDropdown(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
      if (queueRafIdRef.current !== null) {
        window.cancelAnimationFrame(queueRafIdRef.current);
        queueRafIdRef.current = null;
      }
      if (queueAbortControllerRef.current) {
        queueAbortControllerRef.current.abort();
        queueAbortControllerRef.current = null;
      }
    };
  }, []);

  useEffect(() => {
    localStorage.setItem('msisdn_mapping_rules', JSON.stringify(mappingRules));
  }, [mappingRules]);

  useEffect(() => {
    localStorage.setItem(SLOT_PATHS_STORAGE_KEY, JSON.stringify(slotFilePaths));
  }, [slotFilePaths]);

  useEffect(() => {
    try {
      localStorage.setItem(PATH_CONFIG_STORAGE_KEY, JSON.stringify(pathConfig));
    } catch { /* ignore storage quota */ }
  }, [pathConfig]);

  useEffect(() => {
    try {
      localStorage.setItem(DND_MAPPING_STORAGE_KEY, JSON.stringify(dndMappingConfig));
    } catch { /* ignore storage quota */ }
  }, [dndMappingConfig]);

  useEffect(() => {
    const rule = dndMappingConfig[activeDndMappingTarget];
    if (rule) {
      setDndMappingDraft({
        dndLists: [...rule.dndLists],
        leadLists: [...rule.leadLists],
      });
    }
    setDndMappingSavedFeedback(false);
  }, [activeDndMappingTarget, dndMappingConfig, showMappingModal]);

  // Keep slotFilePaths in sync with resolved 3-segment paths
  useEffect(() => {
    const getEff = (key: SegmentLocalKey): string => {
      const spec = SEGMENT_LOCAL_SPECS.find(s => s.key === key)!;
      return pathConfig.overrides[key]?.trim() || spec.getDefaultPath(pathConfig.baseFolder, pathConfig.targetDateYMD);
    };

    const nextLead = [getEff('main_cohort')];
    const nextAcq: string[] = [];
    const nextDnd = SEGMENT_LOCAL_SPECS.filter(s => s.slot === 'dnd').map(s => getEff(s.key));
    if (pathConfig.manualExcludeUrl.trim()) {
      nextDnd.push(pathConfig.manualExcludeUrl.trim());
    }
    const nextCall = [getEff('previous_month')];

    setSlotFilePaths(prev => {
      const sameArr = (a: string[], b: string[]) => a.length === b.length && a.every((v, i) => v === b[i]);
      if (
        sameArr(prev.lead, nextLead) &&
        sameArr(prev.acq, nextAcq) &&
        sameArr(prev.dnd, nextDnd) &&
        sameArr(prev.call, nextCall)
      ) {
        return prev;
      }
      return {
        lead: nextLead,
        acq: nextAcq,
        dnd: nextDnd,
        call: nextCall,
      };
    });
  }, [pathConfig]);

  // Silently re-scan persisted directory handle on mount if read permission is already granted
  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const savedHandle = await loadDirectoryHandleFromIdb();
        if (!savedHandle || typeof savedHandle.queryPermission !== 'function') return;
        const perm = await savedHandle.queryPermission({ mode: 'read' });
        if (perm === 'granted' && !cancelled) {
          const scanned = await scanDirectoryHandleFiles(savedHandle);
          if (!cancelled) {
            setCachedFolderFiles(scanned.files);
            setCachedFolderRootName(scanned.rootName);
            setFolderScanMeta({
              totalFiles: scanned.totalFiles,
              durationMs: scanned.durationMs,
              rootName: scanned.rootName,
            });
          }
        }
      } catch { /* ignore */ }
    })();
    return () => { cancelled = true; };
  }, []);

  const persistSlotPaths = (updated: SlotFilePaths) => {
    try {
      localStorage.setItem(SLOT_PATHS_STORAGE_KEY, JSON.stringify(updated));
    } catch { /* ignore storage quota */ }
  };

  const updateSlotFilePathAt = (slot: UploadSlot, index: number, nextValue: string) => {
    setSlotFilePaths(prev => {
      const nextList = [...prev[slot]];
      if (nextValue.includes('\n')) {
        const lines = nextValue
          .split(/\r?\n/)
          .map(s => s.trim())
          .filter(Boolean);
        if (lines.length > 0) {
          nextList.splice(index, 1, ...lines);
        } else {
          nextList[index] = '';
        }
      } else {
        nextList[index] = nextValue;
      }
      const updated: SlotFilePaths = { ...prev, [slot]: nextList.length > 0 ? nextList : [''] };
      persistSlotPaths(updated);
      return updated;
    });
  };

  const addSlotFilePath = (slot: UploadSlot) => {
    setSlotFilePaths(prev => {
      const updated: SlotFilePaths = { ...prev, [slot]: [...prev[slot], ''] };
      persistSlotPaths(updated);
      return updated;
    });
  };

  const removeSlotFilePathAt = (slot: UploadSlot, index: number) => {
    setSlotFilePaths(prev => {
      const filtered = prev[slot].filter((_, idx) => idx !== index);
      const updated: SlotFilePaths = { ...prev, [slot]: filtered.length > 0 ? filtered : [''] };
      persistSlotPaths(updated);
      return updated;
    });
  };

  const resetSlotFilePaths = () => {
    const resetVal: SlotFilePaths = {
      lead: [...DEFAULT_SLOT_FILE_PATHS.lead],
      acq: [...DEFAULT_SLOT_FILE_PATHS.acq],
      dnd: [...DEFAULT_SLOT_FILE_PATHS.dnd],
      call: [...DEFAULT_SLOT_FILE_PATHS.call],
    };
    setSlotFilePaths(resetVal);
    persistSlotPaths(resetVal);
  };

  const resetMappingRules = () => {
    setMappingRules(DEFAULT_MAPPING_RULES);
    localStorage.setItem('msisdn_mapping_rules', JSON.stringify(DEFAULT_MAPPING_RULES));
  };

  const handleAddRule = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newKeyword.trim() || !newStatus.trim()) return;
    const newRule: MappingRule = {
      id: Date.now().toString(),
      keyword: newKeyword.toLowerCase().trim(),
      status: newStatus.trim(),
      priority: Number(newPriority) || 6
    };
    setMappingRules([...mappingRules, newRule]);
    setNewKeyword('');
    setNewStatus('');
    setNewPriority(mappingRules.length + 2);
  };

  const deleteRule = (id: string) => {
    setMappingRules(mappingRules.filter(r => r.id !== id));
  };

  const updateRulePriority = (id: string, nextPriority: number) => {
    const safePriority = Number.isFinite(nextPriority) && nextPriority >= 1 ? Math.floor(nextPriority) : 1;
    setMappingRules(prev => prev.map(r => (r.id === id ? { ...r, priority: safePriority } : r)));
  };

  const getStatusAndPriority = (fileName: string): { status: string; priority: number } => {
    const lowerName = fileName.toLowerCase();
    const sortedRules = [...mappingRules].sort((a, b) => a.priority - b.priority);
    for (const rule of sortedRules) {
      if (lowerName.includes(rule.keyword.toLowerCase())) {
        return { status: rule.status, priority: rule.priority };
      }
    }
    if (lowerName.includes('manual_exclude') || lowerName.includes('manual exclude')) {
      return { status: 'Manual Exclude List', priority: 3 };
    }
    if (lowerName.includes('extra_dnd') || lowerName.includes('extra dnd')) {
      return { status: 'Extra DND List Lead', priority: 5 };
    }
    if (lowerName.includes('ordered_customer') || lowerName.includes('ordered customer')) {
      return { status: 'Ordered Customer', priority: 6 };
    }
    const cleanName = fileName.replace(/\.[^/.]+$/, '').replace(/[_-_]/g, ' ').trim();
    return { status: cleanName || 'Unknown', priority: 8 };
  };

  const parseExcelDateCached = (
    val: any,
    cache: Map<string | number, { ymd: string; utc: number } | null>,
    date1904 = false
  ): { ymd: string; utc: number } | null => {
    if (val === null || val === undefined || val === '') return null;

    if (typeof val === 'number') {
      const hit = cache.get(val);
      if (hit !== undefined) return hit;
      let res: { ymd: string; utc: number } | null = null;
      if (val >= 19000101 && val <= 21991231 && Number.isInteger(val)) {
        const y = Math.floor(val / 10000);
        const m = Math.floor((val % 10000) / 100);
        const d = val % 100;
        if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
          res = { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
        }
      } else {
        const serial = date1904 ? val + 1462 : val;
        const d = XLSX.SSF.parse_date_code(serial);
        if (d && d.y >= 1900 && d.m >= 1 && d.d >= 1) {
          res = { ymd: formatYMD(d.y, d.m, d.d), utc: Date.UTC(d.y, d.m - 1, d.d) };
        }
      }
      cache.set(val, res);
      return res;
    }

    if (val instanceof Date) {
      if (isNaN(val.getTime())) return null;
      const rounded = new Date(Math.round(val.getTime() / 60000) * 60000);
      const y = rounded.getFullYear();
      const m = rounded.getMonth() + 1;
      const d = rounded.getDate();
      return { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
    }

    const str = String(val).trim();
    if (!str) return null;
    const hit = cache.get(str);
    if (hit !== undefined) return hit;

    let res: { ymd: string; utc: number } | null = null;

    // 1. Compact YYYYMMDD string (e.g. "20261129")
    if (/^(19|20|21)\d{6}$/.test(str)) {
      const y = Number(str.slice(0, 4));
      const m = Number(str.slice(4, 6));
      const d = Number(str.slice(6, 8));
      if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        res = { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
      }
    }

    // 2. Excel serial string (e.g. "46355" or "46355.5")
    if (!res && /^\d{5}(\.\d+)?$/.test(str)) {
      const rawSerial = Number(str);
      if (rawSerial > 20000 && rawSerial < 90000) {
        const serial = date1904 ? rawSerial + 1462 : rawSerial;
        const d = XLSX.SSF.parse_date_code(serial);
        if (d && d.y >= 1900 && d.m >= 1 && d.d >= 1) {
          res = { ymd: formatYMD(d.y, d.m, d.d), utc: Date.UTC(d.y, d.m - 1, d.d) };
        }
      }
    }

    // 3. ISO YYYY-MM-DD or YYYY/MM/DD
    if (!res) {
      const isoMatch = str.match(/^(\d{4})[-\/\.](\d{1,2})[-\/\.](\d{1,2})(?:[T\s].*)?$/);
      if (isoMatch) {
        const y = Number(isoMatch[1]);
        const m = Number(isoMatch[2]);
        const d = Number(isoMatch[3]);
        if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
          res = { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
        }
      }
    }

    // 4. DD-MMM-YYYY / DD MMM YY
    if (!res) {
      const ddMmmYyyy = str.match(/^(\d{1,2})[-\/\.\s]([A-Za-z]{3,9})[-\/\.\s](\d{2,4})(?:[\s,T].*)?$/);
      if (ddMmmYyyy) {
        const d = Number(ddMmmYyyy[1]);
        const m = MONTH_MAP[ddMmmYyyy[2].toLowerCase()];
        const rawY = Number(ddMmmYyyy[3]);
        const y = ddMmmYyyy[3].length === 2 ? 2000 + rawY : rawY;
        if (m && d >= 1 && d <= 31) {
          res = { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
        }
      }
    }

    // 4b. MMM DD, YYYY
    if (!res) {
      const mmmDdYyyy = str.match(/^([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(\d{2,4})(?:[\s,T].*)?$/);
      if (mmmDdYyyy) {
        const m = MONTH_MAP[mmmDdYyyy[1].toLowerCase()];
        const d = Number(mmmDdYyyy[2]);
        const rawY = Number(mmmDdYyyy[3]);
        const y = mmmDdYyyy[3].length === 2 ? 2000 + rawY : rawY;
        if (m && d >= 1 && d <= 31) {
          res = { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
        }
      }
    }

    // 5. Numeric DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY, MM/DD/YYYY
    if (!res) {
      const numDate = str.match(/^(\d{1,2})([-\/\.])(\d{1,2})\2(\d{2,4})(?:[\s,T].*)?$/);
      if (numDate) {
        const p1 = Number(numDate[1]);
        const sep = numDate[2];
        const p2 = Number(numDate[3]);
        const rawY = Number(numDate[4]);
        const y = numDate[4].length === 2 ? 2000 + rawY : rawY;
        let m = 0;
        let d = 0;
        if (p1 > 12 && p2 >= 1 && p2 <= 12) {
          d = p1;
          m = p2;
        } else if (p2 > 12 && p1 >= 1 && p1 <= 12) {
          m = p1;
          d = p2;
        } else if (sep === '-' || sep === '.') {
          d = p1;
          m = p2;
        } else {
          m = p1;
          d = p2;
        }
        if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
          res = { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
        }
      }
    }

    if (!res) {
      const parsed = new Date(str);
      if (!isNaN(parsed.getTime())) {
        const y = parsed.getFullYear();
        const m = parsed.getMonth() + 1;
        const d = parsed.getDate();
        res = { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
      }
    }

    cache.set(str, res);
    return res;
  };

  const normalizeZipDataDescriptors = (data: ArrayBuffer): Uint8Array => {
    const rawViewBytes = new Uint8Array(data);
    if (
      rawViewBytes.length < 30 ||
      rawViewBytes[0] !== 0x50 ||
      rawViewBytes[1] !== 0x4b ||
      rawViewBytes[2] !== 0x03 ||
      rawViewBytes[3] !== 0x04
    ) {
      return rawViewBytes;
    }

    let bytes = rawViewBytes;
    let cloned = false;

    try {
      const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

      // Locate End of Central Directory (PK\x05\x06)
      const minEocdPos = Math.max(0, bytes.length - 65557);
      let eocdPos = -1;
      for (let i = bytes.length - 22; i >= minEocdPos; i--) {
        if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) {
          const commentLen = view.getUint16(i + 20, true);
          if (i + 22 + commentLen === bytes.length) {
            eocdPos = i;
            break;
          }
        }
      }
      if (eocdPos < 0) return bytes;

      let totalEntries = view.getUint16(eocdPos + 10, true);
      let cdOffset = view.getUint32(eocdPos + 16, true);

      // Handle ZIP64 End of Central Directory Locator if present
      if ((totalEntries === 0xffff || cdOffset === 0xffffffff) && eocdPos >= 20) {
        if (view.getUint32(eocdPos - 20, true) === 0x07064b50) {
          const zip64EocdOffset = Number(view.getBigUint64(eocdPos - 12, true));
          if (zip64EocdOffset + 56 <= bytes.length && view.getUint32(zip64EocdOffset, true) === 0x06064b50) {
            totalEntries = Number(view.getBigUint64(zip64EocdOffset + 32, true));
            cdOffset = Number(view.getBigUint64(zip64EocdOffset + 48, true));
          }
        }
      }

      let cursor = cdOffset;
      let writeView = view;
      for (let i = 0; i < totalEntries && cursor + 46 <= bytes.length; i++) {
        if (view.getUint32(cursor, true) !== 0x02014b50) break;

        const crc32 = view.getUint32(cursor + 16, true);
        let csz = view.getUint32(cursor + 20, true);
        let usz = view.getUint32(cursor + 24, true);
        const nameLen = view.getUint16(cursor + 28, true);
        const extraLen = view.getUint16(cursor + 30, true);
        const commentLen = view.getUint16(cursor + 32, true);
        let localOffset = view.getUint32(cursor + 42, true);

        // Check ZIP64 extra field (0x0001) if any 32-bit size/offset is 0xffffffff
        if ((csz === 0xffffffff || usz === 0xffffffff || localOffset === 0xffffffff) && extraLen > 0) {
          let exPos = cursor + 46 + nameLen;
          const exEnd = Math.min(bytes.length, exPos + extraLen);
          while (exPos + 4 <= exEnd) {
            const headerId = view.getUint16(exPos, true);
            const dataSize = view.getUint16(exPos + 2, true);
            if (headerId === 0x0001 && exPos + 4 + dataSize <= exEnd) {
              let zPos = exPos + 4;
              if (usz === 0xffffffff && zPos + 8 <= exPos + 4 + dataSize) {
                usz = Number(view.getBigUint64(zPos, true));
                zPos += 8;
              }
              if (csz === 0xffffffff && zPos + 8 <= exPos + 4 + dataSize) {
                csz = Number(view.getBigUint64(zPos, true));
                zPos += 8;
              }
              if (localOffset === 0xffffffff && zPos + 8 <= exPos + 4 + dataSize) {
                localOffset = Number(view.getBigUint64(zPos, true));
              }
              break;
            }
            exPos += 4 + dataSize;
          }
        }

        if (
          localOffset + 30 <= bytes.length &&
          view.getUint32(localOffset, true) === 0x04034b50 &&
          csz < 0xffffffff &&
          usz < 0xffffffff
        ) {
          const lfhFlags = view.getUint16(localOffset + 6, true);
          const lfhCsz = view.getUint32(localOffset + 18, true);
          const lfhUsz = view.getUint32(localOffset + 22, true);
          if ((lfhFlags & 0x0008) !== 0 || lfhCsz !== csz || lfhUsz !== usz) {
            if (!cloned) {
              bytes = new Uint8Array(data.slice(0));
              writeView = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
              cloned = true;
            }
            writeView.setUint16(localOffset + 6, lfhFlags & ~0x0008, true);
            writeView.setUint32(localOffset + 14, crc32, true);
            writeView.setUint32(localOffset + 18, csz, true);
            writeView.setUint32(localOffset + 22, usz, true);
          }
        }

        cursor += 46 + nameLen + extraLen + commentLen;
      }
    } catch {
      return rawViewBytes;
    }

    return bytes;
  };

  const readWorkbookSafely = (data: ArrayBuffer, preserveCellNF = false): XLSX.WorkBook => {
    const normalizedBytes = normalizeZipDataDescriptors(data);
    try {
      return XLSX.read(normalizedBytes, { type: 'array', cellDates: false, cellNF: preserveCellNF, cellStyles: false });
    } catch {
      const chunks: string[] = [];
      for (let i = 0; i < normalizedBytes.length; i += 8192) {
        chunks.push(String.fromCharCode(...normalizedBytes.subarray(i, i + 8192)));
      }
      return XLSX.read(chunks.join(''), { type: 'binary', cellDates: false, cellNF: preserveCellNF, cellStyles: false });
    }
  };

  const extractStandardMsisdns = (worksheet: XLSX.WorkSheet | undefined): string[] => {
    if (!worksheet || !worksheet['!ref']) return [];
    const aoa = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1, defval: '', blankrows: false });
    if (aoa.length === 0) return [];
    const header = aoa[0].map(h => String(h ?? '').trim().toUpperCase());
    const matchedIdx = header.findIndex(u => u === 'MSISDN' || u === 'MSSISDN' || u.includes('MSISDN') || u.includes('PHONE') || u.includes('MOBILE'));
    const msisdnIdx = matchedIdx >= 0 ? matchedIdx : 0;
    const firstCell = String(aoa[0]?.[msisdnIdx] ?? '').trim();
    const looksLikeHeaderlessPhone = matchedIdx < 0 && /^\+?\d{7,15}$/.test(firstCell);
    const startIdx = looksLikeHeaderlessPhone ? 0 : 1;

    const result: string[] = [];
    for (let i = startIdx; i < aoa.length; i++) {
      const row = aoa[i];
      if (!row) continue;
      const val = row[msisdnIdx];
      if (val !== undefined && val !== null) {
        const str = String(val).trim();
        if (str !== '') result.push(str);
      }
    }
    return result;
  };

  const detectSegHint = (text: string): 'aqn' | 'rtn' | 'any' => {
    const lower = text.toLowerCase();
    if (lower.includes('retention') || lower.includes('rtn') || /\bret\b/.test(lower)) {
      return 'rtn';
    }
    if (lower.includes('acquisition') || lower.includes('aqn') || /\bacq\b/.test(lower)) {
      return 'aqn';
    }
    return 'any';
  };

  const extractCohortSheetRows = (
    worksheet: XLSX.WorkSheet | undefined,
    sheetSource: 'Sheet1' | 'Sheet2',
    dateCache: Map<string | number, { ymd: string; utc: number } | null>,
    date1904 = false
  ): CohortCallRow[] => {
    if (!worksheet || !worksheet['!ref']) return [];
    const aoa = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1, defval: '', blankrows: false });
    if (aoa.length === 0) return [];

    const hasMsisdnHeaderToken = (u: string) =>
      u === 'MSISDN' || u === 'MSSISDN' || u.includes('MSISDN') ||
      u.includes('PHONE') || u.includes('MOBILE') || u.includes('NUMBER') || u.includes('CONTACT');
    const hasDateHeaderToken = (u: string) =>
      u === 'DATE' || u === 'DATETIME' || u === 'DAY' || u === 'DT' ||
      u.includes('DATE') || u.includes('TIME') || u.includes('DAY') || u.includes('CREATED');

    // Locate header row within first 15 rows (prefer a row matching BOTH Date & MSISDN)
    let headerRowIdx = -1;
    const scanLimit = Math.min(15, aoa.length);
    for (let r = 0; r < scanLimit; r++) {
      const cand = (aoa[r] || []).map(h => String(h ?? '').trim().toUpperCase());
      if (cand.some(hasMsisdnHeaderToken) && cand.some(hasDateHeaderToken)) {
        headerRowIdx = r;
        break;
      }
    }
    if (headerRowIdx < 0) {
      for (let r = 0; r < scanLimit; r++) {
        const cand = (aoa[r] || []).map(h => String(h ?? '').trim().toUpperCase());
        if (cand.some(hasMsisdnHeaderToken) || cand.some(hasDateHeaderToken)) {
          headerRowIdx = r;
          break;
        }
      }
    }

    const foundHeader = headerRowIdx >= 0;
    const effectiveHdrIdx = foundHeader ? headerRowIdx : 0;
    const header = foundHeader
      ? (aoa[effectiveHdrIdx] || []).map(h => String(h ?? '').trim().toUpperCase())
      : [];

    let dateIdx = header.findIndex(hasDateHeaderToken);
    let msisdnIdx = header.findIndex(hasMsisdnHeaderToken);
    let statusIdx = header.findIndex(u =>
      u === 'STATUS' || u === 'TYPE' || u === 'RESULT' || u === 'SEGMENT' ||
      u.includes('STATUS') || u.includes('DISPOSITION') || u.includes('SEGMENT') || u.includes('COHORT')
    );

    const sampleStart = foundHeader ? effectiveHdrIdx + 1 : 0;
    const sampleEnd = Math.min(aoa.length, sampleStart + 15);
    const maxCols = Math.max(header.length, ...(aoa.slice(0, sampleEnd).map(r => (r ? r.length : 0))));

    if (dateIdx < 0) {
      let bestDateCol = -1;
      let bestDateHits = 0;
      for (let c = 0; c < maxCols; c++) {
        if (c === msisdnIdx) continue;
        let hits = 0;
        for (let r = sampleStart; r < sampleEnd; r++) {
          const val = aoa[r]?.[c];
          if (val === undefined || val === null || val === '') continue;
          const s = String(val).trim();
          if (/^\+?\d{7,15}$/.test(s) && !/^(19|20|21)\d{6}$/.test(s) && !(Number(s) > 20000 && Number(s) < 90000)) continue;
          if (parseExcelDateCached(val, dateCache, date1904)) hits++;
        }
        if (hits > bestDateHits) {
          bestDateHits = hits;
          bestDateCol = c;
        }
      }
      dateIdx = bestDateCol >= 0 ? bestDateCol : 0;
    }

    if (msisdnIdx < 0) {
      let bestMsisdnCol = -1;
      let bestMsisdnHits = 0;
      for (let c = 0; c < maxCols; c++) {
        if (c === dateIdx) continue;
        let hits = 0;
        for (let r = sampleStart; r < sampleEnd; r++) {
          const s = String(aoa[r]?.[c] ?? '').trim();
          if (/^\+?\d{8,15}$/.test(s) && !/^(19|20|21)\d{6}$/.test(s)) hits++;
        }
        if (hits > bestMsisdnHits) {
          bestMsisdnHits = hits;
          bestMsisdnCol = c;
        }
      }
      msisdnIdx = bestMsisdnCol >= 0 ? bestMsisdnCol : 1;
    }

    if (statusIdx < 0) statusIdx = 2;

    const startDataIdx = foundHeader ? effectiveHdrIdx + 1 : 0;
    const rows: CohortCallRow[] = [];

    for (let i = startDataIdx; i < aoa.length; i++) {
      const row = aoa[i];
      if (!row) continue;

      const rawMsisdn = row[msisdnIdx];
      if (rawMsisdn === undefined || rawMsisdn === null) continue;
      const msisdn = String(rawMsisdn).trim();
      if (!msisdn) continue;

      const rawDate = row[dateIdx];
      const parsedDate = parseExcelDateCached(rawDate, dateCache, date1904);
      const statusStr = String(row[statusIdx] ?? '').trim();

      let segHint: 'aqn' | 'rtn' | 'any' = detectSegHint(statusStr);
      if (segHint === 'any' && row.length > 1) {
        for (let c = 0; c < row.length; c++) {
          if (c === dateIdx || c === msisdnIdx || c === statusIdx) continue;
          const hint = detectSegHint(String(row[c] ?? ''));
          if (hint !== 'any') {
            segHint = hint;
            break;
          }
        }
      }

      rows.push({
        dayUTC: parsedDate ? parsedDate.utc : null,
        dateStr: parsedDate ? parsedDate.ymd : String(rawDate ?? ''),
        msisdn,
        status: statusStr,
        sheetSource,
        segHint,
      });
    }

    return rows;
  };

  const isMainCohortFileName = (fileName: string): boolean => {
    const normalized = fileName.trim().toLowerCase().replace(/[\s_]+/g, ' ');
    return normalized.startsWith('main cohort on');
  };

  const extractExactCellText = (cell: XLSX.CellObject | undefined): string => {
    if (!cell || cell.v === undefined || cell.v === null) return '';
    if (cell.t === 's' || cell.t === 'b') {
      return String(cell.v).trim();
    }
    if (cell.t === 'n') {
      if (typeof cell.w === 'string' && /^\d+$/.test(cell.w.trim())) {
        return cell.w.trim();
      }
      if (typeof cell.v === 'number' && Number.isInteger(cell.v)) {
        return cell.v.toFixed(0);
      }
      return String(cell.v).trim();
    }
    return String(cell.v).trim();
  };

  const extractMainCohortRows = (worksheet: XLSX.WorkSheet | undefined): MainCohortRow[] => {
    if (!worksheet) return [];
    const ref = worksheet['!ref'];
    if (!ref) return [];
    const range = XLSX.utils.decode_range(ref);
    const rows: MainCohortRow[] = [];

    let clmColIdx = -1;
    let yearColIdx = -1;
    let genderColIdx = -1;
    let genderHeaderIsFemaleFlag = false;
    let secondSbuColIdx = -1;
    let thirdSbuColIdx = -1;
    let fourthSbuColIdx = -1;
    let headerRowIdx = -1;

    const headerScanEnd = Math.min(range.e.r, range.s.r + 5);
    for (let r = range.s.r; r <= headerScanEnd; r++) {
      let rowClm = -1;
      let rowYear = -1;
      let rowGender = -1;
      let rowGenderFemaleFlag = false;
      let rowSecond = -1;
      let rowThird = -1;
      let rowFourth = -1;
      let hits = 0;

      for (let c = range.s.c; c <= range.e.c; c++) {
        const cellText = extractExactCellText(worksheet[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined);
        if (!cellText) continue;
        const norm = cellText.toLowerCase().replace(/[\s_-]+/g, '');
        if (rowClm < 0 && (norm === 'clmmapping' || (norm.includes('clm') && norm.includes('mapping')))) {
          rowClm = c;
          hits++;
        } else if (rowYear < 0 && (norm === 'lastservedyear' || (norm.includes('last') && norm.includes('served') && norm.includes('year')))) {
          rowYear = c;
          hits++;
        } else if (rowGender < 0 && (norm === 'gender' || norm === 'sex' || norm === 'female')) {
          rowGender = c;
          rowGenderFemaleFlag = norm === 'female';
          hits++;
        } else if (rowSecond < 0 && (norm === 'secondmainsbu' || norm === '2ndmainsbu' || (norm.includes('second') && norm.includes('sbu')))) {
          rowSecond = c;
          hits++;
        } else if (rowThird < 0 && (norm === 'thirdmainsbu' || norm === '3rdmainsbu' || (norm.includes('third') && norm.includes('sbu')))) {
          rowThird = c;
          hits++;
        } else if (rowFourth < 0 && (norm === 'fourthmainsbu' || norm === '4thmainsbu' || (norm.includes('fourth') && norm.includes('sbu')))) {
          rowFourth = c;
          hits++;
        }
      }

      if (hits > 0 && (rowClm >= 0 || rowYear >= 0 || headerRowIdx < 0)) {
        clmColIdx = rowClm;
        yearColIdx = rowYear;
        genderColIdx = rowGender;
        genderHeaderIsFemaleFlag = rowGenderFemaleFlag;
        secondSbuColIdx = rowSecond;
        thirdSbuColIdx = rowThird;
        fourthSbuColIdx = rowFourth;
        headerRowIdx = r;
        if (rowClm >= 0 && rowYear >= 0) break;
      }
    }

    const parseYearCell = (cell: XLSX.CellObject | undefined): number | null => {
      if (!cell || cell.v === undefined || cell.v === null) return null;
      if (typeof cell.v === 'number') {
        if (cell.v >= 1900 && cell.v <= 2199) return Math.trunc(cell.v);
        if (cell.v > 20000 && cell.v < 90000) {
          const d = XLSX.SSF.parse_date_code(cell.v);
          if (d && d.y >= 1900 && d.y <= 2199) return d.y;
        }
      }
      const str = extractExactCellText(cell);
      if (!str) return null;
      if (/^(19|20|21)\d{2}$/.test(str)) return Number(str);
      const m = /(19|20|21)\d{2}/.exec(str);
      return m ? Number(m[0]) : null;
    };

    const hasSbuVal = (cell: XLSX.CellObject | undefined): boolean => {
      const t = extractExactCellText(cell).toLowerCase();
      return t !== '' && t !== '0' && t !== 'null' && t !== 'n/a' && t !== 'na' && t !== 'none' && t !== '-' && t !== 'false' && t !== 'no';
    };

    let checkedHeader = false;
    for (let r = range.s.r; r <= range.e.r; r++) {
      const addr = XLSX.utils.encode_cell({ r, c: 0 });
      const text = extractExactCellText(worksheet[addr] as XLSX.CellObject | undefined);
      const isExplicitHeader = headerRowIdx >= 0 && r === headerRowIdx;
      if (!text && !isExplicitHeader) continue;

      let isHeader = false;
      if (headerRowIdx >= 0) {
        isHeader = isExplicitHeader;
      } else if (!checkedHeader) {
        checkedHeader = true;
        if (!/^\+?\d{6,}$/.test(text)) {
          isHeader = true;
        }
      }

      const clmMapping =
        clmColIdx >= 0
          ? extractExactCellText(worksheet[XLSX.utils.encode_cell({ r, c: clmColIdx })] as XLSX.CellObject | undefined)
          : '';
      const lastServedYear =
        !isHeader && yearColIdx >= 0
          ? parseYearCell(worksheet[XLSX.utils.encode_cell({ r, c: yearColIdx })] as XLSX.CellObject | undefined)
          : null;

      let isFemale = false;
      if (!isHeader && genderColIdx >= 0) {
        const gText = extractExactCellText(worksheet[XLSX.utils.encode_cell({ r, c: genderColIdx })] as XLSX.CellObject | undefined).toLowerCase();
        isFemale = genderHeaderIsFemaleFlag
          ? gText === 'female' || gText === 'f' || gText === '1' || gText === 'yes' || gText === 'y' || gText === 'true'
          : gText === 'female' || gText === 'f';
      }

      const hasSecondSbu =
        !isHeader && secondSbuColIdx >= 0
          ? hasSbuVal(worksheet[XLSX.utils.encode_cell({ r, c: secondSbuColIdx })] as XLSX.CellObject | undefined)
          : false;
      const hasThirdSbu =
        !isHeader && thirdSbuColIdx >= 0
          ? hasSbuVal(worksheet[XLSX.utils.encode_cell({ r, c: thirdSbuColIdx })] as XLSX.CellObject | undefined)
          : false;
      const hasFourthSbu =
        !isHeader && fourthSbuColIdx >= 0
          ? hasSbuVal(worksheet[XLSX.utils.encode_cell({ r, c: fourthSbuColIdx })] as XLSX.CellObject | undefined)
          : false;

      rows.push({
        rowIndex: r,
        msisdn: text,
        clmMapping,
        lastServedYear,
        isFemale,
        hasSecondSbu,
        hasThirdSbu,
        hasFourthSbu,
        isHeader,
      });
    }

    return rows;
  };

  const isCohortWorkbook = (lowerFileName: string, workbook: XLSX.WorkBook): boolean => {
    if (isMainCohortFileName(lowerFileName)) {
      return false;
    }
    if (
      lowerFileName.includes('call_details_for_ts_cohort') ||
      lowerFileName.includes('ts_cohort') ||
      lowerFileName.includes('ts cohort') ||
      lowerFileName.includes('call_details') ||
      lowerFileName.includes('call details') ||
      lowerFileName.includes('cohort')
    ) {
      return true;
    }
    if (workbook.SheetNames.length >= 2) {
      const sheetsToCheck = workbook.SheetNames.slice(0, 2);
      for (const sName of sheetsToCheck) {
        const ws = workbook.Sheets[sName];
        if (!ws || !ws['!ref']) continue;
        const preview = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, defval: '', blankrows: false }).slice(0, 15);
        const hasHdr = preview.some(row => {
          const hdr = (row || []).map(c => String(c ?? '').trim().toUpperCase());
          const hasDate = hdr.some(u =>
            u === 'DATE' || u === 'DATETIME' || u === 'DAY' || u === 'DT' ||
            u.includes('DATE') || u.includes('TIME') || u.includes('DAY') || u.includes('CREATED')
          );
          const hasMsisdn = hdr.some(u =>
            u === 'MSISDN' || u === 'MSSISDN' || u.includes('MSISDN') ||
            u.includes('PHONE') || u.includes('MOBILE') || u.includes('NUMBER') || u.includes('CONTACT')
          );
          return hasDate && hasMsisdn;
        });
        if (hasHdr) return true;
      }
    }
    return false;
  };

  const getCohortMatchDiagnostic = (
    rows: CohortCallRow[],
    segments: CohortSegmentConfig[],
    today: string,
    masterSet: Set<string>
  ): string | null => {
    if (rows.length === 0) return null;

    let validDateCount = 0;
    let minYmd = '';
    let maxYmd = '';
    let minUtc = Infinity;
    let maxUtc = -Infinity;
    let dndSkipped = 0;

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (r.dayUTC !== null) {
        validDateCount++;
        if (r.dayUTC < minUtc) {
          minUtc = r.dayUTC;
          minYmd = r.dateStr;
        }
        if (r.dayUTC > maxUtc) {
          maxUtc = r.dayUTC;
          maxYmd = r.dateStr;
        }
      }
      if (masterSet.has(r.msisdn)) dndSkipped++;
    }

    if (validDateCount === 0) {
      return `Loaded ${rows.length.toLocaleString()} cohort rows, but none had a recognized Date format. Check the Date column in Sheet1/Sheet2.`;
    }

    const activeRanges = segments.map(seg => {
      const startYMD = seg.useCustomDates ? seg.startDate : shiftYMD(today, -Math.max(0, seg.days));
      const endYMD = seg.useCustomDates ? seg.endDate : today;
      return {
        ...seg,
        startUTC: ymdToUTC(startYMD),
        endUTC: ymdToUTC(endYMD),
        isAqn: seg.group === 'Acquisition',
        isRtn: seg.group === 'Retention',
      };
    });

    const seen = new Set<string>();
    let matched = 0;
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      if (row.dayUTC === null) continue;
      if (masterSet.has(row.msisdn) || seen.has(row.msisdn)) continue;
      for (let j = 0; j < activeRanges.length; j++) {
        const seg = activeRanges[j];
        if (row.sheetSource !== seg.sheet) continue;
        if (row.dayUTC >= seg.startUTC && row.dayUTC <= seg.endUTC) {
          if (seg.isAqn && row.segHint === 'rtn') continue;
          if (seg.isRtn && row.segHint === 'aqn') continue;
          seen.add(row.msisdn);
          matched++;
          break;
        }
      }
    }

    if (matched === 0) {
      const dateSpan = minYmd === maxYmd ? minYmd : `${minYmd} to ${maxYmd}`;
      if (dndSkipped >= validDateCount) {
        return `0 unique cohort rows remained because all ${validDateCount.toLocaleString()} rows were excluded by the Master Priority List.`;
      }
      return `0 of ${rows.length.toLocaleString()} cohort rows matched the submitted date filters (file dates: ${dateSpan}). Adjust Start Date / End Date and click Submit.`;
    }

    return null;
  };

  const removeFile = (key: string) => {
    const newMap = new Map(uploadedFilesMap);
    const removed = newMap.get(key);
    newMap.delete(key);
    setUploadedFilesMap(newMap);
    if (newMap.size === 0) {
      setHasSubmitted(false);
      setHasCalculatedFilters(false);
      setShowExportDropdown(false);
      if (activePreviewTab === 'uploadedFiles') {
        setActivePreviewTab('main');
        setCurrentPage(1);
      }
    }
    const hasRemainingMc = Array.from(newMap.values()).some(s => s.isMainCohort);
    if (removed?.isMainCohort && (activePreviewTab === 'mainCohort' || activePreviewTab === 'sbuSummary')) {
      if (!hasRemainingMc) {
        setActivePreviewTab('main');
      }
      setCurrentPage(1);
    }
  };

  const stopQueueRafLoop = () => {
    if (queueRafIdRef.current !== null) {
      window.cancelAnimationFrame(queueRafIdRef.current);
      queueRafIdRef.current = null;
    }
    if (liveQueueStateRef.current) {
      liveQueueStateRef.current.active = false;
    }
  };

  const resetQueueProgressState = () => {
    stopQueueRafLoop();
    liveQueueStateRef.current = null;
    setQueueProgressMap({});
    setActiveProcessBanner(null);
  };

  const handleCancelUnifiedProcess = () => {
    if (!isQueueProcessing) return;
    queueCancelRequestedRef.current = true;
    if (queueAbortControllerRef.current) {
      queueAbortControllerRef.current.abort();
    }
    if (liveQueueStateRef.current) {
      liveQueueStateRef.current.stageText = 'Cancelling...';
    }
    setActiveProcessBanner(prev =>
      prev ? { ...prev, stageText: 'Cancelling...' } : prev
    );
  };

  const clearAllFiles = () => {
    if (isQueueProcessing) {
      handleCancelUnifiedProcess();
    }
    setUploadedFilesMap(new Map());
    setPendingSlotFiles({ lead: [], acq: [], dnd: [], call: [] });
    resetQueueProgressState();
    setHasSubmitted(false);
    setHasCalculatedFilters(false);
    setShowExportDropdown(false);
    setPreviewModalTarget(null);
    setSegmentFilter('ALL');
    setNoticeMsg(null);
    setErrorMsg(null);
    if (activePreviewTab === 'mainCohort' || activePreviewTab === 'sbuSummary' || activePreviewTab === 'acqLeads' || activePreviewTab === 'uploadedFiles') {
      setActivePreviewTab('main');
      setCurrentPage(1);
    }
  };

  const isSupportedUploadFileName = (fileName: string): boolean => {
    const lower = fileName.trim().toLowerCase();
    return lower.endsWith('.xlsx') || lower.endsWith('.csv');
  };

  const stageSlotFiles = (slot: UploadSlot, fileList: FileList | File[] | null | undefined) => {
    if (!fileList || fileList.length === 0) return;
    const incoming = Array.from(fileList);
    const validFiles: File[] = [];
    const invalidNames: string[] = [];

    for (let i = 0; i < incoming.length; i++) {
      const f = incoming[i];
      if (isSupportedUploadFileName(f.name)) {
        validFiles.push(f);
      } else {
        invalidNames.push(f.name);
      }
    }

    if (invalidNames.length > 0) {
      setErrorMsg(`Only .xlsx and .csv files are supported. Skipped: ${invalidNames.join(', ')}`);
    } else {
      setErrorMsg(null);
    }

    if (validFiles.length === 0) return;

    setPendingSlotFiles(prev => {
      const nextSlot = [...prev[slot]];
      const byNameLower = new Map<string, number>();
      for (let i = 0; i < nextSlot.length; i++) {
        byNameLower.set(nextSlot[i].name.toLowerCase(), i);
      }
      for (let i = 0; i < validFiles.length; i++) {
        const f = validFiles[i];
        const key = f.name.toLowerCase();
        const existingIdx = byNameLower.get(key);
        if (existingIdx !== undefined) {
          nextSlot[existingIdx] = f;
        } else {
          byNameLower.set(key, nextSlot.length);
          nextSlot.push(f);
        }
      }
      return { ...prev, [slot]: nextSlot };
    });
  };

  const handleSlotFilesSelected = (slot: UploadSlot) => (e: React.ChangeEvent<HTMLInputElement>) => {
    stageSlotFiles(slot, e.target.files);
    e.target.value = '';
  };

  const removePendingSlotFile = (slot: UploadSlot, idx: number) => {
    setPendingSlotFiles(prev => ({
      ...prev,
      [slot]: prev[slot].filter((_, i) => i !== idx),
    }));
  };

  const clearPendingSlotFiles = (slot?: UploadSlot) => {
    if (slot) {
      setPendingSlotFiles(prev => ({ ...prev, [slot]: [] }));
    } else {
      setPendingSlotFiles({ lead: [], acq: [], dnd: [], call: [] });
    }
  };

  const totalPendingCount =
    pendingSlotFiles.lead.length +
    pendingSlotFiles.acq.length +
    pendingSlotFiles.dnd.length +
    pendingSlotFiles.call.length;

  const SLOT_LABELS: Record<UploadSlot, string> = {
    lead: 'Main Cohort',
    acq: 'Acquisition Lead',
    dnd: 'Exclude / DND',
    call: 'Call Details',
  };

  const getSlotConfiguredEntries = (paths: SlotFilePaths, slot: UploadSlot): string[] => {
    const seen = new Set<string>();
    const out: string[] = [];
    for (const raw of paths[slot] || []) {
      const items = parseConfiguredPathEntries(raw);
      for (const item of items) {
        if (!seen.has(item)) {
          seen.add(item);
          out.push(item);
        }
      }
    }
    return out;
  };

  const normalizePathForMatch = (p: string): string =>
    p.trim().replace(/^["']+|["']+$/g, '').replace(/\\/g, '/').replace(/\/+/g, '/').replace(/\/+$/, '').toLowerCase();

  const isFetchableUrlEntry = (entry: string): boolean => {
    const trimmed = entry.trim();
    if (/^https?:\/\//i.test(trimmed) || /^\.\//i.test(trimmed)) return true;
    if (trimmed.startsWith('/')) {
      if (/^\/(users|home|var|tmp|mnt|media|volumes|opt|srv|etc|root)\//i.test(trimmed)) return false;
      const lower = trimmed.toLowerCase();
      return lower.endsWith('.xlsx') || lower.endsWith('.csv');
    }
    return false;
  };

  const matchesConfiguredEntries = (file: File, entries: string[]): boolean => {
    const fileNameLower = file.name.trim().toLowerCase();
    if (fileNameLower.startsWith('~$') || !isSupportedUploadFileName(fileNameLower)) {
      return false;
    }
    if (entries.length === 0) return false;

    const rawRel =
      fileRelativePathMap.get(file) ||
      ((file as any).webkitRelativePath as string | undefined) ||
      '';
    const fileRelPath = normalizePathForMatch(rawRel);
    const fileDir = fileRelPath.includes('/') ? fileRelPath.slice(0, fileRelPath.lastIndexOf('/')) : '';

    for (const rawEntry of entries) {
      const norm = normalizePathForMatch(rawEntry);
      if (!norm) continue;
      const noDrive = norm.replace(/^[a-z]:\//i, '').replace(/^\/+/, '');
      if (!noDrive) continue;

      if (noDrive.includes('*')) {
        const escaped = noDrive.replace(/[.+?^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*');
        const re = new RegExp(`(^|/)${escaped}$`, 'i');
        if (re.test(fileRelPath || fileNameLower) || re.test(fileNameLower)) return true;
        continue;
      }

      const segments = noDrive.split('/').filter(Boolean);
      if (segments.length === 0) continue;
      const lastSeg = segments[segments.length - 1];
      const looksLikeFilePattern = lastSeg.endsWith('.xlsx') || lastSeg.endsWith('.csv');

      if (looksLikeFilePattern) {
        if (segments.length === 1) {
          if (fileNameLower === lastSeg) return true;
          continue;
        }
        if (fileRelPath) {
          if (fileRelPath === noDrive || fileRelPath.endsWith(`/${noDrive}`) || noDrive.endsWith(`/${fileRelPath}`) || noDrive === fileRelPath) {
            return true;
          }
          let matchedSuffix = false;
          for (let s = 0; s < segments.length - 1; s++) {
            const suffix = segments.slice(s).join('/');
            if (fileRelPath === suffix || fileRelPath.endsWith(`/${suffix}`)) {
              matchedSuffix = true;
              break;
            }
          }
          if (matchedSuffix) return true;
        } else if (fileNameLower === lastSeg) {
          return true;
        }
      } else {
        if (fileDir) {
          for (let s = 0; s < segments.length; s++) {
            const sub = segments.slice(s).join('/');
            if (
              fileDir === sub ||
              fileDir.startsWith(`${sub}/`) ||
              fileDir.endsWith(`/${sub}`) ||
              fileDir.includes(`/${sub}/`)
            ) {
              return true;
            }
          }
          const firstDirSeg = fileDir.split('/')[0];
          if (firstDirSeg && firstDirSeg === lastSeg) return true;
        }
        if (segments.length === 1 && fileNameLower.includes(lastSeg)) {
          return true;
        }
      }
    }
    return false;
  };

  const scanDirectoryHandleFiles = async (dirHandle: any): Promise<{ files: File[]; rootName: string; totalFiles: number; durationMs: number }> => {
    const t0 = performance.now();
    const rootName: string = dirHandle?.name || 'Selected Folder';
    const collected: File[] = [];
    let totalFiles = 0;

    const walk = async (handle: any, prefix: string) => {
      for await (const entry of handle.values()) {
        if (entry.kind === 'file') {
          totalFiles++;
          const lower = String(entry.name || '').trim().toLowerCase();
          if (!lower.startsWith('~$') && isSupportedUploadFileName(lower)) {
            const file: File = await entry.getFile();
            fileRelativePathMap.set(file, `${prefix}/${entry.name}`);
            collected.push(file);
          }
        } else if (entry.kind === 'directory') {
          await walk(entry, `${prefix}/${entry.name}`);
        }
      }
    };

    await walk(dirHandle, rootName);
    const durationMs = Math.max(1, Math.round(performance.now() - t0));
    return { files: collected, rootName, totalFiles, durationMs };
  };

  const applyPathFilterFromFiles = (
    target: UploadSlot | 'all',
    sourceFiles: File[],
    sourceLabel: string,
    latestPaths: SlotFilePaths
  ) => {
    const slotsToLoad: UploadSlot[] =
      target === 'all'
        ? (['lead', 'acq', 'dnd', 'call'] as UploadSlot[]).filter(s => getSlotConfiguredEntries(latestPaths, s).length > 0)
        : [target];

    const matchedBySlot: Record<UploadSlot, File[]> = { lead: [], acq: [], dnd: [], call: [] };
    for (const s of slotsToLoad) {
      const entries = getSlotConfiguredEntries(latestPaths, s);
      if (entries.length === 0) continue;
      const matches = sourceFiles.filter(f => matchesConfiguredEntries(f, entries));
      if (matches.length > 0) {
        matchedBySlot[s] = matches;
        stageSlotFiles(s, matches);
      }
    }

    const totalMatched =
      matchedBySlot.lead.length +
      matchedBySlot.acq.length +
      matchedBySlot.dnd.length +
      matchedBySlot.call.length;
    if (totalMatched > 0) {
      const summaryParts = slotsToLoad
        .filter(s => matchedBySlot[s].length > 0)
        .map(s => `${SLOT_LABELS[s]}: ${matchedBySlot[s].length}`);
      setErrorMsg(null);
      setNoticeMsg({
        type: 'success',
        text: `Matched ${totalMatched} file${totalMatched === 1 ? '' : 's'}${sourceLabel ? ` from "${sourceLabel}"` : ''} (${summaryParts.join(', ')}). Click Process to execute.`,
      });
    } else {
      const targetDesc =
        target === 'all'
          ? 'any configured segment paths'
          : `${SLOT_LABELS[target]} paths (${getSlotConfiguredEntries(latestPaths, target).join(', ')})`;
      setNoticeMsg({
        type: 'warning',
        text: `0 .xlsx/.csv files matched ${targetDesc}${sourceLabel ? ` in "${sourceLabel}"` : ''}. Verify paths in ⋮ Path Settings or select the Base Folder.`,
      });
    }
  };

  const loadSlotFromConfiguredPath = async (target: UploadSlot | 'all', forceChooseFolder = false) => {
    const latestPaths = slotFilePaths;
    const slotsToCheck: UploadSlot[] = target === 'all' ? ['lead', 'acq', 'dnd', 'call'] : [target];
    const configuredSlots = slotsToCheck.filter(s => getSlotConfiguredEntries(latestPaths, s).length > 0);

    if (configuredSlots.length === 0) {
      setNoticeMsg({
        type: 'warning',
        text: 'No file paths configured yet. Open ⋮ Path Settings to configure source paths.',
      });
      setShowMappingModal(true);
      return;
    }

    setErrorMsg(null);
    setIsLoadingFromPath(target);

    try {
      let urlMatchedTotal = 0;
      const urlSummaryParts: string[] = [];
      let needsLocalFolderScan = forceChooseFolder;

      for (const s of configuredSlots) {
        const entries = getSlotConfiguredEntries(latestPaths, s);
        const urlEntries = entries.filter(isFetchableUrlEntry);
        const nonUrlEntries = entries.filter(e => !isFetchableUrlEntry(e));
        if (nonUrlEntries.length > 0) {
          needsLocalFolderScan = true;
        }

        if (urlEntries.length > 0 && !forceChooseFolder) {
          const fetchedFiles: File[] = [];
          for (const url of urlEntries) {
            const candidateUrls = /docs\.google\.com\/spreadsheets/i.test(url)
              ? resolveGoogleSheetCsvUrls(url)
              : [url];
            let fetchedThisUrl = false;
            for (const candidateUrl of candidateUrls) {
              try {
                const res = await fetch(candidateUrl);
                if (!res.ok) continue;
                const contentType = (res.headers.get('content-type') || '').toLowerCase();
                if (contentType.includes('text/html')) continue;
                const blob = await res.blob();
                const cleanUrl = candidateUrl.split('?')[0].split('#')[0];
                let fileName = cleanUrl.slice(cleanUrl.lastIndexOf('/') + 1) || `${s}.xlsx`;
                if (/docs\.google\.com\/spreadsheets/i.test(candidateUrl) || contentType.includes('text/csv')) {
                  fileName = 'Manual Exclude List (Google Sheet).csv';
                }
                if (!isSupportedUploadFileName(fileName)) continue;
                fetchedFiles.push(new File([blob], fileName, { type: blob.type || 'text/csv' }));
                fetchedThisUrl = true;
                break;
              } catch {
                // try next candidate
              }
            }
            if (!fetchedThisUrl) {
              needsLocalFolderScan = true;
            }
          }
          if (fetchedFiles.length > 0) {
            stageSlotFiles(s, fetchedFiles);
            urlMatchedTotal += fetchedFiles.length;
            urlSummaryParts.push(`${SLOT_LABELS[s]}: ${fetchedFiles.length}`);
          } else if (urlEntries.length === entries.length) {
            needsLocalFolderScan = true;
          }
        }
      }

      if (!needsLocalFolderScan && urlMatchedTotal > 0) {
        setNoticeMsg({
          type: 'success',
          text: `Loaded ${urlMatchedTotal} file${urlMatchedTotal === 1 ? '' : 's'} from URL (${urlSummaryParts.join(', ')}). Click Process to execute.`,
        });
        return;
      }

      if (!forceChooseFolder && cachedFolderFiles.length > 0) {
        applyPathFilterFromFiles(target, cachedFolderFiles, cachedFolderRootName, latestPaths);
        return;
      }

      if (!forceChooseFolder) {
        const savedHandle = await loadDirectoryHandleFromIdb();
        if (savedHandle && typeof savedHandle.queryPermission === 'function') {
          try {
            let perm = await savedHandle.queryPermission({ mode: 'read' });
            if (perm !== 'granted' && typeof savedHandle.requestPermission === 'function') {
              perm = await savedHandle.requestPermission({ mode: 'read' });
            }
            if (perm === 'granted') {
              const scanned = await scanDirectoryHandleFiles(savedHandle);
              setCachedFolderFiles(scanned.files);
              setCachedFolderRootName(scanned.rootName);
              setFolderScanMeta({
                totalFiles: scanned.totalFiles,
                durationMs: scanned.durationMs,
                rootName: scanned.rootName,
              });
              applyPathFilterFromFiles(target, scanned.files, scanned.rootName, latestPaths);
              return;
            }
          } catch {
            // Fall through to picker
          }
        }
      }

      const showDirPicker = (window as any).showDirectoryPicker;
      if (typeof showDirPicker === 'function') {
        try {
          const pickedHandle = await showDirPicker({ mode: 'read' });
          await saveDirectoryHandleToIdb(pickedHandle);
          const scanned = await scanDirectoryHandleFiles(pickedHandle);
          setCachedFolderFiles(scanned.files);
          setCachedFolderRootName(scanned.rootName);
          setFolderScanMeta({
            totalFiles: scanned.totalFiles,
            durationMs: scanned.durationMs,
            rootName: scanned.rootName,
          });
          applyPathFilterFromFiles(target, scanned.files, scanned.rootName, latestPaths);
          return;
        } catch (err: any) {
          if (err?.name === 'AbortError') {
            return;
          }
        }
      }

      folderTargetSlotRef.current = target;
      folderInputRef.current?.click();
    } finally {
      setIsLoadingFromPath(null);
    }
  };

  const normalizeNameStem = (name: string): string =>
    name
      .replace(/\.[^/.]+$/, '')
      .trim()
      .toLowerCase()
      .replace(/[\s_-]+/g, '');

  const findMatchedFileForSpec = (
    spec: SegmentLocalSpec,
    config: PathMappingConfig,
    folderFiles: File[],
    overridesMap: Partial<Record<SegmentLocalKey, File>>
  ): { file: File | null; source: 'manual' | 'folder' | 'staged' | 'uploaded' | null } => {
    const manualFile = overridesMap[spec.key];
    if (manualFile) {
      return { file: manualFile, source: 'manual' };
    }

    const overridePath = config.overrides[spec.key]?.trim();
    const effectivePath = overridePath || spec.getDefaultPath(config.baseFolder, config.targetDateYMD);
    const expectedNameLower = (overridePath ? extractFileNameFromPath(overridePath) : spec.getFileName(config.targetDateYMD)).toLowerCase();
    const expectedStem = normalizeNameStem(expectedNameLower);

    if (folderFiles.length > 0) {
      if (overridePath) {
        const directMatch = folderFiles.find(f => matchesConfiguredEntries(f, [effectivePath]));
        if (directMatch) return { file: directMatch, source: 'folder' };
      } else if (spec.subfolder) {
        const subLower = spec.subfolder.toLowerCase();
        const subExact = folderFiles.find(f => {
          const rawRel = fileRelativePathMap.get(f) || ((f as any).webkitRelativePath as string | undefined) || '';
          const rel = normalizePathForMatch(rawRel);
          return (
            rel.endsWith(`/${subLower}/${expectedNameLower}`) ||
            rel === `${subLower}/${expectedNameLower}` ||
            (rel.includes(`/${subLower}/`) && normalizeNameStem(f.name) === expectedStem)
          );
        });
        if (subExact) return { file: subExact, source: 'folder' };

        const nameExact = folderFiles.find(f => f.name.trim().toLowerCase() === expectedNameLower);
        if (nameExact) return { file: nameExact, source: 'folder' };

        if (spec.segmentId !== 'main_cohort') {
          const stemMatch = folderFiles.find(f => normalizeNameStem(f.name) === expectedStem);
          if (stemMatch) return { file: stemMatch, source: 'folder' };
        }
      } else {
        const rootMatch = folderFiles.find(f => {
          if (f.name.trim().toLowerCase() !== expectedNameLower) return false;
          const rawRel = fileRelativePathMap.get(f) || ((f as any).webkitRelativePath as string | undefined) || '';
          const relParts = normalizePathForMatch(rawRel).split('/').filter(Boolean);
          return relParts.length <= 2;
        });
        if (rootMatch) return { file: rootMatch, source: 'folder' };
        const anyMatch = folderFiles.find(f => f.name.trim().toLowerCase() === expectedNameLower);
        if (anyMatch) return { file: anyMatch, source: 'folder' };
        const stemMatch = folderFiles.find(f => normalizeNameStem(f.name) === expectedStem);
        if (stemMatch) return { file: stemMatch, source: 'folder' };
      }
    }

    const stagedHit = pendingSlotFiles[spec.slot].find(f => f.name.trim().toLowerCase() === expectedNameLower);
    if (stagedHit) return { file: stagedHit, source: 'staged' };

    const uploadedHit = uploadedFilesMap.get(expectedNameLower);
    if (uploadedHit?.rawFileObj || uploadedHit?.mainCohortFileObj) {
      return { file: uploadedHit.rawFileObj ?? uploadedHit.mainCohortFileObj ?? null, source: 'uploaded' };
    }
    if (uploadedHit) {
      return { file: new File([], uploadedHit.fileName), source: 'uploaded' };
    }

    return { file: null, source: null };
  };

  const segmentValidation = useMemo(() => {
    const localItems = SEGMENT_LOCAL_SPECS.map(spec => {
      const overridePath = pathConfig.overrides[spec.key]?.trim() || '';
      const defaultPath = spec.getDefaultPath(pathConfig.baseFolder, pathConfig.targetDateYMD);
      const effectivePath = overridePath || defaultPath;
      const isOverridden = Boolean(overridePath);
      const match = findMatchedFileForSpec(spec, pathConfig, cachedFolderFiles, manualOverrideFiles);
      const isFound = Boolean(match.file);
      return {
        spec,
        effectivePath,
        defaultPath,
        isOverridden,
        isFound,
        matchedFile: match.file,
        matchSource: match.source,
      };
    });

    const gsheetUrl = pathConfig.manualExcludeUrl.trim();
    const isGsheetLinked = isValidHttpUrl(gsheetUrl);
    const gsheetStagedOrUploaded =
      pendingSlotFiles.dnd.some(f => f.name.toLowerCase().includes('manual exclude list (google sheet)')) ||
      Array.from(uploadedFilesMap.keys()).some(k => k.includes('manual exclude list (google sheet)'));

    const foundLocalCount = localItems.filter(i => i.isFound).length;
    const totalLocalCount = localItems.length;

    const readinessBySegment: Record<SegmentGroupId, { total: number; ready: number }> = {
      main_cohort: { total: 1, ready: 0 },
      system_exclude: { total: 6, ready: 1 }, // 5 local + 1 Auto Google Sheet
      called_customers: { total: 1, ready: 0 },
    };

    for (const item of localItems) {
      if (item.isFound) {
        readinessBySegment[item.spec.segmentId].ready += 1;
      }
    }

    return {
      localItems,
      gsheetUrl,
      isGsheetLinked,
      gsheetStagedOrUploaded,
      foundLocalCount,
      totalLocalCount,
      readinessBySegment,
    };
  }, [pathConfig, cachedFolderFiles, manualOverrideFiles, pendingSlotFiles, uploadedFilesMap]);

  interface UnifiedQueueItem {
    id: string;
    kind: 'auto_gsheet' | 'local';
    fileName: string;
    displayName: string;
    variableName: string;
    segmentLabel: string;
    typeTag: 'XLSX' | 'CSV';
    slot: UploadSlot;
    specKey?: SegmentLocalKey;
    specLabel?: string;
    sizeBytes?: number;
    sizeLabel: string;
    file?: File;
    isAutoSource?: boolean;
  }

  const unifiedQueueItems = useMemo((): UnifiedQueueItem[] => {
    const items: UnifiedQueueItem[] = [
      {
        id: 'auto:manual_exclude',
        kind: 'auto_gsheet',
        fileName: 'Manual Exclude List (Google Sheet).csv',
        displayName: 'Manual Exclude (Google Sheet)',
        variableName: 'manual_exclude',
        segmentLabel: 'System Exclude',
        typeTag: 'CSV',
        slot: 'dnd',
        sizeLabel: 'Live CSV',
        isAutoSource: true,
        file:
          uploadedFilesMap.get('manual exclude list (google sheet).csv')?.rawFileObj ||
          pendingSlotFiles.dnd.find(f => f.name.toLowerCase() === 'manual exclude list (google sheet).csv'),
      },
    ];

    const seenNames = new Set<string>(['manual exclude list (google sheet).csv']);

    for (const item of segmentValidation.localItems) {
      if (item.isFound && item.matchedFile) {
        const lower = item.matchedFile.name.toLowerCase();
        seenNames.add(lower);
        items.push({
          id: `local:${item.spec.key}`,
          kind: 'local',
          fileName: item.matchedFile.name,
          displayName: item.matchedFile.name,
          variableName: item.spec.variableName,
          segmentLabel: item.spec.segmentLabel,
          typeTag: lower.endsWith('.csv') ? 'CSV' : 'XLSX',
          slot: item.spec.slot,
          specKey: item.spec.key,
          specLabel: item.spec.label,
          sizeBytes: item.matchedFile.size,
          sizeLabel: item.matchedFile.size > 0 ? formatFileSize(item.matchedFile.size) : 'Loaded',
          file: item.matchedFile,
        });
      }
    }

    // Also include any manually dropped/staged files not already matched to the 15 specs
    const extraSlots: UploadSlot[] = ['lead', 'acq', 'dnd', 'call'];
    for (const slot of extraSlots) {
      for (const f of pendingSlotFiles[slot]) {
        const lower = f.name.toLowerCase();
        if (seenNames.has(lower)) continue;
        seenNames.add(lower);
        items.push({
          id: `staged:${slot}:${lower}`,
          kind: 'local',
          fileName: f.name,
          displayName: f.name,
          variableName: slot,
          segmentLabel: SLOT_LABELS[slot],
          typeTag: lower.endsWith('.csv') ? 'CSV' : 'XLSX',
          slot,
          sizeBytes: f.size,
          sizeLabel: formatFileSize(f.size),
          file: f,
        });
      }
    }

    return items;
  }, [segmentValidation.localItems, pendingSlotFiles, uploadedFilesMap]);

  const getQueueItemTotalRatio = (item: Pick<UnifiedQueueItem, 'kind' | 'slot'>): number => {
    if (item.kind === 'auto_gsheet') return 2;
    if (item.slot === 'lead' || item.slot === 'call') return 3;
    return 1;
  };

  const fetchGoogleSheetExcludeCsv = async (
    urlToFetch?: string,
    quiet = false,
    signal?: AbortSignal
  ): Promise<File | null> => {
    const rawUrl = (urlToFetch ?? pathConfig.manualExcludeUrl).trim();
    if (!isValidHttpUrl(rawUrl)) {
      if (!quiet) {
        setGsheetFetchState({ status: 'error', message: 'Enter a valid Google Sheet CSV URL first.' });
      }
      return null;
    }

    setGsheetFetchState({ status: 'fetching', message: 'Fetching Google Sheet CSV...' });
    const candidates = resolveGoogleSheetCsvUrls(rawUrl);

    for (const candidateUrl of candidates) {
      if (signal?.aborted) {
        setGsheetFetchState({ status: 'idle' });
        return null;
      }
      try {
        const res = await fetch(candidateUrl, { signal });
        if (!res.ok) continue;
        const contentType = (res.headers.get('content-type') || '').toLowerCase();
        if (contentType.includes('text/html')) continue;
        const text = await res.text();
        if (signal?.aborted) {
          setGsheetFetchState({ status: 'idle' });
          return null;
        }
        if (!text || /^\s*<!doctype\s+html/i.test(text) || /^\s*<html\b/i.test(text)) continue;

        const file = new File([text], 'Manual Exclude List (Google Sheet).csv', { type: 'text/csv' });
        stageSlotFiles('dnd', [file]);
        setGsheetFetchState({
          status: 'loaded',
          fileName: file.name,
          message: `Fetched ${text.split(/\r?\n/).filter(Boolean).length.toLocaleString()} lines from Google Sheet`,
        });
        return file;
      } catch (err: any) {
        if (signal?.aborted || err?.name === 'AbortError') {
          setGsheetFetchState({ status: 'idle' });
          return null;
        }
        // Try next candidate URL
      }
    }

    if (signal?.aborted) {
      setGsheetFetchState({ status: 'idle' });
      return null;
    }

    const errText = 'Could not fetch Google Sheet CSV directly (check that the sheet is shared publicly / published as CSV). Link preserved.';
    setGsheetFetchState({ status: 'error', message: errText });
    if (!quiet) {
      setNoticeMsg({ type: 'warning', text: errText });
    }
    return null;
  };

  const applyBaseFolderAutoMatch = async (
    files: File[],
    rootName: string,
    configToUse: PathMappingConfig,
    alsoFetchGsheet = false
  ) => {
    const matchedBySlot: Record<UploadSlot, File[]> = { lead: [], acq: [], dnd: [], call: [] };
    let matchedLocalCount = 0;

    for (const spec of SEGMENT_LOCAL_SPECS) {
      const match = findMatchedFileForSpec(spec, configToUse, files, manualOverrideFiles);
      if (match.file) {
        matchedLocalCount++;
        if (match.source !== 'uploaded') {
          matchedBySlot[spec.slot].push(match.file);
        }
      }
    }

    if (matchedBySlot.lead.length > 0) stageSlotFiles('lead', matchedBySlot.lead);
    if (matchedBySlot.acq.length > 0) stageSlotFiles('acq', matchedBySlot.acq);
    if (matchedBySlot.dnd.length > 0) stageSlotFiles('dnd', matchedBySlot.dnd);
    if (matchedBySlot.call.length > 0) stageSlotFiles('call', matchedBySlot.call);

    if (alsoFetchGsheet && isValidHttpUrl(configToUse.manualExcludeUrl)) {
      await fetchGoogleSheetExcludeCsv(configToUse.manualExcludeUrl, true);
    }

    resetQueueProgressState();
    setHasCalculatedFilters(false);
    setErrorMsg(null);
    setNoticeMsg({
      type: matchedLocalCount === SEGMENT_LOCAL_SPECS.length ? 'success' : 'info',
      text: `Matched ${matchedLocalCount} of ${SEGMENT_LOCAL_SPECS.length} local files from "${rootName}" + 1 Auto Google Sheet. Click Process to run.`,
    });
  };

  const handleSelectBaseFolder = async () => {
    setErrorMsg(null);
    setIsLoadingFromPath('base');
    try {
      const showDirPicker = (window as any).showDirectoryPicker;
      if (typeof showDirPicker === 'function') {
        try {
          const pickedHandle = await showDirPicker({ mode: 'read' });
          await saveDirectoryHandleToIdb(pickedHandle);
          const scanned = await scanDirectoryHandleFiles(pickedHandle);
          setCachedFolderFiles(scanned.files);
          setCachedFolderRootName(scanned.rootName);
          setFolderScanMeta({
            totalFiles: scanned.totalFiles,
            durationMs: scanned.durationMs,
            rootName: scanned.rootName,
          });

          // Update baseFolder only if picked folder name differs from current tail (keep full Windows path if tail matches)
          // Never touch manualExcludeUrl on folder selection.
          let nextConfig = pathConfig;
          const cleanCurrent = trimTrailingPathSep(pathConfig.baseFolder);
          const currentTail = extractFileNameFromPath(cleanCurrent);
          if (scanned.rootName && currentTail.toLowerCase() !== scanned.rootName.toLowerCase()) {
            const sep = cleanCurrent.includes('\\') ? '\\' : '/';
            const parentIdx = Math.max(cleanCurrent.lastIndexOf('\\'), cleanCurrent.lastIndexOf('/'));
            const nextBase = parentIdx >= 0
              ? `${cleanCurrent.slice(0, parentIdx)}${sep}${scanned.rootName}`
              : scanned.rootName;
            nextConfig = { ...pathConfig, baseFolder: nextBase };
            setPathConfig(nextConfig);
          }

          await applyBaseFolderAutoMatch(scanned.files, scanned.rootName, nextConfig, false);
          return;
        } catch (err: any) {
          if (err?.name === 'AbortError') {
            return;
          }
          // Fall back to webkitdirectory input inside iframe/unsupported browsers
        }
      }

      folderTargetSlotRef.current = 'base';
      folderInputRef.current?.click();
    } finally {
      setIsLoadingFromPath(null);
    }
  };

  const handleTargetDateChange = (nextYMD: string) => {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(nextYMD)) return;
    if (isQueueProcessing) {
      handleCancelUnifiedProcess();
    }
    const nextConfig: PathMappingConfig = { ...pathConfig, targetDateYMD: nextYMD };
    setPathConfig(nextConfig);
    resetQueueProgressState();
    setHasCalculatedFilters(false);

    if (cachedFolderFiles.length > 0 && !nextConfig.overrides.main_cohort) {
      const mcSpec = SEGMENT_LOCAL_SPECS[0];
      const match = findMatchedFileForSpec(mcSpec, nextConfig, cachedFolderFiles, manualOverrideFiles);
      if (match.file && match.source !== 'uploaded') {
        setPendingSlotFiles(prev => ({ ...prev, lead: [match.file!] }));
      }
    }
  };

  const handleRowBrowseSelected = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    const targetKey = rowBrowseKeyRef.current;
    e.target.value = '';
    if (!file || !targetKey) return;

    const spec = SEGMENT_LOCAL_SPECS.find(s => s.key === targetKey);
    if (!spec) return;

    const rawRel = ((file as any).webkitRelativePath as string | undefined) || file.name;
    setManualOverrideFiles(prev => ({ ...prev, [targetKey]: file }));
    setPathConfig(prev => ({
      ...prev,
      overrides: { ...prev.overrides, [targetKey]: rawRel },
    }));
    stageSlotFiles(spec.slot, [file]);
    setNoticeMsg({
      type: 'success',
      text: `Overrode ${spec.variableName} with "${file.name}" and added to queue.`,
    });
  };

  const handleFolderSelected = (e: React.ChangeEvent<HTMLInputElement>) => {
    const fileList = e.target.files;
    if (!fileList || fileList.length === 0) {
      e.target.value = '';
      return;
    }

    const t0 = performance.now();
    const allIncoming = Array.from(fileList);
    const validFiles = allIncoming.filter(f => {
      const lower = f.name.trim().toLowerCase();
      return !lower.startsWith('~$') && isSupportedUploadFileName(lower);
    });
    const durationMs = Math.max(1, Math.round(performance.now() - t0));

    const firstRel = ((allIncoming[0] as any)?.webkitRelativePath as string | undefined) || '';
    const rootName = firstRel.includes('/') ? firstRel.split('/')[0] : 'Selected Folder';

    setCachedFolderFiles(validFiles);
    setCachedFolderRootName(rootName);
    setFolderScanMeta({
      totalFiles: allIncoming.length,
      durationMs,
      rootName,
    });

    if (folderTargetSlotRef.current === 'base') {
      let nextConfig = pathConfig;
      const cleanCurrent = trimTrailingPathSep(pathConfig.baseFolder);
      const currentTail = extractFileNameFromPath(cleanCurrent);
      if (rootName && currentTail.toLowerCase() !== rootName.toLowerCase()) {
        const sep = cleanCurrent.includes('\\') ? '\\' : '/';
        const parentIdx = Math.max(cleanCurrent.lastIndexOf('\\'), cleanCurrent.lastIndexOf('/'));
        const nextBase = parentIdx >= 0
          ? `${cleanCurrent.slice(0, parentIdx)}${sep}${rootName}`
          : rootName;
        nextConfig = { ...pathConfig, baseFolder: nextBase };
        setPathConfig(nextConfig);
      }
      void applyBaseFolderAutoMatch(validFiles, rootName, nextConfig, false);
    } else {
      applyPathFilterFromFiles(folderTargetSlotRef.current, validFiles, rootName, slotFilePaths);
    }
    e.target.value = '';
  };

  const parseSingleFileIntoMap = async (
    file: File,
    slot: UploadSlot,
    targetMap: Map<string, StoredFile>,
    dateCache: Map<string | number, { ymd: string; utc: number } | null>,
    onFileProgress: (frac: number, stageMsg: string) => void,
    meta?: { specKey?: SegmentLocalKey; specLabel?: string },
    shouldCancel?: () => boolean
  ): Promise<{ ok: boolean; cancelled?: boolean; error?: string; hasCohort?: boolean; hasMainCohort?: boolean }> => {
    const yieldFrame = () => new Promise<void>(r => window.requestAnimationFrame(() => r()));
    const lowerName = file.name.toLowerCase();
    const isCsv = lowerName.endsWith('.csv');

    if (shouldCancel?.()) return { ok: false, cancelled: true };

    // Segment 1: Main Cohort
    if (slot === 'lead' || (slot !== 'acq' && slot !== 'call' && isMainCohortFileName(file.name))) {
      if (isCsv) {
        onFileProgress(0.15, 'Streaming CSV');
        const csvMc = await streamExtractMainCohortFromCsv(file, (frac, msg) => onFileProgress(frac, msg));
        if (shouldCancel?.()) return { ok: false, cancelled: true };
        if (!csvMc) {
          return { ok: false, error: `Unable to read Main Cohort CSV file "${file.name}".` };
        }
        targetMap.set(lowerName, {
          fileName: file.name,
          uploadSlot: 'lead',
          isCohort: false,
          isMainCohort: true,
          mainCohortSheetName: csvMc.mcSheetName,
          mainCohortRows: csvMc.mcRows,
          mainCohortFileObj: file,
          rawFileObj: file,
        });
        return { ok: true, hasMainCohort: true };
      }

      let streamedMc: { mcSheetName: string; mcRows: MainCohortRow[] } | null = null;
      if (lowerName.endsWith('.xlsx') && typeof DecompressionStream !== 'undefined') {
        onFileProgress(0.15, 'Reading file');
        streamedMc = await streamExtractMainCohortFromXlsx(file, (frac, msg) => onFileProgress(frac, msg), true);
        if (shouldCancel?.()) return { ok: false, cancelled: true };
      }
      if (streamedMc) {
        targetMap.set(lowerName, {
          fileName: file.name,
          uploadSlot: 'lead',
          isCohort: false,
          isMainCohort: true,
          mainCohortSheetName: streamedMc.mcSheetName,
          mainCohortRows: streamedMc.mcRows,
          mainCohortFileObj: file,
          rawFileObj: file,
        });
        return { ok: true, hasMainCohort: true };
      }

      onFileProgress(0.22, 'Reading file');
      await yieldFrame();
      if (shouldCancel?.()) return { ok: false, cancelled: true };
      const data = await file.arrayBuffer();
      if (shouldCancel?.()) return { ok: false, cancelled: true };

      onFileProgress(0.45, 'Parsing workbook');
      await yieldFrame();
      if (shouldCancel?.()) return { ok: false, cancelled: true };
      const workbook = readWorkbookSafely(data, true);
      const validSheets = workbook.SheetNames.filter(n => Boolean(workbook.Sheets[n]?.['!ref']));
      const mcSheetName =
        validSheets.find(n => n.trim().toLowerCase() === 'main_cohort') ||
        validSheets.find(n => n.trim().toLowerCase().replace(/[\s-]+/g, '_') === 'main_cohort') ||
        validSheets[0];

      if (!mcSheetName || !workbook.Sheets[mcSheetName]?.['!ref']) {
        return { ok: false, error: `File "${file.name}" does not contain a readable "main_cohort" worksheet.` };
      }

      onFileProgress(0.75, `Extracting ${mcSheetName}`);
      await yieldFrame();
      if (shouldCancel?.()) return { ok: false, cancelled: true };
      const mcRows = extractMainCohortRows(workbook.Sheets[mcSheetName]);
      onFileProgress(0.95, 'Indexing cohort rows');
      await yieldFrame();
      targetMap.set(lowerName, {
        fileName: file.name,
        uploadSlot: 'lead',
        isCohort: false,
        isMainCohort: true,
        mainCohortSheetName: mcSheetName,
        mainCohortRows: mcRows,
        mainCohortBuffer: data,
        mainCohortFileObj: file,
        rawFileObj: file,
      });
      return { ok: true, hasMainCohort: true };
    }

    // Acquisition Lead Files (if any manually staged)
    if (slot === 'acq') {
      if (isCsv) {
        const csvMsisdns = await streamExtractDndFromCsv(file, (frac, msg) => onFileProgress(frac, msg));
        if (shouldCancel?.()) return { ok: false, cancelled: true };
        if (!csvMsisdns) {
          return { ok: false, error: `Unable to read Acquisition Lead CSV file "${file.name}".` };
        }
        targetMap.set(lowerName, {
          fileName: file.name,
          uploadSlot: 'acq',
          isCohort: false,
          isAcquisitionLead: true,
          acqSpecKey: meta?.specKey,
          acqLabel: meta?.specLabel,
          msisdns: csvMsisdns,
          rawFileObj: file,
        });
        return { ok: true };
      }

      if (file.size >= 15 * 1024 * 1024 && lowerName.endsWith('.xlsx') && typeof DecompressionStream !== 'undefined') {
        const streamedMsisdns = await streamExtractDndFromXlsx(file, (frac, msg) => onFileProgress(frac, msg));
        if (shouldCancel?.()) return { ok: false, cancelled: true };
        if (streamedMsisdns) {
          targetMap.set(lowerName, {
            fileName: file.name,
            uploadSlot: 'acq',
            isCohort: false,
            isAcquisitionLead: true,
            acqSpecKey: meta?.specKey,
            acqLabel: meta?.specLabel,
            msisdns: streamedMsisdns,
            rawFileObj: file,
          });
          return { ok: true };
        }
      }

      onFileProgress(0.28, 'Reading file');
      await yieldFrame();
      if (shouldCancel?.()) return { ok: false, cancelled: true };
      const data = await file.arrayBuffer();
      if (shouldCancel?.()) return { ok: false, cancelled: true };
      onFileProgress(0.6, 'Parsing workbook');
      await yieldFrame();
      const workbook = readWorkbookSafely(data, false);
      const validSheetNames = workbook.SheetNames.filter(n => Boolean(workbook.Sheets[n]?.['!ref']));
      const firstSheetName = validSheetNames[0];
      const worksheet = firstSheetName ? workbook.Sheets[firstSheetName] : undefined;
      onFileProgress(0.85, 'Extracting MSISDNs');
      await yieldFrame();
      const msisdns = extractStandardMsisdns(worksheet);
      targetMap.set(lowerName, {
        fileName: file.name,
        uploadSlot: 'acq',
        isCohort: false,
        isAcquisitionLead: true,
        acqSpecKey: meta?.specKey,
        acqLabel: meta?.specLabel,
        msisdns,
        rawFileObj: file,
      });
      return { ok: true };
    }

    // CSV DND / Call Details
    if (isCsv) {
      if (slot === 'call') {
        const csvCohortRows = await streamExtractCohortFromCsv(file, dateCache, (frac, msg) => onFileProgress(frac, msg));
        if (shouldCancel?.()) return { ok: false, cancelled: true };
        if (!csvCohortRows) {
          return { ok: false, error: `Unable to read Call Details CSV file "${file.name}".` };
        }
        targetMap.set(lowerName, {
          fileName: file.name,
          uploadSlot: 'call',
          isCohort: true,
          cohortRows: csvCohortRows,
          rawFileObj: file,
        });
        return { ok: true, hasCohort: true };
      }
      const csvMsisdns = await streamExtractDndFromCsv(file, (frac, msg) => onFileProgress(frac, msg));
      if (shouldCancel?.()) return { ok: false, cancelled: true };
      if (!csvMsisdns) {
        return { ok: false, error: `Unable to read Exclude CSV file "${file.name}".` };
      }
      targetMap.set(lowerName, {
        fileName: file.name,
        uploadSlot: 'dnd',
        isCohort: false,
        msisdns: csvMsisdns,
        rawFileObj: file,
      });
      return { ok: true };
    }

    // Large XLSX streaming (>= 15MB)
    if (file.size >= 15 * 1024 * 1024 && lowerName.endsWith('.xlsx') && typeof DecompressionStream !== 'undefined') {
      if (slot === 'call') {
        const streamedRows = await streamExtractCohortFromXlsx(file, dateCache, (frac, msg) => onFileProgress(frac, msg));
        if (shouldCancel?.()) return { ok: false, cancelled: true };
        if (streamedRows) {
          targetMap.set(lowerName, {
            fileName: file.name,
            uploadSlot: 'call',
            isCohort: true,
            cohortRows: streamedRows,
            rawFileObj: file,
          });
          return { ok: true, hasCohort: true };
        }
      } else {
        const streamedMsisdns = await streamExtractDndFromXlsx(file, (frac, msg) => onFileProgress(frac, msg));
        if (shouldCancel?.()) return { ok: false, cancelled: true };
        if (streamedMsisdns) {
          targetMap.set(lowerName, {
            fileName: file.name,
            uploadSlot: 'dnd',
            isCohort: false,
            msisdns: streamedMsisdns,
            rawFileObj: file,
          });
          return { ok: true };
        }
      }
    }

    onFileProgress(0.24, 'Reading file');
    await yieldFrame();
    if (shouldCancel?.()) return { ok: false, cancelled: true };
    const data = await file.arrayBuffer();
    if (shouldCancel?.()) return { ok: false, cancelled: true };

    onFileProgress(0.45, 'Parsing workbook');
    await yieldFrame();
    if (shouldCancel?.()) return { ok: false, cancelled: true };
    let workbook: XLSX.WorkBook | null = null;
    try {
      workbook = readWorkbookSafely(data, false);
    } catch {
      workbook = null;
    }

    if (!workbook) {
      if (lowerName.endsWith('.xlsx') && typeof DecompressionStream !== 'undefined') {
        if (slot === 'call') {
          const streamedRows = await streamExtractCohortFromXlsx(file, dateCache, (frac, msg) => onFileProgress(frac, msg));
          if (shouldCancel?.()) return { ok: false, cancelled: true };
          if (streamedRows) {
            targetMap.set(lowerName, {
              fileName: file.name,
              uploadSlot: 'call',
              isCohort: true,
              cohortRows: streamedRows,
              rawFileObj: file,
            });
            return { ok: true, hasCohort: true };
          }
        } else {
          const streamedMsisdns = await streamExtractDndFromXlsx(file, (frac, msg) => onFileProgress(frac, msg));
          if (shouldCancel?.()) return { ok: false, cancelled: true };
          if (streamedMsisdns) {
            targetMap.set(lowerName, {
              fileName: file.name,
              uploadSlot: 'dnd',
              isCohort: false,
              msisdns: streamedMsisdns,
              rawFileObj: file,
            });
            return { ok: true };
          }
        }
      }
      return { ok: false, error: `Unable to parse workbook "${file.name}".` };
    }

    const date1904 = Boolean((workbook as any).Workbook?.WBProps?.date1904);
    onFileProgress(0.62, 'Extracting records');
    await yieldFrame();
    if (shouldCancel?.()) return { ok: false, cancelled: true };

    if (slot === 'call' || isCohortWorkbook(lowerName, workbook)) {
      const sheetNames = workbook.SheetNames.filter(n => Boolean(workbook!.Sheets[n]?.['!ref']));
      const s1Name =
        sheetNames.find(n => n.toLowerCase().trim() === 'sheet1') ||
        sheetNames.find(n => n.toLowerCase().includes('dial')) ||
        sheetNames[0];
      const s2Name =
        sheetNames.find(n => n.toLowerCase().trim() === 'sheet2') ||
        sheetNames.find(n => n.toLowerCase().includes('ans') && n !== s1Name) ||
        sheetNames.find(n => n !== s1Name);

      const s1Rows = s1Name ? extractCohortSheetRows(workbook.Sheets[s1Name], 'Sheet1', dateCache, date1904) : [];
      onFileProgress(0.84, 'Parsing Sheet2');
      await yieldFrame();
      if (shouldCancel?.()) return { ok: false, cancelled: true };
      const s2Rows = s2Name && s2Name !== s1Name ? extractCohortSheetRows(workbook.Sheets[s2Name], 'Sheet2', dateCache, date1904) : [];
      onFileProgress(0.95, 'Finalizing records');
      await yieldFrame();

      targetMap.set(lowerName, {
        fileName: file.name,
        uploadSlot: 'call',
        isCohort: true,
        cohortRows: s1Rows.concat(s2Rows),
        rawFileObj: file,
      });
      return { ok: true, hasCohort: true };
    }

    const validSheetNames = workbook.SheetNames.filter(n => Boolean(workbook!.Sheets[n]?.['!ref']));
    const firstSheetName = validSheetNames[0];
    const worksheet = firstSheetName ? workbook.Sheets[firstSheetName] : undefined;
    const msisdns = extractStandardMsisdns(worksheet);
    onFileProgress(0.92, 'Indexing MSISDNs');
    await yieldFrame();
    targetMap.set(lowerName, {
      fileName: file.name,
      uploadSlot: 'dnd',
      isCohort: false,
      msisdns,
      rawFileObj: file,
    });
    return { ok: true };
  };

  const runUnifiedProcess = async () => {
    if (isQueueProcessing || isLoading) return;
    const items = unifiedQueueItems;
    if (items.length === 0) return;

    stopQueueRafLoop();
    const totalCount = items.length;
    const startedAt = performance.now();
    const abortController = new AbortController();
    queueAbortControllerRef.current = abortController;
    queueCancelRequestedRef.current = false;

    setIsQueueProcessing(true);
    setErrorMsg(null);
    setNoticeMsg(null);

    const liveRows: Record<string, LiveQueueRowState> = {};
    const initProgressMap: Record<string, QueueRowProgress> = {};
    const itemOrder: string[] = [];

    for (const it of items) {
      const totalRatio = getQueueItemTotalRatio(it);
      itemOrder.push(it.id);
      liveRows[it.id] = {
        status: 'idle',
        targetPct: 0,
        displayPct: 0,
        doneRatio: 0,
        totalRatio,
        detail: 'Queued',
      };
      initProgressMap[it.id] = {
        status: 'idle',
        pct: 0,
        doneRatio: 0,
        totalRatio,
        detail: 'Queued',
      };
    }

    liveQueueStateRef.current = {
      active: true,
      startedAt,
      totalCount,
      activeItemId: items[0].id,
      activeLabel: items[0].displayName,
      stageText: 'Starting queue...',
      completedCount: 0,
      itemOrder,
      rows: liveRows,
    };

    setQueueProgressMap(initProgressMap);
    setActiveProcessBanner({
      isRunning: true,
      activeLabel: items[0].displayName,
      stageText: 'Starting queue...',
      completedCount: 0,
      totalCount,
      overallPct: 0,
      elapsedMs: 0,
    });

    const flushLiveSnapshot = (isRunning: boolean) => {
      const live = liveQueueStateRef.current;
      if (!live) return;

      const nextProgMap: Record<string, QueueRowProgress> = {};
      let pctSum = 0;

      for (const id of live.itemOrder) {
        const r = live.rows[id];
        if (!r) continue;
        let shownPct: number;
        let doneRatio: number;

        if (r.status === 'done') {
          if (r.displayPct >= 99.5) {
            r.displayPct = 100;
            shownPct = 100;
            doneRatio = r.totalRatio;
          } else {
            shownPct = Math.min(99, Math.max(0, Math.round(r.displayPct)));
            doneRatio = Math.min(r.totalRatio - 1, Math.floor((shownPct / 100) * r.totalRatio));
          }
        } else if (r.status === 'error' || r.status === 'cancelled' || r.status === 'idle') {
          shownPct = 0;
          doneRatio = 0;
        } else {
          shownPct = Math.min(99, Math.max(0, Math.round(r.displayPct)));
          doneRatio = Math.min(r.totalRatio - 1, Math.floor((shownPct / 100) * r.totalRatio));
        }

        r.doneRatio = doneRatio;
        pctSum += r.status === 'error' || r.status === 'cancelled' ? 0 : r.displayPct;
        nextProgMap[id] = {
          status: r.status,
          pct: shownPct,
          doneRatio,
          totalRatio: r.totalRatio,
          detail: r.detail,
        };
      }

      const overallPct = live.totalCount > 0 ? Math.min(100, Math.max(0, pctSum / live.totalCount)) : 0;

      setQueueProgressMap(nextProgMap);
      setActiveProcessBanner({
        isRunning,
        activeLabel: live.activeLabel,
        stageText: live.stageText,
        completedCount: live.completedCount,
        totalCount: live.totalCount,
        overallPct,
        elapsedMs: Math.round(performance.now() - live.startedAt),
      });
    };

    let lastRafTime = performance.now();
    const runRafTick = (now: number) => {
      const live = liveQueueStateRef.current;
      if (!live || !live.active) return;

      const dt = Math.min(0.05, Math.max(0.001, (now - lastRafTime) / 1000));
      lastRafTime = now;

      let hasAnimatingRows = false;
      for (const id of live.itemOrder) {
        const r = live.rows[id];
        if (!r) continue;

        if (r.status === 'processing') {
          hasAnimatingRows = true;
          const creepTarget = 96;
          if (r.displayPct < creepTarget) {
            const creepRate = Math.max(dt * 18, (creepTarget - r.displayPct) * Math.min(1, dt * 2.5));
            r.displayPct = Math.min(creepTarget, r.displayPct + creepRate);
          }
        } else if (r.status === 'done' && r.displayPct < 100) {
          hasAnimatingRows = true;
          const finishStep = Math.max(dt * 240, (100 - r.displayPct) * Math.min(1, dt * 20));
          r.displayPct = Math.min(100, r.displayPct + finishStep);
          if (100 - r.displayPct < 0.35) {
            r.displayPct = 100;
          }
        }
      }

      flushLiveSnapshot(true);

      if (live.active || hasAnimatingRows) {
        queueRafIdRef.current = window.requestAnimationFrame(runRafTick);
      } else {
        queueRafIdRef.current = null;
      }
    };

    queueRafIdRef.current = window.requestAnimationFrame(runRafTick);

    const yieldFrame = () => new Promise<void>(r => window.requestAnimationFrame(() => r()));
    const nextMap = new Map(uploadedFilesMap);
    const dateCache = new Map<string | number, { ymd: string; utc: number } | null>();
    let completedCount = 0;
    let errorCount = 0;
    let lastError = '';

    try {
      await Promise.all(
        items.map(async (item) => {
          if (queueCancelRequestedRef.current) return;
          const live = liveQueueStateRef.current;
          if (live) {
            live.activeItemId = item.id;
            live.activeLabel = item.displayName;
            live.stageText = 'Reading file';
            const rowState = live.rows[item.id];
            if (rowState) {
              rowState.status = 'processing';
              rowState.targetPct = 10;
              rowState.displayPct = Math.max(rowState.displayPct, 2);
              rowState.detail = 'Reading file';
            }
          }

          let fileToParse = item.file;
          if (item.kind === 'auto_gsheet') {
            if (isValidHttpUrl(pathConfig.manualExcludeUrl)) {
              if (liveQueueStateRef.current) {
                liveQueueStateRef.current.stageText = 'Fetching Google Sheet CSV';
                const rowState = liveQueueStateRef.current.rows[item.id];
                if (rowState) {
                  rowState.targetPct = 28;
                  rowState.detail = 'Fetching Google Sheet CSV';
                }
              }
              const fetched = await fetchGoogleSheetExcludeCsv(
                pathConfig.manualExcludeUrl,
                true,
                abortController.signal
              );
              if (queueCancelRequestedRef.current) return;

              if (fetched) {
                fileToParse = fetched;
                if (liveQueueStateRef.current) {
                  liveQueueStateRef.current.stageText = 'Extracting CSV records';
                  const rowState = liveQueueStateRef.current.rows[item.id];
                  if (rowState) {
                    rowState.targetPct = 55;
                    rowState.detail = 'Extracting CSV records';
                  }
                }
              } else {
                errorCount++;
                lastError = 'Could not fetch Google Sheet CSV (check public/CSV link in Settings).';
                completedCount++;
                if (liveQueueStateRef.current) {
                  liveQueueStateRef.current.completedCount = completedCount;
                  const rowState = liveQueueStateRef.current.rows[item.id];
                  if (rowState) {
                    rowState.status = 'error';
                    rowState.targetPct = 0;
                    rowState.displayPct = 0;
                    rowState.doneRatio = 0;
                    rowState.detail = 'Fetch failed';
                  }
                }
                return;
              }
            } else {
              completedCount++;
              if (liveQueueStateRef.current) {
                liveQueueStateRef.current.completedCount = completedCount;
                const rowState = liveQueueStateRef.current.rows[item.id];
                if (rowState) {
                  rowState.status = 'done';
                  rowState.targetPct = 100;
                  rowState.displayPct = 100;
                  rowState.doneRatio = rowState.totalRatio;
                  rowState.detail = 'No URL configured';
                }
              }
              return;
            }
          }

          if (!fileToParse) {
            completedCount++;
            if (liveQueueStateRef.current) {
              liveQueueStateRef.current.completedCount = completedCount;
              const rowState = liveQueueStateRef.current.rows[item.id];
              if (rowState) {
                rowState.status = 'error';
                rowState.targetPct = 0;
                rowState.displayPct = 0;
                rowState.doneRatio = 0;
                rowState.detail = 'File unavailable';
              }
            }
            return;
          }

          const baseFracOffset = item.kind === 'auto_gsheet' ? 55 : 12;
          const fracSpan = item.kind === 'auto_gsheet' ? 40 : 83;

          const res = await parseSingleFileIntoMap(
            fileToParse,
            item.slot,
            nextMap,
            dateCache,
            (frac, stageMsg) => {
              const liveInner = liveQueueStateRef.current;
              if (!liveInner || queueCancelRequestedRef.current) return;
              const target = Math.min(96, Math.max(baseFracOffset, baseFracOffset + frac * fracSpan));
              const label = stageMsg || 'Reading file';
              liveInner.stageText = label;
              const rowState = liveInner.rows[item.id];
              if (rowState && rowState.status === 'processing') {
                rowState.targetPct = Math.max(rowState.targetPct, target);
                rowState.detail = label;
              }
            },
            { specKey: item.specKey, specLabel: item.specLabel },
            () => queueCancelRequestedRef.current
          );

          if (queueCancelRequestedRef.current || res.cancelled) {
            return;
          }

          completedCount++;
          if (liveQueueStateRef.current) {
            liveQueueStateRef.current.completedCount = completedCount;
            const rowState = liveQueueStateRef.current.rows[item.id];
            if (rowState) {
              if (res.ok) {
                rowState.status = 'done';
                rowState.targetPct = 100;
                rowState.detail = 'Completed';
              } else {
                errorCount++;
                lastError = res.error || `Failed to parse ${item.displayName}`;
                rowState.status = 'error';
                rowState.targetPct = 0;
                rowState.displayPct = 0;
                rowState.doneRatio = 0;
                rowState.detail = res.error || 'Error';
              }
            }
          }
        })
      );

      if (queueCancelRequestedRef.current) {
        stopQueueRafLoop();
        const finalElapsed = Math.round(performance.now() - startedAt);
        const cancelledMap: Record<string, QueueRowProgress> = {};
        for (const it of items) {
          const totalRatio = getQueueItemTotalRatio(it);
          cancelledMap[it.id] = {
            status: 'cancelled',
            pct: 0,
            doneRatio: 0,
            totalRatio,
            detail: 'Cancelled',
          };
        }
        liveQueueStateRef.current = null;
        setQueueProgressMap(cancelledMap);
        setActiveProcessBanner({
          isRunning: false,
          activeLabel: 'Queue cancelled',
          stageText: 'Cancelled',
          completedCount,
          totalCount,
          overallPct: 0,
          elapsedMs: finalElapsed,
        });
        setNoticeMsg({
          type: 'warning',
          text: `Processing cancelled after ${(finalElapsed / 1000).toFixed(1)}s. Progress has been reset.`,
        });
        return;
      }

      // Let all completed bars smoothly glide to 100% before finalizing banner
      const settleStart = performance.now();
      while (
        !queueCancelRequestedRef.current &&
        performance.now() - settleStart < 450 &&
        items.some(it => {
          const r = liveQueueStateRef.current?.rows[it.id];
          return r && r.status === 'done' && r.displayPct < 100;
        })
      ) {
        await yieldFrame();
      }

      if (liveQueueStateRef.current) {
        for (const id of liveQueueStateRef.current.itemOrder) {
          const r = liveQueueStateRef.current.rows[id];
          if (r && r.status === 'done') {
            r.targetPct = 100;
            r.displayPct = 100;
            r.doneRatio = r.totalRatio;
          }
        }
        liveQueueStateRef.current.activeLabel = 'All queued sources';
        liveQueueStateRef.current.stageText =
          errorCount > 0 ? `Completed with ${errorCount} warning(s)` : 'Processing complete';
        liveQueueStateRef.current.completedCount = totalCount;
        flushLiveSnapshot(false);
      }

      stopQueueRafLoop();
      setUploadedFilesMap(nextMap);
      setPendingSlotFiles({ lead: [], acq: [], dnd: [], call: [] });
      setHasSubmitted(true);
      setHasCalculatedFilters(false);

      const finalElapsed = Math.round(performance.now() - startedAt);
      const finalOverallPct =
        errorCount === 0
          ? 100
          : Math.round((((totalCount - errorCount) / Math.max(1, totalCount)) * 100) * 10) / 10;

      setActiveProcessBanner({
        isRunning: false,
        activeLabel: 'All queued sources',
        stageText: errorCount > 0 ? `Completed with ${errorCount} warning(s)` : 'Processing complete',
        completedCount: totalCount,
        totalCount,
        overallPct: finalOverallPct,
        elapsedMs: finalElapsed,
      });

      if (lastError) {
        setNoticeMsg({ type: 'warning', text: lastError });
      }
    } catch (err: any) {
      stopQueueRafLoop();
      if (queueCancelRequestedRef.current || err?.name === 'AbortError') {
        setNoticeMsg({ type: 'warning', text: 'Processing cancelled.' });
      } else {
        setErrorMsg('Error processing queue: ' + (err?.message || 'Unknown error'));
      }
    } finally {
      stopQueueRafLoop();
      queueAbortControllerRef.current = null;
      queueCancelRequestedRef.current = false;
      setIsQueueProcessing(false);
    }
  };

  const processPendingUpload = async () => {
    await runUnifiedProcess();
  };

  const deduplicatedRecords = useMemo(() => {
    const allRecords: ProcessedRecord[] = [];

    uploadedFilesMap.forEach((stored) => {
      if (!stored.isCohort && !stored.isMainCohort && !stored.isAcquisitionLead && stored.msisdns) {
        const { status, priority } = getStatusAndPriority(stored.fileName);
        const list = stored.msisdns;
        for (let i = 0; i < list.length; i++) {
          allRecords.push({
            msisdn: list[i],
            status,
            priority,
            fileName: stored.fileName
          });
        }
      }
    });

    allRecords.sort((a, b) => a.priority - b.priority);

    const msisdnMap = new Map<string, ProcessedRecord>();
    for (let i = 0; i < allRecords.length; i++) {
      const rec = allRecords[i];
      if (!msisdnMap.has(rec.msisdn)) {
        msisdnMap.set(rec.msisdn, rec);
      }
    }

    return Array.from(msisdnMap.values());
  }, [uploadedFilesMap, mappingRules]);

  const cohortRows = useMemo(() => {
    const cohortLists: CohortCallRow[][] = [];
    uploadedFilesMap.forEach((stored) => {
      if (stored.isCohort && stored.cohortRows && stored.cohortRows.length > 0) {
        cohortLists.push(stored.cohortRows);
      }
    });
    if (cohortLists.length === 0) return [];
    if (cohortLists.length === 1) return cohortLists[0];
    const rows: CohortCallRow[] = [];
    for (let i = 0; i < cohortLists.length; i++) {
      const list = cohortLists[i];
      for (let k = 0; k < list.length; k++) {
        rows.push(list[k]);
      }
    }
    return rows;
  }, [uploadedFilesMap]);

  const masterMsisdnSet = useMemo(() => {
    const set = new Set<string>();
    for (let i = 0; i < deduplicatedRecords.length; i++) {
      set.add(deduplicatedRecords[i].msisdn);
    }
    return set;
  }, [deduplicatedRecords]);

  const filteredCohortRows = useMemo(() => {
    if (cohortRows.length === 0) return [] as FilteredCohortRow[];

    const activeRanges = submittedCohortSegments.map(seg => {
      const startYMD = seg.useCustomDates
        ? seg.startDate
        : shiftYMD(todayYMD, -Math.max(0, seg.days));
      const endYMD = seg.useCustomDates ? seg.endDate : todayYMD;
      return {
        ...seg,
        startUTC: ymdToUTC(startYMD),
        endUTC: ymdToUTC(endYMD),
        isAqn: seg.group === 'Acquisition',
        isRtn: seg.group === 'Retention',
      };
    });

    const seenIncomingMsisdns = new Set<string>();
    const result: FilteredCohortRow[] = [];

    for (let i = 0; i < cohortRows.length; i++) {
      const row = cohortRows[i];
      if (row.dayUTC === null) continue;
      if (masterMsisdnSet.has(row.msisdn) || seenIncomingMsisdns.has(row.msisdn)) continue;

      for (let j = 0; j < activeRanges.length; j++) {
        const seg = activeRanges[j];
        if (row.sheetSource !== seg.sheet) continue;

        if (row.dayUTC >= seg.startUTC && row.dayUTC <= seg.endUTC) {
          if (seg.isAqn && row.segHint === 'rtn') continue;
          if (seg.isRtn && row.segHint === 'aqn') continue;

          seenIncomingMsisdns.add(row.msisdn);
          result.push({ ...row, matchedSegment: seg.label });
          break;
        }
      }
    }

    return result;
  }, [cohortRows, submittedCohortSegments, todayYMD, masterMsisdnSet]);

  const visibleMainRows = deduplicatedRecords;

  const summaryStats = useMemo(() => {
    let kamCount = 0;
    let metabaseCount = 0;
    let manualExcludeCount = 0;
    let recentOrderedCount = 0;
    let extraDndCount = 0;
    let orderedCustomerCount = 0;
    let allDndUniqueCount = 0;

    for (let i = 0; i < deduplicatedRecords.length; i++) {
      const statusLower = deduplicatedRecords[i].status.trim().toLowerCase();
      if (statusLower === 'ordered customer') {
        orderedCustomerCount++;
      } else {
        allDndUniqueCount++;
        if (statusLower === 'kam tagged customer') {
          kamCount++;
        } else if (statusLower === 'metabase dnd') {
          metabaseCount++;
        } else if (statusLower === 'manual exclude list') {
          manualExcludeCount++;
        } else if (statusLower === 'recent ordered customer') {
          recentOrderedCount++;
        } else if (statusLower === 'extra dnd list lead') {
          extraDndCount++;
        }
      }
    }

    let acquisitionCalledCount = 0;
    let retentionCalledCount = 0;
    for (let i = 0; i < filteredCohortRows.length; i++) {
      const seg = filteredCohortRows[i].matchedSegment;
      if (seg.startsWith('Acquisition')) {
        acquisitionCalledCount++;
      } else if (seg.startsWith('Retention')) {
        retentionCalledCount++;
      }
    }

    return {
      kamCount,
      metabaseCount,
      manualExcludeCount,
      recentOrderedCount,
      extraDndCount,
      orderedCustomerCount,
      allDndUniqueCount,
      acquisitionCalledCount,
      retentionCalledCount,
    };
  }, [deduplicatedRecords, filteredCohortRows]);

  const acquisitionLeadSummaries = useMemo(() => {
    const allDndSet = new Set<string>();
    const orderedSet = new Set<string>();
    for (let i = 0; i < visibleMainRows.length; i++) {
      const rec = visibleMainRows[i];
      const key = rec.msisdn.trim();
      if (!key) continue;
      if (rec.status.trim().toLowerCase() === 'ordered customer') orderedSet.add(key);
      else allDndSet.add(key);
    }
    const acqCalledSet = new Set<string>();
    for (let i = 0; i < filteredCohortRows.length; i++) {
      const r = filteredCohortRows[i];
      if (r.matchedSegment.startsWith('Acquisition')) {
        acqCalledSet.add(r.msisdn.trim());
      }
    }

    const list: Array<{
      fileName: string;
      label: string;
      rawCount: number;
      excludedCount: number;
      readyMsisdns: string[];
    }> = [];

    uploadedFilesMap.forEach((stored) => {
      if (!stored.isAcquisitionLead || !stored.msisdns) return;
      const seen = new Set<string>();
      const ready: string[] = [];
      let rawCount = 0;
      for (let i = 0; i < stored.msisdns.length; i++) {
        const m = stored.msisdns[i].trim();
        if (!m) continue;
        rawCount++;
        if (seen.has(m)) continue;
        seen.add(m);
        if (!allDndSet.has(m) && !acqCalledSet.has(m) && !orderedSet.has(m)) {
          ready.push(m);
        }
      }
      list.push({
        fileName: stored.fileName,
        label: stored.acqLabel || stored.fileName,
        rawCount,
        excludedCount: Math.max(0, seen.size - ready.length),
        readyMsisdns: ready,
      });
    });
    return list;
  }, [uploadedFilesMap, visibleMainRows, filteredCohortRows]);

  const mainCohortFiles = useMemo(() => {
    const list: StoredFile[] = [];
    uploadedFilesMap.forEach((stored) => {
      if (stored.isMainCohort) {
        list.push(stored);
      }
    });
    return list;
  }, [uploadedFilesMap]);

  const mainCohortFile = mainCohortFiles[0] ?? null;

  const cohortLookupLabels = useMemo(() => {
    const acqDialDays = submittedCohortSegments.find(s => s.id === 'seg1')?.days ?? 0;
    const acqAnsDays = submittedCohortSegments.find(s => s.id === 'seg2')?.days ?? 0;
    const retDialDays = submittedCohortSegments.find(s => s.id === 'seg3')?.days ?? 0;
    const retAnsDays = submittedCohortSegments.find(s => s.id === 'seg4')?.days ?? 0;
    return {
      allDndLabel: 'All DND',
      acqLabel: `Acquisition [${acqDialDays}D & ${acqAnsDays}D]`,
      retLabel: `Retention [${retDialDays}D & ${retAnsDays}D]`,
      orderedLabel: 'Ordered Customer',
    };
  }, [submittedCohortSegments]);

  const getReportDateLabelForFile = (fileName?: string): string => {
    if (fileName) {
      const base = fileName
        .replace(/\.[^/.]+$/, '')
        .replace(/\s*\(\d+\)\s*$/, '')
        .replace(/\s*-\s*copy(?:\s*\(\d+\))?\s*$/i, '')
        .trim();
      const m = /^main[\s_]+cohort[\s_]+on[\s_:-]*(.+)$/i.exec(base);
      if (m && m[1]) {
        let candidate = m[1].trim();
        if (
          (candidate.startsWith('(') && candidate.endsWith(')')) ||
          (candidate.startsWith('[') && candidate.endsWith(']'))
        ) {
          candidate = candidate.slice(1, -1).trim();
        }
        if (/\d/.test(candidate)) {
          return candidate;
        }
      }
    }

    let latestEndYmd = todayYMD;
    let maxUtc = -1;
    for (let i = 0; i < submittedCohortSegments.length; i++) {
      const seg = submittedCohortSegments[i];
      const endYmd = seg.useCustomDates ? seg.endDate : todayYMD;
      const utc = ymdToUTC(endYmd);
      if (utc > maxUtc) {
        maxUtc = utc;
        latestEndYmd = endYmd;
      }
    }
    const parts = latestEndYmd.split('-');
    if (parts.length === 3) {
      const monthNames = [
        'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December',
      ];
      const mIdx = Number(parts[1]) - 1;
      if (mIdx >= 0 && mIdx < 12) {
        return `${parts[2]}-${monthNames[mIdx]}-${parts[0]}`;
      }
    }
    return latestEndYmd;
  };

  const mainCohortReportDateLabel = useMemo(
    () => getReportDateLabelForFile(mainCohortFile?.fileName),
    [mainCohortFile, submittedCohortSegments, todayYMD]
  );

  const getClmDndScope = (clmMapping: string): { acq: boolean; ret: boolean; ordered: boolean } => {
    const norm = clmMapping.trim().toLowerCase().replace(/\s+/g, ' ');
    if (!norm) {
      return { acq: true, ret: true, ordered: true };
    }
    if (norm === '0 served cold') {
      return { acq: true, ret: false, ordered: false };
    }
    if (
      norm === 'internal_cold_lead' ||
      norm === 'external_cold_lead' ||
      norm === 'plus_80_sec_lead' ||
      norm === '>30k order amount fahim bhai' ||
      norm === 'info_call_lead' ||
      norm === 'ib_call_lead' ||
      norm === 'reg_this_month'
    ) {
      return { acq: true, ret: false, ordered: true };
    }
    if (
      norm === 'cleaning_lead' ||
      norm === 'appliance_lead' ||
      norm === 'glow_by_sheba_lead' ||
      norm === 'ac_lead' ||
      norm === 'shifting_renovation_vehicle_healthcare' ||
      norm === 'other_sbu_lead'
    ) {
      return { acq: false, ret: true, ordered: false };
    }
    return { acq: true, ret: true, ordered: true };
  };

  const classifyDndFileKey = (fileName: string, status: string): string => {
    const lowerFile = fileName.trim().toLowerCase();
    const statusLower = status.trim().toLowerCase();
    if (lowerFile.includes('google sheet') || lowerFile === 'manual exclude list (google sheet).csv') {
      return 'manual_exclude';
    }
    if (lowerFile.includes('manual exclude') || lowerFile.includes('manual_exclude') || statusLower === 'manual exclude list') {
      return 'manual_exclude_xlsx';
    }
    if (lowerFile.includes('kam') || statusLower === 'kam tagged customer') {
      return 'kam';
    }
    if (lowerFile.includes('metabase') || statusLower === 'metabase dnd') {
      return 'metabase_DND';
    }
    if (lowerFile.includes('recent_ordered') || lowerFile.includes('recent ordered') || statusLower === 'recent ordered customer') {
      return 'recent_ordered_customer';
    }
    if (lowerFile.includes('extra_dnd') || lowerFile.includes('extra dnd') || statusLower === 'extra dnd list lead') {
      return 'extra_dnd_list_lead';
    }
    if (lowerFile.includes('out_of_area') || lowerFile.includes('out of area') || statusLower === 'out of area') {
      return 'out_of_area';
    }
    if (lowerFile.includes('never_ans') || lowerFile.includes('never ans') || statusLower === 'never ans list') {
      return 'never_ans_list';
    }
    if (lowerFile.includes('partner ordered') || lowerFile.includes('ordered_customer') || statusLower === 'ordered customer') {
      return 'ordered_customer';
    }
    return 'other';
  };

  const resolveDndTargetForClm = (clmNorm: string): DndMappingTargetKey | null => {
    if (
      clmNorm === 'cleaning_lead' ||
      clmNorm === 'appliance_lead' ||
      clmNorm === 'glow_by_sheba_lead' ||
      clmNorm === 'ac_lead' ||
      clmNorm === 'shifting_renovation_vehicle_healthcare' ||
      clmNorm === 'other_sbu_lead'
    ) {
      return 'retention_lead';
    }
    if (clmNorm === 'internal_cold_lead') return 'internal_cold';
    if (clmNorm === 'external_cold_lead') return 'external_cold';
    if (clmNorm === 'plus_80_sec_lead' || clmNorm === 'plus_45') return 'plus_45';
    if (clmNorm === 'info_call_lead') return 'info_call';
    if (clmNorm === 'ib_call_lead') return 'ib_call';
    if (clmNorm === 'reg_this_month' || clmNorm === 'new_reg') return 'new_reg';
    if (clmNorm === 'second_main_sbu') return 'second_main_sbu';
    return null;
  };

  const dndSourceLookupSets = useMemo(() => {
    const byDndKey = new Map<string, Set<string>>();
    for (const k of DND_LIST_KEYS) {
      byDndKey.set(k, new Set<string>());
    }
    const otherDndSet = new Set<string>();

    for (let i = 0; i < visibleMainRows.length; i++) {
      const rec = visibleMainRows[i];
      const key = rec.msisdn.trim();
      if (!key) continue;
      const dndKey = classifyDndFileKey(rec.fileName, rec.status);
      const bucket = byDndKey.get(dndKey);
      if (bucket) {
        bucket.add(key);
      } else {
        otherDndSet.add(key);
      }
    }

    const acqDialSet = byDndKey.get('acquisition_dial')!;
    const acqAnsSet = byDndKey.get('acquisition_ans')!;
    const retDialSet = byDndKey.get('retention_dial')!;
    const retAnsSet = byDndKey.get('retention_ans')!;

    for (let i = 0; i < filteredCohortRows.length; i++) {
      const r = filteredCohortRows[i];
      const key = r.msisdn.trim();
      if (!key) continue;
      if (r.matchedSegment === 'Acquisition Dial') acqDialSet.add(key);
      else if (r.matchedSegment === 'Acquisition Ans') acqAnsSet.add(key);
      else if (r.matchedSegment === 'Retention Dial') retDialSet.add(key);
      else if (r.matchedSegment === 'Retention Ans') retAnsSet.add(key);
    }

    const byLeadKey = new Map<string, Set<string>>();
    for (const k of LEAD_MSISDN_LIST_KEYS) {
      byLeadKey.set(k, new Set<string>());
    }
    const mainCohortAllSet = byLeadKey.get('main_cohort')!;
    const secondSbuSet = byLeadKey.get('second_main_sbu')!;

    for (let f = 0; f < mainCohortFiles.length; f++) {
      const rows = mainCohortFiles[f].mainCohortRows;
      if (!rows) continue;
      for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        if (row.isHeader) continue;
        const m = row.msisdn.trim();
        if (!m) continue;
        mainCohortAllSet.add(m);
        if (row.hasSecondSbu) secondSbuSet.add(m);
        const clmNorm = row.clmMapping.trim().toLowerCase().replace(/\s+/g, ' ');
        const target = resolveDndTargetForClm(clmNorm);
        if (target && byLeadKey.has(target)) {
          byLeadKey.get(target)!.add(m);
        }
      }
    }

    uploadedFilesMap.forEach((stored) => {
      if (!stored.isAcquisitionLead || !stored.msisdns) return;
      const lower = stored.fileName.toLowerCase();
      let leadKey: string | null = null;
      if (lower.includes('new_reg') || lower.includes('reg_this_month')) leadKey = 'new_reg';
      else if (lower.includes('internal_cold')) leadKey = 'internal_cold';
      else if (lower.includes('external_cold')) leadKey = 'external_cold';
      else if (lower.includes('plus_45') || lower.includes('plus_80')) leadKey = 'plus_45';
      else if (lower.includes('ib_call')) leadKey = 'ib_call';
      else if (lower.includes('info_call')) leadKey = 'info_call';
      if (!leadKey) return;
      const bucket = byLeadKey.get(leadKey);
      if (!bucket) return;
      for (let i = 0; i < stored.msisdns.length; i++) {
        const m = stored.msisdns[i].trim();
        if (m) bucket.add(m);
      }
    });

    return { byDndKey, otherDndSet, byLeadKey };
  }, [visibleMainRows, filteredCohortRows, mainCohortFiles, uploadedFilesMap]);

  const evaluateMsisdnAgainstDndMapping = (
    msisdnKey: string,
    clmNorm: string
  ): { allDnd: boolean; acq: boolean; ret: boolean; ordered: boolean } => {
    if (!clmNorm || clmNorm === '0 served cold') {
      const scope = getClmDndScope(clmNorm);
      const allDndHit =
        dndSourceLookupSets.otherDndSet.has(msisdnKey) ||
        (['kam', 'metabase_DND', 'manual_exclude_xlsx', 'manual_exclude', 'recent_ordered_customer', 'extra_dnd_list_lead', 'out_of_area', 'never_ans_list'] as const).some(
          k => dndSourceLookupSets.byDndKey.get(k)?.has(msisdnKey)
        );
      const acqHit =
        scope.acq &&
        Boolean(
          dndSourceLookupSets.byDndKey.get('acquisition_dial')?.has(msisdnKey) ||
          dndSourceLookupSets.byDndKey.get('acquisition_ans')?.has(msisdnKey)
        );
      const retHit =
        scope.ret &&
        Boolean(
          dndSourceLookupSets.byDndKey.get('retention_dial')?.has(msisdnKey) ||
          dndSourceLookupSets.byDndKey.get('retention_ans')?.has(msisdnKey)
        );
      const orderedHit =
        scope.ordered && Boolean(dndSourceLookupSets.byDndKey.get('ordered_customer')?.has(msisdnKey));
      return { allDnd: allDndHit, acq: acqHit, ret: retHit, ordered: orderedHit };
    }

    const targetKey = resolveDndTargetForClm(clmNorm) ?? 'main_cohort';
    const rule = dndMappingConfig[targetKey];
    const dndSet = new Set(rule.dndLists);
    const leadSet = new Set(rule.leadLists);

    let allDndHit = dndSourceLookupSets.otherDndSet.has(msisdnKey);
    if (!allDndHit) {
      for (const k of ['kam', 'metabase_DND', 'manual_exclude_xlsx', 'manual_exclude', 'recent_ordered_customer', 'extra_dnd_list_lead', 'out_of_area', 'never_ans_list']) {
        if (dndSet.has(k) && dndSourceLookupSets.byDndKey.get(k)?.has(msisdnKey)) {
          allDndHit = true;
          break;
        }
      }
    }
    if (!allDndHit && leadSet.size > 0) {
      for (const lk of leadSet) {
        if (dndSourceLookupSets.byLeadKey.get(lk)?.has(msisdnKey)) {
          allDndHit = true;
          break;
        }
      }
    }

    const acqHit =
      (dndSet.has('acquisition_dial') && Boolean(dndSourceLookupSets.byDndKey.get('acquisition_dial')?.has(msisdnKey))) ||
      (dndSet.has('acquisition_ans') && Boolean(dndSourceLookupSets.byDndKey.get('acquisition_ans')?.has(msisdnKey)));
    const retHit =
      (dndSet.has('retention_dial') && Boolean(dndSourceLookupSets.byDndKey.get('retention_dial')?.has(msisdnKey))) ||
      (dndSet.has('retention_ans') && Boolean(dndSourceLookupSets.byDndKey.get('retention_ans')?.has(msisdnKey)));
    const orderedHit =
      dndSet.has('ordered_customer') && Boolean(dndSourceLookupSets.byDndKey.get('ordered_customer')?.has(msisdnKey));

    return { allDnd: allDndHit, acq: acqHit, ret: retHit, ordered: orderedHit };
  };

  const mainCohortPerFile = useMemo(() => {
    const activeFiles = mainCohortFiles.filter(f => f.mainCohortRows && f.mainCohortRows.length > 0);
    if (activeFiles.length === 0) return [];

    const { allDndLabel, acqLabel, retLabel, orderedLabel } = cohortLookupLabels;
    const lookupCache = new Map<string, { aa: string; ab: string; ac: string; ad: string }>();

    return activeFiles.map((file) => {
      const srcRows = file.mainCohortRows!;
      const out: MainCohortEnrichedRow[] = new Array(srcRows.length);

      for (let i = 0; i < srcRows.length; i++) {
        const row = srcRows[i];
        if (row.isHeader) {
          out[i] = {
            rowIndex: row.rowIndex,
            msisdn: row.msisdn,
            clmMapping: row.clmMapping,
            lastServedYear: null,
            isFemale: false,
            hasSecondSbu: false,
            hasThirdSbu: false,
            hasFourthSbu: false,
            isHeader: true,
            aa: allDndLabel,
            ab: acqLabel,
            ac: retLabel,
            ad: orderedLabel,
          };
          continue;
        }

        const key = row.msisdn.trim();
        const clmNorm = row.clmMapping.trim().toLowerCase().replace(/\s+/g, ' ');
        const cacheKey = `${key}|${clmNorm}`;
        let matched = lookupCache.get(cacheKey);
        if (!matched) {
          const hit = evaluateMsisdnAgainstDndMapping(key, clmNorm);
          matched = {
            aa: hit.allDnd ? allDndLabel : '',
            ab: hit.acq ? acqLabel : '',
            ac: hit.ret ? retLabel : '',
            ad: hit.ordered ? orderedLabel : '',
          };
          lookupCache.set(cacheKey, matched);
        }

        out[i] = {
          rowIndex: row.rowIndex,
          msisdn: row.msisdn,
          clmMapping: row.clmMapping,
          lastServedYear: row.lastServedYear,
          isFemale: row.isFemale,
          hasSecondSbu: row.hasSecondSbu,
          hasThirdSbu: row.hasThirdSbu,
          hasFourthSbu: row.hasFourthSbu,
          isHeader: false,
          aa: matched.aa,
          ab: matched.ab,
          ac: matched.ac,
          ad: matched.ad,
        };
      }

      return {
        file,
        enrichedRows: out,
        reportDateLabel: getReportDateLabelForFile(file.fileName),
      };
    });
  }, [mainCohortFiles, dndSourceLookupSets, dndMappingConfig, cohortLookupLabels, submittedCohortSegments, todayYMD]);

  const mainCohortEnrichedRows = useMemo((): MainCohortEnrichedRow[] => {
    if (mainCohortPerFile.length === 0) return [];
    if (mainCohortPerFile.length === 1) return mainCohortPerFile[0].enrichedRows;
    const combined: MainCohortEnrichedRow[] = [];
    for (let f = 0; f < mainCohortPerFile.length; f++) {
      const rows = mainCohortPerFile[f].enrichedRows;
      for (let i = 0; i < rows.length; i++) {
        combined.push(rows[i]);
      }
    }
    return combined;
  }, [mainCohortPerFile]);

  const dndCheckRemoveCount = useMemo(() => {
    let removed = 0;
    for (let i = 0; i < mainCohortEnrichedRows.length; i++) {
      const r = mainCohortEnrichedRows[i];
      if (!r.isHeader && (r.aa || r.ab || r.ac || r.ad)) {
        removed++;
      }
    }
    return removed;
  }, [mainCohortEnrichedRows]);

  const mainCohortDataRows = useMemo(
    () => mainCohortEnrichedRows.filter(r => !r.isHeader && !(r.aa || r.ab || r.ac || r.ad)),
    [mainCohortEnrichedRows]
  );

  const visibleCohortRows = useMemo(() => {
    if (segmentFilter === 'ALL') return filteredCohortRows;
    return filteredCohortRows.filter(r => r.matchedSegment === segmentFilter);
  }, [filteredCohortRows, segmentFilter]);

  const totalPreviewCount =
    activePreviewTab === 'main'
      ? visibleMainRows.length
      : activePreviewTab === 'mainCohort'
        ? mainCohortDataRows.length
        : visibleCohortRows.length;

  const totalPages = Math.ceil(totalPreviewCount / rowsPerPage) || 1;
  const paginatedPreviewData = useMemo(() => {
    const start = (currentPage - 1) * rowsPerPage;
    if (activePreviewTab === 'main') {
      return visibleMainRows.slice(start, start + rowsPerPage).map(r => ({
        col1: r.msisdn,
        col2: r.status,
        col3: `Priority ${r.priority}`,
        col4: '',
        col5: '',
      }));
    }
    if (activePreviewTab === 'mainCohort') {
      return mainCohortDataRows.slice(start, start + rowsPerPage).map(r => ({
        col1: r.msisdn,
        col2: r.clmMapping,
        col3: '',
        col4: '',
        col5: '',
      }));
    }
    return visibleCohortRows.slice(start, start + rowsPerPage).map(r => ({
      col1: r.dateStr,
      col2: r.msisdn,
      col3: r.status,
      col4: r.matchedSegment,
      col5: r.sheetSource,
    }));
  }, [activePreviewTab, visibleMainRows, mainCohortDataRows, visibleCohortRows, currentPage, rowsPerPage]);

  const updateSegmentDays = (id: string, rawValue: string) => {
    const days = Math.max(0, Number(rawValue) || 0);
    setCohortSegments(prev =>
      prev.map(seg =>
        seg.id === id
          ? {
              ...seg,
              days,
              startDate: shiftYMD(todayYMD, -days),
              endDate: todayYMD,
              useCustomDates: false
            }
          : seg
      )
    );
  };

  const updateSegmentDate = (id: string, field: 'startDate' | 'endDate', value: string) => {
    if (!value) return;
    setCohortSegments(prev =>
      prev.map(seg => {
        if (seg.id !== id) return seg;
        const nextStart = field === 'startDate' ? value : seg.startDate;
        const nextEnd = field === 'endDate' ? value : seg.endDate;
        const diffDays = Math.max(0, Math.round((ymdToUTC(nextEnd) - ymdToUTC(nextStart)) / MS_PER_DAY));
        return {
          ...seg,
          startDate: nextStart,
          endDate: nextEnd,
          days: diffDays,
          useCustomDates: true,
        };
      })
    );
  };

  const handleGlobalSubmit = async () => {
    if (isCalculating) return;
    const committed = cohortSegments.map(seg => ({ ...seg }));
    const yieldFrame = () => new Promise<void>(r => setTimeout(r, 16));

    setIsCalculating(true);
    setCalcProgress(0);
    setCalcStatus('Initializing date filters...');
    setNoticeMsg(null);
    await yieldFrame();

    try {
      // Stage 1 (0% -> 45%): Chunked Cohort Filtering Calculation
      const activeRanges = committed.map(seg => {
        const startYMD = seg.useCustomDates
          ? seg.startDate
          : shiftYMD(todayYMD, -Math.max(0, seg.days));
        const endYMD = seg.useCustomDates ? seg.endDate : todayYMD;
        return {
          ...seg,
          startUTC: ymdToUTC(startYMD),
          endUTC: ymdToUTC(endYMD),
          isAqn: seg.group === 'Acquisition',
          isRtn: seg.group === 'Retention',
        };
      });

      const seenIncomingMsisdns = new Set<string>();
      const computedCohort: FilteredCohortRow[] = [];
      const totalCohort = cohortRows.length;
      const CHUNK_SIZE = 20000;

      if (totalCohort === 0) {
        setCalcProgress(25);
        setCalcStatus('Checking cohort call records...');
        await yieldFrame();
        setCalcProgress(45);
      } else {
        for (let start = 0; start < totalCohort; start += CHUNK_SIZE) {
          const end = Math.min(start + CHUNK_SIZE, totalCohort);
          for (let i = start; i < end; i++) {
            const row = cohortRows[i];
            if (row.dayUTC === null) continue;
            if (masterMsisdnSet.has(row.msisdn) || seenIncomingMsisdns.has(row.msisdn)) continue;

            for (let j = 0; j < activeRanges.length; j++) {
              const seg = activeRanges[j];
              if (row.sheetSource !== seg.sheet) continue;

              if (row.dayUTC >= seg.startUTC && row.dayUTC <= seg.endUTC) {
                if (seg.isAqn && row.segHint === 'rtn') continue;
                if (seg.isRtn && row.segHint === 'aqn') continue;

                seenIncomingMsisdns.add(row.msisdn);
                computedCohort.push({ ...row, matchedSegment: seg.label });
                break;
              }
            }
          }
          const pct = 5 + Math.round((end / totalCohort) * 40);
          setCalcProgress(pct);
          setCalcStatus(`Filtering call details (${end.toLocaleString()} / ${totalCohort.toLocaleString()} rows)...`);
          await yieldFrame();
        }
      }

      // Stage 2 (45% -> 85%): Chunked Main Cohort DND Lookup Calculation
      const mcRows = mainCohortFiles.flatMap(f => f.mainCohortRows ?? []);
      if (mcRows.length === 0) {
        setCalcProgress(70);
        setCalcStatus('Computing summary counts...');
        await yieldFrame();
        setCalcProgress(85);
      } else {
        const acqSet = new Set<string>();
        const retSet = new Set<string>();
        for (let i = 0; i < computedCohort.length; i++) {
          const r = computedCohort[i];
          const key = r.msisdn.trim();
          if (!key) continue;
          if (r.matchedSegment.startsWith('Acquisition')) acqSet.add(key);
          else if (r.matchedSegment.startsWith('Retention')) retSet.add(key);
        }

        const allDndSet = new Set<string>();
        const orderedSet = new Set<string>();
        for (let i = 0; i < visibleMainRows.length; i++) {
          const rec = visibleMainRows[i];
          const key = rec.msisdn.trim();
          if (!key) continue;
          if (rec.status.trim().toLowerCase() === 'ordered customer') orderedSet.add(key);
          else allDndSet.add(key);
        }

        const lookupCache = new Map<string, boolean>();
        const totalMc = mcRows.length;
        for (let start = 0; start < totalMc; start += CHUNK_SIZE) {
          const end = Math.min(start + CHUNK_SIZE, totalMc);
          for (let i = start; i < end; i++) {
            const row = mcRows[i];
            if (row.isHeader) continue;
            const key = row.msisdn.trim();
            const clmNorm = row.clmMapping.trim().toLowerCase().replace(/\s+/g, ' ');
            const cacheKey = `${key}|${clmNorm}`;
            if (!lookupCache.has(cacheKey)) {
              const scope = getClmDndScope(clmNorm);
              const matched = Boolean(
                allDndSet.has(key) ||
                (scope.acq && acqSet.has(key)) ||
                (scope.ret && retSet.has(key)) ||
                (scope.ordered && orderedSet.has(key))
              );
              lookupCache.set(cacheKey, matched);
            }
          }
          const pct = 45 + Math.round((end / totalMc) * 40);
          setCalcProgress(pct);
          setCalcStatus(`Running Main Cohort DND check (${end.toLocaleString()} / ${totalMc.toLocaleString()} rows)...`);
          await yieldFrame();
        }
      }

      // Stage 3 (85% -> 100%): Commit filters and render updated results
      setCalcProgress(92);
      setCalcStatus('Updating summary & rendering results...');
      await yieldFrame();

      setSubmittedCohortSegments(committed);
      localStorage.setItem('ts_cohort_submitted_segments', JSON.stringify(committed));
      setCurrentPage(1);
      setHasSubmitted(true);
      setHasCalculatedFilters(true);

      const diag = getCohortMatchDiagnostic(cohortRows, committed, todayYMD, masterMsisdnSet);
      if (diag) {
        setNoticeMsg({ type: 'warning', text: diag });
      } else {
        setNoticeMsg({
          type: 'success',
          text: 'Date filters applied. Export is now available.',
        });
      }

      setCalcProgress(100);
      setCalcStatus('Calculation complete');
      await new Promise<void>(r => setTimeout(r, 260));
    } finally {
      setIsCalculating(false);
      setCalcProgress(0);
      setCalcStatus('');
    }
  };

  const CRC32_TABLE = useMemo(() => {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) {
        c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      }
      table[i] = c >>> 0;
    }
    return table;
  }, []);

  const updateCrc32 = (crcStart: number, bytes: Uint8Array): number => {
    let crc = crcStart >>> 0;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return crc >>> 0;
  };

  const computeCrc32 = (bytes: Uint8Array): number => (updateCrc32(0xffffffff, bytes) ^ 0xffffffff) >>> 0;

  const deflateRawNative = async (data: Uint8Array): Promise<Uint8Array> => {
    const cs = new CompressionStream('deflate-raw');
    const readPromise = new Response(cs.readable).arrayBuffer();
    const writer = cs.writable.getWriter();
    const CHUNK_SIZE = 524288;
    for (let off = 0; off < data.byteLength; off += CHUNK_SIZE) {
      const slice = data.subarray(off, Math.min(off + CHUNK_SIZE, data.byteLength));
      const copy = new Uint8Array(slice.byteLength);
      copy.set(slice);
      await writer.ready;
      await writer.write(copy);
    }
    await writer.close();
    const ab = await readPromise;
    return new Uint8Array(ab);
  };

  const escapeXmlText = (s: string): string =>
    s
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '')
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');

  const formatCellXml = (colLetter: string, rowNum: number, rawVal: string | undefined, intStyleId = 1): string => {
    if (!rawVal) return '';
    const trimmed = rawVal.trim();
    if (!trimmed) return '';
    if (/^(0|[1-9]\d{0,14})$/.test(trimmed)) {
      const num = Number(trimmed);
      if (Number.isSafeInteger(num)) {
        return `<c r="${colLetter}${rowNum}" s="${intStyleId}"><v>${num}</v></c>`;
      }
    }
    return `<c r="${colLetter}${rowNum}" t="inlineStr"><is><t>${escapeXmlText(trimmed)}</t></is></c>`;
  };

  const buildFastXlsxBytes = async (
    headers: [string, string, string, string],
    dndRows: ProcessedRecord[],
    acqRows: FilteredCohortRow[],
    retRows: FilteredCohortRow[],
    orderedRows: ProcessedRecord[]
  ): Promise<Uint8Array> => {
    const maxRows = Math.max(dndRows.length, acqRows.length, retRows.length, orderedRows.length);

    if (typeof CompressionStream === 'undefined') {
      const aoa: any[][] = [headers];
      const toNumOrStr = (val: string): number | string => {
        const trimmed = val.trim();
        if (/^(0|[1-9]\d{0,14})$/.test(trimmed)) {
          const num = Number(trimmed);
          if (Number.isSafeInteger(num)) return num;
        }
        return trimmed;
      };
      for (let i = 0; i < maxRows; i++) {
        aoa.push([
          dndRows[i] ? toNumOrStr(dndRows[i].msisdn) : undefined,
          acqRows[i] ? toNumOrStr(acqRows[i].msisdn) : undefined,
          retRows[i] ? toNumOrStr(retRows[i].msisdn) : undefined,
          orderedRows[i] ? toNumOrStr(orderedRows[i].msisdn) : undefined,
        ]);
      }
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      for (let r = 1; r < aoa.length; r++) {
        for (let c = 0; c < 4; c++) {
          const addr = XLSX.utils.encode_cell({ r, c });
          const cell = ws[addr];
          if (cell && cell.t === 'n') cell.z = '0';
        }
      }
      ws['!cols'] = [{ wch: 18 }, { wch: 24 }, { wch: 24 }, { wch: 18 }];
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Dnd');
      return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true }));
    }

    const totalRowCount = maxRows + 1;
    const xmlParts: string[] = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:D${totalRowCount}"/>` +
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
        '<cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="24" customWidth="1"/><col min="3" max="3" width="24" customWidth="1"/><col min="4" max="4" width="18" customWidth="1"/></cols>' +
        '<sheetData>' +
        `<row r="1"><c r="A1" t="inlineStr" s="2"><is><t>${escapeXmlText(headers[0])}</t></is></c><c r="B1" t="inlineStr" s="2"><is><t>${escapeXmlText(headers[1])}</t></is></c><c r="C1" t="inlineStr" s="2"><is><t>${escapeXmlText(headers[2])}</t></is></c><c r="D1" t="inlineStr" s="2"><is><t>${escapeXmlText(headers[3])}</t></is></c></row>`,
    ];

    let chunk = '';
    for (let i = 0; i < maxRows; i++) {
      const r = i + 2;
      const cA = formatCellXml('A', r, dndRows[i]?.msisdn, 1);
      const cB = formatCellXml('B', r, acqRows[i]?.msisdn, 1);
      const cC = formatCellXml('C', r, retRows[i]?.msisdn, 1);
      const cD = formatCellXml('D', r, orderedRows[i]?.msisdn, 1);
      if (cA || cB || cC || cD) {
        chunk += `<row r="${r}">${cA}${cB}${cC}${cD}</row>`;
      }
      if ((i & 4095) === 4095) {
        xmlParts.push(chunk);
        chunk = '';
      }
    }
    if (chunk) xmlParts.push(chunk);
    xmlParts.push('</sheetData></worksheet>');

    const enc = new TextEncoder();
    const sheetBlob = new Blob(xmlParts);
    const sheetRaw = new Uint8Array(await sheetBlob.arrayBuffer());

    const staticFiles: Array<[string, Uint8Array]> = [
      [
        '[Content_Types].xml',
        enc.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
            '<Default Extension="xml" ContentType="application/xml"/>' +
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
            '</Types>'
        ),
      ],
      [
        '_rels/.rels',
        enc.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
            '</Relationships>'
        ),
      ],
      [
        'xl/_rels/workbook.xml.rels',
        enc.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
            '</Relationships>'
        ),
      ],
      [
        'xl/workbook.xml',
        enc.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
            '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12300"/></bookViews>' +
            '<sheets><sheet name="Dnd" sheetId="1" r:id="rId1"/></sheets>' +
            '</workbook>'
        ),
      ],
      [
        'xl/styles.xml',
        enc.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
            '<fonts count="2"><font><sz val="10.5"/><name val="Calibri"/></font><font><b/><sz val="10.5"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>' +
            '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF351C75"/><bgColor indexed="64"/></patternFill></fill></fills>' +
            '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>' +
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
            '<cellXfs count="3">' +
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
            '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
            '</cellXfs>' +
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
            '</styleSheet>'
        ),
      ],
      ['xl/worksheets/sheet1.xml', sheetRaw],
    ];

    interface FastZipEntry {
      nameBytes: Uint8Array;
      flags: number;
      crc: number;
      usz: number;
      csz: number;
      method: number;
      comp: Uint8Array;
      offset: number;
    }

    const entries: FastZipEntry[] = [];
    for (const [name, raw] of staticFiles) {
      const nameBytes = enc.encode(name);
      const crc = computeCrc32(raw);
      let comp = raw;
      let method = 0;
      if (raw.length > 64) {
        const deflated = await deflateRawNative(raw);
        if (deflated.length < raw.length) {
          comp = deflated;
          method = 8;
        }
      }
      let hasNonAsciiName = false;
      for (let b = 0; b < nameBytes.length; b++) {
        if (nameBytes[b] >= 0x80) {
          hasNonAsciiName = true;
          break;
        }
      }
      entries.push({ nameBytes, flags: hasNonAsciiName ? 0x0800 : 0, crc, usz: raw.length, csz: comp.length, method, comp, offset: 0 });
    }

    let totalLen = 22;
    for (const e of entries) {
      totalLen += 30 + e.nameBytes.length + e.csz + 46 + e.nameBytes.length;
    }

    const out = new Uint8Array(totalLen);
    const outView = new DataView(out.buffer);
    let pos = 0;
    const dosDate = 0x0021;
    const dosTime = 0x0000;

    for (const e of entries) {
      e.offset = pos;
      outView.setUint32(pos, 0x04034b50, true);
      outView.setUint16(pos + 4, 20, true);
      outView.setUint16(pos + 6, e.flags, true);
      outView.setUint16(pos + 8, e.method, true);
      outView.setUint16(pos + 10, dosTime, true);
      outView.setUint16(pos + 12, dosDate, true);
      outView.setUint32(pos + 14, e.crc, true);
      outView.setUint32(pos + 18, e.csz, true);
      outView.setUint32(pos + 22, e.usz, true);
      outView.setUint16(pos + 26, e.nameBytes.length, true);
      pos += 30;
      out.set(e.nameBytes, pos);
      pos += e.nameBytes.length;
      out.set(e.comp, pos);
      pos += e.csz;
    }

    const cdStart = pos;
    for (const e of entries) {
      outView.setUint32(pos, 0x02014b50, true);
      outView.setUint16(pos + 4, 20, true);
      outView.setUint16(pos + 6, 20, true);
      outView.setUint16(pos + 8, e.flags, true);
      outView.setUint16(pos + 10, e.method, true);
      outView.setUint16(pos + 12, dosTime, true);
      outView.setUint16(pos + 14, dosDate, true);
      outView.setUint32(pos + 16, e.crc, true);
      outView.setUint32(pos + 20, e.csz, true);
      outView.setUint32(pos + 24, e.usz, true);
      outView.setUint16(pos + 28, e.nameBytes.length, true);
      outView.setUint32(pos + 42, e.offset, true);
      pos += 46;
      out.set(e.nameBytes, pos);
      pos += e.nameBytes.length;
    }

    outView.setUint32(pos, 0x06054b50, true);
    outView.setUint16(pos + 8, entries.length, true);
    outView.setUint16(pos + 10, entries.length, true);
    outView.setUint32(pos + 12, pos - cdStart, true);
    outView.setUint32(pos + 16, cdStart, true);

    return out;
  };

  const colLettersToIndex = (letters: string): number => {
    let idx = 0;
    for (let i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return idx - 1;
  };

  const indexToColLetters = (index: number): string => {
    let n = index + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  };

  const isSbuSummarySheetName = (sheetName: string): boolean => {
    const lower = sheetName.trim().toLowerCase();
    if (lower === 'main_cohort' || lower === 'dnd') return false;
    return lower.includes('sbu') || lower.includes('summary');
  };

  const inflateRawNative = async (compressed: Uint8Array): Promise<Uint8Array> => {
    if (compressed.byteLength === 0) return new Uint8Array(0);
    const ds = new DecompressionStream('deflate-raw');
    const readPromise = new Response(ds.readable).arrayBuffer();
    const writer = ds.writable.getWriter();
    const CHUNK_SIZE = 524288;
    for (let off = 0; off < compressed.byteLength; off += CHUNK_SIZE) {
      const slice = compressed.subarray(off, Math.min(off + CHUNK_SIZE, compressed.byteLength));
      const copy = new Uint8Array(slice.byteLength);
      copy.set(slice);
      await writer.ready;
      await writer.write(copy);
    }
    await writer.close();
    return new Uint8Array(await readPromise);
  };

  type ZipSource = Blob | ArrayBuffer;

  const getZipSourceSize = (source: ZipSource): number =>
    source instanceof Blob ? source.size : source.byteLength;

  const readZipSourceSlice = async (source: ZipSource, start: number, end: number): Promise<Uint8Array> => {
    const safeStart = Math.max(0, start);
    const safeEnd = Math.min(getZipSourceSize(source), end);
    if (safeEnd <= safeStart) return new Uint8Array(0);
    if (source instanceof Blob) {
      return new Uint8Array(await source.slice(safeStart, safeEnd).arrayBuffer());
    }
    return new Uint8Array(source, safeStart, safeEnd - safeStart);
  };

  interface ZipDirEntry {
    versionMade: number;
    versionNeed: number;
    flags: number;
    method: number;
    modTime: number;
    modDate: number;
    crc32: number;
    csz: number;
    usz: number;
    intAttr: number;
    extAttr: number;
    name: string;
    nameBytes: Uint8Array;
    localOffset: number;
  }

  const parseZipDirectory = async (source: ZipSource): Promise<ZipDirEntry[] | null> => {
    const totalSize = getZipSourceSize(source);
    if (totalSize < 30) return null;

    const head = await readZipSourceSlice(source, 0, 4);
    if (head.length < 4 || head[0] !== 0x50 || head[1] !== 0x4b || head[2] !== 0x03 || head[3] !== 0x04) {
      return null;
    }

    const tailLen = Math.min(totalSize, 65557);
    const tailStart = totalSize - tailLen;
    const tail = await readZipSourceSlice(source, tailStart, totalSize);
    const tailView = new DataView(tail.buffer, tail.byteOffset, tail.byteLength);

    let eocdRel = -1;
    for (let i = tail.length - 22; i >= 0; i--) {
      if (tail[i] === 0x50 && tail[i + 1] === 0x4b && tail[i + 2] === 0x05 && tail[i + 3] === 0x06) {
        if (i + 22 + tailView.getUint16(i + 20, true) === tail.length) {
          eocdRel = i;
          break;
        }
      }
    }
    if (eocdRel < 0) return null;

    let totalEntries = tailView.getUint16(eocdRel + 10, true);
    let cdSize = tailView.getUint32(eocdRel + 12, true);
    let cdOffset = tailView.getUint32(eocdRel + 16, true);

    if ((totalEntries === 0xffff || cdOffset === 0xffffffff || cdSize === 0xffffffff) && eocdRel >= 20) {
      if (tailView.getUint32(eocdRel - 20, true) === 0x07064b50) {
        const zip64EocdOffset = Number(tailView.getBigUint64(eocdRel - 12, true));
        const z64 = await readZipSourceSlice(source, zip64EocdOffset, zip64EocdOffset + 56);
        if (z64.length >= 56) {
          const zView = new DataView(z64.buffer, z64.byteOffset, z64.byteLength);
          if (zView.getUint32(0, true) === 0x06064b50) {
            totalEntries = Number(zView.getBigUint64(32, true));
            cdSize = Number(zView.getBigUint64(40, true));
            cdOffset = Number(zView.getBigUint64(48, true));
          }
        }
      }
    }

    if (cdOffset < 0 || cdSize <= 0 || cdOffset + cdSize > totalSize) return null;

    const cdBytes = await readZipSourceSlice(source, cdOffset, cdOffset + cdSize);
    const cdView = new DataView(cdBytes.buffer, cdBytes.byteOffset, cdBytes.byteLength);
    const dec = new TextDecoder();
    const out: ZipDirEntry[] = [];

    let cdCursor = 0;
    for (let i = 0; i < totalEntries && cdCursor + 46 <= cdBytes.length; i++) {
      if (cdView.getUint32(cdCursor, true) !== 0x02014b50) break;
      const versionMade = cdView.getUint16(cdCursor + 4, true);
      const versionNeed = cdView.getUint16(cdCursor + 6, true);
      const flags = cdView.getUint16(cdCursor + 8, true);
      const method = cdView.getUint16(cdCursor + 10, true);
      const modTime = cdView.getUint16(cdCursor + 12, true);
      const modDate = cdView.getUint16(cdCursor + 14, true);
      const crc32 = cdView.getUint32(cdCursor + 16, true);
      let csz = cdView.getUint32(cdCursor + 20, true);
      let usz = cdView.getUint32(cdCursor + 24, true);
      const nameLen = cdView.getUint16(cdCursor + 28, true);
      const extraLen = cdView.getUint16(cdCursor + 30, true);
      const commentLen = cdView.getUint16(cdCursor + 32, true);
      const intAttr = cdView.getUint16(cdCursor + 36, true);
      const extAttr = cdView.getUint32(cdCursor + 38, true);
      let localOffset = cdView.getUint32(cdCursor + 42, true);

      if ((csz === 0xffffffff || usz === 0xffffffff || localOffset === 0xffffffff) && extraLen > 0) {
        let exPos = cdCursor + 46 + nameLen;
        const exEnd = Math.min(cdBytes.length, exPos + extraLen);
        while (exPos + 4 <= exEnd) {
          const headerId = cdView.getUint16(exPos, true);
          const dataSize = cdView.getUint16(exPos + 2, true);
          if (headerId === 0x0001 && exPos + 4 + dataSize <= exEnd) {
            let zPos = exPos + 4;
            if (usz === 0xffffffff && zPos + 8 <= exPos + 4 + dataSize) {
              usz = Number(cdView.getBigUint64(zPos, true));
              zPos += 8;
            }
            if (csz === 0xffffffff && zPos + 8 <= exPos + 4 + dataSize) {
              csz = Number(cdView.getBigUint64(zPos, true));
              zPos += 8;
            }
            if (localOffset === 0xffffffff && zPos + 8 <= exPos + 4 + dataSize) {
              localOffset = Number(cdView.getBigUint64(zPos, true));
            }
            break;
          }
          exPos += 4 + dataSize;
        }
      }

      const nameBytes = cdBytes.slice(cdCursor + 46, cdCursor + 46 + nameLen);
      const name = dec.decode(nameBytes);
      out.push({
        versionMade,
        versionNeed,
        flags,
        method,
        modTime,
        modDate,
        crc32,
        csz,
        usz,
        intAttr,
        extAttr,
        name,
        nameBytes,
        localOffset,
      });
      cdCursor += 46 + nameLen + extraLen + commentLen;
    }

    return out;
  };

  const getZipEntryDataRange = async (
    source: ZipSource,
    entry: ZipDirEntry
  ): Promise<{ dataStart: number; dataEnd: number } | null> => {
    const lfh = await readZipSourceSlice(source, entry.localOffset, entry.localOffset + 30);
    if (lfh.length < 30) return null;
    const view = new DataView(lfh.buffer, lfh.byteOffset, lfh.byteLength);
    if (view.getUint32(0, true) !== 0x04034b50) return null;
    const lfhNameLen = view.getUint16(26, true);
    const lfhExtraLen = view.getUint16(28, true);
    const dataStart = entry.localOffset + 30 + lfhNameLen + lfhExtraLen;
    const dataEnd = dataStart + entry.csz;
    if (dataEnd > getZipSourceSize(source)) return null;
    return { dataStart, dataEnd };
  };

  const readZipDirEntryRawBytes = async (source: ZipSource, entry: ZipDirEntry): Promise<Uint8Array | null> => {
    const range = await getZipEntryDataRange(source, entry);
    if (!range) return null;
    const compressed = await readZipSourceSlice(source, range.dataStart, range.dataEnd);
    if (entry.method === 0) {
      return compressed.slice();
    }
    if (entry.method === 8) {
      return await inflateRawNative(compressed);
    }
    return null;
  };

  const streamZipEntryTextChunks = async (
    source: ZipSource,
    entry: ZipDirEntry,
    onChunk: (text: string, progressFraction: number) => Promise<void | boolean> | void | boolean
  ): Promise<boolean> => {
    const range = await getZipEntryDataRange(source, entry);
    if (!range) return false;
    if (entry.method !== 0 && entry.method !== 8) return false;

    const totalComp = Math.max(range.dataEnd - range.dataStart, 1);
    const SLICE_SIZE = 524288;
    const dec = new TextDecoder('utf-8');
    let firstChunk = true;
    let stopRequested = false;

    const emitDecoded = async (bytes: Uint8Array | null, done: boolean, fraction: number) => {
      if (stopRequested) return;
      let text = bytes ? dec.decode(bytes, { stream: !done }) : dec.decode();
      if (firstChunk && text.length > 0) {
        firstChunk = false;
        if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
      }
      if (text.length > 0) {
        const res = await onChunk(text, fraction);
        if (res === false) stopRequested = true;
      }
    };

    if (entry.method === 0) {
      for (let off = range.dataStart; off < range.dataEnd && !stopRequested; off += SLICE_SIZE) {
        const end = Math.min(off + SLICE_SIZE, range.dataEnd);
        const slice = await readZipSourceSlice(source, off, end);
        await emitDecoded(slice, false, (end - range.dataStart) / totalComp);
      }
      if (!stopRequested) {
        await emitDecoded(null, true, 1);
      }
      return true;
    }

    if (typeof DecompressionStream === 'undefined') return false;
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    const reader = ds.readable.getReader();
    let fedBytes = 0;

    const writerPromise = (async () => {
      try {
        for (let off = range.dataStart; off < range.dataEnd && !stopRequested; off += SLICE_SIZE) {
          const end = Math.min(off + SLICE_SIZE, range.dataEnd);
          const slice = await readZipSourceSlice(source, off, end);
          if (stopRequested) break;
          const copy = new Uint8Array(slice.byteLength);
          copy.set(slice);
          await writer.ready;
          if (stopRequested) break;
          await writer.write(copy);
          fedBytes = end - range.dataStart;
        }
        if (stopRequested) {
          try { await writer.abort(); } catch { /* ignore */ }
        } else {
          await writer.close();
        }
      } catch (err) {
        if (stopRequested) return;
        try { await writer.abort(err); } catch { /* ignore */ }
        throw err;
      }
    })();

    const readerPromise = (async () => {
      try {
        while (!stopRequested) {
          const { value, done } = await reader.read();
          if (done) break;
          if (value && value.byteLength > 0) {
            await emitDecoded(value, false, Math.min(0.99, fedBytes / totalComp));
            if (stopRequested) break;
          }
        }
        if (stopRequested) {
          try { await reader.cancel(); } catch { /* ignore */ }
        } else {
          await emitDecoded(null, true, 1);
        }
      } catch (err) {
        if (stopRequested) return;
        throw err;
      }
    })();

    await Promise.all([writerPromise, readerPromise]);
    return true;
  };

  const decodeXmlEntities = (s: string): string => {
    if (!s.includes('&')) return s;
    return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (full, ent) => {
      if (ent === 'amp') return '&';
      if (ent === 'lt') return '<';
      if (ent === 'gt') return '>';
      if (ent === 'quot') return '"';
      if (ent === 'apos') return "'";
      if (ent[0] === '#') {
        const code = ent[1] === 'x' || ent[1] === 'X'
          ? parseInt(ent.slice(2), 16)
          : parseInt(ent.slice(1), 10);
        if (Number.isFinite(code) && code > 0) {
          try { return String.fromCodePoint(code); } catch { return full; }
        }
      }
      return full;
    });
  };

  const streamParseSstXml = async (
    source: ZipSource,
    sstEntry: ZipDirEntry,
    onProgress?: (fraction: number) => void
  ): Promise<{ sstValues: string[]; emptySstSet: Set<string> }> => {
    const sstValues: string[] = [];
    const emptySstSet = new Set<string>();
    let carry = '';
    let idx = 0;

    await streamZipEntryTextChunks(source, sstEntry, async (chunk, frac) => {
      carry += chunk;
      let pos = 0;

      while (pos < carry.length) {
        const siStart = carry.indexOf('<si', pos);
        if (siStart < 0) {
          const lastLt = carry.lastIndexOf('<');
          pos = lastLt >= pos ? lastLt : carry.length;
          break;
        }
        if (siStart + 3 >= carry.length) {
          pos = siStart;
          break;
        }
        const nextCh = carry[siStart + 3];
        if (nextCh !== '>' && nextCh !== ' ' && nextCh !== '/') {
          pos = siStart + 3;
          continue;
        }
        const siOpenEnd = carry.indexOf('>', siStart);
        if (siOpenEnd < 0) {
          pos = siStart;
          break;
        }
        if (carry[siOpenEnd - 1] === '/') {
          sstValues.push('');
          emptySstSet.add(String(idx));
          idx++;
          pos = siOpenEnd + 1;
          continue;
        }
        const siEnd = carry.indexOf('</si>', siOpenEnd + 1);
        if (siEnd < 0) {
          pos = siStart;
          break;
        }

        const inner = carry.slice(siOpenEnd + 1, siEnd);
        let text = '';
        let tCursor = 0;
        while (true) {
          const tStart = inner.indexOf('<t', tCursor);
          if (tStart < 0) break;
          const tNext = inner[tStart + 2];
          if (tNext !== '>' && tNext !== ' ' && tNext !== '/') {
            tCursor = tStart + 2;
            continue;
          }
          const tOpenEnd = inner.indexOf('>', tStart);
          if (tOpenEnd < 0) break;
          if (inner[tOpenEnd - 1] === '/') {
            tCursor = tOpenEnd + 1;
            continue;
          }
          const tClose = inner.indexOf('</t>', tOpenEnd + 1);
          if (tClose < 0) break;
          text += inner.slice(tOpenEnd + 1, tClose);
          tCursor = tClose + 4;
        }

        const decoded = decodeXmlEntities(text);
        sstValues.push(decoded);
        if (!text) emptySstSet.add(String(idx));
        idx++;
        pos = siEnd + 5;
      }

      carry = carry.slice(pos);
      if (onProgress) onProgress(frac);
    });

    return { sstValues, emptySstSet };
  };

  interface ParsedXmlCell {
    colIdx: number;
    text: string;
    numVal: number | null;
  }

  const streamParseWorksheetRows = async (
    source: ZipSource,
    sheetEntry: ZipDirEntry,
    sstValues: string[],
    onRow: (rowIndex: number, cells: ParsedXmlCell[]) => void,
    onProgress?: (fraction: number) => void
  ): Promise<boolean> => {
    let carry = '';
    let inSheetData = false;
    let finishedSheetData = false;
    let seqRowIndex = -1;
    let rowCountSinceYield = 0;

    const parseRowXml = (rowOpenTag: string, rInner: string) => {
      const rMatch = /\br=["'](\d+)["']/i.exec(rowOpenTag);
      const rowIndex = rMatch ? Number(rMatch[1]) - 1 : seqRowIndex + 1;
      seqRowIndex = rowIndex;

      const cells: ParsedXmlCell[] = [];
      let cCursor = 0;
      let seqCol = 0;

      while (cCursor < rInner.length) {
        const cStart = rInner.indexOf('<c', cCursor);
        if (cStart < 0) break;
        const cNext = rInner[cStart + 2];
        if (cNext !== ' ' && cNext !== '>' && cNext !== '/') {
          cCursor = cStart + 2;
          continue;
        }
        const cTagEnd = rInner.indexOf('>', cStart);
        if (cTagEnd < 0) break;

        let openTag: string;
        let inner = '';
        if (rInner[cTagEnd - 1] === '/') {
          openTag = rInner.slice(cStart, cTagEnd + 1);
          cCursor = cTagEnd + 1;
        } else {
          const cClose = rInner.indexOf('</c>', cTagEnd + 1);
          if (cClose < 0) break;
          openTag = rInner.slice(cStart, cTagEnd + 1);
          inner = rInner.slice(cTagEnd + 1, cClose);
          cCursor = cClose + 4;
        }

        const refMatch = /\br=["']([A-Za-z]+)\d+["']/i.exec(openTag);
        const colIdx = refMatch ? colLettersToIndex(refMatch[1].toUpperCase()) : seqCol;
        seqCol = colIdx + 1;

        const tMatch = /\bt=["']([^"']+)["']/i.exec(openTag);
        const tType = tMatch ? tMatch[1] : '';

        let text = '';
        let numVal: number | null = null;

        if (tType === 's') {
          const vS = inner.indexOf('<v');
          if (vS >= 0) {
            const vOE = inner.indexOf('>', vS);
            const vC = vOE >= 0 ? inner.indexOf('</v>', vOE + 1) : -1;
            if (vOE >= 0 && vC > vOE + 1) {
              const sstIdx = Number(inner.slice(vOE + 1, vC));
              text = sstValues[sstIdx] ?? '';
            }
          }
        } else if (tType === 'inlineStr') {
          let tCur = 0;
          while (true) {
            const tS = inner.indexOf('<t', tCur);
            if (tS < 0) break;
            const tOE = inner.indexOf('>', tS);
            if (tOE < 0) break;
            if (inner[tOE - 1] === '/') { tCur = tOE + 1; continue; }
            const tC = inner.indexOf('</t>', tOE + 1);
            if (tC < 0) break;
            text += inner.slice(tOE + 1, tC);
            tCur = tC + 4;
          }
          text = decodeXmlEntities(text);
        } else {
          const vS = inner.indexOf('<v');
          if (vS >= 0) {
            const vOE = inner.indexOf('>', vS);
            const vC = vOE >= 0 ? inner.indexOf('</v>', vOE + 1) : -1;
            if (vOE >= 0 && vC > vOE + 1) {
              const rawV = inner.slice(vOE + 1, vC).trim();
              if (tType === 'str' || tType === 'e' || tType === 'b') {
                text = decodeXmlEntities(rawV);
              } else {
                const n = Number(rawV);
                if (!Number.isNaN(n) && rawV !== '') {
                  numVal = n;
                  if (Number.isInteger(n) && Math.abs(n) < 1e16) {
                    text = n.toFixed(0);
                  } else {
                    text = rawV;
                  }
                } else {
                  text = decodeXmlEntities(rawV);
                }
              }
            }
          }
        }

        if (text !== '' || numVal !== null) {
          cells.push({ colIdx, text: text.trim(), numVal });
        }
      }

      onRow(rowIndex, cells);
    };

    const ok = await streamZipEntryTextChunks(source, sheetEntry, async (chunk, frac) => {
      if (finishedSheetData) return;
      carry += chunk;
      let pos = 0;

      if (!inSheetData) {
        const sdStart = carry.indexOf('<sheetData');
        if (sdStart < 0) {
          const lastLt = carry.lastIndexOf('<');
          carry = lastLt >= 0 ? carry.slice(lastLt) : '';
          if (onProgress) onProgress(frac);
          return;
        }
        const sdOpenEnd = carry.indexOf('>', sdStart);
        if (sdOpenEnd < 0) {
          carry = carry.slice(sdStart);
          return;
        }
        if (carry[sdOpenEnd - 1] === '/') {
          finishedSheetData = true;
          carry = '';
          return;
        }
        inSheetData = true;
        pos = sdOpenEnd + 1;
      }

      while (pos < carry.length) {
        const sdClose = carry.indexOf('</sheetData>', pos);
        const rStart = carry.indexOf('<row', pos);

        if (sdClose >= 0 && (rStart < 0 || sdClose < rStart)) {
          finishedSheetData = true;
          pos = sdClose + 12;
          break;
        }

        if (rStart < 0) {
          const lastLt = carry.lastIndexOf('<');
          pos = lastLt >= pos ? lastLt : carry.length;
          break;
        }
        if (rStart + 4 >= carry.length) {
          pos = rStart;
          break;
        }
        const nextCh = carry[rStart + 4];
        if (nextCh !== ' ' && nextCh !== '>' && nextCh !== '/') {
          pos = rStart + 4;
          continue;
        }
        const rOpenEnd = carry.indexOf('>', rStart);
        if (rOpenEnd < 0) {
          pos = rStart;
          break;
        }
        if (carry[rOpenEnd - 1] === '/') {
          const rOpenTag = carry.slice(rStart, rOpenEnd + 1);
          const rMatch = /\br=["'](\d+)["']/i.exec(rOpenTag);
          seqRowIndex = rMatch ? Number(rMatch[1]) - 1 : seqRowIndex + 1;
          pos = rOpenEnd + 1;
          continue;
        }
        const rClose = carry.indexOf('</row>', rOpenEnd + 1);
        if (rClose < 0) {
          pos = rStart;
          break;
        }

        const rOpenTag = carry.slice(rStart, rOpenEnd + 1);
        const rInner = carry.slice(rOpenEnd + 1, rClose);
        pos = rClose + 6;
        parseRowXml(rOpenTag, rInner);

        rowCountSinceYield++;
        if (rowCountSinceYield >= 15000) {
          rowCountSinceYield = 0;
          if (onProgress) onProgress(frac);
          await new Promise<void>(r => setTimeout(r, 0));
        }
      }

      carry = finishedSheetData ? '' : carry.slice(pos);
      if (onProgress) onProgress(frac);
    });

    return ok;
  };

  const resolveWorkbookSheetsFromZip = async (
    source: ZipSource,
    dirEntries: ZipDirEntry[]
  ): Promise<{
    byNameLower: Map<string, ZipDirEntry>;
    sheets: Array<{ name: string; path: string | null; isWorksheet: boolean }>;
    date1904: boolean;
  } | null> => {
    const byNameLower = new Map<string, ZipDirEntry>();
    for (const e of dirEntries) {
      const norm = e.name.replace(/\\/g, '/').replace(/^\/+/, '');
      byNameLower.set(norm.toLowerCase(), e);
    }

    const wbEntry = byNameLower.get('xl/workbook.xml');
    const relsEntry = byNameLower.get('xl/_rels/workbook.xml.rels');
    if (!wbEntry || !relsEntry) return null;

    const wbBytes = await readZipDirEntryRawBytes(source, wbEntry);
    const relsBytes = await readZipDirEntryRawBytes(source, relsEntry);
    if (!wbBytes || !relsBytes) return null;

    const dec = new TextDecoder();
    const workbookXml = dec.decode(wbBytes).replace(/^\uFEFF/, '');
    const relsXml = dec.decode(relsBytes).replace(/^\uFEFF/, '');

    const parser = new DOMParser();
    const wbDoc = parser.parseFromString(workbookXml, 'application/xml');
    const relsDoc = parser.parseFromString(relsXml, 'application/xml');

    const wbPr = getXmlElementsByLocalName(wbDoc, 'workbookPr')[0];
    const date1904 = wbPr ? (wbPr.getAttribute('date1904') === '1' || wbPr.getAttribute('date1904') === 'true') : false;

    const relById = new Map<string, { target: string; type: string }>();
    const relEls = getXmlElementsByLocalName(relsDoc, 'Relationship');
    for (const rel of relEls) {
      const id = rel.getAttribute('Id') || '';
      const target = rel.getAttribute('Target') || '';
      const type = rel.getAttribute('Type') || '';
      if (id) relById.set(id, { target, type });
    }

    const sheetEls = getXmlElementsByLocalName(wbDoc, 'sheet');
    const sheets: Array<{ name: string; path: string | null; isWorksheet: boolean }> = [];
    for (const s of sheetEls) {
      const name = s.getAttribute('name') || '';
      const rid =
        s.getAttribute('r:id') ||
        s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') ||
        s.getAttribute('id') ||
        '';
      const rel = relById.get(rid);
      const path = rel ? normalizeZipRelTarget('xl', rel.target) : null;
      const isChartOrDialog = rel ? /chartsheet|dialogsheet|macrosheet/i.test(rel.type) : false;
      const hasEntry = Boolean(path && byNameLower.has(path.toLowerCase()));
      sheets.push({ name, path, isWorksheet: hasEntry && !isChartOrDialog });
    }

    return { byNameLower, sheets, date1904 };
  };

  const streamExtractMainCohortFromXlsx = async (
    file: File,
    onProgress: (fraction: number, message: string) => void,
    allowFirstWorksheetFallback: boolean
  ): Promise<{ mcSheetName: string; mcRows: MainCohortRow[] } | null> => {
    try {
      const dir = await parseZipDirectory(file);
      if (!dir) return null;

      onProgress(0.08, `Inspecting workbook structure: ${file.name}...`);
      const resolved = await resolveWorkbookSheetsFromZip(file, dir);
      if (!resolved) return null;

      const { byNameLower, sheets, date1904 } = resolved;
      const wsCandidates = sheets.filter(s => s.isWorksheet && s.path);
      const targetSheet =
        wsCandidates.find(s => s.name.trim().toLowerCase() === 'main_cohort') ||
        wsCandidates.find(s => s.name.trim().toLowerCase().replace(/[\s-]+/g, '_') === 'main_cohort') ||
        (allowFirstWorksheetFallback ? wsCandidates[0] : undefined);

      if (!targetSheet || !targetSheet.path) return null;
      const sheetEntry = byNameLower.get(targetSheet.path.toLowerCase());
      if (!sheetEntry) return null;

      const sstEntry = byNameLower.get('xl/sharedstrings.xml');
      let sstValues: string[] = [];
      if (sstEntry) {
        onProgress(0.14, `Streaming shared strings from ${file.name}...`);
        const parsedSst = await streamParseSstXml(file, sstEntry, frac => {
          onProgress(0.14 + frac * 0.16, `Reading shared strings from ${file.name}...`);
        });
        sstValues = parsedSst.sstValues;
      }

      onProgress(0.32, `Streaming ${targetSheet.name} tab from ${file.name}...`);

      let clmColIdx = -1;
      let yearColIdx = -1;
      let genderColIdx = -1;
      let genderHeaderIsFemaleFlag = false;
      let secondSbuColIdx = -1;
      let thirdSbuColIdx = -1;
      let fourthSbuColIdx = -1;
      let headerRowIdx = -1;
      let headerFinalized = false;
      let checkedHeader = false;

      const topRows: Array<{ rowIndex: number; cells: ParsedXmlCell[] }> = [];
      const mcRows: MainCohortRow[] = [];

      const parseYear = (cell: ParsedXmlCell | undefined): number | null => {
        if (!cell) return null;
        if (cell.numVal !== null) {
          if (cell.numVal >= 1900 && cell.numVal <= 2199) return Math.trunc(cell.numVal);
          if (cell.numVal > 20000 && cell.numVal < 90000) {
            const serial = date1904 ? cell.numVal + 1462 : cell.numVal;
            const d = XLSX.SSF.parse_date_code(serial);
            if (d && d.y >= 1900 && d.y <= 2199) return d.y;
          }
        }
        const str = cell.text;
        if (!str) return null;
        if (/^(19|20|21)\d{2}$/.test(str)) return Number(str);
        const m = /(19|20|21)\d{2}/.exec(str);
        return m ? Number(m[0]) : null;
      };

      const hasSbuVal = (cell: ParsedXmlCell | undefined): boolean => {
        if (!cell) return false;
        const t = cell.text.toLowerCase();
        return t !== '' && t !== '0' && t !== 'null' && t !== 'n/a' && t !== 'na' && t !== 'none' && t !== '-' && t !== 'false' && t !== 'no';
      };

      const finalizeHeaderDetection = () => {
        if (headerFinalized) return;
        headerFinalized = true;

        for (let i = 0; i < topRows.length; i++) {
          const { rowIndex, cells } = topRows[i];
          let rowClm = -1;
          let rowYear = -1;
          let rowGender = -1;
          let rowGenderFemaleFlag = false;
          let rowSecond = -1;
          let rowThird = -1;
          let rowFourth = -1;
          let hits = 0;

          for (let j = 0; j < cells.length; j++) {
            const c = cells[j];
            if (!c.text) continue;
            const norm = c.text.toLowerCase().replace(/[\s_-]+/g, '');
            if (rowClm < 0 && (norm === 'clmmapping' || (norm.includes('clm') && norm.includes('mapping')))) {
              rowClm = c.colIdx;
              hits++;
            } else if (rowYear < 0 && (norm === 'lastservedyear' || (norm.includes('last') && norm.includes('served') && norm.includes('year')))) {
              rowYear = c.colIdx;
              hits++;
            } else if (rowGender < 0 && (norm === 'gender' || norm === 'sex' || norm === 'female')) {
              rowGender = c.colIdx;
              rowGenderFemaleFlag = norm === 'female';
              hits++;
            } else if (rowSecond < 0 && (norm === 'secondmainsbu' || norm === '2ndmainsbu' || (norm.includes('second') && norm.includes('sbu')))) {
              rowSecond = c.colIdx;
              hits++;
            } else if (rowThird < 0 && (norm === 'thirdmainsbu' || norm === '3rdmainsbu' || (norm.includes('third') && norm.includes('sbu')))) {
              rowThird = c.colIdx;
              hits++;
            } else if (rowFourth < 0 && (norm === 'fourthmainsbu' || norm === '4thmainsbu' || (norm.includes('fourth') && norm.includes('sbu')))) {
              rowFourth = c.colIdx;
              hits++;
            }
          }

          if (hits > 0 && (rowClm >= 0 || rowYear >= 0 || headerRowIdx < 0)) {
            clmColIdx = rowClm;
            yearColIdx = rowYear;
            genderColIdx = rowGender;
            genderHeaderIsFemaleFlag = rowGenderFemaleFlag;
            secondSbuColIdx = rowSecond;
            thirdSbuColIdx = rowThird;
            fourthSbuColIdx = rowFourth;
            headerRowIdx = rowIndex;
            if (rowClm >= 0 && rowYear >= 0) break;
          }
        }

        for (let i = 0; i < topRows.length; i++) {
          emitMcRow(topRows[i].rowIndex, topRows[i].cells);
        }
        topRows.length = 0;
      };

      const emitMcRow = (rowIndex: number, cells: ParsedXmlCell[]) => {
        let colACell: ParsedXmlCell | undefined;
        let clmCell: ParsedXmlCell | undefined;
        let yearCell: ParsedXmlCell | undefined;
        let genderCell: ParsedXmlCell | undefined;
        let secondCell: ParsedXmlCell | undefined;
        let thirdCell: ParsedXmlCell | undefined;
        let fourthCell: ParsedXmlCell | undefined;

        for (let i = 0; i < cells.length; i++) {
          const c = cells[i];
          if (c.colIdx === 0) colACell = c;
          else if (c.colIdx === clmColIdx) clmCell = c;
          else if (c.colIdx === yearColIdx) yearCell = c;
          else if (c.colIdx === genderColIdx) genderCell = c;
          else if (c.colIdx === secondSbuColIdx) secondCell = c;
          else if (c.colIdx === thirdSbuColIdx) thirdCell = c;
          else if (c.colIdx === fourthSbuColIdx) fourthCell = c;
        }

        const text = colACell ? colACell.text : '';
        const isExplicitHeader = headerRowIdx >= 0 && rowIndex === headerRowIdx;
        if (!text && !isExplicitHeader) return;

        let isHeader = false;
        if (headerRowIdx >= 0) {
          isHeader = isExplicitHeader;
        } else if (!checkedHeader) {
          checkedHeader = true;
          if (!/^\+?\d{6,}$/.test(text)) {
            isHeader = true;
          }
        }

        const clmMapping = clmCell ? clmCell.text : '';
        const lastServedYear = !isHeader ? parseYear(yearCell) : null;

        let isFemale = false;
        if (!isHeader && genderCell) {
          const gText = genderCell.text.toLowerCase();
          isFemale = genderHeaderIsFemaleFlag
            ? gText === 'female' || gText === 'f' || gText === '1' || gText === 'yes' || gText === 'y' || gText === 'true'
            : gText === 'female' || gText === 'f';
        }

        mcRows.push({
          rowIndex,
          msisdn: text,
          clmMapping,
          lastServedYear,
          isFemale,
          hasSecondSbu: !isHeader && hasSbuVal(secondCell),
          hasThirdSbu: !isHeader && hasSbuVal(thirdCell),
          hasFourthSbu: !isHeader && hasSbuVal(fourthCell),
          isHeader,
        });
      };

      const ok = await streamParseWorksheetRows(
        file,
        sheetEntry,
        sstValues,
        (rowIndex, cells) => {
          if (!headerFinalized) {
            if (topRows.length < 6) {
              topRows.push({ rowIndex, cells });
              if (topRows.length === 6) finalizeHeaderDetection();
            }
          } else {
            emitMcRow(rowIndex, cells);
          }
        },
        frac => {
          onProgress(
            0.32 + frac * 0.62,
            `Streaming ${targetSheet.name} (${mcRows.length.toLocaleString()} rows) from ${file.name}...`
          );
        }
      );

      if (!ok) return null;
      finalizeHeaderDetection();
      return { mcSheetName: targetSheet.name, mcRows };
    } catch {
      return null;
    }
  };

  const streamExtractDndFromXlsx = async (
    file: File,
    onProgress: (fraction: number, message: string) => void
  ): Promise<string[] | null> => {
    try {
      const dir = await parseZipDirectory(file);
      if (!dir) return null;
      const resolved = await resolveWorkbookSheetsFromZip(file, dir);
      if (!resolved) return null;
      const { byNameLower, sheets } = resolved;
      const targetSheet = sheets.find(s => s.isWorksheet && s.path);
      if (!targetSheet || !targetSheet.path) return null;
      const sheetEntry = byNameLower.get(targetSheet.path.toLowerCase());
      if (!sheetEntry) return null;

      const sstEntry = byNameLower.get('xl/sharedstrings.xml');
      let sstValues: string[] = [];
      if (sstEntry) {
        onProgress(0.15, `Streaming shared strings from ${file.name}...`);
        sstValues = (await streamParseSstXml(file, sstEntry)).sstValues;
      }

      const msisdns: string[] = [];
      let msisdnIdx = -1;
      let isFirstRow = true;

      const ok = await streamParseWorksheetRows(
        file,
        sheetEntry,
        sstValues,
        (_, cells) => {
          if (isFirstRow) {
            isFirstRow = false;
            for (const c of cells) {
              const u = c.text.toUpperCase();
              if (u === 'MSISDN' || u === 'MSSISDN' || u.includes('MSISDN') || u.includes('PHONE') || u.includes('MOBILE')) {
                msisdnIdx = c.colIdx;
                break;
              }
            }
            if (msisdnIdx < 0) {
              msisdnIdx = 0;
              const c0 = cells.find(c => c.colIdx === 0);
              if (c0 && /^\+?\d{7,15}$/.test(c0.text)) msisdns.push(c0.text);
            }
            return;
          }
          const target = cells.find(c => c.colIdx === msisdnIdx);
          if (target && target.text) msisdns.push(target.text);
        },
        frac => onProgress(0.3 + frac * 0.65, `Streaming ${file.name} (${msisdns.length.toLocaleString()} MSISDNs)...`)
      );

      return ok ? msisdns : null;
    } catch {
      return null;
    }
  };

  const streamExtractCohortFromXlsx = async (
    file: File,
    dateCache: Map<string | number, { ymd: string; utc: number } | null>,
    onProgress: (fraction: number, message: string) => void
  ): Promise<CohortCallRow[] | null> => {
    try {
      const dir = await parseZipDirectory(file);
      if (!dir) return null;
      const resolved = await resolveWorkbookSheetsFromZip(file, dir);
      if (!resolved) return null;
      const { byNameLower, sheets, date1904 } = resolved;
      const wsList = sheets.filter(s => s.isWorksheet && s.path);
      if (wsList.length === 0) return [];

      const s1Sheet =
        wsList.find(s => s.name.toLowerCase().trim() === 'sheet1') ||
        wsList.find(s => s.name.toLowerCase().includes('dial')) ||
        wsList[0];
      const s2Sheet =
        wsList.find(s => s.name.toLowerCase().trim() === 'sheet2') ||
        wsList.find(s => s.name.toLowerCase().includes('ans') && s !== s1Sheet) ||
        wsList.find(s => s !== s1Sheet);

      const sstEntry = byNameLower.get('xl/sharedstrings.xml');
      let sstValues: string[] = [];
      if (sstEntry) {
        onProgress(0.12, `Streaming shared strings from ${file.name}...`);
        sstValues = (await streamParseSstXml(file, sstEntry)).sstValues;
      }

      const hasMsisdnHdr = (u: string) =>
        u === 'MSISDN' || u === 'MSSISDN' || u.includes('MSISDN') ||
        u.includes('PHONE') || u.includes('MOBILE') || u.includes('NUMBER') || u.includes('CONTACT');
      const hasDateHdr = (u: string) =>
        u === 'DATE' || u === 'DATETIME' || u === 'DAY' || u === 'DT' ||
        u.includes('DATE') || u.includes('TIME') || u.includes('DAY') || u.includes('CREATED');

      const parseSheet = async (
        sheetMeta: { name: string; path: string | null },
        sheetSource: 'Sheet1' | 'Sheet2',
        pStart: number,
        pSpan: number
      ): Promise<CohortCallRow[]> => {
        if (!sheetMeta.path) return [];
        const entry = byNameLower.get(sheetMeta.path.toLowerCase());
        if (!entry) return [];

        const outRows: CohortCallRow[] = [];
        const topBuffer: Array<{ rowIndex: number; cells: ParsedXmlCell[] }> = [];
        let finalized = false;
        let headerRowIndex = -1;
        let dateIdx = -1;
        let msisdnIdx = -1;
        let statusIdx = -1;

        const emitRow = (rowIndex: number, cells: ParsedXmlCell[]) => {
          if (headerRowIndex >= 0 && rowIndex <= headerRowIndex) return;
          const mCell = cells.find(c => c.colIdx === msisdnIdx);
          if (!mCell || !mCell.text) return;
          const dCell = cells.find(c => c.colIdx === dateIdx);
          const sCell = cells.find(c => c.colIdx === statusIdx);
          const rawDate = dCell ? (dCell.numVal !== null ? dCell.numVal : dCell.text) : '';
          const parsedDate = parseExcelDateCached(rawDate, dateCache, date1904);
          const statusStr = sCell ? sCell.text : '';
          let segHint: 'aqn' | 'rtn' | 'any' = detectSegHint(statusStr);
          if (segHint === 'any') {
            for (const c of cells) {
              if (c.colIdx === dateIdx || c.colIdx === msisdnIdx || c.colIdx === statusIdx) continue;
              const h = detectSegHint(c.text);
              if (h !== 'any') { segHint = h; break; }
            }
          }
          outRows.push({
            dayUTC: parsedDate ? parsedDate.utc : null,
            dateStr: parsedDate ? parsedDate.ymd : String(rawDate ?? ''),
            msisdn: mCell.text,
            status: statusStr,
            sheetSource,
            segHint,
          });
        };

        const finalizeCols = () => {
          if (finalized) return;
          finalized = true;
          let hdrPosInBuf = -1;
          for (let i = 0; i < topBuffer.length; i++) {
            const uppers = topBuffer[i].cells.map(c => c.text.toUpperCase());
            if (uppers.some(hasMsisdnHdr) && uppers.some(hasDateHdr)) { hdrPosInBuf = i; break; }
          }
          if (hdrPosInBuf < 0) {
            for (let i = 0; i < topBuffer.length; i++) {
              const uppers = topBuffer[i].cells.map(c => c.text.toUpperCase());
              if (uppers.some(hasMsisdnHdr) || uppers.some(hasDateHdr)) { hdrPosInBuf = i; break; }
            }
          }
          if (hdrPosInBuf >= 0) {
            headerRowIndex = topBuffer[hdrPosInBuf].rowIndex;
            for (const c of topBuffer[hdrPosInBuf].cells) {
              const u = c.text.toUpperCase();
              if (dateIdx < 0 && hasDateHdr(u)) dateIdx = c.colIdx;
              else if (msisdnIdx < 0 && hasMsisdnHdr(u)) msisdnIdx = c.colIdx;
              else if (
                statusIdx < 0 &&
                (u === 'STATUS' || u === 'TYPE' || u === 'RESULT' || u === 'SEGMENT' ||
                  u.includes('STATUS') || u.includes('DISPOSITION') || u.includes('SEGMENT') || u.includes('COHORT'))
              ) {
                statusIdx = c.colIdx;
              }
            }
          }

          if (dateIdx < 0) {
            let bestCol = 0;
            let bestHits = 0;
            const colHits = new Map<number, number>();
            for (let i = hdrPosInBuf + 1; i < topBuffer.length; i++) {
              for (const c of topBuffer[i].cells) {
                if (c.colIdx === msisdnIdx) continue;
                const s = c.text;
                if (/^\+?\d{7,15}$/.test(s) && !/^(19|20|21)\d{6}$/.test(s) && !(Number(s) > 20000 && Number(s) < 90000)) continue;
                const rawVal = c.numVal !== null ? c.numVal : c.text;
                if (parseExcelDateCached(rawVal, dateCache, date1904)) {
                  const next = (colHits.get(c.colIdx) ?? 0) + 1;
                  colHits.set(c.colIdx, next);
                  if (next > bestHits) { bestHits = next; bestCol = c.colIdx; }
                }
              }
            }
            dateIdx = bestCol;
          }

          if (msisdnIdx < 0) {
            let bestCol = 1;
            let bestHits = 0;
            const colHits = new Map<number, number>();
            for (let i = hdrPosInBuf + 1; i < topBuffer.length; i++) {
              for (const c of topBuffer[i].cells) {
                if (c.colIdx === dateIdx) continue;
                if (/^\+?\d{8,15}$/.test(c.text) && !/^(19|20|21)\d{6}$/.test(c.text)) {
                  const next = (colHits.get(c.colIdx) ?? 0) + 1;
                  colHits.set(c.colIdx, next);
                  if (next > bestHits) { bestHits = next; bestCol = c.colIdx; }
                }
              }
            }
            msisdnIdx = bestCol;
          }

          if (statusIdx < 0) statusIdx = 2;

          for (const item of topBuffer) emitRow(item.rowIndex, item.cells);
          topBuffer.length = 0;
        };

        const ok = await streamParseWorksheetRows(
          file,
          entry,
          sstValues,
          (rowIndex, cells) => {
            if (!finalized) {
              topBuffer.push({ rowIndex, cells });
              if (topBuffer.length >= 20) finalizeCols();
            } else {
              emitRow(rowIndex, cells);
            }
          },
          frac => onProgress(pStart + frac * pSpan, `Streaming ${sheetMeta.name} (${outRows.length.toLocaleString()} rows)...`)
        );

        if (!ok) return [];
        finalizeCols();
        return outRows;
      };

      const r1 = s1Sheet ? await parseSheet(s1Sheet, 'Sheet1', 0.25, s2Sheet ? 0.35 : 0.7) : [];
      const r2 = s2Sheet ? await parseSheet(s2Sheet, 'Sheet2', 0.6, 0.35) : [];
      return r1.concat(r2);
    } catch {
      return null;
    }
  };

  const detectCsvDelimiter = (sampleText: string): string => {
    const firstLineEnd = sampleText.search(/\r?\n|\r/);
    const firstLine = firstLineEnd >= 0 ? sampleText.slice(0, firstLineEnd) : sampleText;
    let commas = 0;
    let semis = 0;
    let tabs = 0;
    let inQ = false;
    for (let i = 0; i < firstLine.length; i++) {
      const ch = firstLine[i];
      if (ch === '"') inQ = !inQ;
      else if (!inQ) {
        if (ch === ',') commas++;
        else if (ch === ';') semis++;
        else if (ch === '\t') tabs++;
      }
    }
    if (tabs > commas && tabs >= semis) return '\t';
    if (semis > commas && semis > tabs) return ';';
    return ',';
  };

  const streamCsvRows = async (
    file: File,
    onRow: (rowIndex: number, fields: string[]) => Promise<void | boolean> | void | boolean,
    onProgress?: (fraction: number) => void
  ): Promise<boolean> => {
    try {
      const totalSize = Math.max(file.size, 1);
      const SLICE_SIZE = 524288;
      const dec = new TextDecoder('utf-8');

      let delimiter: string | null = null;
      let isFirstChunk = true;
      let inQuotes = false;
      let pendingQuote = false;
      let pendingCr = false;
      let currentField = '';
      let currentRow: string[] = [];
      let rowIndex = 0;
      let rowsSinceYield = 0;
      let stopRequested = false;

      const emitCompletedRow = async () => {
        currentRow.push(currentField);
        currentField = '';
        const isBlank =
          currentRow.length === 0 ||
          (currentRow.length === 1 && currentRow[0].trim() === '');
        if (!isBlank) {
          const res = await onRow(rowIndex, currentRow);
          if (res === false) stopRequested = true;
          rowIndex++;
          rowsSinceYield++;
        }
        currentRow = [];
      };

      for (let off = 0; off < file.size && !stopRequested; off += SLICE_SIZE) {
        const end = Math.min(off + SLICE_SIZE, file.size);
        const bytes = new Uint8Array(await file.slice(off, end).arrayBuffer());
        let text = dec.decode(bytes, { stream: end < file.size });
        if (isFirstChunk) {
          isFirstChunk = false;
          if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
          delimiter = detectCsvDelimiter(text);
        }
        if (!delimiter) delimiter = ',';

        let i = 0;
        if (pendingCr) {
          pendingCr = false;
          if (text[0] === '\n') i = 1;
        }
        if (pendingQuote && i < text.length) {
          pendingQuote = false;
          if (text[i] === '"') {
            currentField += '"';
            i++;
          } else {
            inQuotes = false;
          }
        }

        let tokenStart = i;
        while (i < text.length && !stopRequested) {
          const ch = text[i];
          if (inQuotes) {
            if (ch === '"') {
              currentField += text.slice(tokenStart, i);
              if (i + 1 < text.length) {
                if (text[i + 1] === '"') {
                  currentField += '"';
                  i += 2;
                  tokenStart = i;
                } else {
                  inQuotes = false;
                  i++;
                  tokenStart = i;
                }
              } else {
                pendingQuote = true;
                i++;
                tokenStart = i;
              }
            } else {
              i++;
            }
          } else {
            if (ch === '"' && currentField === '' && i === tokenStart) {
              inQuotes = true;
              i++;
              tokenStart = i;
            } else if (ch === delimiter) {
              currentField += text.slice(tokenStart, i);
              currentRow.push(currentField);
              currentField = '';
              i++;
              tokenStart = i;
            } else if (ch === '\r' || ch === '\n') {
              currentField += text.slice(tokenStart, i);
              await emitCompletedRow();
              if (stopRequested) break;
              if (ch === '\r') {
                if (i + 1 < text.length) {
                  if (text[i + 1] === '\n') i += 2;
                  else i += 1;
                } else {
                  pendingCr = true;
                  i += 1;
                }
              } else {
                i += 1;
              }
              tokenStart = i;
            } else {
              i++;
            }
          }
        }

        if (!stopRequested && tokenStart < text.length) {
          currentField += text.slice(tokenStart);
        }

        if (!stopRequested && rowsSinceYield >= 15000) {
          rowsSinceYield = 0;
          if (onProgress) onProgress(end / totalSize);
          await new Promise<void>(r => setTimeout(r, 0));
        } else if (onProgress) {
          onProgress(end / totalSize);
        }
      }

      if (!stopRequested) {
        const tail = dec.decode();
        if (tail) currentField += tail;
        if (currentField !== '' || currentRow.length > 0) {
          await emitCompletedRow();
        }
      }
      if (onProgress) onProgress(1);
      return true;
    } catch {
      return false;
    }
  };

  const streamExtractMainCohortFromCsv = async (
    file: File,
    onProgress: (fraction: number, message: string) => void
  ): Promise<{ mcSheetName: string; mcRows: MainCohortRow[] } | null> => {
    let clmColIdx = -1;
    let yearColIdx = -1;
    let genderColIdx = -1;
    let genderHeaderIsFemaleFlag = false;
    let secondSbuColIdx = -1;
    let thirdSbuColIdx = -1;
    let fourthSbuColIdx = -1;
    let headerRowIdx = -1;
    let headerFinalized = false;
    let checkedHeader = false;

    const topRows: Array<{ rowIndex: number; fields: string[] }> = [];
    const mcRows: MainCohortRow[] = [];

    const parseYearText = (raw: string): number | null => {
      const str = raw.trim();
      if (!str) return null;
      if (/^(19|20|21)\d{2}$/.test(str)) return Number(str);
      if (/^\d{5}(\.\d+)?$/.test(str)) {
        const n = Number(str);
        if (n > 20000 && n < 90000) {
          const d = XLSX.SSF.parse_date_code(n);
          if (d && d.y >= 1900 && d.y <= 2199) return d.y;
        }
      }
      const m = /(19|20|21)\d{2}/.exec(str);
      return m ? Number(m[0]) : null;
    };

    const hasSbuStr = (raw: string): boolean => {
      const t = raw.trim().toLowerCase();
      return t !== '' && t !== '0' && t !== 'null' && t !== 'n/a' && t !== 'na' && t !== 'none' && t !== '-' && t !== 'false' && t !== 'no';
    };

    const emitCsvMcRow = (rowIndex: number, fields: string[]) => {
      const text = (fields[0] ?? '').trim();
      const isExplicitHeader = headerRowIdx >= 0 && rowIndex === headerRowIdx;
      if (!text && !isExplicitHeader) return;

      let isHeader = false;
      if (headerRowIdx >= 0) {
        isHeader = isExplicitHeader;
      } else if (!checkedHeader) {
        checkedHeader = true;
        if (!/^\+?\d{6,}$/.test(text)) {
          isHeader = true;
        }
      }

      const clmMapping = clmColIdx >= 0 ? (fields[clmColIdx] ?? '').trim() : '';
      const lastServedYear = !isHeader && yearColIdx >= 0 ? parseYearText(fields[yearColIdx] ?? '') : null;

      let isFemale = false;
      if (!isHeader && genderColIdx >= 0) {
        const gText = (fields[genderColIdx] ?? '').trim().toLowerCase();
        isFemale = genderHeaderIsFemaleFlag
          ? gText === 'female' || gText === 'f' || gText === '1' || gText === 'yes' || gText === 'y' || gText === 'true'
          : gText === 'female' || gText === 'f';
      }

      mcRows.push({
        rowIndex,
        msisdn: text,
        clmMapping,
        lastServedYear,
        isFemale,
        hasSecondSbu: !isHeader && secondSbuColIdx >= 0 && hasSbuStr(fields[secondSbuColIdx] ?? ''),
        hasThirdSbu: !isHeader && thirdSbuColIdx >= 0 && hasSbuStr(fields[thirdSbuColIdx] ?? ''),
        hasFourthSbu: !isHeader && fourthSbuColIdx >= 0 && hasSbuStr(fields[fourthSbuColIdx] ?? ''),
        isHeader,
      });
    };

    const finalizeHeaderDetection = () => {
      if (headerFinalized) return;
      headerFinalized = true;

      for (let i = 0; i < topRows.length; i++) {
        const { rowIndex, fields } = topRows[i];
        let rowClm = -1;
        let rowYear = -1;
        let rowGender = -1;
        let rowGenderFemaleFlag = false;
        let rowSecond = -1;
        let rowThird = -1;
        let rowFourth = -1;
        let hits = 0;

        for (let colIdx = 0; colIdx < fields.length; colIdx++) {
          const val = (fields[colIdx] ?? '').trim();
          if (!val) continue;
          const norm = val.toLowerCase().replace(/[\s_-]+/g, '');
          if (rowClm < 0 && (norm === 'clmmapping' || (norm.includes('clm') && norm.includes('mapping')))) {
            rowClm = colIdx;
            hits++;
          } else if (rowYear < 0 && (norm === 'lastservedyear' || (norm.includes('last') && norm.includes('served') && norm.includes('year')))) {
            rowYear = colIdx;
            hits++;
          } else if (rowGender < 0 && (norm === 'gender' || norm === 'sex' || norm === 'female')) {
            rowGender = colIdx;
            rowGenderFemaleFlag = norm === 'female';
            hits++;
          } else if (rowSecond < 0 && (norm === 'secondmainsbu' || norm === '2ndmainsbu' || (norm.includes('second') && norm.includes('sbu')))) {
            rowSecond = colIdx;
            hits++;
          } else if (rowThird < 0 && (norm === 'thirdmainsbu' || norm === '3rdmainsbu' || (norm.includes('third') && norm.includes('sbu')))) {
            rowThird = colIdx;
            hits++;
          } else if (rowFourth < 0 && (norm === 'fourthmainsbu' || norm === '4thmainsbu' || (norm.includes('fourth') && norm.includes('sbu')))) {
            rowFourth = colIdx;
            hits++;
          }
        }

        if (hits > 0 && (rowClm >= 0 || rowYear >= 0 || headerRowIdx < 0)) {
          clmColIdx = rowClm;
          yearColIdx = rowYear;
          genderColIdx = rowGender;
          genderHeaderIsFemaleFlag = rowGenderFemaleFlag;
          secondSbuColIdx = rowSecond;
          thirdSbuColIdx = rowThird;
          fourthSbuColIdx = rowFourth;
          headerRowIdx = rowIndex;
          if (rowClm >= 0 && rowYear >= 0) break;
        }
      }

      for (let i = 0; i < topRows.length; i++) {
        emitCsvMcRow(topRows[i].rowIndex, topRows[i].fields);
      }
      topRows.length = 0;
    };

    const ok = await streamCsvRows(
      file,
      (rowIndex, fields) => {
        if (!headerFinalized) {
          if (topRows.length < 6) {
            topRows.push({ rowIndex, fields });
            if (topRows.length === 6) finalizeHeaderDetection();
          }
        } else {
          emitCsvMcRow(rowIndex, fields);
        }
      },
      frac => {
        onProgress(
          0.08 + frac * 0.86,
          `Streaming CSV (${mcRows.length.toLocaleString()} rows) from ${file.name}...`
        );
      }
    );

    if (!ok) return null;
    finalizeHeaderDetection();
    return { mcSheetName: 'main_cohort', mcRows };
  };

  const streamExtractDndFromCsv = async (
    file: File,
    onProgress: (fraction: number, message: string) => void
  ): Promise<string[] | null> => {
    const msisdns: string[] = [];
    let msisdnIdx = -1;
    let isFirstRow = true;

    const ok = await streamCsvRows(
      file,
      (_, fields) => {
        if (isFirstRow) {
          isFirstRow = false;
          for (let c = 0; c < fields.length; c++) {
            const u = (fields[c] ?? '').trim().toUpperCase();
            if (u === 'MSISDN' || u === 'MSSISDN' || u.includes('MSISDN') || u.includes('PHONE') || u.includes('MOBILE')) {
              msisdnIdx = c;
              break;
            }
          }
          if (msisdnIdx < 0) {
            msisdnIdx = 0;
            const c0 = (fields[0] ?? '').trim();
            if (/^\+?\d{7,15}$/.test(c0)) msisdns.push(c0);
          }
          return;
        }
        const val = (fields[msisdnIdx] ?? '').trim();
        if (val) msisdns.push(val);
      },
      frac => onProgress(0.08 + frac * 0.86, `Streaming ${file.name} (${msisdns.length.toLocaleString()} MSISDNs)...`)
    );

    return ok ? msisdns : null;
  };

  const streamExtractCohortFromCsv = async (
    file: File,
    dateCache: Map<string | number, { ymd: string; utc: number } | null>,
    onProgress: (fraction: number, message: string) => void
  ): Promise<CohortCallRow[] | null> => {
    const lowerName = file.name.toLowerCase();
    const sheetSource: 'Sheet1' | 'Sheet2' =
      lowerName.includes('ans') || lowerName.includes('answer') || lowerName.includes('sheet2') || lowerName.includes('sheet 2')
        ? 'Sheet2'
        : 'Sheet1';

    const hasMsisdnHdr = (u: string) =>
      u === 'MSISDN' || u === 'MSSISDN' || u.includes('MSISDN') ||
      u.includes('PHONE') || u.includes('MOBILE') || u.includes('NUMBER') || u.includes('CONTACT');
    const hasDateHdr = (u: string) =>
      u === 'DATE' || u === 'DATETIME' || u === 'DAY' || u === 'DT' ||
      u.includes('DATE') || u.includes('TIME') || u.includes('DAY') || u.includes('CREATED');

    const outRows: CohortCallRow[] = [];
    const topBuffer: Array<{ rowIndex: number; fields: string[] }> = [];
    let finalized = false;
    let headerRowIndex = -1;
    let dateIdx = -1;
    let msisdnIdx = -1;
    let statusIdx = -1;

    const emitRow = (rowIndex: number, fields: string[]) => {
      if (headerRowIndex >= 0 && rowIndex <= headerRowIndex) return;
      const msisdn = (fields[msisdnIdx] ?? '').trim();
      if (!msisdn) return;
      const rawDateStr = (fields[dateIdx] ?? '').trim();
      const rawDate: string | number = /^\d+(\.\d+)?$/.test(rawDateStr) && Number(rawDateStr) > 20000 && Number(rawDateStr) < 90000
        ? Number(rawDateStr)
        : rawDateStr;
      const parsedDate = parseExcelDateCached(rawDate, dateCache, false);
      const statusStr = (fields[statusIdx] ?? '').trim();
      let segHint: 'aqn' | 'rtn' | 'any' = detectSegHint(statusStr);
      if (segHint === 'any') {
        for (let c = 0; c < fields.length; c++) {
          if (c === dateIdx || c === msisdnIdx || c === statusIdx) continue;
          const h = detectSegHint((fields[c] ?? '').trim());
          if (h !== 'any') { segHint = h; break; }
        }
      }
      outRows.push({
        dayUTC: parsedDate ? parsedDate.utc : null,
        dateStr: parsedDate ? parsedDate.ymd : String(rawDate ?? ''),
        msisdn,
        status: statusStr,
        sheetSource,
        segHint,
      });
    };

    const finalizeCols = () => {
      if (finalized) return;
      finalized = true;
      let hdrPosInBuf = -1;
      for (let i = 0; i < topBuffer.length; i++) {
        const uppers = topBuffer[i].fields.map(f => f.trim().toUpperCase());
        if (uppers.some(hasMsisdnHdr) && uppers.some(hasDateHdr)) { hdrPosInBuf = i; break; }
      }
      if (hdrPosInBuf < 0) {
        for (let i = 0; i < topBuffer.length; i++) {
          const uppers = topBuffer[i].fields.map(f => f.trim().toUpperCase());
          if (uppers.some(hasMsisdnHdr) || uppers.some(hasDateHdr)) { hdrPosInBuf = i; break; }
        }
      }
      if (hdrPosInBuf >= 0) {
        headerRowIndex = topBuffer[hdrPosInBuf].rowIndex;
        const hdrFields = topBuffer[hdrPosInBuf].fields;
        for (let c = 0; c < hdrFields.length; c++) {
          const u = hdrFields[c].trim().toUpperCase();
          if (dateIdx < 0 && hasDateHdr(u)) dateIdx = c;
          else if (msisdnIdx < 0 && hasMsisdnHdr(u)) msisdnIdx = c;
          else if (
            statusIdx < 0 &&
            (u === 'STATUS' || u === 'TYPE' || u === 'RESULT' || u === 'SEGMENT' ||
              u.includes('STATUS') || u.includes('DISPOSITION') || u.includes('SEGMENT') || u.includes('COHORT'))
          ) {
            statusIdx = c;
          }
        }
      }

      const maxCols = topBuffer.reduce((m, r) => Math.max(m, r.fields.length), 0);

      if (dateIdx < 0) {
        let bestCol = 0;
        let bestHits = 0;
        for (let c = 0; c < maxCols; c++) {
          if (c === msisdnIdx) continue;
          let hits = 0;
          for (let i = hdrPosInBuf + 1; i < topBuffer.length; i++) {
            const s = (topBuffer[i].fields[c] ?? '').trim();
            if (!s) continue;
            if (/^\+?\d{7,15}$/.test(s) && !/^(19|20|21)\d{6}$/.test(s) && !(Number(s) > 20000 && Number(s) < 90000)) continue;
            if (parseExcelDateCached(s, dateCache, false)) hits++;
          }
          if (hits > bestHits) { bestHits = hits; bestCol = c; }
        }
        dateIdx = bestCol;
      }

      if (msisdnIdx < 0) {
        let bestCol = 1;
        let bestHits = 0;
        for (let c = 0; c < maxCols; c++) {
          if (c === dateIdx) continue;
          let hits = 0;
          for (let i = hdrPosInBuf + 1; i < topBuffer.length; i++) {
            const s = (topBuffer[i].fields[c] ?? '').trim();
            if (/^\+?\d{8,15}$/.test(s) && !/^(19|20|21)\d{6}$/.test(s)) hits++;
          }
          if (hits > bestHits) { bestHits = hits; bestCol = c; }
        }
        msisdnIdx = bestCol;
      }

      if (statusIdx < 0) statusIdx = 2;

      for (const item of topBuffer) emitRow(item.rowIndex, item.fields);
      topBuffer.length = 0;
    };

    const ok = await streamCsvRows(
      file,
      (rowIndex, fields) => {
        if (!finalized) {
          topBuffer.push({ rowIndex, fields });
          if (topBuffer.length >= 20) finalizeCols();
        } else {
          emitRow(rowIndex, fields);
        }
      },
      frac => onProgress(0.08 + frac * 0.86, `Streaming ${file.name} (${outRows.length.toLocaleString()} rows)...`)
    );

    if (!ok) return null;
    finalizeCols();
    return outRows;
  };


  const streamParseSstSelective = async (
    source: ZipSource,
    sstEntry: ZipDirEntry,
    neededIndices: Set<number>,
    maxNeededIdx: number
  ): Promise<Map<number, string>> => {
    const resolved = new Map<number, string>();
    if (neededIndices.size === 0 || maxNeededIdx < 0) return resolved;

    let carry = '';
    let idx = 0;

    await streamZipEntryTextChunks(source, sstEntry, chunk => {
      carry += chunk;
      let pos = 0;

      while (pos < carry.length) {
        if (idx > maxNeededIdx || resolved.size >= neededIndices.size) {
          return false;
        }
        const siStart = carry.indexOf('<si', pos);
        if (siStart < 0) {
          const lastLt = carry.lastIndexOf('<');
          pos = lastLt >= pos ? lastLt : carry.length;
          break;
        }
        if (siStart + 3 >= carry.length) {
          pos = siStart;
          break;
        }
        const nextCh = carry[siStart + 3];
        if (nextCh !== '>' && nextCh !== ' ' && nextCh !== '/') {
          pos = siStart + 3;
          continue;
        }
        const siOpenEnd = carry.indexOf('>', siStart);
        if (siOpenEnd < 0) {
          pos = siStart;
          break;
        }
        if (carry[siOpenEnd - 1] === '/') {
          if (neededIndices.has(idx)) resolved.set(idx, '');
          idx++;
          pos = siOpenEnd + 1;
          continue;
        }
        const siEnd = carry.indexOf('</si>', siOpenEnd + 1);
        if (siEnd < 0) {
          pos = siStart;
          break;
        }

        if (neededIndices.has(idx)) {
          const inner = carry.slice(siOpenEnd + 1, siEnd);
          let text = '';
          let tCursor = 0;
          while (true) {
            const tStart = inner.indexOf('<t', tCursor);
            if (tStart < 0) break;
            const tNext = inner[tStart + 2];
            if (tNext !== '>' && tNext !== ' ' && tNext !== '/') {
              tCursor = tStart + 2;
              continue;
            }
            const tOpenEnd = inner.indexOf('>', tStart);
            if (tOpenEnd < 0) break;
            if (inner[tOpenEnd - 1] === '/') {
              tCursor = tOpenEnd + 1;
              continue;
            }
            const tClose = inner.indexOf('</t>', tOpenEnd + 1);
            if (tClose < 0) break;
            text += inner.slice(tOpenEnd + 1, tClose);
            tCursor = tClose + 4;
          }
          resolved.set(idx, decodeXmlEntities(text));
        }

        idx++;
        pos = siEnd + 5;
      }

      carry = carry.slice(pos);
      if (idx > maxNeededIdx || resolved.size >= neededIndices.size) {
        return false;
      }
      return true;
    });

    return resolved;
  };

  const extractFilePreviewSample = async (
    opts: { file?: File; stored?: StoredFile },
    requestedSheetName?: string,
    maxRows = 100
  ): Promise<{
    sheetNames: string[];
    activeSheetName: string;
    rows: string[][];
    maxCols: number;
    truncated: boolean;
  }> => {
    const file = opts.file ?? opts.stored?.rawFileObj ?? opts.stored?.mainCohortFileObj;
    const stored = opts.stored;
    const fileName = file?.name || stored?.fileName || '';
    const lowerName = fileName.toLowerCase();

    // 1. Streaming preview for CSV files (reads only first ~101 rows, safe for 100MB+ files)
    if (file && lowerName.endsWith('.csv')) {
      const collected: string[][] = [];
      let truncated = false;
      let maxCols = 1;
      await streamCsvRows(file, (_, fields) => {
        if (collected.length >= maxRows) {
          truncated = true;
          return false;
        }
        const cleaned = fields.map(f => (f ?? '').trim());
        if (cleaned.length > maxCols) maxCols = cleaned.length;
        collected.push(cleaned);
        return true;
      });
      return {
        sheetNames: ['CSV'],
        activeSheetName: 'CSV',
        rows: collected,
        maxCols: Math.min(Math.max(maxCols, 1), 80),
        truncated,
      };
    }

    // 2. Streaming preview for .xlsx files (reads only first ~101 rows of chosen worksheet)
    const zipSource: ZipSource | undefined = file ?? stored?.mainCohortBuffer;
    if (zipSource && lowerName.endsWith('.xlsx') && typeof DecompressionStream !== 'undefined') {
      const dir = await parseZipDirectory(zipSource);
      if (dir) {
        const resolved = await resolveWorkbookSheetsFromZip(zipSource, dir);
        if (resolved) {
          const wsCandidates = resolved.sheets.filter(s => s.isWorksheet && s.path);
          if (wsCandidates.length > 0) {
            const sheetNames = wsCandidates.map(s => s.name);
            const targetSheet =
              (requestedSheetName ? wsCandidates.find(s => s.name === requestedSheetName) : undefined) ||
              (stored?.mainCohortSheetName ? wsCandidates.find(s => s.name === stored.mainCohortSheetName) : undefined) ||
              wsCandidates[0];

            const sheetEntry = targetSheet.path ? resolved.byNameLower.get(targetSheet.path.toLowerCase()) : undefined;
            if (sheetEntry) {
              interface PreviewRawCell {
                colIdx: number;
                sstIdx: number | null;
                text: string;
              }
              const rawPreviewRows: PreviewRawCell[][] = [];
              const neededSstIndices = new Set<number>();
              let maxNeededSstIdx = -1;
              let truncated = false;
              let maxColIdx = 0;

              let carry = '';
              let inSheetData = false;
              let finishedSheetData = false;

              const collectPreviewRow = (rInner: string) => {
                const rowCells: PreviewRawCell[] = [];
                let cCursor = 0;
                let seqCol = 0;

                while (cCursor < rInner.length) {
                  const cStart = rInner.indexOf('<c', cCursor);
                  if (cStart < 0) break;
                  const cNext = rInner[cStart + 2];
                  if (cNext !== ' ' && cNext !== '>' && cNext !== '/') {
                    cCursor = cStart + 2;
                    continue;
                  }
                  const cTagEnd = rInner.indexOf('>', cStart);
                  if (cTagEnd < 0) break;

                  let openTag: string;
                  let inner = '';
                  if (rInner[cTagEnd - 1] === '/') {
                    openTag = rInner.slice(cStart, cTagEnd + 1);
                    cCursor = cTagEnd + 1;
                  } else {
                    const cClose = rInner.indexOf('</c>', cTagEnd + 1);
                    if (cClose < 0) break;
                    openTag = rInner.slice(cStart, cTagEnd + 1);
                    inner = rInner.slice(cTagEnd + 1, cClose);
                    cCursor = cClose + 4;
                  }

                  const refMatch = /\br=["']([A-Za-z]+)\d+["']/i.exec(openTag);
                  const colIdx = refMatch ? colLettersToIndex(refMatch[1].toUpperCase()) : seqCol;
                  seqCol = colIdx + 1;

                  const tMatch = /\bt=["']([^"']+)["']/i.exec(openTag);
                  const tType = tMatch ? tMatch[1] : '';

                  if (tType === 's') {
                    const vS = inner.indexOf('<v');
                    if (vS >= 0) {
                      const vOE = inner.indexOf('>', vS);
                      const vC = vOE >= 0 ? inner.indexOf('</v>', vOE + 1) : -1;
                      if (vOE >= 0 && vC > vOE + 1) {
                        const sstIdx = Number(inner.slice(vOE + 1, vC));
                        if (Number.isInteger(sstIdx) && sstIdx >= 0) {
                          neededSstIndices.add(sstIdx);
                          if (sstIdx > maxNeededSstIdx) maxNeededSstIdx = sstIdx;
                          rowCells.push({ colIdx, sstIdx, text: '' });
                          if (colIdx > maxColIdx) maxColIdx = colIdx;
                        }
                      }
                    }
                  } else if (tType === 'inlineStr') {
                    let text = '';
                    let tCur = 0;
                    while (true) {
                      const tS = inner.indexOf('<t', tCur);
                      if (tS < 0) break;
                      const tOE = inner.indexOf('>', tS);
                      if (tOE < 0) break;
                      if (inner[tOE - 1] === '/') { tCur = tOE + 1; continue; }
                      const tC = inner.indexOf('</t>', tOE + 1);
                      if (tC < 0) break;
                      text += inner.slice(tOE + 1, tC);
                      tCur = tC + 4;
                    }
                    const cleaned = decodeXmlEntities(text).trim();
                    if (cleaned !== '') {
                      rowCells.push({ colIdx, sstIdx: null, text: cleaned });
                      if (colIdx > maxColIdx) maxColIdx = colIdx;
                    }
                  } else {
                    const vS = inner.indexOf('<v');
                    if (vS >= 0) {
                      const vOE = inner.indexOf('>', vS);
                      const vC = vOE >= 0 ? inner.indexOf('</v>', vOE + 1) : -1;
                      if (vOE >= 0 && vC > vOE + 1) {
                        const rawV = inner.slice(vOE + 1, vC).trim();
                        if (rawV !== '') {
                          let valText = rawV;
                          if (tType === 'str' || tType === 'e' || tType === 'b') {
                            valText = decodeXmlEntities(rawV);
                          } else {
                            const n = Number(rawV);
                            if (!Number.isNaN(n) && Number.isInteger(n) && Math.abs(n) < 1e16) {
                              valText = n.toFixed(0);
                            }
                          }
                          rowCells.push({ colIdx, sstIdx: null, text: valText });
                          if (colIdx > maxColIdx) maxColIdx = colIdx;
                        }
                      }
                    }
                  }
                }

                if (rowCells.length > 0) {
                  if (rawPreviewRows.length >= maxRows) {
                    truncated = true;
                    return false;
                  }
                  rawPreviewRows.push(rowCells);
                }
                return true;
              };

              await streamZipEntryTextChunks(zipSource, sheetEntry, chunk => {
                if (finishedSheetData) return false;
                carry += chunk;
                let pos = 0;

                if (!inSheetData) {
                  const sdStart = carry.indexOf('<sheetData');
                  if (sdStart < 0) {
                    const lastLt = carry.lastIndexOf('<');
                    carry = lastLt >= 0 ? carry.slice(lastLt) : '';
                    return true;
                  }
                  const sdOpenEnd = carry.indexOf('>', sdStart);
                  if (sdOpenEnd < 0) {
                    carry = carry.slice(sdStart);
                    return true;
                  }
                  if (carry[sdOpenEnd - 1] === '/') {
                    finishedSheetData = true;
                    carry = '';
                    return false;
                  }
                  inSheetData = true;
                  pos = sdOpenEnd + 1;
                }

                while (pos < carry.length) {
                  const sdClose = carry.indexOf('</sheetData>', pos);
                  const rStart = carry.indexOf('<row', pos);
                  if (sdClose >= 0 && (rStart < 0 || sdClose < rStart)) {
                    finishedSheetData = true;
                    return false;
                  }
                  if (rStart < 0) {
                    const lastLt = carry.lastIndexOf('<');
                    pos = lastLt >= pos ? lastLt : carry.length;
                    break;
                  }
                  if (rStart + 4 >= carry.length) {
                    pos = rStart;
                    break;
                  }
                  const nextCh = carry[rStart + 4];
                  if (nextCh !== ' ' && nextCh !== '>' && nextCh !== '/') {
                    pos = rStart + 4;
                    continue;
                  }
                  const rOpenEnd = carry.indexOf('>', rStart);
                  if (rOpenEnd < 0) {
                    pos = rStart;
                    break;
                  }
                  if (carry[rOpenEnd - 1] === '/') {
                    pos = rOpenEnd + 1;
                    continue;
                  }
                  const rClose = carry.indexOf('</row>', rOpenEnd + 1);
                  if (rClose < 0) {
                    pos = rStart;
                    break;
                  }
                  const rInner = carry.slice(rOpenEnd + 1, rClose);
                  pos = rClose + 6;
                  if (!collectPreviewRow(rInner)) {
                    finishedSheetData = true;
                    return false;
                  }
                }

                carry = carry.slice(pos);
                return true;
              });

              let sstMap = new Map<number, string>();
              const sstEntry = resolved.byNameLower.get('xl/sharedstrings.xml');
              if (sstEntry && neededSstIndices.size > 0) {
                sstMap = await streamParseSstSelective(zipSource, sstEntry, neededSstIndices, maxNeededSstIdx);
              }

              const colCount = Math.min(Math.max(maxColIdx + 1, 1), 80);
              const rows: string[][] = rawPreviewRows.map(cells => {
                const rowArr = new Array<string>(colCount).fill('');
                for (let i = 0; i < cells.length; i++) {
                  const c = cells[i];
                  if (c.colIdx >= colCount) continue;
                  rowArr[c.colIdx] = c.sstIdx !== null ? (sstMap.get(c.sstIdx) ?? '') : c.text;
                }
                return rowArr;
              });

              return {
                sheetNames,
                activeSheetName: targetSheet.name,
                rows,
                maxCols: colCount,
                truncated,
              };
            }
          }
        }
      }
    }

    // 3. Fallback via SheetJS bounded read (for non-streaming environments or small buffers)
    if (file && (!stored || file.size < 25 * 1024 * 1024)) {
      const ab = await file.arrayBuffer();
      const wb = XLSX.read(normalizeZipDataDescriptors(ab), {
        type: 'array',
        sheetRows: maxRows + 1,
        cellDates: false,
      });
      const validNames = wb.SheetNames.filter(n => Boolean(wb.Sheets[n]?.['!ref']));
      const activeSheet =
        (requestedSheetName && validNames.includes(requestedSheetName) ? requestedSheetName : undefined) ||
        validNames[0] ||
        wb.SheetNames[0] ||
        'Sheet1';
      const ws = wb.Sheets[activeSheet];
      const aoa = ws && ws['!ref']
        ? XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, defval: '', blankrows: false })
        : [];
      const truncated = aoa.length > maxRows;
      const sliced = aoa.slice(0, maxRows);
      let maxCols = 1;
      const rows = sliced.map(r => {
        const arr = (r || []).map(v => (v === undefined || v === null ? '' : String(v).trim()));
        if (arr.length > maxCols) maxCols = arr.length;
        return arr;
      });
      return {
        sheetNames: validNames.length > 0 ? validNames : [activeSheet],
        activeSheetName: activeSheet,
        rows,
        maxCols: Math.min(Math.max(maxCols, 1), 80),
        truncated,
      };
    }

    // 4. Fallback directly from StoredFile parsed data
    if (stored?.isMainCohort && stored.mainCohortRows) {
      const slice = stored.mainCohortRows.slice(0, maxRows);
      const rows = slice.map(r => [
        r.msisdn,
        r.clmMapping,
        r.lastServedYear !== null ? String(r.lastServedYear) : '',
        r.isHeader ? 'Female' : r.isFemale ? 'Female' : '',
      ]);
      return {
        sheetNames: [stored.mainCohortSheetName || 'main_cohort'],
        activeSheetName: stored.mainCohortSheetName || 'main_cohort',
        rows,
        maxCols: 4,
        truncated: stored.mainCohortRows.length > maxRows,
      };
    }
    if (stored?.isCohort && stored.cohortRows) {
      const slice = stored.cohortRows.slice(0, maxRows);
      const rows = [['Date', 'MSISDN', 'Status', 'Sheet Source'], ...slice.map(r => [r.dateStr, r.msisdn, r.status, r.sheetSource])];
      return {
        sheetNames: ['Call Details'],
        activeSheetName: 'Call Details',
        rows,
        maxCols: 4,
        truncated: stored.cohortRows.length > maxRows,
      };
    }
    if (stored?.msisdns) {
      const slice = stored.msisdns.slice(0, maxRows);
      const rows = [['MSISDN'], ...slice.map(m => [m])];
      return {
        sheetNames: ['DND'],
        activeSheetName: 'DND',
        rows,
        maxCols: 1,
        truncated: stored.msisdns.length > maxRows,
      };
    }

    return {
      sheetNames: [],
      activeSheetName: '',
      rows: [],
      maxCols: 0,
      truncated: false,
    };
  };

  const loadFilePreviewData = async (
    opts: { file?: File; stored?: StoredFile },
    requestedSheetName?: string
  ) => {
    const reqId = ++previewReqIdRef.current;
    setPreviewState(prev => ({
      ...prev,
      loading: true,
      error: null,
    }));
    try {
      const result = await extractFilePreviewSample(opts, requestedSheetName, 100);
      if (previewReqIdRef.current !== reqId) return;
      setPreviewState({
        loading: false,
        error: null,
        sheetNames: result.sheetNames,
        activeSheetName: result.activeSheetName,
        rows: result.rows,
        maxCols: result.maxCols,
        truncated: result.truncated,
      });
    } catch (err: any) {
      if (previewReqIdRef.current !== reqId) return;
      setPreviewState({
        loading: false,
        error: err?.message || 'Failed to preview file.',
        sheetNames: [],
        activeSheetName: '',
        rows: [],
        maxCols: 0,
        truncated: false,
      });
    }
  };

  const openFilePreviewModal = (target: PreviewModalTarget) => {
    setPreviewModalTarget(target);
    void loadFilePreviewData({ file: target.file, stored: target.stored });
  };

  useEffect(() => {
    if (activePreviewTab !== 'uploadedFiles') return;
    const entries = Array.from(uploadedFilesMap.entries());
    if (entries.length === 0) return;
    const matched = entries.find(([k]) => k === selectedRawPreviewKey) ?? entries[0];
    if (matched[0] !== selectedRawPreviewKey) {
      setSelectedRawPreviewKey(matched[0]);
      return;
    }
    const stored = matched[1];
    void loadFilePreviewData({ file: stored.rawFileObj ?? stored.mainCohortFileObj, stored });
  }, [activePreviewTab, selectedRawPreviewKey, uploadedFilesMap]);

  interface ZipEntryData {
    versionMade: number;
    versionNeed: number;
    modTime: number;
    modDate: number;
    intAttr: number;
    extAttr: number;
    name: string;
    nameBytes: Uint8Array;
    rawData: Uint8Array;
  }

  const readZipEntries = async (buffer: ArrayBuffer): Promise<ZipEntryData[] | null> => {
    const bytes = new Uint8Array(buffer);
    if (bytes.length < 30 || bytes[0] !== 0x50 || bytes[1] !== 0x4b || bytes[2] !== 0x03 || bytes[3] !== 0x04) {
      return null;
    }

    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const minEocd = Math.max(0, bytes.length - 65557);
    let eocd = -1;
    for (let i = bytes.length - 22; i >= minEocd; i--) {
      if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) {
        if (i + 22 + view.getUint16(i + 20, true) === bytes.length) {
          eocd = i;
          break;
        }
      }
    }
    if (eocd < 0) return null;

    let totalEntries = view.getUint16(eocd + 10, true);
    let cdCursor = view.getUint32(eocd + 16, true);
    if ((totalEntries === 0xffff || cdCursor === 0xffffffff) && eocd >= 20) {
      if (view.getUint32(eocd - 20, true) === 0x07064b50) {
        const zip64EocdOffset = Number(view.getBigUint64(eocd - 12, true));
        if (zip64EocdOffset + 56 <= bytes.length && view.getUint32(zip64EocdOffset, true) === 0x06064b50) {
          totalEntries = Number(view.getBigUint64(zip64EocdOffset + 32, true));
          cdCursor = Number(view.getBigUint64(zip64EocdOffset + 48, true));
        }
      }
    }

    const dec = new TextDecoder();
    const out: ZipEntryData[] = [];

    for (let i = 0; i < totalEntries && cdCursor + 46 <= bytes.length; i++) {
      if (view.getUint32(cdCursor, true) !== 0x02014b50) break;
      const versionMade = view.getUint16(cdCursor + 4, true);
      const versionNeed = view.getUint16(cdCursor + 6, true);
      const method = view.getUint16(cdCursor + 10, true);
      const modTime = view.getUint16(cdCursor + 12, true);
      const modDate = view.getUint16(cdCursor + 14, true);
      let csz = view.getUint32(cdCursor + 20, true);
      let usz = view.getUint32(cdCursor + 24, true);
      const nameLen = view.getUint16(cdCursor + 28, true);
      const extraLen = view.getUint16(cdCursor + 30, true);
      const commentLen = view.getUint16(cdCursor + 32, true);
      const intAttr = view.getUint16(cdCursor + 36, true);
      const extAttr = view.getUint32(cdCursor + 38, true);
      let localOff = view.getUint32(cdCursor + 42, true);

      if ((csz === 0xffffffff || usz === 0xffffffff || localOff === 0xffffffff) && extraLen > 0) {
        let exPos = cdCursor + 46 + nameLen;
        const exEnd = Math.min(bytes.length, exPos + extraLen);
        while (exPos + 4 <= exEnd) {
          const headerId = view.getUint16(exPos, true);
          const dataSize = view.getUint16(exPos + 2, true);
          if (headerId === 0x0001 && exPos + 4 + dataSize <= exEnd) {
            let zPos = exPos + 4;
            if (usz === 0xffffffff && zPos + 8 <= exPos + 4 + dataSize) {
              usz = Number(view.getBigUint64(zPos, true));
              zPos += 8;
            }
            if (csz === 0xffffffff && zPos + 8 <= exPos + 4 + dataSize) {
              csz = Number(view.getBigUint64(zPos, true));
              zPos += 8;
            }
            if (localOff === 0xffffffff && zPos + 8 <= exPos + 4 + dataSize) {
              localOff = Number(view.getBigUint64(zPos, true));
            }
            break;
          }
          exPos += 4 + dataSize;
        }
      }

      if (localOff + 30 > bytes.length || view.getUint32(localOff, true) !== 0x04034b50) {
        return null;
      }

      const nameBytes = bytes.slice(cdCursor + 46, cdCursor + 46 + nameLen);
      const name = dec.decode(nameBytes);
      const lfhNameLen = view.getUint16(localOff + 26, true);
      const lfhExtraLen = view.getUint16(localOff + 28, true);
      const dataStart = localOff + 30 + lfhNameLen + lfhExtraLen;
      if (dataStart + csz > bytes.length) return null;

      const compressedSlice = bytes.subarray(dataStart, dataStart + csz);
      let rawData: Uint8Array;
      if (method === 0) {
        rawData = bytes.slice(dataStart, dataStart + csz);
      } else if (method === 8) {
        rawData = await inflateRawNative(compressedSlice);
      } else {
        return null;
      }

      out.push({
        versionMade,
        versionNeed,
        modTime,
        modDate,
        intAttr,
        extAttr,
        name,
        nameBytes,
        rawData,
      });

      cdCursor += 46 + nameLen + extraLen + commentLen;
    }

    return out;
  };

  const buildZipBytes = async (rawEntries: ZipEntryData[]): Promise<Uint8Array> => {
    const entries: Array<{
      versionMade: number;
      versionNeed: number;
      flags: number;
      modTime: number;
      modDate: number;
      crc32: number;
      usz: number;
      csz: number;
      method: number;
      intAttr: number;
      extAttr: number;
      nameBytes: Uint8Array;
      comp: Uint8Array;
      localOff: number;
    }> = [];

    for (let i = 0; i < rawEntries.length; i++) {
      const re = rawEntries[i];
      const usz = re.rawData.length;
      const crc32 = computeCrc32(re.rawData);
      let comp = re.rawData;
      let method = 0;
      if (usz > 64) {
        const deflated = await deflateRawNative(re.rawData);
        if (deflated.length < usz) {
          comp = deflated;
          method = 8;
        }
      }
      let hasNonAsciiName = false;
      for (let b = 0; b < re.nameBytes.length; b++) {
        if (re.nameBytes[b] >= 0x80) {
          hasNonAsciiName = true;
          break;
        }
      }
      entries.push({
        versionMade: 20,
        versionNeed: 20,
        flags: hasNonAsciiName ? 0x0800 : 0,
        modTime: re.modTime || 0,
        modDate: re.modDate || 0x0021,
        crc32,
        usz,
        csz: comp.length,
        method,
        intAttr: 0,
        extAttr: 0,
        nameBytes: re.nameBytes,
        comp,
        localOff: 0,
      });
    }

    let totalLen = 22;
    for (const e of entries) totalLen += 30 + e.nameBytes.length + e.csz + 46 + e.nameBytes.length;

    const out = new Uint8Array(totalLen);
    const outView = new DataView(out.buffer);
    let pos = 0;
    for (const e of entries) {
      e.localOff = pos;
      outView.setUint32(pos, 0x04034b50, true);
      outView.setUint16(pos + 4, e.versionNeed, true);
      outView.setUint16(pos + 6, e.flags, true);
      outView.setUint16(pos + 8, e.method, true);
      outView.setUint16(pos + 10, e.modTime, true);
      outView.setUint16(pos + 12, e.modDate, true);
      outView.setUint32(pos + 14, e.crc32, true);
      outView.setUint32(pos + 18, e.csz, true);
      outView.setUint32(pos + 22, e.usz, true);
      outView.setUint16(pos + 26, e.nameBytes.length, true);
      pos += 30;
      out.set(e.nameBytes, pos);
      pos += e.nameBytes.length;
      out.set(e.comp, pos);
      pos += e.csz;
    }

    const cdStart = pos;
    for (const e of entries) {
      outView.setUint32(pos, 0x02014b50, true);
      outView.setUint16(pos + 4, e.versionMade, true);
      outView.setUint16(pos + 6, e.versionNeed, true);
      outView.setUint16(pos + 8, e.flags, true);
      outView.setUint16(pos + 10, e.method, true);
      outView.setUint16(pos + 12, e.modTime, true);
      outView.setUint16(pos + 14, e.modDate, true);
      outView.setUint32(pos + 16, e.crc32, true);
      outView.setUint32(pos + 20, e.csz, true);
      outView.setUint32(pos + 24, e.usz, true);
      outView.setUint16(pos + 28, e.nameBytes.length, true);
      outView.setUint16(pos + 36, e.intAttr, true);
      outView.setUint32(pos + 38, e.extAttr, true);
      outView.setUint32(pos + 42, e.localOff, true);
      pos += 46;
      out.set(e.nameBytes, pos);
      pos += e.nameBytes.length;
    }

    outView.setUint32(pos, 0x06054b50, true);
    outView.setUint16(pos + 8, entries.length, true);
    outView.setUint16(pos + 10, entries.length, true);
    outView.setUint32(pos + 12, pos - cdStart, true);
    outView.setUint32(pos + 16, cdStart, true);
    return out;
  };

  const getXmlElementsByLocalName = (root: Document | Element, localName: string): Element[] => {
    const direct = root.getElementsByTagName(localName);
    if (direct && direct.length > 0) return Array.from(direct);
    if (typeof (root as any).getElementsByTagNameNS === 'function') {
      const nsList = (root as any).getElementsByTagNameNS('*', localName);
      if (nsList && nsList.length > 0) return Array.from(nsList);
    }
    return [];
  };

  const normalizeZipRelTarget = (baseDir: string, rawTarget: string): string | null => {
    const cleaned = (rawTarget || '').trim().replace(/\\/g, '/');
    if (!cleaned) return null;
    if (cleaned.startsWith('/')) {
      return cleaned.replace(/^\/+/, '');
    }
    const baseParts = baseDir ? baseDir.split('/').filter(Boolean) : [];
    const relParts = cleaned.split('/');
    for (const part of relParts) {
      if (!part || part === '.') continue;
      if (part === '..') {
        if (baseParts.length > 0) baseParts.pop();
      } else {
        baseParts.push(part);
      }
    }
    return baseParts.join('/');
  };

  const resolveSheetXmlPath = (workbookXml: string, relsXml: string, targetSheetName: string): string | null => {
    try {
      const parser = new DOMParser();
      const wbDoc = parser.parseFromString(workbookXml.replace(/^\uFEFF/, ''), 'application/xml');
      const sheets = getXmlElementsByLocalName(wbDoc, 'sheet');
      let targetRid: string | null = null;
      for (let i = 0; i < sheets.length; i++) {
        const s = sheets[i];
        if (s.getAttribute('name') === targetSheetName) {
          targetRid =
            s.getAttribute('r:id') ||
            s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') ||
            s.getAttribute('id');
          break;
        }
      }
      if (!targetRid) return null;

      const relsDoc = parser.parseFromString(relsXml.replace(/^\uFEFF/, ''), 'application/xml');
      const rels = getXmlElementsByLocalName(relsDoc, 'Relationship');
      for (let i = 0; i < rels.length; i++) {
        const rel = rels[i];
        if (rel.getAttribute('Id') === targetRid) {
          return normalizeZipRelTarget('xl', rel.getAttribute('Target') || '');
        }
      }
      return null;
    } catch {
      return null;
    }
  };

  const parseEmptySstIndices = (sharedStringsXml: string): Set<string> => {
    const emptySet = new Set<string>();
    let pos = 0;
    let idx = 0;
    while (true) {
      const siStart = sharedStringsXml.indexOf('<si', pos);
      if (siStart < 0) break;
      const nextCh = sharedStringsXml[siStart + 3];
      if (nextCh !== '>' && nextCh !== ' ' && nextCh !== '/') {
        pos = siStart + 3;
        continue;
      }
      const siOpenEnd = sharedStringsXml.indexOf('>', siStart);
      if (siOpenEnd < 0) break;
      if (sharedStringsXml[siOpenEnd - 1] === '/') {
        emptySet.add(String(idx));
        idx++;
        pos = siOpenEnd + 1;
        continue;
      }
      const siEnd = sharedStringsXml.indexOf('</si>', siOpenEnd + 1);
      if (siEnd < 0) break;
      const inner = sharedStringsXml.slice(siOpenEnd + 1, siEnd);
      let hasText = false;
      let tCursor = 0;
      while (true) {
        const tStart = inner.indexOf('<t', tCursor);
        if (tStart < 0) break;
        const tNext = inner[tStart + 2];
        if (tNext !== '>' && tNext !== ' ' && tNext !== '/') {
          tCursor = tStart + 2;
          continue;
        }
        const tOpenEnd = inner.indexOf('>', tStart);
        if (tOpenEnd < 0) break;
        if (inner[tOpenEnd - 1] === '/') {
          tCursor = tOpenEnd + 1;
          continue;
        }
        const tClose = inner.indexOf('</t>', tOpenEnd + 1);
        if (tClose < 0) break;
        if (tClose > tOpenEnd + 1) {
          hasText = true;
          break;
        }
        tCursor = tClose + 4;
      }
      if (!hasText) {
        emptySet.add(String(idx));
      }
      idx++;
      pos = siEnd + 5;
    }
    return emptySet;
  };

  const parseSstValues = (sharedStringsXml: string | null): string[] => {
    if (!sharedStringsXml) return [];
    const vals: string[] = [];
    let pos = 0;
    while (true) {
      const siStart = sharedStringsXml.indexOf('<si', pos);
      if (siStart < 0) break;
      const nextCh = sharedStringsXml[siStart + 3];
      if (nextCh !== '>' && nextCh !== ' ' && nextCh !== '/') {
        pos = siStart + 3;
        continue;
      }
      const siOpenEnd = sharedStringsXml.indexOf('>', siStart);
      if (siOpenEnd < 0) break;
      if (sharedStringsXml[siOpenEnd - 1] === '/') {
        vals.push('');
        pos = siOpenEnd + 1;
        continue;
      }
      const siEnd = sharedStringsXml.indexOf('</si>', siOpenEnd + 1);
      if (siEnd < 0) break;
      const inner = sharedStringsXml.slice(siOpenEnd + 1, siEnd);
      let text = '';
      let tCursor = 0;
      while (true) {
        const tStart = inner.indexOf('<t', tCursor);
        if (tStart < 0) break;
        const tNext = inner[tStart + 2];
        if (tNext !== '>' && tNext !== ' ' && tNext !== '/') {
          tCursor = tStart + 2;
          continue;
        }
        const tOpenEnd = inner.indexOf('>', tStart);
        if (tOpenEnd < 0) break;
        if (inner[tOpenEnd - 1] === '/') {
          tCursor = tOpenEnd + 1;
          continue;
        }
        const tClose = inner.indexOf('</t>', tOpenEnd + 1);
        if (tClose < 0) break;
        text += inner.slice(tOpenEnd + 1, tClose);
        tCursor = tClose + 4;
      }
      vals.push(
        text
          .replace(/&amp;/g, '&')
          .replace(/&lt;/g, '<')
          .replace(/&gt;/g, '>')
          .replace(/&quot;/g, '"')
          .replace(/&apos;/g, "'")
      );
      pos = siEnd + 5;
    }
    return vals;
  };

  const isUnnecessaryMainCohortColHeader = (rawText: string): boolean => {
    const norm = rawText.trim().toLowerCase().replace(/\s+/g, ' ');
    return (
      norm === 'all dnd' ||
      norm === 'ordered customer' ||
      /^acquisition\s*\[\s*\d+\s*d\s*&\s*\d+\s*d\s*\]$/i.test(norm) ||
      /^retention\s*\[\s*\d+\s*d\s*&\s*\d+\s*d\s*\]$/i.test(norm)
    );
  };

  const insertIntoXmlCollection = (xml: string, tagName: string, addedItemsXml: string, newCount: number): string => {
    if (!addedItemsXml) return xml;
    const openMatch = new RegExp(`<((?:[A-Za-z0-9_]+:)?${tagName})(?=[\\s>/])`).exec(xml);
    if (!openMatch) return xml;
    const actualTagName = openMatch[1];
    const openIdx = openMatch.index;
    const openEnd = xml.indexOf('>', openIdx);
    if (openEnd < 0) return xml;

    let openTag = xml.slice(openIdx, openEnd + 1);
    const isSelfClosing = openTag.endsWith('/>');
    if (/\bcount="\d+"/.test(openTag)) {
      openTag = openTag.replace(/\bcount="\d+"/, `count="${newCount}"`);
    } else if (isSelfClosing) {
      openTag = openTag.slice(0, -2) + ` count="${newCount}"/>`;
    } else {
      openTag = openTag.slice(0, -1) + ` count="${newCount}">`;
    }

    if (isSelfClosing) {
      const expanded = openTag.slice(0, -2) + '>' + addedItemsXml + `</${actualTagName}>`;
      return xml.slice(0, openIdx) + expanded + xml.slice(openEnd + 1);
    }

    const closeTag = `</${actualTagName}>`;
    const closeIdx = xml.indexOf(closeTag, openEnd + 1);
    if (closeIdx < 0) return xml;
    return xml.slice(0, openIdx) + openTag + xml.slice(openEnd + 1, closeIdx) + addedItemsXml + xml.slice(closeIdx);
  };

  const hasWorksheetCellData = (openTag: string, inner: string, emptySstSet: Set<string>): boolean => {
    if (inner.indexOf('<f') >= 0) return true;
    const vStart = inner.indexOf('<v');
    if (vStart >= 0) {
      const vOpenEnd = inner.indexOf('>', vStart);
      if (vOpenEnd >= 0 && inner[vOpenEnd - 1] !== '/') {
        const vEnd = inner.indexOf('</v>', vOpenEnd + 1);
        if (vEnd > vOpenEnd + 1) {
          const vVal = inner.slice(vOpenEnd + 1, vEnd);
          const isSharedString = openTag.includes('t="s"');
          if (!isSharedString || !emptySstSet.has(vVal)) {
            return true;
          }
        }
      }
    }
    let tCursor = 0;
    while (true) {
      const tStart = inner.indexOf('<t', tCursor);
      if (tStart < 0) break;
      const tOpenEnd = inner.indexOf('>', tStart);
      if (tOpenEnd < 0) break;
      if (inner[tOpenEnd - 1] === '/') {
        tCursor = tOpenEnd + 1;
        continue;
      }
      const tClose = inner.indexOf('</t>', tOpenEnd + 1);
      if (tClose < 0) break;
      if (tClose > tOpenEnd + 1) return true;
      tCursor = tClose + 4;
    }
    return false;
  };

  interface StylesManager {
    hasExistingCustomPalette: boolean;
    headerXfId: number;
    intDataXfId: number;
    lookupCellXfId: number;
    summaryDataXfId: number;
    summaryNumXfId: number;
    summaryTotalXfId: number;
    summaryYearXfId: number;
    summaryPctXfId: number;
    summarySubtotalXfId: number;
    summaryTotalNumCommaXfId: number;
    summaryTotalNumPlainXfId: number;
    summaryTotalPctXfId: number;
    summaryTitleXfId: number;
    getBorderedXf: (origXfId: number, forceIntFmt: boolean) => number;
    finalize: () => string;
  }

  const createStylesManager = (rawStylesXml: string | null): StylesManager => {
    const baseStylesXml =
      (rawStylesXml ? rawStylesXml.replace(/^\uFEFF/, '') : null) ||
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="1"><font><sz val="10.5"/><name val="Calibri"/></font></fonts>' +
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
        '</styleSheet>';

    const parser = new DOMParser();
    const stylesDoc = parser.parseFromString(baseStylesXml, 'application/xml');
    const fontsEl = getXmlElementsByLocalName(stylesDoc, 'fonts')[0];
    const fillsEl = getXmlElementsByLocalName(stylesDoc, 'fills')[0];
    const bordersEl = getXmlElementsByLocalName(stylesDoc, 'borders')[0];
    const cellXfsEl = getXmlElementsByLocalName(stylesDoc, 'cellXfs')[0];

    if (!fontsEl || !fillsEl || !bordersEl || !cellXfsEl) {
      return {
        hasExistingCustomPalette: false,
        headerXfId: 0,
        intDataXfId: 0,
        lookupCellXfId: 0,
        summaryDataXfId: 0,
        summaryNumXfId: 0,
        summaryTotalXfId: 0,
        summaryYearXfId: 0,
        summaryPctXfId: 0,
        summarySubtotalXfId: 0,
        summaryTotalNumCommaXfId: 0,
        summaryTotalNumPlainXfId: 0,
        summaryTotalPctXfId: 0,
        summaryTitleXfId: 0,
        getBorderedXf: () => 0,
        finalize: () => baseStylesXml,
      };
    }

    const baseFontCount = getXmlElementsByLocalName(fontsEl, 'font').length;
    const baseFillCount = getXmlElementsByLocalName(fillsEl, 'fill').length;
    const baseBorderCount = getXmlElementsByLocalName(bordersEl, 'border').length;
    const cellStyleXfsEl = getXmlElementsByLocalName(stylesDoc, 'cellStyleXfs')[0];
    const hasCellStyleXfs = Boolean(cellStyleXfsEl && getXmlElementsByLocalName(cellStyleXfsEl, 'xf').length > 0);
    const xfIdAttr = hasCellStyleXfs ? ' xfId="0"' : '';

    const origXfMeta: Array<{ numFmtId: number; fontId: number; fillId: number; alignmentXml: string }> = [];
    const xfChildren = Array.from(cellXfsEl.children).filter(
      el => el.localName === 'xf' || el.tagName === 'xf'
    );
    for (let i = 0; i < xfChildren.length; i++) {
      const xfEl = xfChildren[i];
      const numFmtId = Number(xfEl.getAttribute('numFmtId') || '0') || 0;
      const fontId = Number(xfEl.getAttribute('fontId') || '0') || 0;
      const fillId = Number(xfEl.getAttribute('fillId') || '0') || 0;
      let alignmentXml = '';
      const alignEl = Array.from(xfEl.children).find(
        c => c.localName === 'alignment' || c.tagName === 'alignment'
      );
      if (alignEl) {
        const attrs: string[] = [];
        for (let a = 0; a < alignEl.attributes.length; a++) {
          const attr = alignEl.attributes[a];
          attrs.push(`${attr.name}="${escapeXmlText(attr.value)}"`);
        }
        alignmentXml = attrs.length > 0 ? `<alignment ${attrs.join(' ')}/>` : '<alignment/>';
      }
      origXfMeta.push({ numFmtId, fontId, fillId, alignmentXml });
    }

    const baseXfCount = origXfMeta.length;
    const hasExistingCustomPalette = baseFillCount > 2 || baseBorderCount > 1 || baseFontCount > 1;

    const dataFontId = baseFontCount;
    const headerFontId = baseFontCount + 1;
    const totalFontId = baseFontCount + 2;
    const titleFontId = baseFontCount + 3;
    const headerFillId = baseFillCount;
    const totalFillId = baseFillCount + 1;
    const thinBorderId = baseBorderCount;

    const appendedFonts =
      '<font><sz val="10.5"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="10.5"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="10.5"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>';
    const appendedFills =
      '<fill><patternFill patternType="solid"><fgColor rgb="FF26105B"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>';
    const appendedBorders =
      '<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border>';

    const headerXfId = baseXfCount;
    const intDataXfId = baseXfCount + 1;
    const lookupCellXfId = baseXfCount + 2;
    const summaryDataXfId = baseXfCount + 3;
    const summaryNumXfId = baseXfCount + 4;
    const summaryTotalXfId = baseXfCount + 5;
    const summaryYearXfId = baseXfCount + 6;
    const summaryPctXfId = baseXfCount + 7;
    const summarySubtotalXfId = baseXfCount + 8;
    const summaryTotalNumCommaXfId = baseXfCount + 9;
    const summaryTotalNumPlainXfId = baseXfCount + 10;
    const summaryTotalPctXfId = baseXfCount + 11;
    const summaryTitleXfId = baseXfCount + 12;

    const STATIC_XF_COUNT = 13;
    const appendedStaticXfs =
      `<xf numFmtId="0" fontId="${headerFontId}" fillId="${headerFillId}" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="1" fontId="${dataFontId}" fillId="0" borderId="0"${xfIdAttr} applyNumberFormat="1" applyFont="1"/>` +
      `<xf numFmtId="0" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyBorder="1"/>` +
      `<xf numFmtId="0" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>` +
      `<xf numFmtId="3" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="0" fontId="${totalFontId}" fillId="${totalFillId}" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="1" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="9" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="0" fontId="${totalFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>` +
      `<xf numFmtId="3" fontId="${totalFontId}" fillId="${totalFillId}" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="1" fontId="${totalFontId}" fillId="${totalFillId}" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="9" fontId="${totalFontId}" fillId="${totalFillId}" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="0" fontId="${titleFontId}" fillId="${headerFillId}" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>`;

    const dynamicXfs: string[] = [];
    const borderedXfCache = new Map<string, number>();
    borderedXfCache.set(`0|${dataFontId}|0|`, lookupCellXfId);

    const getBorderedXf = (origXfId: number, forceIntFmt: boolean): number => {
      const meta = origXfMeta[origXfId] || { numFmtId: 0, fontId: dataFontId, fillId: 0, alignmentXml: '' };
      const numFmtId = forceIntFmt && meta.numFmtId === 0 ? 1 : meta.numFmtId;
      const fontId = origXfId > 0 && meta.fontId < baseFontCount ? meta.fontId : dataFontId;
      const fillId = origXfId > 0 && meta.fillId > 1 && meta.fillId < baseFillCount ? meta.fillId : 0;
      const cacheKey = `${numFmtId}|${fontId}|${fillId}|${meta.alignmentXml}`;
      const existing = borderedXfCache.get(cacheKey);
      if (existing !== undefined) return existing;

      const newXfId = baseXfCount + STATIC_XF_COUNT + dynamicXfs.length;
      const numFmtAttr = numFmtId !== 0 ? ' applyNumberFormat="1"' : '';
      const fillAttr = fillId !== 0 ? ' applyFill="1"' : '';
      const alignAttr = meta.alignmentXml ? ' applyAlignment="1"' : '';
      const xfXml = meta.alignmentXml
        ? `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${thinBorderId}"${xfIdAttr}${numFmtAttr} applyFont="1"${fillAttr} applyBorder="1"${alignAttr}>${meta.alignmentXml}</xf>`
        : `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${thinBorderId}"${xfIdAttr}${numFmtAttr} applyFont="1"${fillAttr} applyBorder="1"/>`;

      dynamicXfs.push(xfXml);
      borderedXfCache.set(cacheKey, newXfId);
      return newXfId;
    };

    const finalize = (): string => {
      let nextStylesXml = baseStylesXml;
      nextStylesXml = insertIntoXmlCollection(nextStylesXml, 'fonts', appendedFonts, baseFontCount + 4);
      nextStylesXml = insertIntoXmlCollection(nextStylesXml, 'fills', appendedFills, baseFillCount + 2);
      nextStylesXml = insertIntoXmlCollection(nextStylesXml, 'borders', appendedBorders, baseBorderCount + 1);
      nextStylesXml = insertIntoXmlCollection(
        nextStylesXml,
        'cellXfs',
        appendedStaticXfs + dynamicXfs.join(''),
        baseXfCount + STATIC_XF_COUNT + dynamicXfs.length
      );
      return nextStylesXml;
    };

    return {
      hasExistingCustomPalette,
      headerXfId,
      intDataXfId,
      lookupCellXfId,
      summaryDataXfId,
      summaryNumXfId,
      summaryTotalXfId,
      summaryYearXfId,
      summaryPctXfId,
      summarySubtotalXfId,
      summaryTotalNumCommaXfId,
      summaryTotalNumPlainXfId,
      summaryTotalPctXfId,
      summaryTitleXfId,
      getBorderedXf,
      finalize,
    };
  };

  const setCellStyleAttr = (openTag: string, styleIdx: number): string => {
    if (/\bs="\d+"/.test(openTag)) {
      return openTag.replace(/\bs="\d+"/, `s="${styleIdx}"`);
    }
    return openTag.endsWith('/>')
      ? openTag.slice(0, -2) + ` s="${styleIdx}"/>`
      : openTag.slice(0, -1) + ` s="${styleIdx}">`;
  };

  const stripFormulaCachedValues = (sheetXml: string): string => {
    const sdStart = sheetXml.indexOf('<sheetData');
    if (sdStart < 0) return sheetXml;
    const sdOpenEnd = sheetXml.indexOf('>', sdStart);
    if (sdOpenEnd < 0 || sheetXml[sdOpenEnd - 1] === '/') return sheetXml;
    const sdEnd = sheetXml.indexOf('</sheetData>', sdOpenEnd + 1);
    if (sdEnd < 0) return sheetXml;

    const outParts: string[] = [sheetXml.slice(0, sdOpenEnd + 1)];
    let cursor = sdOpenEnd + 1;
    let chunk = '';

    while (cursor < sdEnd) {
      const fPos = sheetXml.indexOf('<f', cursor);
      if (fPos < 0 || fPos >= sdEnd) {
        chunk += sheetXml.slice(cursor, sdEnd);
        break;
      }
      const nextCh = sheetXml[fPos + 2];
      if (nextCh !== '>' && nextCh !== ' ' && nextCh !== '/') {
        chunk += sheetXml.slice(cursor, fPos + 2);
        cursor = fPos + 2;
        continue;
      }
      const cClose = sheetXml.indexOf('</c>', fPos);
      if (cClose < 0 || cClose >= sdEnd) {
        chunk += sheetXml.slice(cursor, sdEnd);
        break;
      }
      chunk += sheetXml.slice(cursor, fPos);
      const tail = sheetXml.slice(fPos, cClose).replace(/<v>[\s\S]*?<\/v>/g, '').replace(/<v\/>/g, '');
      chunk += tail + '</c>';
      cursor = cClose + 4;

      if (chunk.length >= 65536) {
        outParts.push(chunk);
        chunk = '';
      }
    }
    if (chunk) outParts.push(chunk);
    outParts.push(sheetXml.slice(sdEnd));
    return outParts.join('');
  };

  const processSbuSummarySheetXml = (
    rawSheetXml: string,
    emptySstSet: Set<string>,
    stylesInfo: StylesManager
  ): string => {
    const sheetXml = stripFormulaCachedValues(rawSheetXml);
    const sdStart = sheetXml.indexOf('<sheetData');
    if (sdStart < 0) return sheetXml;
    const sdOpenEnd = sheetXml.indexOf('>', sdStart);
    if (sdOpenEnd < 0 || sheetXml[sdOpenEnd - 1] === '/') return sheetXml;
    const sdEnd = sheetXml.indexOf('</sheetData>', sdOpenEnd + 1);
    if (sdEnd < 0) return sheetXml;

    let styledCellsCount = 0;
    let scanPos = sdOpenEnd + 1;
    while (scanPos < sdEnd && styledCellsCount < 4) {
      const cPos = sheetXml.indexOf('<c', scanPos);
      if (cPos < 0 || cPos >= sdEnd) break;
      const nextCh = sheetXml[cPos + 2];
      if (nextCh !== ' ' && nextCh !== '>' && nextCh !== '/') {
        scanPos = cPos + 2;
        continue;
      }
      const tagEnd = sheetXml.indexOf('>', cPos);
      if (tagEnd < 0 || tagEnd >= sdEnd) break;
      const openTag = sheetXml.slice(cPos, tagEnd + 1);
      const sMatch = /\bs="(\d+)"/.exec(openTag);
      if (sMatch && Number(sMatch[1]) > 0) {
        styledCellsCount++;
      }
      scanPos = tagEnd + 1;
    }

    if (stylesInfo.hasExistingCustomPalette && styledCellsCount >= 2) {
      return sheetXml;
    }

    const body = sheetXml.slice(sdOpenEnd + 1, sdEnd);
    let prefix = sheetXml.slice(0, sdOpenEnd + 1);
    const suffix = sheetXml.slice(sdEnd);

    let firstPopulatedRow = -1;
    const colMaxWidth = new Map<number, number>();
    const outRows: string[] = [];

    let rCursor = 0;
    let seqRowNum = 0;
    while (rCursor < body.length) {
      const rStart = body.indexOf('<row', rCursor);
      if (rStart < 0) break;
      const nextCh = body[rStart + 4];
      if (nextCh !== ' ' && nextCh !== '>' && nextCh !== '/') {
        rCursor = rStart + 4;
        continue;
      }
      const rOpenEnd = body.indexOf('>', rStart);
      if (rOpenEnd < 0) break;
      const rOpenTag = body.slice(rStart, rOpenEnd + 1);
      const rMatch = /\br="(\d+)"/.exec(rOpenTag);
      const rowNum = rMatch ? Number(rMatch[1]) : seqRowNum + 1;
      seqRowNum = rowNum;

      if (body[rOpenEnd - 1] === '/') {
        rCursor = rOpenEnd + 1;
        continue;
      }
      const rClose = body.indexOf('</row>', rOpenEnd + 1);
      if (rClose < 0) break;
      const rInner = body.slice(rOpenEnd + 1, rClose);
      rCursor = rClose + 6;

      interface ParsedCell {
        openTag: string;
        inner: string;
        colIdx: number;
        textGuess: string;
        isNum: boolean;
      }

      const cells: ParsedCell[] = [];
      let cCursor = 0;
      while (cCursor < rInner.length) {
        const cStart = rInner.indexOf('<c', cCursor);
        if (cStart < 0) break;
        const cNext = rInner[cStart + 2];
        if (cNext !== ' ' && cNext !== '>' && cNext !== '/') {
          cCursor = cStart + 2;
          continue;
        }
        const cTagEnd = rInner.indexOf('>', cStart);
        if (cTagEnd < 0) break;

        let openTag: string;
        let inner = '';
        if (rInner[cTagEnd - 1] === '/') {
          openTag = rInner.slice(cStart, cTagEnd + 1);
          cCursor = cTagEnd + 1;
        } else {
          const cClose = rInner.indexOf('</c>', cTagEnd + 1);
          if (cClose < 0) break;
          openTag = rInner.slice(cStart, cTagEnd + 1);
          inner = rInner.slice(cTagEnd + 1, cClose);
          cCursor = cClose + 4;
        }

        if (!hasWorksheetCellData(openTag, inner, emptySstSet)) continue;
        const refMatch = /\br="([A-Z]+)\d+"/.exec(openTag);
        const colIdx = refMatch ? colLettersToIndex(refMatch[1]) : cells.length;
        const isNum = !openTag.includes('t="s"') && !openTag.includes('t="str"') && !openTag.includes('t="inlineStr"') && !openTag.includes('t="b"');

        let textGuess = '';
        const tMatch = /<t[^>]*>([\s\S]*?)<\/t>/.exec(inner);
        const vMatch = /<v>([\s\S]*?)<\/v>/.exec(inner);
        if (tMatch) textGuess = tMatch[1];
        else if (vMatch && isNum) textGuess = vMatch[1];

        const prevW = colMaxWidth.get(colIdx) ?? 12;
        const estW = Math.min(34, Math.max(prevW, (textGuess.length || 12) + 4));
        colMaxWidth.set(colIdx, estW);

        cells.push({ openTag, inner, colIdx, textGuess, isNum });
      }

      if (cells.length === 0) continue;
      if (firstPopulatedRow < 0) firstPopulatedRow = rowNum;
      const isHeaderRow = rowNum === firstPopulatedRow;
      const isTotalRow = !isHeaderRow && cells.some(c => c.textGuess.toLowerCase().includes('total'));

      let rowXml = rOpenTag;
      for (const cell of cells) {
        const targetXf = isHeaderRow
          ? stylesInfo.headerXfId
          : isTotalRow
            ? stylesInfo.summaryTotalXfId
            : cell.isNum
              ? stylesInfo.summaryNumXfId
              : stylesInfo.summaryDataXfId;
        const styledTag = setCellStyleAttr(cell.openTag, targetXf);
        rowXml += cell.openTag.endsWith('/>') ? styledTag : styledTag + cell.inner + '</c>';
      }
      rowXml += '</row>';
      outRows.push(rowXml);
    }

    if (outRows.length === 0) return sheetXml;

    if (!/<sheetViews[\s>]/.test(prefix)) {
      const sdIdx = prefix.indexOf('<sheetData');
      const freezeXml =
        `<sheetViews><sheetView workbookViewId="0"><pane ySplit="${Math.max(1, firstPopulatedRow)}" topLeftCell="A${Math.max(2, firstPopulatedRow + 1)}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`;
      prefix = prefix.slice(0, sdIdx) + freezeXml + prefix.slice(sdIdx);
    }

    if (!/<cols[\s>]/.test(prefix) && colMaxWidth.size > 0) {
      const colsXml = Array.from(colMaxWidth.entries())
        .sort((a, b) => a[0] - b[0])
        .map(([cIdx, w]) => `<col min="${cIdx + 1}" max="${cIdx + 1}" width="${w}" customWidth="1"/>`)
        .join('');
      const sdIdx = prefix.indexOf('<sheetData');
      prefix = prefix.slice(0, sdIdx) + `<cols>${colsXml}</cols>` + prefix.slice(sdIdx);
    }

    return prefix + outRows.join('') + suffix;
  };

  const computeSbuYearSummaryData = (enrichedRows: MainCohortEnrichedRow[]) => {
    const YEARS = [2026, 2025, 2024, 2023, 2022, 2021, 2020, 2019, 2018, 2017] as const;
    const SBU_CLM_ROWS = [
      'ac_lead',
      'appliance_lead',
      'cleaning_lead',
      'glow_by_sheba_lead',
      'other_sbu_lead',
      'shifting_renovation_vehicle_healthcare',
    ] as const;

    const yearBuckets = new Map<
      number,
      { year: number; cohort: number; female: number; secondSbu: number; thirdSbu: number; fourthSbu: number }
    >();
    for (const y of YEARS) {
      yearBuckets.set(y, { year: y, cohort: 0, female: 0, secondSbu: 0, thirdSbu: 0, fourthSbu: 0 });
    }

    const sbuClmMap = new Map<string, { label: string; y1721: number; y2226: number }>();
    for (const label of SBU_CLM_ROWS) {
      sbuClmMap.set(label, { label, y1721: 0, y2226: 0 });
    }
    const otherClmMap = new Map<string, { label: string; y1721: number; y2226: number }>();

    for (let i = 0; i < enrichedRows.length; i++) {
      const r = enrichedRows[i];
      if (r.isHeader) continue;
      // Exclude any row that matched any DND column (AA, AB, AC, AD)
      if (r.aa || r.ab || r.ac || r.ad) continue;

      const yr = r.lastServedYear;
      if (yr !== null) {
        const yb = yearBuckets.get(yr);
        if (yb) {
          yb.cohort++;
          if (r.isFemale) yb.female++;
          if (r.hasSecondSbu) yb.secondSbu++;
          if (r.hasThirdSbu) yb.thirdSbu++;
          if (r.hasFourthSbu) yb.fourthSbu++;
        }

        const is1721 = yr >= 2017 && yr <= 2021;
        const is2226 = yr >= 2022 && yr <= 2026;
        if (is1721 || is2226) {
          const rawClm = r.clmMapping.trim();
          const clmKey = rawClm.toLowerCase().replace(/\s+/g, ' ');
          const fixed = sbuClmMap.get(clmKey);
          if (fixed) {
            if (is1721) fixed.y1721++;
            else fixed.y2226++;
          } else if (rawClm) {
            let extra = otherClmMap.get(clmKey);
            if (!extra) {
              extra = { label: rawClm, y1721: 0, y2226: 0 };
              otherClmMap.set(clmKey, extra);
            }
            if (is1721) extra.y1721++;
            else extra.y2226++;
          }
        }
      }
    }

    const yearRows = YEARS.map(y => yearBuckets.get(y)!);
    let totalCohort = 0;
    let totalFemale = 0;
    let totalSecondSbu = 0;
    let totalThirdSbu = 0;
    let totalFourthSbu = 0;
    let sub2226 = 0;
    let sub1721 = 0;

    for (const row of yearRows) {
      totalCohort += row.cohort;
      totalFemale += row.female;
      totalSecondSbu += row.secondSbu;
      totalThirdSbu += row.thirdSbu;
      totalFourthSbu += row.fourthSbu;
      if (row.year >= 2022) sub2226 += row.cohort;
      else sub1721 += row.cohort;
    }

    const pct2226 = totalCohort > 0 ? Math.round((sub2226 / totalCohort) * 100) : 0;
    const pct1721 = totalCohort > 0 ? 100 - pct2226 : 0;

    const fixedClmRows = SBU_CLM_ROWS.map(k => sbuClmMap.get(k)!);
    const hasAnyFixedClm = fixedClmRows.some(c => c.y1721 > 0 || c.y2226 > 0);
    const clmRows =
      hasAnyFixedClm || otherClmMap.size === 0
        ? fixedClmRows
        : Array.from(otherClmMap.values()).sort((a, b) => a.label.localeCompare(b.label));

    let clmTotal1721 = 0;
    let clmTotal2226 = 0;
    for (const c of clmRows) {
      clmTotal1721 += c.y1721;
      clmTotal2226 += c.y2226;
    }

    return {
      yearRows,
      totalCohort,
      totalFemale,
      totalSecondSbu,
      totalThirdSbu,
      totalFourthSbu,
      sub2226,
      pct2226,
      sub1721,
      pct1721,
      clmRows,
      clmTotal1721,
      clmTotal2226,
      clmGrandTotal: clmTotal1721 + clmTotal2226,
    };
  };

  const sbuYearSummaryData = useMemo(
    () => computeSbuYearSummaryData(mainCohortEnrichedRows),
    [mainCohortEnrichedRows]
  );

  const computeSbuYearSummaryColWidths = (
    s: ReturnType<typeof computeSbuYearSummaryData>,
    dateHeaderText: string
  ): number[] => {
    const maxLen = (vals: Array<string | number>, minW: number, pad = 4): number => {
      let m = 0;
      for (const v of vals) {
        const lines = String(v ?? '').split('\n');
        for (const line of lines) {
          if (line.length > m) m = line.length;
        }
      }
      return Math.min(60, Math.max(minW, m + pad));
    };

    const sub2226Text = `${s.sub2226.toLocaleString('en-US')}\n(${s.pct2226}%)`;
    const sub1721Text = `${s.sub1721.toLocaleString('en-US')}\n(${s.pct1721}%)`;

    const col1 = maxLen(
      ['Last_Served_Year', 'CLM_Mapping', 'Total', ...s.yearRows.map(r => r.year), ...s.clmRows.map(c => c.label)],
      16,
      4
    );
    const col2 = maxLen(
      [
        'Cohort',
        '2017 - 2021',
        s.totalCohort.toLocaleString('en-US'),
        s.clmTotal1721,
        ...s.yearRows.map(r => r.cohort.toLocaleString('en-US')),
        ...s.clmRows.map(c => c.y1721),
      ],
      12,
      4
    );
    const col3 = maxLen(
      ['Ratio', '2022 - 2026', '100%', s.clmTotal2226, ...s.clmRows.map(c => c.y2226)],
      12,
      4
    );
    const col4 = maxLen(
      ['Subtotal', 'Total', sub2226Text, sub1721Text, s.clmGrandTotal, ...s.clmRows.map(c => c.y1721 + c.y2226)],
      12,
      4
    );
    const col5 = maxLen(
      ['Female', s.totalFemale.toLocaleString('en-US'), ...s.yearRows.map(r => r.female.toLocaleString('en-US'))],
      10,
      4
    );
    const col6 = maxLen(
      ['Second_Main_SBU', s.totalSecondSbu.toLocaleString('en-US'), ...s.yearRows.map(r => r.secondSbu.toLocaleString('en-US'))],
      14,
      4
    );
    const col7 = maxLen(
      ['Third_Main_SBU', s.totalThirdSbu.toLocaleString('en-US'), ...s.yearRows.map(r => r.thirdSbu.toLocaleString('en-US'))],
      14,
      4
    );
    const col8 = maxLen(
      ['Fourth_Main_SBU', s.totalFourthSbu.toLocaleString('en-US'), ...s.yearRows.map(r => r.fourthSbu.toLocaleString('en-US'))],
      14,
      4
    );

    void dateHeaderText;
    return [col1, col2, col3, col4, col5, col6, col7, col8];
  };

  const buildSbuYearSummarySheetXml = (
    enrichedRows: MainCohortEnrichedRow[],
    stylesInfo: StylesManager,
    reportDateLabel: string
  ): Uint8Array => {
    const s = computeSbuYearSummaryData(enrichedRows);
    const enc = new TextEncoder();
    const strCell = (col: string, r: number, val: string, xf: number) =>
      `<c r="${col}${r}" t="inlineStr" s="${xf}"><is><t>${escapeXmlText(val)}</t></is></c>`;
    const emptyCell = (col: string, r: number, xf: number) =>
      `<c r="${col}${r}" s="${xf}"/>`;
    const numCell = (col: string, r: number, val: number, xf: number) =>
      `<c r="${col}${r}" s="${xf}"><v>${val}</v></c>`;

    const dateHeaderText = `Report Date: ${reportDateLabel}`;
    const colWidths = computeSbuYearSummaryColWidths(s, dateHeaderText);
    const rowsXml: string[] = [];

    // Row 1: Active Report/Filter Date Header (A1:H1 merged)
    rowsXml.push(
      `<row r="1" ht="22" customHeight="1">` +
        strCell('A', 1, dateHeaderText, stylesInfo.summaryTitleXfId) +
        emptyCell('B', 1, stylesInfo.summaryTitleXfId) +
        emptyCell('C', 1, stylesInfo.summaryTitleXfId) +
        emptyCell('D', 1, stylesInfo.summaryTitleXfId) +
        emptyCell('E', 1, stylesInfo.summaryTitleXfId) +
        emptyCell('F', 1, stylesInfo.summaryTitleXfId) +
        emptyCell('G', 1, stylesInfo.summaryTitleXfId) +
        emptyCell('H', 1, stylesInfo.summaryTitleXfId) +
        '</row>'
    );

    // Table 1: Last_Served_Year Summary (A3:H14)
    const t1HdrRow = 3;
    const t1Headers = [
      'Last_Served_Year',
      'Cohort',
      'Ratio',
      'Subtotal',
      'Female',
      'Second_Main_SBU',
      'Third_Main_SBU',
      'Fourth_Main_SBU',
    ];
    rowsXml.push(
      `<row r="${t1HdrRow}" ht="21" customHeight="1">${t1Headers
        .map((h, idx) => strCell(indexToColLetters(idx), t1HdrRow, h, stylesInfo.headerXfId))
        .join('')}</row>`
    );

    const sub2226Text = `${s.sub2226.toLocaleString('en-US')}\n(${s.pct2226}%)`;
    const sub1721Text = `${s.sub1721.toLocaleString('en-US')}\n(${s.pct1721}%)`;

    for (let i = 0; i < s.yearRows.length; i++) {
      const r = t1HdrRow + 1 + i;
      const item = s.yearRows[i];
      const ratio = s.totalCohort > 0 ? item.cohort / s.totalCohort : 0;
      const colDXml =
        i === 0
          ? strCell('D', r, sub2226Text, stylesInfo.summarySubtotalXfId)
          : i === 5
            ? strCell('D', r, sub1721Text, stylesInfo.summarySubtotalXfId)
            : emptyCell('D', r, stylesInfo.summarySubtotalXfId);

      rowsXml.push(
        `<row r="${r}" ht="20" customHeight="1">` +
          numCell('A', r, item.year, stylesInfo.summaryYearXfId) +
          numCell('B', r, item.cohort, stylesInfo.summaryNumXfId) +
          numCell('C', r, Number(ratio.toFixed(6)), stylesInfo.summaryPctXfId) +
          colDXml +
          numCell('E', r, item.female, stylesInfo.summaryNumXfId) +
          numCell('F', r, item.secondSbu, stylesInfo.summaryNumXfId) +
          numCell('G', r, item.thirdSbu, stylesInfo.summaryNumXfId) +
          numCell('H', r, item.fourthSbu, stylesInfo.summaryNumXfId) +
          '</row>'
      );
    }

    // Row 14: Total (A14:H14)
    const t1TotalRow = t1HdrRow + 1 + s.yearRows.length;
    rowsXml.push(
      `<row r="${t1TotalRow}" ht="21" customHeight="1">` +
        strCell('A', t1TotalRow, 'Total', stylesInfo.summaryTotalXfId) +
        numCell('B', t1TotalRow, s.totalCohort, stylesInfo.summaryTotalNumCommaXfId) +
        numCell('C', t1TotalRow, s.totalCohort > 0 ? 1 : 0, stylesInfo.summaryTotalPctXfId) +
        emptyCell('D', t1TotalRow, stylesInfo.summaryTotalXfId) +
        numCell('E', t1TotalRow, s.totalFemale, stylesInfo.summaryTotalNumCommaXfId) +
        numCell('F', t1TotalRow, s.totalSecondSbu, stylesInfo.summaryTotalNumCommaXfId) +
        numCell('G', t1TotalRow, s.totalThirdSbu, stylesInfo.summaryTotalNumCommaXfId) +
        numCell('H', t1TotalRow, s.totalFourthSbu, stylesInfo.summaryTotalNumCommaXfId) +
        '</row>'
    );

    // Table 2: CLM_Mapping Summary (A16:D23)
    const t2HdrRow = t1TotalRow + 2;
    const t2Headers = ['CLM_Mapping', '2017 - 2021', '2022 - 2026', 'Total'];
    rowsXml.push(
      `<row r="${t2HdrRow}" ht="21" customHeight="1">${t2Headers
        .map((h, idx) => strCell(indexToColLetters(idx), t2HdrRow, h, stylesInfo.summaryTotalXfId))
        .join('')}</row>`
    );

    let cursorRow = t2HdrRow + 1;
    for (const clm of s.clmRows) {
      const rowTotal = clm.y1721 + clm.y2226;
      rowsXml.push(
        `<row r="${cursorRow}" ht="20" customHeight="1">` +
          strCell('A', cursorRow, clm.label, stylesInfo.summaryDataXfId) +
          numCell('B', cursorRow, clm.y1721, stylesInfo.summaryYearXfId) +
          numCell('C', cursorRow, clm.y2226, stylesInfo.summaryYearXfId) +
          numCell('D', cursorRow, rowTotal, stylesInfo.summaryYearXfId) +
          '</row>'
      );
      cursorRow++;
    }

    rowsXml.push(
      `<row r="${cursorRow}" ht="21" customHeight="1">` +
        strCell('A', cursorRow, 'Total', stylesInfo.summaryTotalXfId) +
        numCell('B', cursorRow, s.clmTotal1721, stylesInfo.summaryTotalNumPlainXfId) +
        numCell('C', cursorRow, s.clmTotal2226, stylesInfo.summaryTotalNumPlainXfId) +
        numCell('D', cursorRow, s.clmGrandTotal, stylesInfo.summaryTotalNumPlainXfId) +
        '</row>'
    );

    const colsXml = colWidths
      .map((w, idx) => `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`)
      .join('');

    const xml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:H${cursorRow}"/>` +
      '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>' +
      `<cols>${colsXml}</cols>` +
      `<sheetData>${rowsXml.join('')}</sheetData>` +
      '<mergeCells count="3"><mergeCell ref="A1:H1"/><mergeCell ref="D4:D8"/><mergeCell ref="D9:D13"/></mergeCells>' +
      '</worksheet>';
    return enc.encode(xml);
  };

  const patchMainCohortSheetXml = (
    rawSheetXmlInput: string,
    enrichedRows: MainCohortEnrichedRow[],
    stylesInfo: StylesManager,
    sharedStringsXml: string | null
  ): string => {
    const rawSheetXml = rawSheetXmlInput.replace(/^\uFEFF/, '');
    const sdStart = rawSheetXml.indexOf('<sheetData');
    if (sdStart < 0) return rawSheetXml;
    const sdOpenEnd = rawSheetXml.indexOf('>', sdStart);
    if (sdOpenEnd < 0) return rawSheetXml;

    const isEmptySheetData = rawSheetXml[sdOpenEnd - 1] === '/';
    const sdEnd = isEmptySheetData ? sdOpenEnd + 1 : rawSheetXml.indexOf('</sheetData>', sdOpenEnd + 1);
    if (sdEnd < 0) return rawSheetXml;

    const cleanSstXml = sharedStringsXml ? sharedStringsXml.replace(/^\uFEFF/, '') : null;
    const emptySstSet = cleanSstXml ? parseEmptySstIndices(cleanSstXml) : new Set<string>();
    const sstValues = cleanSstXml ? parseSstValues(cleanSstXml) : [];

    const enrichedByRowNum = new Map<number, MainCohortEnrichedRow>();
    let maxRowNum = 1;
    let explicitHeaderRowNum: number | null = null;
    for (let i = 0; i < enrichedRows.length; i++) {
      const r = enrichedRows[i];
      const rn = r.rowIndex + 1;
      enrichedByRowNum.set(rn, r);
      if (r.isHeader && explicitHeaderRowNum === null) explicitHeaderRowNum = rn;
      if (rn > maxRowNum) maxRowNum = rn;
    }

    let prefix = rawSheetXml.slice(0, sdOpenEnd + 1);
    if (isEmptySheetData) {
      prefix = prefix.slice(0, -2) + '>';
    }
    const suffix = rawSheetXml
      .slice(sdEnd)
      .replace(/<(?:[a-z0-9_]+:)?tableParts\b[^>]*\/>|<(?:[a-z0-9_]+:)?tableParts\b[^>]*>[\s\S]*?<\/(?:[a-z0-9_]+:)?tableParts>/gi, '')
      .replace(/<(?:[a-z0-9_]+:)?ext\b[^>]*>(?=[\s\S]*?(?:slicerList|timelineRefs))[\s\S]*?<\/(?:[a-z0-9_]+:)?ext>/gi, '');

    const dimRegex = /<dimension\b[^>]*?(?:\/>|><\/dimension>)/;
    const dimMatch = /<dimension\b[^>]*\bref="([^"]+)"/.exec(prefix);
    if (dimMatch) {
      const parts = dimMatch[1].split(':');
      const endRef = parts[1] || parts[0] || 'A1';
      const endRefMatch = /^([A-Za-z]+)(\d+)$/.exec(endRef);
      const origEndCol = endRefMatch ? colLettersToIndex(endRefMatch[1].toUpperCase()) : 0;
      const origEndRow = endRefMatch ? Number(endRefMatch[2]) : 1;
      const finalEndCol = indexToColLetters(origEndCol);
      const finalEndRow = Math.max(origEndRow, maxRowNum);
      prefix = prefix.replace(dimRegex, `<dimension ref="A1:${finalEndCol}${finalEndRow}"/>`);
    }

    const freezeXml =
      '<sheetViews><sheetView workbookViewId="0">' +
      '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>' +
      '<selection pane="bottomRight" activeCell="B2" sqref="B2"/>' +
      '</sheetView></sheetViews>';
    if (/<sheetViews\b[^>]*\/>|<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/.test(prefix)) {
      prefix = prefix.replace(/<sheetViews\b[^>]*\/>|<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/, freezeXml);
    } else {
      const sfIdx = prefix.indexOf('<sheetFormatPr');
      const colsIdx = prefix.indexOf('<cols');
      const sdIdx = prefix.indexOf('<sheetData');
      const candidates = [sfIdx, colsIdx, sdIdx].filter(i => i >= 0);
      const insertAt = candidates.length > 0 ? Math.min(...candidates) : sdIdx;
      prefix = prefix.slice(0, insertAt) + freezeXml + prefix.slice(insertAt);
    }

    const colsRegex = /<cols\b[^>]*\/>|<cols\b[^>]*>[\s\S]*?<\/cols>/;
    if (!colsRegex.test(prefix)) {
      const sdIdx = prefix.indexOf('<sheetData');
      prefix =
        prefix.slice(0, sdIdx) +
        '<cols><col min="1" max="1" width="18" customWidth="1"/></cols>' +
        prefix.slice(sdIdx);
    }

    const outParts: string[] = [prefix];
    const excludedColIndices = new Set<number>();
    let headerMaxCol = 0;
    let maxEmittedCol = 0;
    let maxEmittedRow = 1;
    let outRowNum = 0;

    const extractCellDisplayText = (openTag: string, inner: string): string => {
      const tTypeM = /\bt=['"]([^'"]+)['"]/i.exec(openTag);
      const tType = tTypeM ? tTypeM[1] : '';
      if (tType === 's') {
        const vM = /<v>(\d+)<\/v>/.exec(inner);
        return vM ? (sstValues[Number(vM[1])] || '') : '';
      }
      if (tType === 'str') {
        const vM = /<v>([\s\S]*?)<\/v>/.exec(inner);
        return vM ? decodeXmlEntities(vM[1]) : '';
      }
      const tM = /<t[^>]*>([\s\S]*?)<\/t>/.exec(inner);
      return tM ? decodeXmlEntities(tM[1]) : '';
    };

    if (!isEmptySheetData) {
      let cursor = sdOpenEnd + 1;
      let chunk = '';
      let seqRowNum = 0;

      while (cursor < sdEnd) {
        const rStart = rawSheetXml.indexOf('<row', cursor);
        if (rStart < 0 || rStart >= sdEnd) break;
        const nextCh = rawSheetXml[rStart + 4];
        if (nextCh !== ' ' && nextCh !== '>' && nextCh !== '/') {
          cursor = rStart + 4;
          continue;
        }
        const rOpenEnd = rawSheetXml.indexOf('>', rStart);
        if (rOpenEnd < 0 || rOpenEnd >= sdEnd) break;
        const rOpenTag = rawSheetXml.slice(rStart, rOpenEnd + 1);
        const rMatch = /\br="(\d+)"/.exec(rOpenTag);
        const rowNum = rMatch ? Number(rMatch[1]) : seqRowNum + 1;
        seqRowNum = rowNum;

        if (rawSheetXml[rOpenEnd - 1] === '/') {
          cursor = rOpenEnd + 1;
          continue;
        }
        const rClose = rawSheetXml.indexOf('</row>', rOpenEnd + 1);
        if (rClose < 0 || rClose >= sdEnd) break;

        const rInner = rawSheetXml.slice(rOpenEnd + 1, rClose);
        cursor = rClose + 6;

        const enriched = enrichedByRowNum.get(rowNum);
        const isRowHeader = explicitHeaderRowNum !== null ? rowNum === explicitHeaderRowNum : rowNum === 1;
        const hasDnd = Boolean(
          !isRowHeader &&
          enriched &&
          (enriched.aa || enriched.ab || enriched.ac || enriched.ad)
        );
        if (hasDnd) {
          continue;
        }

        const rawRowCells = new Map<number, { openTag: string; inner: string }>();
        let rowMaxCol = headerMaxCol;
        let rowHasAnyData = false;
        let cCursor = 0;
        let seqColIdx = 0;

        while (cCursor < rInner.length) {
          const cStart = rInner.indexOf('<c', cCursor);
          if (cStart < 0) break;
          const cNext = rInner[cStart + 2];
          if (cNext !== ' ' && cNext !== '>' && cNext !== '/') {
            cCursor = cStart + 2;
            continue;
          }
          const cTagEnd = rInner.indexOf('>', cStart);
          if (cTagEnd < 0) break;

          let openTag: string;
          let inner = '';
          if (rInner[cTagEnd - 1] === '/') {
            openTag = rInner.slice(cStart, cTagEnd + 1);
            cCursor = cTagEnd + 1;
          } else {
            const cClose = rInner.indexOf('</c>', cTagEnd + 1);
            if (cClose < 0) break;
            openTag = rInner.slice(cStart, cTagEnd + 1);
            inner = rInner.slice(cTagEnd + 1, cClose);
            cCursor = cClose + 4;
          }

          const refMatch = /\br=['"]([A-Za-z]+)\d+['"]/i.exec(openTag);
          const colIdx = refMatch ? colLettersToIndex(refMatch[1].toUpperCase()) : seqColIdx;
          seqColIdx = colIdx + 1;

          if (!hasWorksheetCellData(openTag, inner, emptySstSet)) continue;

          if (isRowHeader) {
            const hdrText = extractCellDisplayText(openTag, inner);
            if (isUnnecessaryMainCohortColHeader(hdrText)) {
              excludedColIndices.add(colIdx);
              continue;
            }
          } else if (excludedColIndices.has(colIdx)) {
            continue;
          }

          rowHasAnyData = true;

          if (isRowHeader && colIdx > headerMaxCol) {
            headerMaxCol = colIdx;
          }

          rawRowCells.set(colIdx, { openTag, inner });
          if (colIdx > rowMaxCol) rowMaxCol = colIdx;
        }

        if (!isRowHeader && !rowHasAnyData) {
          continue;
        }

        outRowNum += 1;
        if (outRowNum > maxEmittedRow) maxEmittedRow = outRowNum;

        const blankXf = isRowHeader ? stylesInfo.headerXfId : stylesInfo.lookupCellXfId;

        const fillEndCol = Math.max(headerMaxCol, rowMaxCol);
        if (fillEndCol > maxEmittedCol) maxEmittedCol = fillEndCol;
        const rowParts: string[] = [];
        for (let c = 0; c <= fillEndCol; c++) {
          if (excludedColIndices.has(c)) continue;
          const existing = rawRowCells.get(c);
          if (existing) {
            const cellCoord = `${indexToColLetters(c)}${outRowNum}`;
            let finalOpenTag = /\br=['"][A-Za-z]+\d+['"]/i.test(existing.openTag)
              ? existing.openTag.replace(/\br=['"][A-Za-z]+\d+['"]/i, `r="${cellCoord}"`)
              : existing.openTag.slice(0, -1) + ` r="${cellCoord}">`;
            const isNumeric = !/\bt=['"](?:s|str|inlineStr|b|e)['"]/.test(finalOpenTag);
            const sMatch = /\bs=['"](\d+)['"]/.exec(finalOpenTag);
            const origS = sMatch ? Number(sMatch[1]) : 0;

            if (isRowHeader) {
              finalOpenTag = setCellStyleAttr(finalOpenTag, stylesInfo.headerXfId);
            } else {
              const borderedXf = stylesInfo.getBorderedXf(origS, c === 0 && isNumeric);
              finalOpenTag = setCellStyleAttr(finalOpenTag, borderedXf);
            }
            rowParts.push(finalOpenTag + existing.inner + '</c>');
          } else {
            rowParts.push(`<c r="${indexToColLetters(c)}${outRowNum}" s="${blankXf}"/>`);
          }
        }

        chunk += `<row r="${outRowNum}">${rowParts.join('')}</row>`;

        if (chunk.length >= 65536) {
          outParts.push(chunk);
          chunk = '';
        }
      }

      if (chunk) outParts.push(chunk);
    }

    if (dimRegex.test(outParts[0])) {
      outParts[0] = outParts[0].replace(
        dimRegex,
        `<dimension ref="A1:${indexToColLetters(maxEmittedCol)}${Math.max(maxEmittedRow, 1)}"/>`
      );
    }

    const updatedSuffix = suffix.replace(
      /(<autoFilter\b[^>]*\bref=["'])([A-Za-z]+\d+:[A-Za-z]+)\d+(["'][^>]*>)/i,
      `$1$2${Math.max(maxEmittedRow, 1)}$3`
    );

    outParts.push(isEmptySheetData ? '</sheetData>' + updatedSuffix : updatedSuffix);
    return outParts.join('');
  };

  const buildDndSheetXml = async (
    headers: [string, string, string, string],
    dndRows: ProcessedRecord[],
    acqRows: FilteredCohortRow[],
    retRows: FilteredCohortRow[],
    orderedRows: ProcessedRecord[],
    headerXfId: number,
    intDataXfId: number
  ): Promise<Uint8Array> => {
    const maxRows = Math.max(dndRows.length, acqRows.length, retRows.length, orderedRows.length);
    const totalRowCount = maxRows + 1;
    const xmlParts: string[] = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:D${totalRowCount}"/>` +
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
        '<cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="24" customWidth="1"/><col min="3" max="3" width="24" customWidth="1"/><col min="4" max="4" width="18" customWidth="1"/></cols>' +
        '<sheetData>' +
        `<row r="1"><c r="A1" t="inlineStr" s="${headerXfId}"><is><t>${escapeXmlText(headers[0])}</t></is></c><c r="B1" t="inlineStr" s="${headerXfId}"><is><t>${escapeXmlText(headers[1])}</t></is></c><c r="C1" t="inlineStr" s="${headerXfId}"><is><t>${escapeXmlText(headers[2])}</t></is></c><c r="D1" t="inlineStr" s="${headerXfId}"><is><t>${escapeXmlText(headers[3])}</t></is></c></row>`,
    ];

    let chunk = '';
    for (let i = 0; i < maxRows; i++) {
      const r = i + 2;
      const cA = formatCellXml('A', r, dndRows[i]?.msisdn, intDataXfId);
      const cB = formatCellXml('B', r, acqRows[i]?.msisdn, intDataXfId);
      const cC = formatCellXml('C', r, retRows[i]?.msisdn, intDataXfId);
      const cD = formatCellXml('D', r, orderedRows[i]?.msisdn, intDataXfId);
      if (cA || cB || cC || cD) {
        chunk += `<row r="${r}">${cA}${cB}${cC}${cD}</row>`;
      }
      if ((i & 4095) === 4095) {
        xmlParts.push(chunk);
        chunk = '';
      }
    }
    if (chunk) xmlParts.push(chunk);
    xmlParts.push('</sheetData></worksheet>');

    const blob = new Blob(xmlParts);
    return new Uint8Array(await blob.arrayBuffer());
  };

  const buildDndTabData = () => {
    const acqDialDays = submittedCohortSegments.find(s => s.id === 'seg1')?.days ?? 0;
    const acqAnsDays = submittedCohortSegments.find(s => s.id === 'seg2')?.days ?? 0;
    const retDialDays = submittedCohortSegments.find(s => s.id === 'seg3')?.days ?? 0;
    const retAnsDays = submittedCohortSegments.find(s => s.id === 'seg4')?.days ?? 0;

    const dndRows: ProcessedRecord[] = [];
    const orderedRows: ProcessedRecord[] = [];
    for (let i = 0; i < visibleMainRows.length; i++) {
      const r = visibleMainRows[i];
      if (r.status.trim().toLowerCase() === 'ordered customer') {
        orderedRows.push(r);
      } else {
        dndRows.push(r);
      }
    }

    const acqRows: FilteredCohortRow[] = [];
    const retRows: FilteredCohortRow[] = [];
    for (let i = 0; i < filteredCohortRows.length; i++) {
      const r = filteredCohortRows[i];
      if (r.matchedSegment.startsWith('Acquisition')) {
        acqRows.push(r);
      } else if (r.matchedSegment.startsWith('Retention')) {
        retRows.push(r);
      }
    }

    const headers: [string, string, string, string] = [
      'All DND',
      `Acquisition [${acqDialDays}D & ${acqAnsDays}D]`,
      `Retention [${retDialDays}D & ${retAnsDays}D]`,
      'Ordered Customer',
    ];

    return { headers, dndRows, acqRows, retRows, orderedRows };
  };

  interface ZipOutItem {
    versionMade: number;
    versionNeed: number;
    flags: number;
    method: number;
    modTime: number;
    modDate: number;
    crc32: number;
    usz: number;
    csz: number;
    intAttr: number;
    extAttr: number;
    nameBytes: Uint8Array;
    dataParts: Array<Blob | Uint8Array>;
  }

  const buildZipBlobFromItems = (items: ZipOutItem[]): Blob => {
    const blobParts: BlobPart[] = [];
    const cdChunks: Uint8Array[] = [];
    let localOffset = 0;
    let cdTotalSize = 0;

    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      const lfh = new Uint8Array(30 + item.nameBytes.length);
      const lfhView = new DataView(lfh.buffer);
      lfhView.setUint32(0, 0x04034b50, true);
      lfhView.setUint16(4, item.versionNeed, true);
      lfhView.setUint16(6, item.flags, true);
      lfhView.setUint16(8, item.method, true);
      lfhView.setUint16(10, item.modTime, true);
      lfhView.setUint16(12, item.modDate, true);
      lfhView.setUint32(14, item.crc32, true);
      lfhView.setUint32(18, item.csz, true);
      lfhView.setUint32(22, item.usz, true);
      lfhView.setUint16(26, item.nameBytes.length, true);
      lfh.set(item.nameBytes, 30);

      blobParts.push(lfh);
      for (let p = 0; p < item.dataParts.length; p++) {
        blobParts.push(item.dataParts[p] as BlobPart);
      }

      const cd = new Uint8Array(46 + item.nameBytes.length);
      const cdView = new DataView(cd.buffer);
      cdView.setUint32(0, 0x02014b50, true);
      cdView.setUint16(4, item.versionMade, true);
      cdView.setUint16(6, item.versionNeed, true);
      cdView.setUint16(8, item.flags, true);
      cdView.setUint16(10, item.method, true);
      cdView.setUint16(12, item.modTime, true);
      cdView.setUint16(14, item.modDate, true);
      cdView.setUint32(16, item.crc32, true);
      cdView.setUint32(20, item.csz, true);
      cdView.setUint32(24, item.usz, true);
      cdView.setUint16(28, item.nameBytes.length, true);
      cdView.setUint16(36, item.intAttr, true);
      cdView.setUint32(38, item.extAttr, true);
      cdView.setUint32(42, localOffset, true);
      cd.set(item.nameBytes, 46);

      cdChunks.push(cd);
      cdTotalSize += cd.length;
      localOffset += lfh.length + item.csz;
    }

    for (let i = 0; i < cdChunks.length; i++) {
      blobParts.push(cdChunks[i] as BlobPart);
    }

    const eocd = new Uint8Array(22);
    const eocdView = new DataView(eocd.buffer);
    eocdView.setUint32(0, 0x06054b50, true);
    eocdView.setUint16(8, items.length, true);
    eocdView.setUint16(10, items.length, true);
    eocdView.setUint32(12, cdTotalSize, true);
    eocdView.setUint32(16, localOffset, true);
    blobParts.push(eocd);

    return new Blob(blobParts, {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  };

  const makeZipOutItemFromBytes = async (
    name: string,
    rawData: Uint8Array,
    modTime = 0,
    modDate = 0x0021
  ): Promise<ZipOutItem> => {
    const enc = new TextEncoder();
    const nameBytes = enc.encode(name);
    const usz = rawData.length;
    const crc32 = computeCrc32(rawData);
    let comp = rawData;
    let method = 0;
    if (usz > 64 && typeof CompressionStream !== 'undefined') {
      const deflated = await deflateRawNative(rawData);
      if (deflated.length < usz) {
        comp = deflated;
        method = 8;
      }
    }
    let hasNonAsciiName = false;
    for (let b = 0; b < nameBytes.length; b++) {
      if (nameBytes[b] >= 0x80) {
        hasNonAsciiName = true;
        break;
      }
    }
    return {
      versionMade: 20,
      versionNeed: 20,
      flags: hasNonAsciiName ? 0x0800 : 0,
      method,
      modTime,
      modDate,
      crc32,
      usz,
      csz: comp.length,
      intAttr: 0,
      extAttr: 0,
      nameBytes,
      dataParts: [comp],
    };
  };

  const streamPatchMainCohortSheetToDeflated = async (
    source: ZipSource,
    sheetEntry: ZipDirEntry,
    enrichedRows: MainCohortEnrichedRow[],
    stylesInfo: StylesManager,
    sstValues: string[],
    emptySstSet: Set<string>,
    onProgress?: (fraction: number) => void
  ): Promise<{ compBlobs: Blob[]; crc32: number; usz: number; csz: number; method: number } | null> => {
    if (typeof CompressionStream === 'undefined' || typeof DecompressionStream === 'undefined') {
      return null;
    }

    const enrichedByRowNum = new Map<number, MainCohortEnrichedRow>();
    let keptRowEstimate = 0;
    let maxRowNum = 1;
    let explicitHeaderRowNum: number | null = null;
    for (let i = 0; i < enrichedRows.length; i++) {
      const r = enrichedRows[i];
      const rn = r.rowIndex + 1;
      enrichedByRowNum.set(rn, r);
      if (r.isHeader && explicitHeaderRowNum === null) explicitHeaderRowNum = rn;
      if (rn > maxRowNum) maxRowNum = rn;
      if (r.isHeader || !(r.aa || r.ab || r.ac || r.ad)) {
        keptRowEstimate++;
      }
    }

    const enc = new TextEncoder();
    const cs = new CompressionStream('deflate-raw');
    const writer = cs.writable.getWriter();
    const reader = cs.readable.getReader();

    const compBlobs: Blob[] = [];
    let pendingCompChunks: Uint8Array[] = [];
    let pendingCompBytes = 0;
    let csz = 0;

    const flushCompPending = () => {
      if (pendingCompChunks.length === 0) return;
      compBlobs.push(new Blob(pendingCompChunks as BlobPart[]));
      pendingCompChunks = [];
      pendingCompBytes = 0;
    };

    const readerPromise = (async () => {
      while (true) {
        const { value, done } = await reader.read();
        if (done) break;
        if (value && value.byteLength > 0) {
          const copy = new Uint8Array(value.byteLength);
          copy.set(value);
          pendingCompChunks.push(copy);
          pendingCompBytes += copy.byteLength;
          csz += copy.byteLength;
          if (pendingCompBytes >= 2 * 1024 * 1024) {
            flushCompPending();
          }
        }
      }
      flushCompPending();
    })();

    let crc = 0xffffffff;
    let usz = 0;

    const writeTextToDeflate = async (text: string) => {
      if (!text) return;
      const bytes = enc.encode(text);
      crc = updateCrc32(crc, bytes);
      usz += bytes.byteLength;
      const SLICE = 524288;
      for (let off = 0; off < bytes.byteLength; off += SLICE) {
        const sub = bytes.subarray(off, Math.min(off + SLICE, bytes.byteLength));
        const copy = new Uint8Array(sub.byteLength);
        copy.set(sub);
        await writer.ready;
        await writer.write(copy);
      }
    };

    const cleanKeptSheetPr = (xml: string) =>
      xml.replace(/<pageSetup\b([^>]*)\br:id=["'][^"']*["']([^>]*)(?:\/>|>[\s\S]*?<\/pageSetup>)/g, '<pageSetup$1$2/>');

    const extractCellDisplayText = (openTag: string, inner: string): string => {
      const tTypeM = /\bt=['"]([^'"]+)['"]/i.exec(openTag);
      const tType = tTypeM ? tTypeM[1] : '';
      if (tType === 's') {
        const vM = /<v>(\d+)<\/v>/.exec(inner);
        return vM ? (sstValues[Number(vM[1])] || '') : '';
      }
      if (tType === 'str') {
        const vM = /<v>([\s\S]*?)<\/v>/.exec(inner);
        return vM ? decodeXmlEntities(vM[1]) : '';
      }
      const tM = /<t[^>]*>([\s\S]*?)<\/t>/.exec(inner);
      return tM ? decodeXmlEntities(tM[1]) : '';
    };

    const excludedColIndices = new Set<number>();
    let headerMaxCol = 0;
    let maxEmittedRow = 1;
    let outRowNum = 0;
    let seqRowNum = 0;
    let processedRowCounter = 0;

    let carry = '';
    let suffixCarry = '';
    let headerDone = false;
    let isEmptySheetData = false;
    let sheetDataDone = false;
    let aborted = false;
    let outRowBuf = '';

    try {
      const ok = await streamZipEntryTextChunks(source, sheetEntry, async (chunkText, frac) => {
        if (aborted) return;

        if (sheetDataDone) {
          suffixCarry += chunkText;
          return;
        }

        carry += chunkText;

        if (!headerDone) {
          const sdStart = carry.indexOf('<sheetData');
          if (sdStart < 0) {
            if (carry.length > 2 * 1024 * 1024) {
              aborted = true;
            }
            return;
          }
          const sdOpenEnd = carry.indexOf('>', sdStart);
          if (sdOpenEnd < 0) {
            if (carry.length > 2 * 1024 * 1024) {
              aborted = true;
            }
            return;
          }

          isEmptySheetData = carry[sdOpenEnd - 1] === '/';
          let prefix = carry.slice(0, sdOpenEnd + 1);
          if (isEmptySheetData) {
            prefix = prefix.slice(0, -2) + '>';
          }

          const dimRegex = /<dimension\b[^>]*?(?:\/>|><\/dimension>)/;
          const dimMatch = /<dimension\b[^>]*\bref="([^"]+)"/.exec(prefix);
          if (dimMatch) {
            const parts = dimMatch[1].split(':');
            const endRef = parts[1] || parts[0] || 'A1';
            const endRefMatch = /^([A-Za-z]+)(\d+)$/.exec(endRef);
            const origEndCol = endRefMatch ? colLettersToIndex(endRefMatch[1].toUpperCase()) : 0;
            const finalEndCol = indexToColLetters(origEndCol);
            const finalEndRow = Math.max(keptRowEstimate || maxRowNum, 1);
            prefix = prefix.replace(dimRegex, `<dimension ref="A1:${finalEndCol}${finalEndRow}"/>`);
          }

          const freezeXml =
            '<sheetViews><sheetView workbookViewId="0">' +
            '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>' +
            '<selection pane="bottomRight" activeCell="B2" sqref="B2"/>' +
            '</sheetView></sheetViews>';
          if (/<sheetViews\b[^>]*\/>|<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/.test(prefix)) {
            prefix = prefix.replace(/<sheetViews\b[^>]*\/>|<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/, freezeXml);
          } else {
            const sfIdx = prefix.indexOf('<sheetFormatPr');
            const colsIdx = prefix.indexOf('<cols');
            const sdIdx = prefix.indexOf('<sheetData');
            const candidates = [sfIdx, colsIdx, sdIdx].filter(idx => idx >= 0);
            const insertAt = candidates.length > 0 ? Math.min(...candidates) : sdIdx;
            prefix = prefix.slice(0, insertAt) + freezeXml + prefix.slice(insertAt);
          }

          const colsRegex = /<cols\b[^>]*\/>|<cols\b[^>]*>[\s\S]*?<\/cols>/;
          if (!colsRegex.test(prefix)) {
            const sdIdx = prefix.indexOf('<sheetData');
            prefix =
              prefix.slice(0, sdIdx) +
              '<cols><col min="1" max="1" width="18" customWidth="1"/></cols>' +
              prefix.slice(sdIdx);
          }

          await writeTextToDeflate(cleanKeptSheetPr(prefix));
          headerDone = true;
          carry = carry.slice(sdOpenEnd + 1);

          if (isEmptySheetData) {
            sheetDataDone = true;
            suffixCarry = carry;
            carry = '';
            return;
          }
        }

        let pos = 0;
        while (pos < carry.length) {
          const rStart = carry.indexOf('<row', pos);
          const sdClose = carry.indexOf('</sheetData>', pos);

          if (sdClose >= 0 && (rStart < 0 || sdClose < rStart)) {
            if (outRowBuf) {
              await writeTextToDeflate(outRowBuf);
              outRowBuf = '';
            }
            await writeTextToDeflate('</sheetData>');
            sheetDataDone = true;
            suffixCarry = carry.slice(sdClose + 12);
            carry = '';
            return;
          }

          if (rStart < 0) {
            pos = Math.max(pos, carry.length - 16);
            break;
          }

          if (rStart + 4 >= carry.length) {
            pos = rStart;
            break;
          }

          const nextCh = carry[rStart + 4];
          if (nextCh !== ' ' && nextCh !== '>' && nextCh !== '/') {
            pos = rStart + 4;
            continue;
          }

          const rOpenEnd = carry.indexOf('>', rStart);
          if (rOpenEnd < 0) {
            pos = rStart;
            break;
          }

          const rOpenTag = carry.slice(rStart, rOpenEnd + 1);
          const rMatch = /\br="(\d+)"/.exec(rOpenTag);
          const rowNum = rMatch ? Number(rMatch[1]) : seqRowNum + 1;

          if (carry[rOpenEnd - 1] === '/') {
            seqRowNum = rowNum;
            pos = rOpenEnd + 1;
            continue;
          }

          const rClose = carry.indexOf('</row>', rOpenEnd + 1);
          if (rClose < 0) {
            pos = rStart;
            break;
          }

          seqRowNum = rowNum;
          const rInner = carry.slice(rOpenEnd + 1, rClose);
          pos = rClose + 6;

          const enriched = enrichedByRowNum.get(rowNum);
          const isRowHeader = explicitHeaderRowNum !== null ? rowNum === explicitHeaderRowNum : rowNum === 1;
          const hasDnd = Boolean(
            !isRowHeader &&
            enriched &&
            (enriched.aa || enriched.ab || enriched.ac || enriched.ad)
          );
          if (hasDnd) {
            processedRowCounter++;
            continue;
          }

          const rawRowCells = new Map<number, { openTag: string; inner: string }>();
          let rowMaxCol = headerMaxCol;
          let rowHasAnyData = false;
          let cCursor = 0;
          let seqColIdx = 0;

          while (cCursor < rInner.length) {
            const cStart = rInner.indexOf('<c', cCursor);
            if (cStart < 0) break;
            const cNext = rInner[cStart + 2];
            if (cNext !== ' ' && cNext !== '>' && cNext !== '/') {
              cCursor = cStart + 2;
              continue;
            }
            const cTagEnd = rInner.indexOf('>', cStart);
            if (cTagEnd < 0) break;

            let openTag: string;
            let inner = '';
            if (rInner[cTagEnd - 1] === '/') {
              openTag = rInner.slice(cStart, cTagEnd + 1);
              cCursor = cTagEnd + 1;
            } else {
              const cClose = rInner.indexOf('</c>', cTagEnd + 1);
              if (cClose < 0) break;
              openTag = rInner.slice(cStart, cTagEnd + 1);
              inner = rInner.slice(cTagEnd + 1, cClose);
              cCursor = cClose + 4;
            }

            const refMatch = /\br=['"]([A-Za-z]+)\d+['"]/i.exec(openTag);
            const colIdx = refMatch ? colLettersToIndex(refMatch[1].toUpperCase()) : seqColIdx;
            seqColIdx = colIdx + 1;

            if (!hasWorksheetCellData(openTag, inner, emptySstSet)) continue;

            if (isRowHeader) {
              const hdrText = extractCellDisplayText(openTag, inner);
              if (isUnnecessaryMainCohortColHeader(hdrText)) {
                excludedColIndices.add(colIdx);
                continue;
              }
            } else if (excludedColIndices.has(colIdx)) {
              continue;
            }

            rowHasAnyData = true;
            if (isRowHeader && colIdx > headerMaxCol) {
              headerMaxCol = colIdx;
            }

            rawRowCells.set(colIdx, { openTag, inner });
            if (colIdx > rowMaxCol) rowMaxCol = colIdx;
          }

          if (!isRowHeader && !rowHasAnyData) {
            continue;
          }

          outRowNum += 1;
          if (outRowNum > maxEmittedRow) maxEmittedRow = outRowNum;

          const blankXf = isRowHeader ? stylesInfo.headerXfId : stylesInfo.lookupCellXfId;
          const fillEndCol = Math.max(headerMaxCol, rowMaxCol);
          const rowParts: string[] = [];
          for (let c = 0; c <= fillEndCol; c++) {
            if (excludedColIndices.has(c)) continue;
            const existing = rawRowCells.get(c);
            if (existing) {
              const cellCoord = `${indexToColLetters(c)}${outRowNum}`;
              let finalOpenTag = /\br=['"][A-Za-z]+\d+['"]/i.test(existing.openTag)
                ? existing.openTag.replace(/\br=['"][A-Za-z]+\d+['"]/i, `r="${cellCoord}"`)
                : existing.openTag.slice(0, -1) + ` r="${cellCoord}">`;
              const isNumeric = !/\bt=['"](?:s|str|inlineStr|b|e)['"]/.test(finalOpenTag);
              const sMatch = /\bs=['"](\d+)['"]/.exec(finalOpenTag);
              const origS = sMatch ? Number(sMatch[1]) : 0;

              if (isRowHeader) {
                finalOpenTag = setCellStyleAttr(finalOpenTag, stylesInfo.headerXfId);
              } else {
                const borderedXf = stylesInfo.getBorderedXf(origS, c === 0 && isNumeric);
                finalOpenTag = setCellStyleAttr(finalOpenTag, borderedXf);
              }
              rowParts.push(finalOpenTag + existing.inner + '</c>');
            } else {
              rowParts.push(`<c r="${indexToColLetters(c)}${outRowNum}" s="${blankXf}"/>`);
            }
          }

          outRowBuf += `<row r="${outRowNum}">${rowParts.join('')}</row>`;
          if (outRowBuf.length >= 262144) {
            await writeTextToDeflate(outRowBuf);
            outRowBuf = '';
          }

          processedRowCounter++;
          if (processedRowCounter >= 15000) {
            processedRowCounter = 0;
            if (onProgress) onProgress(frac);
            await new Promise<void>(r => setTimeout(r, 0));
          }
        }

        carry = carry.slice(pos);
        if (onProgress) onProgress(frac);
      });

      if (!ok || aborted || !headerDone || !sheetDataDone) {
        try { await writer.abort(); } catch { /* ignore */ }
        await readerPromise.catch(() => {});
        return null;
      }

      if (outRowBuf) {
        await writeTextToDeflate(outRowBuf);
        outRowBuf = '';
      }

      const cleanedSuffix = cleanKeptSheetPr(
        suffixCarry
          .replace(/<(?:[a-z0-9_]+:)?tableParts\b[^>]*\/>|<(?:[a-z0-9_]+:)?tableParts\b[^>]*>[\s\S]*?<\/(?:[a-z0-9_]+:)?tableParts>/gi, '')
          .replace(/<(?:[a-z0-9_]+:)?ext\b[^>]*>(?=[\s\S]*?(?:slicerList|timelineRefs))[\s\S]*?<\/(?:[a-z0-9_]+:)?ext>/gi, '')
          .replace(/(<autoFilter\b[^>]*\bref=["'])([A-Za-z]+\d+:[A-Za-z]+)\d+(["'][^>]*>)/i, `$1$2${Math.max(maxEmittedRow, 1)}$3`)
      );

      await writeTextToDeflate(isEmptySheetData ? '</sheetData>' + cleanedSuffix : cleanedSuffix);
      await writer.close();
      await readerPromise;

      return {
        compBlobs,
        crc32: (crc ^ 0xffffffff) >>> 0,
        usz,
        csz,
        method: 8,
      };
    } catch {
      try { await writer.abort(); } catch { /* ignore */ }
      await readerPromise.catch(() => {});
      return null;
    }
  };

  const patchMainCohortZipDirectly = async (
    source: ZipSource,
    mainCohortSheetName: string,
    enrichedRows: MainCohortEnrichedRow[],
    reportDateLabel: string,
    onProgress?: (msg: string) => void
  ): Promise<Blob | null> => {
    if (typeof DecompressionStream === 'undefined' || typeof CompressionStream === 'undefined') {
      return null;
    }

    const dirEntries = await parseZipDirectory(source);
    if (!dirEntries) return null;

    const dec = new TextDecoder();
    const enc = new TextEncoder();

    const byNameLower = new Map<string, ZipDirEntry>();
    const keptDirEntries: ZipDirEntry[] = [];
    const removedPartPaths: string[] = [];

    for (const entry of dirEntries) {
      const normName = entry.name.replace(/\\/g, '/').replace(/^\/+/, '');
      if (normName !== entry.name) {
        entry.name = normName;
        entry.nameBytes = enc.encode(normName);
      }
      const lower = normName.toLowerCase();
      if (
        lower === 'xl/calcchain.xml' ||
        lower.startsWith('xl/printersettings/') ||
        lower.startsWith('docprops/thumbnail.') ||
        lower.startsWith('xl/tables/')
      ) {
        removedPartPaths.push('/' + normName);
        continue;
      }
      byNameLower.set(lower, entry);
      keptDirEntries.push(entry);
    }

    const workbookEntry = byNameLower.get('xl/workbook.xml');
    const relsEntry = byNameLower.get('xl/_rels/workbook.xml.rels');
    const contentTypesEntry = byNameLower.get('[content_types].xml');
    if (!workbookEntry || !relsEntry || !contentTypesEntry) return null;

    const workbookBytes = await readZipDirEntryRawBytes(source, workbookEntry);
    const relsBytes = await readZipDirEntryRawBytes(source, relsEntry);
    const contentTypesBytes = await readZipDirEntryRawBytes(source, contentTypesEntry);
    if (!workbookBytes || !relsBytes || !contentTypesBytes) return null;

    let workbookXml = dec.decode(workbookBytes).replace(/^\uFEFF/, '');
    let relsXml = dec.decode(relsBytes).replace(/^\uFEFF/, '');
    let contentTypesXml = dec.decode(contentTypesBytes).replace(/^\uFEFF/, '');

    const parser = new DOMParser();
    const wbDoc = parser.parseFromString(workbookXml, 'application/xml');
    const sheetEls = getXmlElementsByLocalName(wbDoc, 'sheet');

    interface OrigSheetMeta {
      origIdx: number;
      name: string;
      sheetId: string;
      rid: string;
      path: string | null;
    }

    const origSheets: OrigSheetMeta[] = [];
    let maxSheetId = 0;

    for (let i = 0; i < sheetEls.length; i++) {
      const s = sheetEls[i];
      const sName = s.getAttribute('name') || '';
      const sheetId = s.getAttribute('sheetId') || String(i + 1);
      const rid =
        s.getAttribute('r:id') ||
        s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') ||
        s.getAttribute('id') ||
        '';
      const numId = Number(sheetId) || 0;
      if (numId > maxSheetId) maxSheetId = numId;
      origSheets.push({
        origIdx: i,
        name: sName,
        sheetId,
        rid,
        path: resolveSheetXmlPath(workbookXml, relsXml, sName),
      });
    }

    const appendXmlChild = (xml: string, rootLocalName: string, childXml: string): string => {
      const closeRe = new RegExp(`<\\/(?:[A-Za-z0-9_]+:)?${rootLocalName}>`, 'i');
      if (closeRe.test(xml)) {
        return xml.replace(closeRe, m => `${childXml}${m}`);
      }
      const selfCloseRe = new RegExp(`<((?:[A-Za-z0-9_]+:)?${rootLocalName}\\b[^>]*?)\\/>`, 'i');
      const m = selfCloseRe.exec(xml);
      if (m) {
        const openTagName = m[1].split(/\s+/)[0];
        return xml.replace(selfCloseRe, `<${m[1]}>${childXml}</${openTagName}>`);
      }
      return xml;
    };

    const mainOrig =
      origSheets.find(s => s.name === mainCohortSheetName) ||
      origSheets.find(s => s.name.trim().toLowerCase() === 'main_cohort') ||
      null;
    const mainDirEntry = mainOrig?.path ? byNameLower.get(mainOrig.path.toLowerCase()) : undefined;
    if (!mainOrig || !mainOrig.path || !mainDirEntry) return null;

    const sbuCandidates = origSheets.filter(
      s => s.rid !== mainOrig.rid && s.name.trim().toLowerCase() !== 'dnd' && isSbuSummarySheetName(s.name)
    );
    const sbuOrig =
      sbuCandidates.find(s => s.name.trim().toLowerCase() === 'sbu year summary') ||
      sbuCandidates.find(s => s.name.trim().toLowerCase() === 'sbu wise summary') ||
      sbuCandidates[0] ||
      null;

    const dndOrig =
      origSheets.find(s => s.rid !== mainOrig.rid && s.rid !== sbuOrig?.rid && s.name.trim().toLowerCase() === 'dnd') ||
      null;

    const dndData = buildDndTabData();
    const stylesDirEntry = byNameLower.get('xl/styles.xml');
    const stylesRawBytes = stylesDirEntry ? await readZipDirEntryRawBytes(source, stylesDirEntry) : null;
    const rawStylesText = stylesRawBytes ? dec.decode(stylesRawBytes).replace(/^\uFEFF/, '') : null;
    if (rawStylesText && !/<styleSheet[\s>]/.test(rawStylesText)) return null;
    const stylesManager = createStylesManager(rawStylesText);

    const sstDirEntry = byNameLower.get('xl/sharedstrings.xml');
    let sstValues: string[] = [];
    let emptySstSet = new Set<string>();
    if (sstDirEntry) {
      if (onProgress) onProgress('Reading shared strings dictionary...');
      const parsedSst = await streamParseSstXml(source, sstDirEntry);
      sstValues = parsedSst.sstValues;
      emptySstSet = parsedSst.emptySstSet;
    }

    const allocateNewSheetSlot = () => {
      let sheetNum = 1;
      while (byNameLower.has(`xl/worksheets/sheet${sheetNum}.xml`)) sheetNum++;
      const path = `xl/worksheets/sheet${sheetNum}.xml`;

      let ridNum = 1;
      while (new RegExp(`\\bId\\s*=\\s*["']rId${ridNum}["']`, 'i').test(relsXml)) ridNum++;
      const rid = `rId${ridNum}`;
      maxSheetId += 1;
      const sheetId = String(maxSheetId);
      return { sheetNum, path, rid, sheetId };
    };

    // 1. Stream-patch main_cohort XML without decompressing/holding full XML string in RAM
    if (onProgress) onProgress('Streaming & filtering main_cohort...');
    const patchedMainStream = await streamPatchMainCohortSheetToDeflated(
      source,
      mainDirEntry,
      enrichedRows,
      stylesManager,
      sstValues,
      emptySstSet,
      frac => {
        if (onProgress) onProgress(`Streaming main_cohort (${Math.round(frac * 100)}%)...`);
      }
    );
    if (!patchedMainStream) return null;

    // 2. Build fresh SBU Year Summary after DND removal
    if (onProgress) onProgress('Building SBU Year Summary & Dnd tabs...');
    const replacedEntries = new Map<string, ZipOutItem>();
    replacedEntries.set(mainOrig.path.toLowerCase(), {
      versionMade: 20,
      versionNeed: 20,
      flags: (mainDirEntry.flags & ~0x0008),
      method: patchedMainStream.method,
      modTime: mainDirEntry.modTime,
      modDate: mainDirEntry.modDate,
      crc32: patchedMainStream.crc32,
      usz: patchedMainStream.usz,
      csz: patchedMainStream.csz,
      intAttr: 0,
      extAttr: 0,
      nameBytes: mainDirEntry.nameBytes,
      dataParts: patchedMainStream.compBlobs,
    });

    let sbuSheetId: string;
    let sbuRid: string;
    let sbuPath: string;
    const sbuBytes = buildSbuYearSummarySheetXml(enrichedRows, stylesManager, reportDateLabel);
    const sbuOrigEntry = sbuOrig?.path ? byNameLower.get(sbuOrig.path.toLowerCase()) : undefined;
    if (sbuOrig && sbuOrig.path && sbuOrigEntry) {
      sbuSheetId = sbuOrig.sheetId;
      sbuRid = sbuOrig.rid;
      sbuPath = sbuOrig.path;
      replacedEntries.set(sbuPath.toLowerCase(), await makeZipOutItemFromBytes(sbuPath, sbuBytes, sbuOrigEntry.modTime, sbuOrigEntry.modDate));
      const sbuFileName = sbuPath.split('/').pop() || '';
      if (sbuFileName) {
        const sbuRels = `xl/worksheets/_rels/${sbuFileName}.rels`;
        removedPartPaths.push('/' + sbuRels);
      }
    } else {
      const slot = allocateNewSheetSlot();
      sbuSheetId = slot.sheetId;
      sbuRid = slot.rid;
      sbuPath = slot.path;
      replacedEntries.set(sbuPath.toLowerCase(), await makeZipOutItemFromBytes(sbuPath, sbuBytes));
      relsXml = appendXmlChild(
        relsXml,
        'Relationships',
        `<Relationship Id="${sbuRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${slot.sheetNum}.xml"/>`
      );
      if (!contentTypesXml.toLowerCase().includes('/' + sbuPath.toLowerCase())) {
        contentTypesXml = appendXmlChild(
          contentTypesXml,
          'Types',
          `<Override PartName="/${sbuPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
        );
      }
    }

    // 3. Build or overwrite Dnd tab XML
    const dndBytes = await buildDndSheetXml(
      dndData.headers,
      dndData.dndRows,
      dndData.acqRows,
      dndData.retRows,
      dndData.orderedRows,
      stylesManager.headerXfId,
      stylesManager.intDataXfId
    );
    let dndSheetId: string;
    let dndRid: string;
    let dndPath: string;
    const dndOrigEntry = dndOrig?.path ? byNameLower.get(dndOrig.path.toLowerCase()) : undefined;
    if (dndOrig && dndOrig.path && dndOrigEntry) {
      dndSheetId = dndOrig.sheetId;
      dndRid = dndOrig.rid;
      dndPath = dndOrig.path;
      replacedEntries.set(dndPath.toLowerCase(), await makeZipOutItemFromBytes(dndPath, dndBytes, dndOrigEntry.modTime, dndOrigEntry.modDate));
      const dndFileName = dndPath.split('/').pop() || '';
      if (dndFileName) {
        const dndRels = `xl/worksheets/_rels/${dndFileName}.rels`;
        removedPartPaths.push('/' + dndRels);
      }
    } else {
      const slot = allocateNewSheetSlot();
      dndSheetId = slot.sheetId;
      dndRid = slot.rid;
      dndPath = slot.path;
      replacedEntries.set(dndPath.toLowerCase(), await makeZipOutItemFromBytes(dndPath, dndBytes));
      relsXml = appendXmlChild(
        relsXml,
        'Relationships',
        `<Relationship Id="${dndRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${slot.sheetNum}.xml"/>`
      );
      if (!contentTypesXml.toLowerCase().includes('/' + dndPath.toLowerCase())) {
        contentTypesXml = appendXmlChild(
          contentTypesXml,
          'Types',
          `<Override PartName="/${dndPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
        );
      }
    }

    // Finalize styles.xml AFTER all sheets (including bordered XFs) have been processed
    const finalizedStylesXml = stylesManager.finalize();
    replacedEntries.set(
      'xl/styles.xml',
      await makeZipOutItemFromBytes(
        stylesDirEntry ? stylesDirEntry.name : 'xl/styles.xml',
        enc.encode(finalizedStylesXml),
        stylesDirEntry?.modTime ?? 0,
        stylesDirEntry?.modDate ?? 0x0021
      )
    );

    // Strip all other tabs outside [main_cohort, SBU Year Summary, Dnd]
    const keptRids = new Set([mainOrig.rid, sbuRid, dndRid]);
    const keptPathsLower = new Set([mainOrig.path.toLowerCase(), sbuPath.toLowerCase(), dndPath.toLowerCase()]);
    const oldToNewIdx = new Map<number, number>();
    oldToNewIdx.set(mainOrig.origIdx, 0);

    const droppedNames: string[] = [];
    if (sbuOrig && sbuOrig.name) droppedNames.push(sbuOrig.name);
    if (dndOrig && dndOrig.name) droppedNames.push(dndOrig.name);
    const droppedZipPathsLower = new Set<string>(removedPartPaths.map(p => p.replace(/^\/+/, '').toLowerCase()));

    for (const s of origSheets) {
      if (keptRids.has(s.rid)) continue;
      droppedNames.push(s.name);
      if (s.rid) {
        const escapedRid = s.rid.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        relsXml = relsXml.replace(
          new RegExp(`<Relationship\\b[^>]*\\bId=["']${escapedRid}["'][^>]*?(?:\\/>|>\\s*<\\/Relationship>)`, 'gi'),
          ''
        );
      }
      if (s.path && !keptPathsLower.has(s.path.toLowerCase())) {
        const pLower = s.path.toLowerCase();
        droppedZipPathsLower.add(pLower);
        removedPartPaths.push('/' + s.path.replace(/^\/+/, ''));
        const sheetFileName = s.path.split('/').pop() || '';
        if (sheetFileName) {
          const sheetRelsPath = `xl/worksheets/_rels/${sheetFileName}.rels`;
          droppedZipPathsLower.add(sheetRelsPath.toLowerCase());
          removedPartPaths.push('/' + sheetRelsPath);
        }
      }
    }

    // Remove dangling calcChain, pivotCacheDefinition, slicerCache, and timelineCache relationships from workbook.xml.rels
    relsXml = relsXml
      .replace(/<Relationship\b[^>]*relationships\/calcChain[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '')
      .replace(/<Relationship\b[^>]*Target=["'][^"']*calcChain\.xml["'][^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '')
      .replace(/<Relationship\b[^>]*pivotCacheDefinition[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '')
      .replace(/<Relationship\b[^>]*slicerCache[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '')
      .replace(/<Relationship\b[^>]*timelineCache[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '');

    // Remove dangling thumbnail relationship in _rels/.rels if docProps/thumbnail.* was removed
    const rootRelsDirEntry = byNameLower.get('_rels/.rels');
    if (rootRelsDirEntry && removedPartPaths.some(p => p.toLowerCase().startsWith('/docprops/thumbnail.'))) {
      const rootRelsBytes = await readZipDirEntryRawBytes(source, rootRelsDirEntry);
      if (rootRelsBytes) {
        const cleanedRootRels = dec
          .decode(rootRelsBytes)
          .replace(/^\uFEFF/, '')
          .replace(/<Relationship\b[^>]*relationships\/metadata\/thumbnail[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '');
        replacedEntries.set(
          '_rels/.rels',
          await makeZipOutItemFromBytes(
            rootRelsDirEntry.name,
            enc.encode(cleanedRootRels),
            rootRelsDirEntry.modTime,
            rootRelsDirEntry.modDate
          )
        );
      }
    }

    // Ensure xmlns:r is declared directly on <workbook> since <sheets> uses r:id
    const wbTagMatch = /<([A-Za-z0-9_]+:)?workbook\b([^>]*)>/.exec(workbookXml);
    const wbPfx = wbTagMatch && wbTagMatch[1] ? wbTagMatch[1] : '';
    if (wbTagMatch && !/\bxmlns:r=/.test(wbTagMatch[2])) {
      workbookXml = workbookXml.replace(
        /<(?:[A-Za-z0-9_]+:)?workbook\b/,
        `<${wbPfx}workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
      );
    }

    // Remove dangling <pivotCaches> and slicer/timeline caches from workbook.xml
    workbookXml = workbookXml
      .replace(/<(?:[a-z0-9_]+:)?pivotCaches\b[^>]*\/>|<(?:[a-z0-9_]+:)?pivotCaches\b[^>]*>[\s\S]*?<\/(?:[a-z0-9_]+:)?pivotCaches>/gi, '')
      .replace(/<(?:[a-z0-9_]+:)?slicerCaches\b[^>]*\/>|<(?:[a-z0-9_]+:)?slicerCaches\b[^>]*>[\s\S]*?<\/(?:[a-z0-9_]+:)?slicerCaches>/gi, '')
      .replace(/<(?:[a-z0-9_]+:)?timelineCaches\b[^>]*\/>|<(?:[a-z0-9_]+:)?timelineCaches\b[^>]*>[\s\S]*?<\/(?:[a-z0-9_]+:)?timelineCaches>/gi, '');

    // Enforce exact 3-tab <sheets> order: main_cohort, SBU Year Summary, Dnd
    const exactSheetsXml =
      `<${wbPfx}sheets>` +
      `<${wbPfx}sheet name="main_cohort" sheetId="${mainOrig.sheetId}" r:id="${mainOrig.rid}"/>` +
      `<${wbPfx}sheet name="SBU Year Summary" sheetId="${sbuSheetId}" r:id="${sbuRid}"/>` +
      `<${wbPfx}sheet name="Dnd" sheetId="${dndSheetId}" r:id="${dndRid}"/>` +
      `</${wbPfx}sheets>`;
    workbookXml = workbookXml.replace(/<(?:[A-Za-z0-9_]+:)?sheets\b[^>]*>[\s\S]*?<\/(?:[A-Za-z0-9_]+:)?sheets>/, exactSheetsXml);

    // Reset activeTab="0" so workbook opens cleanly on main_cohort
    workbookXml = workbookXml.replace(/<((?:[A-Za-z0-9_]+:)?workbookView)\b([^>]*?)(?:\/>|><\/(?:[A-Za-z0-9_]+:)?workbookView>)/g, (_, tagName: string, attrs: string) => {
      let next = attrs.replace(/\bactiveTab="\d+"/g, 'activeTab="0"').replace(/\bfirstSheet="\d+"/g, 'firstSheet="0"');
      if (!/\bactiveTab="/.test(next)) next += ' activeTab="0"';
      return `<${tagName}${next}/>`;
    });

    // Clean or remap <definedNames> for removed/reordered sheets
    workbookXml = workbookXml.replace(/<((?:[A-Za-z0-9_]+:)?definedNames)\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?definedNames>/g, (_, dnsTag: string, innerDns: string) => {
      const keptDns: string[] = [];
      const dnRegex = /<((?:[A-Za-z0-9_]+:)?definedName)\b([^>]*)>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?definedName>/g;
      let m: RegExpExecArray | null;
      while ((m = dnRegex.exec(innerDns)) !== null) {
        const dnTag = m[1];
        let attrs = m[2];
        const body = m[3];
        const localMatch = /\blocalSheetId="(\d+)"/.exec(attrs);
        if (localMatch) {
          const oldIdx = Number(localMatch[1]);
          const newIdx = oldToNewIdx.get(oldIdx);
          if (newIdx === undefined) continue;
          attrs = attrs.replace(/\blocalSheetId="\d+"/, `localSheetId="${newIdx}"`);
        }
        const refsDropped = droppedNames.some(dnName => {
          if (!dnName) return false;
          const esc = dnName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
          return new RegExp(`(?:'${esc}'|\\b${esc})!`, 'i').test(body);
        });
        if (refsDropped) continue;
        keptDns.push(`<${dnTag}${attrs}>${body}</${dnTag}>`);
      }
      return keptDns.length > 0 ? `<${dnsTag}>${keptDns.join('')}</${dnsTag}>` : '';
    });

    // Ensure fullCalcOnLoad="1" so SBU Year Summary formulas recalculate automatically on open
    if (/<(?:[A-Za-z0-9_]+:)?calcPr\b[^>]*?(?:\/>|><\/(?:[A-Za-z0-9_]+:)?calcPr>)/.test(workbookXml)) {
      workbookXml = workbookXml.replace(/<((?:[A-Za-z0-9_]+:)?calcPr)\b([^>]*?)(?:\/>|><\/(?:[A-Za-z0-9_]+:)?calcPr>)/, (_, calcTag: string, attrs: string) => {
        if (/\bfullCalcOnLoad="/.test(attrs)) {
          return `<${calcTag}${attrs.replace(/\bfullCalcOnLoad="[^"]*"/, 'fullCalcOnLoad="1"')}/>`;
        }
        return `<${calcTag}${attrs} fullCalcOnLoad="1"/>`;
      });
    } else if (new RegExp(`<${wbPfx}extLst\\b`).test(workbookXml)) {
      workbookXml = workbookXml.replace(new RegExp(`<${wbPfx}extLst\\b`), `<${wbPfx}calcPr fullCalcOnLoad="1"/><${wbPfx}extLst`);
    } else if (workbookXml.includes(`</${wbPfx}workbook>`)) {
      workbookXml = workbookXml.replace(`</${wbPfx}workbook>`, `<${wbPfx}calcPr fullCalcOnLoad="1"/></${wbPfx}workbook>`);
    }

    // Build final ZIP entries, passing untouched parts through without decompression/recompression
    const outItems: ZipOutItem[] = [];
    const emittedPaths = new Set<string>();

    for (const entry of keptDirEntries) {
      const lower = entry.name.toLowerCase();
      if (
        lower === 'xl/workbook.xml' ||
        lower === 'xl/_rels/workbook.xml.rels' ||
        lower === '[content_types].xml'
      ) {
        continue;
      }

      const replaced = replacedEntries.get(lower);
      if (replaced) {
        outItems.push(replaced);
        emittedPaths.add(lower);
        continue;
      }

      if (
        droppedZipPathsLower.has(lower) ||
        lower.startsWith('xl/pivottables/') ||
        lower.startsWith('xl/pivotcache/') ||
        lower.startsWith('xl/slicers/') ||
        lower.startsWith('xl/slicercaches/') ||
        lower.startsWith('xl/timelines/') ||
        lower.startsWith('xl/timelinecaches/')
      ) {
        removedPartPaths.push('/' + entry.name.replace(/^\/+/, ''));
        continue;
      }

      if (lower.startsWith('xl/worksheets/_rels/') && lower.endsWith('.rels')) {
        const relBytes = await readZipDirEntryRawBytes(source, entry);
        if (!relBytes) continue;
        const cleanedRel = dec
          .decode(relBytes)
          .replace(/^\uFEFF/, '')
          .replace(/<Relationship\b[^>]*printerSettings[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '')
          .replace(/<Relationship\b[^>]*pivotTable[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '')
          .replace(/<Relationship\b[^>]*slicer[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '')
          .replace(/<Relationship\b[^>]*timeline[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '')
          .replace(/<Relationship\b[^>]*relationships\/table(?:SingleCells)?["'][^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '');
        if (!/<Relationship\b/i.test(cleanedRel)) {
          removedPartPaths.push('/' + entry.name.replace(/^\/+/, ''));
          continue;
        }
        outItems.push(await makeZipOutItemFromBytes(entry.name, enc.encode(cleanedRel), entry.modTime, entry.modDate));
        emittedPaths.add(lower);
        continue;
      }

      const range = await getZipEntryDataRange(source, entry);
      if (!range) return null;
      const passthroughPart: Blob | Uint8Array =
        source instanceof Blob
          ? source.slice(range.dataStart, range.dataEnd)
          : new Uint8Array(source, range.dataStart, range.dataEnd - range.dataStart);

      outItems.push({
        versionMade: 20,
        versionNeed: 20,
        flags: (entry.flags & ~0x0008),
        method: entry.method,
        modTime: entry.modTime,
        modDate: entry.modDate,
        crc32: entry.crc32,
        usz: entry.usz,
        csz: entry.csz,
        intAttr: 0,
        extAttr: 0,
        nameBytes: entry.nameBytes,
        dataParts: [passthroughPart],
      });
      emittedPaths.add(lower);
    }

    // Add newly allocated entries (e.g., SBU Year Summary, Dnd, styles.xml if absent originally)
    for (const [lower, item] of replacedEntries.entries()) {
      if (!emittedPaths.has(lower)) {
        outItems.push(item);
        emittedPaths.add(lower);
      }
    }

    // Clean removed part overrides from [Content_Types].xml AFTER checking all kept entries
    for (const partPath of removedPartPaths) {
      const escapedPart = partPath.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      contentTypesXml = contentTypesXml.replace(
        new RegExp(`<Override\\b[^>]*\\bPartName="${escapedPart}"[^>]*?(?:\\/>|>\\s*<\\/Override>)`, 'gi'),
        ''
      );
    }

    outItems.push(await makeZipOutItemFromBytes(workbookEntry.name, enc.encode(workbookXml), workbookEntry.modTime, workbookEntry.modDate));
    outItems.push(await makeZipOutItemFromBytes(relsEntry.name, enc.encode(relsXml), relsEntry.modTime, relsEntry.modDate));
    outItems.push(await makeZipOutItemFromBytes(contentTypesEntry.name, enc.encode(contentTypesXml), contentTypesEntry.modTime, contentTypesEntry.modDate));

    if (onProgress) onProgress('Finalizing .xlsx archive...');
    return buildZipBlobFromItems(outItems);
  };

  const recompressWorkbookZip = async (
    wb: XLSX.WorkBook,
    formatMainCohortSheetName?: string,
    enrichedMainCohortRows?: MainCohortEnrichedRow[],
    reportDateLabel = ''
  ): Promise<Uint8Array> => {
    if (typeof CompressionStream === 'undefined') {
      return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true, bookSST: true }));
    }
    try {
      const rawArr = XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: false, bookSST: true });
      const rawEntries = await readZipEntries(rawArr);
      if (!rawEntries) {
        return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true, bookSST: true }));
      }

      const dec = new TextDecoder();
      const enc = new TextEncoder();
      const byNameLower = new Map<string, ZipEntryData>();
      for (const entry of rawEntries) byNameLower.set(entry.name.toLowerCase(), entry);

      const workbookEntry = byNameLower.get('xl/workbook.xml');
      const relsEntry = byNameLower.get('xl/_rels/workbook.xml.rels');
      const stylesEntry = byNameLower.get('xl/styles.xml');
      const sstEntry = byNameLower.get('xl/sharedstrings.xml');

      if (workbookEntry && relsEntry) {
        let workbookXml = dec.decode(workbookEntry.rawData);
        const relsXml = dec.decode(relsEntry.rawData);
        const stylesManager = createStylesManager(stylesEntry ? dec.decode(stylesEntry.rawData) : null);

        if (/<(?:[A-Za-z0-9_]+:)?calcPr\b[^>]*?(?:\/>|><\/(?:[A-Za-z0-9_]+:)?calcPr>)/.test(workbookXml)) {
          workbookXml = workbookXml.replace(/<((?:[A-Za-z0-9_]+:)?calcPr)\b([^>]*?)(?:\/>|><\/(?:[A-Za-z0-9_]+:)?calcPr>)/, (_, calcTag: string, attrs: string) => {
            if (/\bfullCalcOnLoad="/.test(attrs)) {
              return `<${calcTag}${attrs.replace(/\bfullCalcOnLoad="[^"]*"/, 'fullCalcOnLoad="1"')}/>`;
            }
            return `<${calcTag}${attrs} fullCalcOnLoad="1"/>`;
          });
        } else if (workbookXml.includes('</workbook>')) {
          workbookXml = workbookXml.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
        }
        workbookEntry.rawData = enc.encode(workbookXml);
        const sstRawText = sstEntry ? dec.decode(sstEntry.rawData) : null;
        const emptySstSet = sstRawText ? parseEmptySstIndices(sstRawText) : new Set<string>();

        for (const sName of wb.SheetNames) {
          const sPath = resolveSheetXmlPath(workbookXml, relsXml, sName);
          const sEntry = sPath ? byNameLower.get(sPath.toLowerCase()) : undefined;
          if (!sEntry) continue;
          if (formatMainCohortSheetName && sName === formatMainCohortSheetName) {
            if (enrichedMainCohortRows) {
              sEntry.rawData = enc.encode(
                patchMainCohortSheetXml(
                  dec.decode(sEntry.rawData),
                  enrichedMainCohortRows,
                  stylesManager,
                  sstRawText
                )
              );
            } else {
              sEntry.rawData = enc.encode(
                processSbuSummarySheetXml(dec.decode(sEntry.rawData), emptySstSet, stylesManager)
              );
            }
          } else if (isSbuSummarySheetName(sName) && enrichedMainCohortRows) {
            sEntry.rawData = buildSbuYearSummarySheetXml(enrichedMainCohortRows, stylesManager, reportDateLabel);
          } else if (sName.trim().toLowerCase() === 'dnd' && enrichedMainCohortRows) {
            const dndData = buildDndTabData();
            sEntry.rawData = await buildDndSheetXml(
              dndData.headers,
              dndData.dndRows,
              dndData.acqRows,
              dndData.retRows,
              dndData.orderedRows,
              stylesManager.headerXfId,
              stylesManager.intDataXfId
            );
          } else if (isSbuSummarySheetName(sName) || sName.trim().toLowerCase() === 'dnd') {
            sEntry.rawData = enc.encode(
              processSbuSummarySheetXml(dec.decode(sEntry.rawData), emptySstSet, stylesManager)
            );
          }
        }

        if (stylesEntry) stylesEntry.rawData = enc.encode(stylesManager.finalize());
      }

      return await buildZipBytes(rawEntries);
    } catch {
      return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true, bookSST: true }));
    }
  };

  const triggerBlobDownload = (data: Blob | Uint8Array, fileName: string) => {
    const blob =
      data instanceof Blob
        ? data
        : new Blob([new Uint8Array(data)], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  };

  const buildXlsxFromCsvMainCohort = async (
    csvFile: File,
    enrichedRows: MainCohortEnrichedRow[],
    reportDateLabel: string,
    onProgress?: (msg: string) => void
  ): Promise<Blob | null> => {
    if (typeof CompressionStream === 'undefined') return null;

    const stylesManager = createStylesManager(null);
    const enrichedByRowNum = new Map<number, MainCohortEnrichedRow>();
    let keptRowEstimate = 0;
    let explicitHeaderRowIdx: number | null = null;
    for (let i = 0; i < enrichedRows.length; i++) {
      const r = enrichedRows[i];
      enrichedByRowNum.set(r.rowIndex, r);
      if (r.isHeader && explicitHeaderRowIdx === null) explicitHeaderRowIdx = r.rowIndex;
      if (r.isHeader || !(r.aa || r.ab || r.ac || r.ad)) {
        keptRowEstimate++;
      }
    }

    const enc = new TextEncoder();
    const cs = new CompressionStream('deflate-raw');
    const writer = cs.writable.getWriter();
    const reader = cs.readable.getReader();

    const compBlobs: Blob[] = [];
    let pendingCompChunks: Uint8Array[] = [];
    let pendingCompBytes = 0;
    let csz = 0;

    const flushCompPending = () => {
      if (pendingCompChunks.length === 0) return;
      compBlobs.push(new Blob(pendingCompChunks as BlobPart[]));
      pendingCompChunks = [];
      pendingCompBytes = 0;
    };

    const readerPromise = (async () => {
      while (true) {
        const { value, done } = await reader.read();
        if (done) break;
        if (value && value.byteLength > 0) {
          const copy = new Uint8Array(value.byteLength);
          copy.set(value);
          pendingCompChunks.push(copy);
          pendingCompBytes += copy.byteLength;
          csz += copy.byteLength;
          if (pendingCompBytes >= 2 * 1024 * 1024) {
            flushCompPending();
          }
        }
      }
      flushCompPending();
    })();

    let crc = 0xffffffff;
    let usz = 0;
    const writeTextToDeflate = async (text: string) => {
      if (!text) return;
      const bytes = enc.encode(text);
      crc = updateCrc32(crc, bytes);
      usz += bytes.byteLength;
      const SLICE = 524288;
      for (let off = 0; off < bytes.byteLength; off += SLICE) {
        const sub = bytes.subarray(off, Math.min(off + SLICE, bytes.byteLength));
        const copy = new Uint8Array(sub.byteLength);
        copy.set(sub);
        await writer.ready;
        await writer.write(copy);
      }
    };

    const excludedColIndices = new Set<number>();
    let headerMaxCol = 0;
    let outRowNum = 0;
    let outRowBuf = '';
    let maxColSeen = 0;

    try {
      const sheetPrefix =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:Z${Math.max(keptRowEstimate, 1)}"/>` +
        '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>' +
        '<selection pane="bottomRight" activeCell="B2" sqref="B2"/></sheetView></sheetViews>' +
        '<cols><col min="1" max="1" width="18" customWidth="1"/></cols>' +
        '<sheetData>';

      await writeTextToDeflate(sheetPrefix);

      const ok = await streamCsvRows(
        csvFile,
        async (rowIndex, fields) => {
          const enriched = enrichedByRowNum.get(rowIndex);
          const isRowHeader = explicitHeaderRowIdx !== null ? rowIndex === explicitHeaderRowIdx : rowIndex === 0;
          const hasDnd = Boolean(!isRowHeader && enriched && (enriched.aa || enriched.ab || enriched.ac || enriched.ad));
          if (hasDnd) return;

          const keptCells = new Map<number, string>();
          let rowMaxCol = headerMaxCol;
          let rowHasAnyData = false;

          for (let c = 0; c < fields.length; c++) {
            const val = (fields[c] ?? '').trim();
            if (!val) continue;
            if (isRowHeader) {
              if (isUnnecessaryMainCohortColHeader(val)) {
                excludedColIndices.add(c);
                continue;
              }
              if (c > headerMaxCol) headerMaxCol = c;
            } else if (excludedColIndices.has(c)) {
              continue;
            }
            rowHasAnyData = true;
            keptCells.set(c, val);
            if (c > rowMaxCol) rowMaxCol = c;
          }

          if (!isRowHeader && !rowHasAnyData) return;

          outRowNum += 1;
          const fillEndCol = Math.max(headerMaxCol, rowMaxCol);
          if (fillEndCol > maxColSeen) maxColSeen = fillEndCol;

          const blankXf = isRowHeader ? stylesManager.headerXfId : stylesManager.lookupCellXfId;
          const dataBorderXf = stylesManager.getBorderedXf(0, false);
          const intBorderXf = stylesManager.getBorderedXf(0, true);

          const rowParts: string[] = [];
          for (let c = 0; c <= fillEndCol; c++) {
            if (excludedColIndices.has(c)) continue;
            const colLetter = indexToColLetters(c);
            const val = keptCells.get(c);
            if (val === undefined) {
              rowParts.push(`<c r="${colLetter}${outRowNum}" s="${blankXf}"/>`);
            } else if (isRowHeader) {
              rowParts.push(`<c r="${colLetter}${outRowNum}" t="inlineStr" s="${stylesManager.headerXfId}"><is><t>${escapeXmlText(val)}</t></is></c>`);
            } else if (c === 0 && /^(0|[1-9]\d{0,14})$/.test(val)) {
              rowParts.push(`<c r="${colLetter}${outRowNum}" s="${intBorderXf}"><v>${val}</v></c>`);
            } else if (c > 0 && /^-?(0|[1-9]\d{0,11})(\.\d+)?$/.test(val)) {
              rowParts.push(`<c r="${colLetter}${outRowNum}" s="${dataBorderXf}"><v>${val}</v></c>`);
            } else {
              rowParts.push(`<c r="${colLetter}${outRowNum}" t="inlineStr" s="${dataBorderXf}"><is><t>${escapeXmlText(val)}</t></is></c>`);
            }
          }

          outRowBuf += `<row r="${outRowNum}">${rowParts.join('')}</row>`;
          if (outRowBuf.length >= 262144) {
            await writeTextToDeflate(outRowBuf);
            outRowBuf = '';
          }
        },
        frac => {
          if (onProgress) onProgress(`Converting CSV to main_cohort (${Math.round(frac * 100)}%)...`);
        }
      );

      if (!ok) {
        try { await writer.abort(); } catch { /* ignore */ }
        await readerPromise.catch(() => {});
        return null;
      }

      if (outRowBuf) {
        await writeTextToDeflate(outRowBuf);
        outRowBuf = '';
      }
      await writeTextToDeflate('</sheetData></worksheet>');
      await writer.close();
      await readerPromise;

      const sbuBytes = buildSbuYearSummarySheetXml(enrichedRows, stylesManager, reportDateLabel);
      const dndData = buildDndTabData();
      const dndBytes = await buildDndSheetXml(
        dndData.headers,
        dndData.dndRows,
        dndData.acqRows,
        dndData.retRows,
        dndData.orderedRows,
        stylesManager.headerXfId,
        stylesManager.intDataXfId
      );
      const stylesBytes = enc.encode(stylesManager.finalize());

      const contentTypesBytes = enc.encode(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Default Extension="xml" ContentType="application/xml"/>' +
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
          '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
          '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
          '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
          '</Types>'
      );
      const rootRelsBytes = enc.encode(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
          '</Relationships>'
      );
      const wbRelsBytes = enc.encode(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
          '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>' +
          '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
          '</Relationships>'
      );
      const wbXmlBytes = enc.encode(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
          '<bookViews><workbookView activeTab="0" xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12300"/></bookViews>' +
          '<sheets>' +
          '<sheet name="main_cohort" sheetId="1" r:id="rId1"/>' +
          '<sheet name="SBU Year Summary" sheetId="2" r:id="rId2"/>' +
          '<sheet name="Dnd" sheetId="3" r:id="rId3"/>' +
          '</sheets>' +
          '<calcPr fullCalcOnLoad="1"/>' +
          '</workbook>'
      );

      const mainItem: ZipOutItem = {
        versionMade: 20,
        versionNeed: 20,
        flags: 0,
        method: 8,
        modTime: 0,
        modDate: 0x0021,
        crc32: (crc ^ 0xffffffff) >>> 0,
        usz,
        csz,
        intAttr: 0,
        extAttr: 0,
        nameBytes: enc.encode('xl/worksheets/sheet1.xml'),
        dataParts: compBlobs,
      };

      const items: ZipOutItem[] = [
        await makeZipOutItemFromBytes('[Content_Types].xml', contentTypesBytes),
        await makeZipOutItemFromBytes('_rels/.rels', rootRelsBytes),
        await makeZipOutItemFromBytes('xl/_rels/workbook.xml.rels', wbRelsBytes),
        await makeZipOutItemFromBytes('xl/workbook.xml', wbXmlBytes),
        await makeZipOutItemFromBytes('xl/styles.xml', stylesBytes),
        mainItem,
        await makeZipOutItemFromBytes('xl/worksheets/sheet2.xml', sbuBytes),
        await makeZipOutItemFromBytes('xl/worksheets/sheet3.xml', dndBytes),
      ];

      if (onProgress) onProgress('Finalizing .xlsx archive...');
      return buildZipBlobFromItems(items);
    } catch {
      try { await writer.abort(); } catch { /* ignore */ }
      await readerPromise.catch(() => {});
      return null;
    }
  };

  const exportSingleMainCohortFile = async (target: {
    file: StoredFile;
    enrichedRows: MainCohortEnrichedRow[];
    reportDateLabel: string;
  }) => {
    const { file, enrichedRows, reportDateLabel } = target;
    const sheetName = file.mainCohortSheetName!;
    const exportFileName = file.fileName.toLowerCase().endsWith('.xlsx')
      ? file.fileName
      : `${file.fileName.replace(/\.[^/.]+$/, '')}.xlsx`;

    if (file.fileName.toLowerCase().endsWith('.csv') && file.mainCohortFileObj) {
      const csvXlsxBlob = await buildXlsxFromCsvMainCohort(
        file.mainCohortFileObj,
        enrichedRows,
        reportDateLabel,
        msg => setLoadingProgress(`${file.fileName}: ${msg}`)
      );
      if (csvXlsxBlob) {
        triggerBlobDownload(csvXlsxBlob, exportFileName);
        return;
      }
    }

    const zipSource: ZipSource | undefined = file.mainCohortFileObj ?? file.mainCohortBuffer;
    if (!zipSource) {
      throw new Error(`Source file data missing for "${file.fileName}". Please re-upload the file.`);
    }

    if (!file.fileName.toLowerCase().endsWith('.csv')) {
      const patchedBlob = await patchMainCohortZipDirectly(
        zipSource,
        sheetName,
        enrichedRows,
        reportDateLabel,
        msg => setLoadingProgress(`${file.fileName}: ${msg}`)
      );
      if (patchedBlob) {
        triggerBlobDownload(patchedBlob, exportFileName);
        return;
      }
    }

    // Fallback for legacy .xls or browsers without CompressionStream/DecompressionStream
    const fallbackBuf = file.mainCohortBuffer ?? (file.mainCohortFileObj ? await file.mainCohortFileObj.arrayBuffer() : null);
    if (!fallbackBuf) {
      throw new Error(`Unable to read "${file.fileName}".`);
    }
    const wb = readWorkbookSafely(fallbackBuf, true);
    const resolvedSheetName = wb.Sheets[sheetName]?.['!ref'] ? sheetName : wb.SheetNames[0];
    const ws = resolvedSheetName ? wb.Sheets[resolvedSheetName] : undefined;
    if (!ws || !ws['!ref']) {
      throw new Error(`Sheet "${sheetName}" not found in workbook.`);
    }

    const currentRange = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    let maxRow = currentRange.e.r;

    const removedRowIndices = new Set<number>();
    for (let i = 0; i < enrichedRows.length; i++) {
      const row = enrichedRows[i];
      if (row.rowIndex > maxRow) maxRow = row.rowIndex;
      if (!row.isHeader && (row.aa || row.ab || row.ac || row.ad)) {
        removedRowIndices.add(row.rowIndex);
        continue;
      }

      const colAAddr = XLSX.utils.encode_cell({ r: row.rowIndex, c: 0 });
      const colACell = ws[colAAddr] as XLSX.CellObject | undefined;
      if (colACell && colACell.t === 'n' && typeof colACell.v === 'number' && Number.isInteger(colACell.v)) {
        if (!colACell.z || colACell.z === 'General') {
          colACell.z = '0';
        }
      }
    }

    // Remove any pre-existing unnecessary DND lookup columns from main_cohort if present
    const headerRowForDrop = enrichedRows.find(r => r.isHeader)?.rowIndex ?? currentRange.s.r;
    const dropCols = new Set<number>();
    for (let c = currentRange.s.c; c <= currentRange.e.c; c++) {
      const hdrCell = ws[XLSX.utils.encode_cell({ r: headerRowForDrop, c })] as XLSX.CellObject | undefined;
      const hdrVal = extractExactCellText(hdrCell);
      if (hdrVal && isUnnecessaryMainCohortColHeader(hdrVal)) {
        dropCols.add(c);
      }
    }
    if (dropCols.size > 0 || removedRowIndices.size > 0) {
      let writeR = currentRange.s.r;
      const keptCells: Array<[string, XLSX.CellObject]> = [];
      for (let r = currentRange.s.r; r <= maxRow; r++) {
        if (removedRowIndices.has(r)) {
          for (let c = currentRange.s.c; c <= currentRange.e.c; c++) {
            delete ws[XLSX.utils.encode_cell({ r, c })];
          }
          continue;
        }
        for (let c = currentRange.s.c; c <= currentRange.e.c; c++) {
          const oldAddr = XLSX.utils.encode_cell({ r, c });
          const cell = ws[oldAddr] as XLSX.CellObject | undefined;
          delete ws[oldAddr];
          if (cell && !dropCols.has(c)) {
            keptCells.push([XLSX.utils.encode_cell({ r: writeR, c }), cell]);
          }
        }
        writeR++;
      }
      for (let i = 0; i < keptCells.length; i++) {
        ws[keptCells[i][0]] = keptCells[i][1];
      }
      while (currentRange.e.c > currentRange.s.c && dropCols.has(currentRange.e.c)) {
        currentRange.e.c--;
      }
      maxRow = Math.max(currentRange.s.r, writeR - 1);
    }

    currentRange.e.r = maxRow;
    ws['!ref'] = XLSX.utils.encode_range(currentRange);

    const colCount = currentRange.e.c + 1;
    ws['!cols'] = Array.from({ length: colCount }, () => ({ wch: 18 }));

    const s = computeSbuYearSummaryData(enrichedRows);
    const dateHeaderText = `Report Date: ${reportDateLabel}`;
    const sub2226Label = `${s.sub2226.toLocaleString('en-US')}\n(${s.pct2226}%)`;
    const sub1721Label = `${s.sub1721.toLocaleString('en-US')}\n(${s.pct1721}%)`;
    const sbuAoa: any[][] = [
      [dateHeaderText],
      [],
      ['Last_Served_Year', 'Cohort', 'Ratio', 'Subtotal', 'Female', 'Second_Main_SBU', 'Third_Main_SBU', 'Fourth_Main_SBU'],
      ...s.yearRows.map(yr => [
        yr.year,
        yr.cohort,
        s.totalCohort > 0 ? Number((yr.cohort / s.totalCohort).toFixed(4)) : 0,
        yr.year === 2026 ? sub2226Label : yr.year === 2021 ? sub1721Label : undefined,
        yr.female,
        yr.secondSbu,
        yr.thirdSbu,
        yr.fourthSbu,
      ]),
      ['Total', s.totalCohort, s.totalCohort > 0 ? 1 : 0, undefined, s.totalFemale, s.totalSecondSbu, s.totalThirdSbu, s.totalFourthSbu],
      [],
      ['CLM_Mapping', '2017 - 2021', '2022 - 2026', 'Total'],
      ...s.clmRows.map(clm => [clm.label, clm.y1721, clm.y2226, clm.y1721 + clm.y2226]),
      ['Total', s.clmTotal1721, s.clmTotal2226, s.clmGrandTotal],
    ];
    const sbuWs = XLSX.utils.aoa_to_sheet(sbuAoa);
    sbuWs['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 7 } },
      { s: { r: 3, c: 3 }, e: { r: 7, c: 3 } },
      { s: { r: 8, c: 3 }, e: { r: 12, c: 3 } },
    ];
    sbuWs['!cols'] = computeSbuYearSummaryColWidths(s, dateHeaderText).map(wch => ({ wch }));
    (sbuWs as any)['!views'] = [{ showGridLines: false }];

    const dndData = buildDndTabData();
    const maxDndRows = Math.max(
      dndData.dndRows.length,
      dndData.acqRows.length,
      dndData.retRows.length,
      dndData.orderedRows.length
    );
    const toNumOrStr = (val: string): number | string => {
      const trimmed = val.trim();
      if (/^(0|[1-9]\d{0,14})$/.test(trimmed)) {
        const num = Number(trimmed);
        if (Number.isSafeInteger(num)) return num;
      }
      return trimmed;
    };
    const dndAoa: any[][] = [dndData.headers];
    for (let i = 0; i < maxDndRows; i++) {
      dndAoa.push([
        dndData.dndRows[i] ? toNumOrStr(dndData.dndRows[i].msisdn) : undefined,
        dndData.acqRows[i] ? toNumOrStr(dndData.acqRows[i].msisdn) : undefined,
        dndData.retRows[i] ? toNumOrStr(dndData.retRows[i].msisdn) : undefined,
        dndData.orderedRows[i] ? toNumOrStr(dndData.orderedRows[i].msisdn) : undefined,
      ]);
    }
    const dndWs = XLSX.utils.aoa_to_sheet(dndAoa);
    dndWs['!cols'] = [{ wch: 18 }, { wch: 24 }, { wch: 24 }, { wch: 18 }];

    // Enforce exact 3 tabs: main_cohort, SBU Year Summary, Dnd and clean stale workbook metadata
    wb.SheetNames = ['main_cohort', 'SBU Year Summary', 'Dnd'];
    wb.Sheets = {
      main_cohort: ws,
      'SBU Year Summary': sbuWs,
      Dnd: dndWs,
    };
    if (wb.Workbook) {
      wb.Workbook.Sheets = wb.SheetNames.map(name => ({ name, Hidden: 0 }));
      delete wb.Workbook.Names;
    }

    setLoadingProgress(`Applying formatting & compressing ${exportFileName}...`);
    const xlsxBytes = await recompressWorkbookZip(wb, 'main_cohort', enrichedRows, reportDateLabel);
    triggerBlobDownload(xlsxBytes, exportFileName);
  };

  const downloadMainCohortExcel = (targetIndex?: number) => {
    setNoticeMsg(null);
    setErrorMsg(null);

    const validItems = mainCohortPerFile.filter(
      item => (item.file.mainCohortFileObj || item.file.mainCohortBuffer) && item.file.mainCohortSheetName
    );
    if (validItems.length === 0) {
      setNoticeMsg({
        type: 'warning',
        text: 'Please upload a Lead Raw Excel file containing a "main_cohort" tab first.'
      });
      return;
    }

    const targets =
      targetIndex !== undefined
        ? (validItems[targetIndex] ? [validItems[targetIndex]] : [validItems[0]])
        : validItems;

    setIsLoading(true);
    setLoadingProgress(
      targets.length > 1
        ? `Enriching ${targets.length} Lead Raw files (main_cohort, SBU Year Summary & Dnd)...`
        : `Enriching ${targets[0].file.fileName} (main_cohort, SBU Year Summary & Dnd)...`
    );
    setTimeout(async () => {
      try {
        for (let i = 0; i < targets.length; i++) {
          setLoadingProgress(
            targets.length > 1
              ? `Exporting ${i + 1} of ${targets.length}: ${targets[i].file.fileName}...`
              : `Enriching ${targets[i].file.fileName} (main_cohort, SBU Year Summary & Dnd)...`
          );
          await exportSingleMainCohortFile(targets[i]);
          if (i < targets.length - 1) {
            await new Promise<void>(r => setTimeout(r, 250));
          }
        }
      } catch (err: any) {
        setErrorMsg('Main Cohort export failed: ' + err.message);
      } finally {
        setIsLoading(false);
        setLoadingProgress('');
      }
    }, 20);
  };

  const downloadFinalExcel = () => {
    setNoticeMsg(null);
    setErrorMsg(null);

    if (visibleMainRows.length === 0 && filteredCohortRows.length === 0) {
      setNoticeMsg({
        type: 'warning',
        text: 'No matching records found in Master Priority List or Filtered Call Details. Nothing exported.'
      });
      return;
    }

    setIsLoading(true);
    setLoadingProgress('Generating compact filtered Excel file...');
    setTimeout(async () => {
      try {
        const { headers, dndRows, acqRows, retRows, orderedRows } = buildDndTabData();
        const xlsxBytes = await buildFastXlsxBytes(headers, dndRows, acqRows, retRows, orderedRows);
        triggerBlobDownload(xlsxBytes, `TS_Cohort_Export_${todayYMD}.xlsx`);
      } catch (err: any) {
        setErrorMsg('Export failed: ' + err.message);
      } finally {
        setIsLoading(false);
        setLoadingProgress('');
      }
    }, 20);
  };

  const acquisitionSegments = cohortSegments.filter(s => s.group === 'Acquisition');
  const retentionSegments = cohortSegments.filter(s => s.group === 'Retention');

  const uploadedBySlot = useMemo(() => {
    const grouped: Record<UploadSlot, Array<[string, StoredFile]>> = {
      lead: [],
      acq: [],
      dnd: [],
      call: [],
    };
    uploadedFilesMap.forEach((stored, key) => {
      const slot: UploadSlot =
        stored.uploadSlot ??
        (stored.isMainCohort ? 'lead' : stored.isAcquisitionLead ? 'acq' : stored.isCohort ? 'call' : 'dnd');
      grouped[slot].push([key, stored]);
    });
    return grouped;
  }, [uploadedFilesMap]);

  const stepsMeta = [
    { step: 1 as const, label: 'Import Data' },
    { step: 2 as const, label: 'DND & Exclude Call Details' },
  ];

  const selectedFolderBadgeName = folderScanMeta
    ? (cachedFolderRootName || extractFileNameFromPath(pathConfig.baseFolder))
    : '';

  const mainCohortSpecItem = segmentValidation.localItems[0];

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans flex flex-col">
      {/* Hidden File Inputs (mounted globally for Path Settings & Browse buttons) */}
      <input
        type="file"
        ref={folderInputRef}
        onChange={handleFolderSelected}
        multiple
        {...({ webkitdirectory: '', directory: '' } as React.InputHTMLAttributes<HTMLInputElement>)}
        className="hidden"
      />
      <input
        type="file"
        ref={rowBrowseInputRef}
        onChange={handleRowBrowseSelected}
        accept=".xlsx,.csv"
        className="hidden"
      />
      <input
        type="file"
        ref={leadInputRef}
        onChange={handleSlotFilesSelected('lead')}
        multiple
        accept=".xlsx,.csv"
        className="hidden"
      />
      <input
        type="file"
        ref={dndInputRef}
        onChange={handleSlotFilesSelected('dnd')}
        multiple
        accept=".xlsx,.csv"
        className="hidden"
      />
      <input
        type="file"
        ref={callInputRef}
        onChange={handleSlotFilesSelected('call')}
        multiple
        accept=".xlsx,.csv"
        className="hidden"
      />

      {/* Top Header: Title (left) + 3-dot Path Settings (far right), followed by Page 1 / Page 2 / Page 3 tabs */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30">
        <div className="w-full px-4 sm:px-6 lg:px-8 py-2.5 flex items-center justify-between gap-4">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-blue-600 flex items-center justify-center text-white shrink-0">
              <FileSpreadsheet className="w-4 h-4" />
            </div>
            <h1 className="text-base font-bold text-slate-900 whitespace-nowrap truncate">Telesales Lead Check</h1>
          </div>

          <button
            type="button"
            onClick={() => {
              setModalSegmentFocus('all');
              setMappingModalTab('segments');
              setShowMappingModal(true);
            }}
            className="ml-auto inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold whitespace-nowrap shrink-0 transition"
            title="Settings"
            aria-label="Settings"
          >
            <MoreVertical className="w-4 h-4 text-slate-600" />
            <span className="hidden sm:inline">Settings</span>
          </button>
        </div>

        {/* Page Navigation Bar */}
        <div className="w-full px-4 sm:px-6 lg:px-8 py-2 bg-slate-50/80 border-t border-slate-200/80">
          <nav aria-label="Workflow pages" className="inline-flex items-center gap-1.5 bg-slate-100 p-1 rounded-lg border border-slate-200 overflow-x-auto max-w-full">
            {stepsMeta.map((tab) => {
              const isActive = activeStep === tab.step;
              return (
                <button
                  key={tab.step}
                  type="button"
                  onClick={() => setActiveStep(tab.step)}
                  aria-current={isActive ? 'page' : undefined}
                  className={`px-3.5 py-1.5 rounded-md text-xs font-semibold whitespace-nowrap shrink-0 transition ${
                    isActive
                      ? 'bg-blue-600 text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-white'
                  }`}
                >
                  {tab.label}
                </button>
              );
            })}
          </nav>
        </div>
      </header>

      {/* Loading Overlay */}
      {isLoading && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 flex flex-col items-center justify-center p-4">
          <div className="bg-white text-slate-900 rounded-2xl shadow-2xl border border-slate-200 p-5 w-full max-w-md space-y-3">
            <div className="flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 min-w-0">
                <Loader2 className="w-5 h-5 animate-spin text-blue-600 shrink-0" />
                <p className="text-sm font-semibold text-slate-800 truncate">
                  {loadingProgress || 'Processing...'}
                </p>
              </div>
              {uploadProgress !== null && (
                <span className="text-sm font-bold text-blue-600 tabular-nums shrink-0">
                  {uploadProgress}%
                </span>
              )}
            </div>
            {uploadProgress !== null && (
              <div className="w-full h-2.5 bg-slate-100 rounded-full overflow-hidden border border-slate-200/70">
                <div
                  className="h-full bg-blue-600 transition-all duration-150 ease-out rounded-full"
                  style={{ width: `${uploadProgress}%` }}
                />
              </div>
            )}
          </div>
        </div>
      )}

      {/* Main Content */}
      <main className="w-full px-4 sm:px-6 lg:px-8 py-5 flex-1 space-y-4">
        {noticeMsg && (
          <div className={`px-4 py-3 rounded-xl border text-sm flex items-center justify-between gap-3 ${
            noticeMsg.type === 'warning'
              ? 'bg-amber-50 border-amber-200 text-amber-800'
              : noticeMsg.type === 'success'
                ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                : 'bg-blue-50 border-blue-200 text-blue-800'
          }`}>
            <div className="flex items-center gap-2.5">
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span className="font-medium">{noticeMsg.text}</span>
            </div>
            <button onClick={() => setNoticeMsg(null)} className="p-1 hover:bg-black/5 rounded" aria-label="Dismiss">
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {errorMsg && (
          <div className="px-4 py-3 bg-rose-50 border border-rose-200 rounded-xl text-rose-700 text-sm flex items-center justify-between gap-2.5">
            <div className="flex items-center gap-2.5">
              <AlertCircle className="w-4 h-4 shrink-0 text-rose-500" />
              <span>{errorMsg}</span>
            </div>
            <button onClick={() => setErrorMsg(null)} className="p-1 hover:bg-black/5 rounded" aria-label="Dismiss error">
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {/* Import Data */}
        {activeStep === 1 && (
          <div className="space-y-4">
            {/* Page 1 Action Bar: Select Folder, Counter (0 out of 15 · 1 Auto), Process */}
            <div className="bg-white rounded-xl border border-slate-200 px-4 py-3 flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-2.5 min-w-0">
                {selectedFolderBadgeName ? (
                  <span
                    className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs font-semibold whitespace-nowrap shrink-0"
                    title={pathConfig.baseFolder}
                  >
                    <FolderOpen className="w-3.5 h-3.5 text-emerald-600" />
                    <span>{selectedFolderBadgeName}</span>
                  </span>
                ) : null}

                {!selectedFolderBadgeName && (
                  <span className="text-xs text-slate-500">
                    Select your base folder to auto-match local files across all 3 segments, then click Process.
                  </span>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={handleSelectBaseFolder}
                  disabled={isLoadingFromPath !== null || isQueueProcessing}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold whitespace-nowrap shrink-0 transition disabled:opacity-50"
                >
                  {isLoadingFromPath === 'base' ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin text-blue-600" />
                  ) : (
                    <FolderOpen className="w-3.5 h-3.5 text-slate-500" />
                  )}
                  <span>Select Folder</span>
                </button>

                <span className="inline-flex items-center px-2.5 py-1.5 rounded-lg bg-slate-100 border border-slate-200 text-slate-700 text-xs font-semibold tabular-nums whitespace-nowrap shrink-0">
                  {segmentValidation.foundLocalCount} out of {segmentValidation.totalLocalCount} · 1 Auto
                </span>

                <button
                  type="button"
                  onClick={runUnifiedProcess}
                  disabled={isQueueProcessing || isLoading || unifiedQueueItems.length === 0}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 disabled:bg-blue-300 text-white text-xs font-semibold whitespace-nowrap shrink-0 transition shadow-xs"
                >
                  {isQueueProcessing ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Play className="w-3.5 h-3.5 fill-current" />
                  )}
                  <span>{isQueueProcessing ? 'Processing...' : 'Process'}</span>
                </button>

                {isQueueProcessing && (
                  <button
                    type="button"
                    onClick={handleCancelUnifiedProcess}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold whitespace-nowrap shrink-0 transition shadow-xs"
                  >
                    <X className="w-3.5 h-3.5" />
                    <span>Cancel</span>
                  </button>
                )}
              </div>
            </div>

            {/* Segment Readiness Pills Row */}
            <div className="flex flex-wrap items-center gap-2">
              {SEGMENT_GROUP_META.map((group) => {
                const counts = segmentValidation.readinessBySegment[group.id];
                const allReady = counts.ready >= counts.total;
                return (
                  <button
                    key={group.id}
                    type="button"
                    onClick={() => {
                      setModalSegmentFocus(group.id);
                      setMappingModalTab('segments');
                      setShowMappingModal(true);
                    }}
                    className={`inline-flex items-center gap-2 px-3 py-1.5 rounded-lg border text-xs font-semibold transition whitespace-nowrap shrink-0 ${
                      allReady
                        ? 'bg-white border-emerald-200 hover:border-emerald-300 text-slate-800'
                        : 'bg-white border-slate-200 hover:border-blue-300 text-slate-700'
                    }`}
                    title={`Configure ${group.modalTitle} in Settings`}
                  >
                    <span>{group.pillTitle} · <span className="tabular-nums">{counts.total}</span></span>
                    <span className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
                      counts.ready > 0
                        ? 'bg-emerald-50 text-emerald-700 border border-emerald-200/80'
                        : 'bg-slate-100 text-slate-500'
                    }`}>
                      {counts.ready} ready
                    </span>
                  </button>
                );
              })}
            </div>

            {/* Main Cohort Target Date = Input date {file name} */}
            <div className="bg-white rounded-xl border border-slate-200 px-4 py-3 flex flex-wrap items-center gap-3">
              <label htmlFor="main-cohort-target-date" className="text-xs font-bold text-slate-800 whitespace-nowrap">
                Main Cohort Target Date =
              </label>
              <input
                id="main-cohort-target-date"
                type="date"
                value={pathConfig.targetDateYMD}
                onChange={(e) => handleTargetDateChange(e.target.value)}
                className="px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-medium bg-white text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500"
              />
              <span className="px-3 py-1.5 rounded-lg border border-slate-200 bg-slate-50 text-xs font-mono font-medium text-slate-700">
                {mainCohortSpecItem.spec.getFileName(pathConfig.targetDateYMD)}
              </span>
            </div>

            {/* Queue Table: File Name | Size | Process & Ratio | Preview */}
            <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
              {activeProcessBanner && (
                <div className="px-4 sm:px-5 py-3 bg-blue-50/80 border-b border-blue-200 space-y-2">
                  <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                    <div className="flex items-center gap-2 min-w-0">
                      {activeProcessBanner.isRunning ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin text-blue-600 shrink-0" />
                      ) : activeProcessBanner.stageText === 'Cancelled' ? (
                        <AlertCircle className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                      ) : (
                        <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                      )}
                      <span className="font-semibold text-slate-900 truncate">
                        {activeProcessBanner.isRunning
                          ? `Processing: ${activeProcessBanner.activeLabel} — ${activeProcessBanner.stageText}`
                          : `${activeProcessBanner.stageText}: ${activeProcessBanner.activeLabel}`}{' '}
                        <span className="tabular-nums text-slate-600">
                          ({activeProcessBanner.completedCount}/{activeProcessBanner.totalCount})
                        </span>
                      </span>
                    </div>
                    <div className="flex items-center gap-2.5 shrink-0">
                      <span className="font-bold text-blue-700 tabular-nums">
                        {activeProcessBanner.overallPct.toFixed(1)}% · {(activeProcessBanner.elapsedMs / 1000).toFixed(1)}s
                      </span>
                      {activeProcessBanner.isRunning && (
                        <button
                          type="button"
                          onClick={handleCancelUnifiedProcess}
                          className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-rose-600 hover:bg-rose-700 text-white text-[11px] font-semibold transition"
                        >
                          <X className="w-3 h-3" />
                          <span>Cancel</span>
                        </button>
                      )}
                    </div>
                  </div>
                  <div className="w-full h-2 bg-white rounded-full overflow-hidden border border-blue-200">
                    <div
                      className={`h-full transition-none rounded-full ${
                        activeProcessBanner.stageText === 'Cancelled'
                          ? 'bg-amber-500'
                          : !activeProcessBanner.isRunning && activeProcessBanner.overallPct >= 100
                            ? 'bg-emerald-500'
                            : 'bg-blue-600'
                      }`}
                      style={{ width: `${Math.min(100, Math.max(0, activeProcessBanner.overallPct))}%` }}
                    />
                  </div>
                </div>
              )}

              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                      <th className="px-4 sm:px-5 py-2.5">File Name</th>
                      <th className="px-4 py-2.5 w-32">Size</th>
                      <th className="px-4 py-2.5 w-64">Process &amp; Ratio</th>
                      <th className="px-4 sm:px-5 py-2.5 w-28 text-right">Preview</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-xs">
                    {unifiedQueueItems.map((item) => {
                      const stored = uploadedFilesMap.get(item.fileName.toLowerCase());
                      const rowProg = queueProgressMap[item.id];
                      const isDone = rowProg ? rowProg.status === 'done' : Boolean(stored);
                      const isErr = rowProg?.status === 'error';
                      const isCancelled = rowProg?.status === 'cancelled';
                      const totalRatio = rowProg?.totalRatio ?? getQueueItemTotalRatio(item);
                      const pct = rowProg ? rowProg.pct : stored ? 100 : 0;
                      const doneRatio = rowProg ? rowProg.doneRatio : stored ? totalRatio : 0;
                      const canPreview = Boolean(stored || (item.kind === 'auto_gsheet' && item.file && isDone));

                      return (
                        <tr key={item.id} className="hover:bg-slate-50/80 transition">
                          <td className="px-4 sm:px-5 py-3">
                            <div className="flex flex-wrap items-center gap-2">
                              <span className="font-semibold text-slate-900">{item.displayName}</span>
                              {item.isAutoSource && (
                                <span className="px-1.5 py-0.5 rounded bg-blue-50 border border-blue-200 text-blue-700 text-[10px] font-semibold">
                                  Auto Google Sheet
                                </span>
                              )}
                              <span className="px-1.5 py-0.5 rounded bg-slate-100 border border-slate-200 text-slate-600 font-mono text-[10px] font-semibold">
                                {item.typeTag}
                              </span>
                              <span className="px-1.5 py-0.5 rounded bg-slate-50 border border-slate-200 text-slate-500 text-[10px] font-medium">
                                {item.segmentLabel}
                              </span>
                            </div>
                          </td>
                          <td className="px-4 py-3 text-slate-600 font-medium tabular-nums whitespace-nowrap">
                            {item.sizeLabel}
                          </td>
                          <td className="px-4 py-3">
                            <div className="flex items-center gap-2.5">
                              <div className="flex-1 h-2 bg-slate-100 rounded-full overflow-hidden border border-slate-200/70 min-w-[90px]">
                                <div
                                  className={`h-full transition-none rounded-full ${
                                    isErr ? 'bg-rose-500' : isCancelled ? 'bg-amber-500' : isDone ? 'bg-emerald-500' : 'bg-blue-600'
                                  }`}
                                  style={{ width: `${pct}%` }}
                                />
                              </div>
                              <span className={`font-semibold tabular-nums whitespace-nowrap ${
                                isErr ? 'text-rose-600' : isCancelled ? 'text-amber-600' : isDone ? 'text-emerald-700' : 'text-slate-600'
                              }`}>
                                {pct}% ({doneRatio}/{totalRatio})
                              </span>
                            </div>
                          </td>
                          <td className="px-4 sm:px-5 py-3 text-right">
                            <button
                              type="button"
                              disabled={!canPreview}
                              onClick={() => {
                                if (!canPreview) return;
                                openFilePreviewModal({
                                  title: item.displayName,
                                  slotLabel: item.segmentLabel,
                                  file: stored?.rawFileObj ?? stored?.mainCohortFileObj ?? item.file,
                                  stored,
                                  sizeBytes: item.sizeBytes,
                                });
                              }}
                              className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs font-semibold border transition ${
                                canPreview
                                  ? 'bg-white border-slate-300 hover:border-blue-400 hover:text-blue-700 text-slate-700'
                                  : 'bg-slate-50 border-slate-200 text-slate-400 cursor-not-allowed'
                              }`}
                              title={canPreview ? 'Preview parsed file' : 'Process queue to enable preview'}
                            >
                              {canPreview ? <Eye className="w-3.5 h-3.5" /> : <Lock className="w-3 h-3" />}
                              <span>Preview</span>
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {/* DND & Exclude Call Details */}
        {activeStep === 2 && (
          <div className="space-y-4">
            {/* Acquisition & Retention Date Filters + Calculate & Export */}
            <div className="bg-white rounded-xl border border-slate-200 p-4 sm:p-5 space-y-4">
              <div className="flex flex-col lg:flex-row lg:items-start gap-5 xl:gap-8">
                <div className="space-y-1.5 shrink-0">
                  <h2 className="text-xs font-bold uppercase tracking-wider text-slate-600">Acquisition</h2>
                  <div className="space-y-1.5">
                    {acquisitionSegments.map(seg => (
                      <div key={seg.id} className="flex flex-wrap sm:flex-nowrap items-center gap-2.5 bg-slate-50 border border-slate-200 rounded-lg px-3 py-1.5">
                        <span className="w-14 shrink-0 text-sm font-semibold text-slate-800">{seg.typeLabel}</span>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500">Days</span>
                          <input
                            type="number"
                            min={0}
                            disabled={hasCalculatedFilters || isCalculating}
                            value={seg.days}
                            onChange={(e) => updateSegmentDays(seg.id, e.target.value)}
                            className="w-14 px-1.5 py-1 border border-slate-300 rounded-md text-sm text-center font-medium tabular-nums bg-white focus:outline-none focus:ring-2 focus:ring-blue-500 [appearance:textfield] [&::-webkit-outer-spin-button]:appearance-none [&::-webkit-inner-spin-button]:appearance-none disabled:opacity-50"
                          />
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500 whitespace-nowrap">Start Date</span>
                          <input
                            type="date"
                            disabled={hasCalculatedFilters || isCalculating}
                            value={seg.startDate}
                            onChange={(e) => updateSegmentDate(seg.id, 'startDate', e.target.value)}
                            className="w-[134px] px-2 py-1 border border-slate-300 rounded-md text-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:opacity-50"
                          />
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500 whitespace-nowrap">End Date</span>
                          <input
                            type="date"
                            disabled={hasCalculatedFilters || isCalculating}
                            value={seg.endDate}
                            onChange={(e) => updateSegmentDate(seg.id, 'endDate', e.target.value)}
                            className="w-[134px] px-2 py-1 border border-slate-300 rounded-md text-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:opacity-50"
                          />
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                <div className="space-y-1.5 shrink-0">
                  <h2 className="text-xs font-bold uppercase tracking-wider text-slate-600">Retention</h2>
                  <div className="space-y-1.5">
                    {retentionSegments.map(seg => (
                      <div key={seg.id} className="flex flex-wrap sm:flex-nowrap items-center gap-2.5 bg-slate-50 border border-slate-200 rounded-lg px-3 py-1.5">
                        <span className="w-14 shrink-0 text-sm font-semibold text-slate-800">{seg.typeLabel}</span>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500">Days</span>
                          <input
                            type="number"
                            min={0}
                            disabled={hasCalculatedFilters || isCalculating}
                            value={seg.days}
                            onChange={(e) => updateSegmentDays(seg.id, e.target.value)}
                            className="w-14 px-1.5 py-1 border border-slate-300 rounded-md text-sm text-center font-medium tabular-nums bg-white focus:outline-none focus:ring-2 focus:ring-blue-500 [appearance:textfield] [&::-webkit-outer-spin-button]:appearance-none [&::-webkit-inner-spin-button]:appearance-none disabled:opacity-50"
                          />
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500 whitespace-nowrap">Start Date</span>
                          <input
                            type="date"
                            disabled={hasCalculatedFilters || isCalculating}
                            value={seg.startDate}
                            onChange={(e) => updateSegmentDate(seg.id, 'startDate', e.target.value)}
                            className="w-[134px] px-2 py-1 border border-slate-300 rounded-md text-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:opacity-50"
                          />
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500 whitespace-nowrap">End Date</span>
                          <input
                            type="date"
                            disabled={hasCalculatedFilters || isCalculating}
                            value={seg.endDate}
                            onChange={(e) => updateSegmentDate(seg.id, 'endDate', e.target.value)}
                            className="w-[134px] px-2 py-1 border border-slate-300 rounded-md text-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:opacity-50"
                          />
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              </div>

              {isCalculating && (
                <div className="bg-blue-50/70 border border-blue-200 rounded-xl p-3 space-y-1.5">
                  <div className="flex items-center justify-between gap-2 text-xs">
                    <div className="flex items-center gap-2 min-w-0">
                      <Loader2 className="w-3.5 h-3.5 animate-spin text-blue-600 shrink-0" />
                      <span className="font-semibold text-blue-900 truncate">
                        {calcStatus || 'Calculating...'}
                      </span>
                    </div>
                    <span className="font-bold text-blue-700 tabular-nums shrink-0">{calcProgress}%</span>
                  </div>
                  <div className="w-full h-2.5 bg-white rounded-full overflow-hidden border border-blue-200/80">
                    <div
                      className="h-full bg-blue-600 transition-all duration-150 ease-out rounded-full"
                      style={{ width: `${calcProgress}%` }}
                    />
                  </div>
                </div>
              )}

              <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3">
                <button
                  type="button"
                  onClick={() => setActiveStep(1)}
                  className="inline-flex items-center gap-1.5 px-4 py-2 border border-slate-300 hover:bg-slate-50 text-slate-700 rounded-lg text-xs font-semibold transition"
                >
                  <ArrowLeft className="w-3.5 h-3.5" />
                  <span>Back to Import Data</span>
                </button>

                <div className="flex flex-wrap items-center gap-2.5">
                  {hasCalculatedFilters ? (
                    <>
                      <button
                        type="button"
                        onClick={() => setHasCalculatedFilters(false)}
                        className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg text-xs font-semibold transition flex items-center gap-1.5 shadow-xs"
                      >
                        <RotateCcw className="w-3.5 h-3.5 text-slate-600" />
                        <span>New Date Filter</span>
                      </button>
                      <div className="relative" ref={exportMenuRef}>
                        <button
                          type="button"
                          onClick={() => setShowExportDropdown(prev => !prev)}
                          disabled={isLoading || uploadedFilesMap.size === 0 || (!mainCohortFile && visibleMainRows.length === 0 && filteredCohortRows.length === 0)}
                          aria-expanded={showExportDropdown}
                          aria-haspopup="menu"
                          className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-300 disabled:text-slate-500 text-white rounded-lg text-xs font-semibold transition flex items-center gap-2 shadow-xs"
                        >
                          <Download className="w-4 h-4" />
                          <span>Export Excel (.xlsx)</span>
                          <ChevronDown className={`w-3.5 h-3.5 transition-transform ${showExportDropdown ? 'rotate-180' : ''}`} />
                        </button>

                      {showExportDropdown && uploadedFilesMap.size > 0 && (
                        <div role="menu" className="absolute right-0 mt-1.5 w-72 bg-white rounded-xl shadow-xl border border-slate-200 py-1.5 z-40">
                          <div className="px-3.5 py-1.5 border-b border-slate-100">
                            <p className="text-[11px] font-bold uppercase tracking-wider text-slate-400">Select Workbook</p>
                          </div>
                          {mainCohortPerFile.length === 0 ? (
                            <div className="px-3.5 py-2.5 text-xs text-slate-400">No Main Cohort workbook loaded yet.</div>
                          ) : (
                            <div className="max-h-56 overflow-y-auto divide-y divide-slate-100">
                              {mainCohortPerFile.length > 1 && (
                                <button
                                  type="button"
                                  role="menuitem"
                                  disabled={isLoading}
                                  onClick={() => {
                                    setShowExportDropdown(false);
                                    downloadMainCohortExcel();
                                  }}
                                  className="w-full px-3.5 py-2.5 text-left bg-emerald-50/60 hover:bg-emerald-100/70 transition flex items-start gap-2.5"
                                >
                                  <Download className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
                                  <div className="min-w-0">
                                    <p className="text-xs font-bold text-emerald-900 truncate">Export All Main Cohort ({mainCohortPerFile.length})</p>
                                    <p className="text-[11px] text-emerald-700">Download all enriched workbooks</p>
                                  </div>
                                </button>
                              )}
                              {mainCohortPerFile.map((item, idx) => (
                                <button
                                  key={`${item.file.fileName}-${idx}`}
                                  type="button"
                                  role="menuitem"
                                  disabled={isLoading}
                                  onClick={() => {
                                    setShowExportDropdown(false);
                                    downloadMainCohortExcel(idx);
                                  }}
                                  className="w-full px-3.5 py-2.5 text-left hover:bg-emerald-50 transition flex items-start gap-2.5"
                                >
                                  <FileSpreadsheet className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                                  <div className="min-w-0">
                                    <p className="text-xs font-semibold text-slate-800 truncate">{item.file.fileName}</p>
                                    <p className="text-[11px] text-slate-500">main_cohort, SBU Year Summary &amp; Dnd</p>
                                  </div>
                                </button>
                              ))}
                            </div>
                          )}
                          <button
                            type="button"
                            role="menuitem"
                            disabled={isLoading || (visibleMainRows.length === 0 && filteredCohortRows.length === 0)}
                            onClick={() => {
                              setShowExportDropdown(false);
                              downloadFinalExcel();
                            }}
                            className="w-full px-3.5 py-2.5 text-left hover:bg-blue-50 disabled:opacity-40 transition flex items-start gap-2.5 border-t border-slate-100"
                          >
                            <FileSpreadsheet className="w-4 h-4 text-blue-600 shrink-0 mt-0.5" />
                            <div className="min-w-0">
                              <p className="text-xs font-semibold text-slate-800 truncate">DND Summary Workbook</p>
                              <p className="text-[11px] text-slate-500 truncate">{`TS_Cohort_Export_${todayYMD}.xlsx`}</p>
                            </div>
                          </button>
                        </div>
                      )}
                      </div>
                    </>
                  ) : (
                    <button
                      type="button"
                      onClick={handleGlobalSubmit}
                      disabled={isCalculating}
                      className="px-5 py-2 bg-blue-600 hover:bg-blue-700 disabled:opacity-50 text-white rounded-lg text-xs font-semibold transition shadow-xs"
                    >
                      {isCalculating ? `Calculating (${calcProgress}%)...` : 'Apply Date Filters & Calculate'}
                    </button>
                  )}
                </div>
              </div>
            </div>

            {/* KPI Summary Cards + Summary Table */}
            <div className="bg-white rounded-xl border border-slate-200 p-4 sm:p-5">
              <div className="flex flex-col xl:flex-row xl:items-start gap-5 xl:gap-8">
                <div className="flex-1 min-w-0 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h2 className="text-sm font-bold text-slate-900">DND &amp; Exclude Call Details Summary</h2>
                      <p className="text-xs text-slate-500">
                        Priority-deduplicated exclusion sets and filtered telesales call activity.
                      </p>
                    </div>
                  </div>

                  <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
                    <div className="bg-slate-50/70 px-4 py-3 rounded-xl border border-slate-200">
                      <p className="text-[11px] font-semibold uppercase text-blue-600">All DND</p>
                      <p className="text-xl font-bold text-blue-600 mt-1 tabular-nums">
                        {summaryStats.allDndUniqueCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-slate-400 mt-0.5 truncate">KAM, Metabase, Manual &amp; Extra</p>
                    </div>
                    <div className="bg-slate-50/70 px-4 py-3 rounded-xl border border-slate-200">
                      <p className="text-[11px] font-semibold uppercase text-indigo-600">Acquisition Called DND</p>
                      <p className="text-xl font-bold text-indigo-600 mt-1 tabular-nums">
                        {summaryStats.acquisitionCalledCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-slate-400 mt-0.5 truncate">Unique Dial &amp; Answer</p>
                    </div>
                    <div className="bg-slate-50/70 px-4 py-3 rounded-xl border border-slate-200">
                      <p className="text-[11px] font-semibold uppercase text-purple-600">Retention Called DND</p>
                      <p className="text-xl font-bold text-purple-600 mt-1 tabular-nums">
                        {summaryStats.retentionCalledCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-slate-400 mt-0.5 truncate">Unique Dial &amp; Answer</p>
                    </div>
                    <div className="bg-slate-50/70 px-4 py-3 rounded-xl border border-slate-200">
                      <p className="text-[11px] font-semibold uppercase text-emerald-600">Ordered Customer</p>
                      <p className="text-xl font-bold text-emerald-600 mt-1 tabular-nums">
                        {summaryStats.orderedCustomerCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-slate-400 mt-0.5 truncate">Unique Ordered MSISDNs</p>
                    </div>
                    <div
                      onClick={() => setShowRemovedRowsModal(true)}
                      className="bg-rose-50/60 px-4 py-3 rounded-xl border border-rose-200/80 cursor-pointer hover:bg-rose-100/60 transition group"
                      title="Click to preview removed rows"
                    >
                      <div className="flex items-center justify-between">
                        <p className="text-[11px] font-semibold uppercase text-rose-600">DND Check Remove</p>
                        <Eye className="w-3.5 h-3.5 text-rose-500 opacity-70 group-hover:opacity-100" />
                      </div>
                      <p className="text-xl font-bold text-rose-600 mt-1 tabular-nums">
                        {dndCheckRemoveCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-rose-400 mt-0.5 truncate">Click to preview removed</p>
                    </div>
                  </div>
                </div>

                {/* Summary Table */}
                <div className="space-y-1.5 w-full xl:w-[320px] shrink-0">
                  <h2 className="text-xs font-bold uppercase tracking-wider text-slate-600">Summary</h2>
                  <div className="rounded-lg border border-slate-200 overflow-hidden bg-slate-50/70">
                    <table className="w-full text-left border-collapse">
                      <thead>
                        <tr className="bg-slate-100/90 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                          <th className="px-3 py-1.5">Source</th>
                          <th className="px-3 py-1.5 text-right">DND Count</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200/70 text-xs">
                        <tr>
                          <td className="px-3 py-1.5 font-medium text-slate-700">KAM Tagged Customer</td>
                          <td className="px-3 py-1.5 text-right font-semibold tabular-nums text-slate-900">
                            {summaryStats.kamCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr>
                          <td className="px-3 py-1.5 font-medium text-slate-700">Metabase DND</td>
                          <td className="px-3 py-1.5 text-right font-semibold tabular-nums text-slate-900">
                            {summaryStats.metabaseCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr>
                          <td className="px-3 py-1.5 font-medium text-slate-700">Manual Exclude List</td>
                          <td className="px-3 py-1.5 text-right font-semibold tabular-nums text-slate-900">
                            {summaryStats.manualExcludeCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr>
                          <td className="px-3 py-1.5 font-medium text-slate-700">Recent Ordered Customer</td>
                          <td className="px-3 py-1.5 text-right font-semibold tabular-nums text-slate-900">
                            {summaryStats.recentOrderedCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr>
                          <td className="px-3 py-1.5 font-medium text-slate-700">Extra DND List Lead</td>
                          <td className="px-3 py-1.5 text-right font-semibold tabular-nums text-slate-900">
                            {summaryStats.extraDndCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="bg-blue-50/40">
                          <td className="px-3 py-1.5 font-semibold text-blue-800">Acquisition Called DND</td>
                          <td className="px-3 py-1.5 text-right font-bold tabular-nums text-blue-700">
                            {summaryStats.acquisitionCalledCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="bg-purple-50/40">
                          <td className="px-3 py-1.5 font-semibold text-purple-800">Retention Called DND</td>
                          <td className="px-3 py-1.5 text-right font-bold tabular-nums text-purple-700">
                            {summaryStats.retentionCalledCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="bg-emerald-50/40">
                          <td className="px-3 py-1.5 font-semibold text-emerald-800">Ordered Customer Count</td>
                          <td className="px-3 py-1.5 text-right font-bold tabular-nums text-emerald-700">
                            {summaryStats.orderedCustomerCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="bg-rose-50/50">
                          <td className="px-3 py-1.5 font-semibold text-rose-800">DND Check Remove Count</td>
                          <td className="px-3 py-1.5 text-right font-bold tabular-nums text-rose-700">
                            {dndCheckRemoveCount.toLocaleString()}
                          </td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            </div>

            {/* Preview Tabs: Master Priority List, Filter Call Details & Main Cohort */}
            <div className="bg-white px-4 py-3 rounded-xl border border-slate-200 flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => { setActivePreviewTab('main'); setCurrentPage(1); }}
                  className={`px-3.5 py-2 rounded-lg text-xs font-semibold transition flex items-center gap-2 ${
                    activePreviewTab === 'main' || (activePreviewTab !== 'cohort' && activePreviewTab !== 'dndTab' && activePreviewTab !== 'mainCohort' && activePreviewTab !== 'sbuSummary')
                      ? 'bg-blue-600 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  <Layers className="w-3.5 h-3.5" />
                  <span>Master Priority List ({deduplicatedRecords.length.toLocaleString()})</span>
                </button>
                <button
                  type="button"
                  onClick={() => { setActivePreviewTab('cohort'); setCurrentPage(1); }}
                  className={`px-3.5 py-2 rounded-lg text-xs font-semibold transition flex items-center gap-2 ${
                    activePreviewTab === 'cohort'
                      ? 'bg-blue-600 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  <span>Filter Call Details ({filteredCohortRows.length.toLocaleString()})</span>
                </button>
                {mainCohortFile && (
                  <>
                    <button
                      type="button"
                      onClick={() => { setActivePreviewTab('dndTab'); setCurrentPage(1); }}
                      className={`px-3.5 py-2 rounded-lg text-xs font-semibold transition flex items-center gap-2 ${
                        activePreviewTab === 'dndTab'
                          ? 'bg-blue-600 text-white'
                          : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                      }`}
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5" />
                      <span>DND Tab Data</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => { setActivePreviewTab('mainCohort'); setCurrentPage(1); }}
                      className={`px-3.5 py-2 rounded-lg text-xs font-semibold transition flex items-center gap-2 ${
                        activePreviewTab === 'mainCohort'
                          ? 'bg-blue-600 text-white'
                          : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                      }`}
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5" />
                      <span>Main Cohort Ready ({mainCohortDataRows.length.toLocaleString()})</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => { setActivePreviewTab('sbuSummary'); setCurrentPage(1); }}
                      className={`px-3.5 py-2 rounded-lg text-xs font-semibold transition flex items-center gap-2 ${
                        activePreviewTab === 'sbuSummary'
                          ? 'bg-blue-600 text-white'
                          : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                      }`}
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5" />
                      <span>SBU Year Summary</span>
                    </button>
                  </>
                )}
              </div>

              <select
                value={segmentFilter}
                onChange={(e) => {
                  setSegmentFilter(e.target.value);
                  setActivePreviewTab('cohort');
                  setCurrentPage(1);
                }}
                aria-label="Filter Segment"
                className="px-3 py-1.5 border border-slate-300 rounded-lg text-xs bg-slate-50 focus:outline-none focus:ring-2 focus:ring-blue-500"
              >
                <option value="ALL">Filter Segment: All</option>
                {submittedCohortSegments.map(seg => (
                  <option key={seg.id} value={seg.label}>{seg.label}</option>
                ))}
              </select>
            </div>

            {activePreviewTab === 'sbuSummary' && mainCohortFile ? (
              <div className="bg-white rounded-xl border border-slate-200 p-6 overflow-x-auto">
                <div className="inline-block min-w-max space-y-5">
                  <div className="text-sm font-bold text-white bg-[#26105B] px-4 py-2 rounded-lg tracking-tight w-full text-center shadow-xs">
                    Report Date: {mainCohortReportDateLabel}
                  </div>
                  <table className="w-auto table-auto border-collapse text-xs text-slate-900">
                    <thead>
                      <tr className="bg-[#26105B] text-white font-bold">
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Last_Served_Year</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Cohort</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Ratio</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Subtotal</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Female</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Second_Main_SBU</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Third_Main_SBU</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Fourth_Main_SBU</th>
                      </tr>
                    </thead>
                    <tbody>
                      {sbuYearSummaryData.yearRows.map((item, idx) => {
                        const ratioPct = sbuYearSummaryData.totalCohort > 0 ? `${Math.round((item.cohort / sbuYearSummaryData.totalCohort) * 100)}%` : '0%';
                        return (
                          <tr key={item.year} className="bg-white">
                            <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{item.year}</td>
                            <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{item.cohort.toLocaleString('en-US')}</td>
                            <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{ratioPct}</td>
                            {idx === 0 && (
                              <td rowSpan={5} className="border border-slate-800 px-3.5 py-1.5 text-center font-bold tabular-nums align-middle whitespace-nowrap">
                                <div>{sbuYearSummaryData.sub2226.toLocaleString('en-US')}</div>
                                <div>({sbuYearSummaryData.pct2226}%)</div>
                              </td>
                            )}
                            {idx === 5 && (
                              <td rowSpan={5} className="border border-slate-800 px-3.5 py-1.5 text-center font-bold tabular-nums align-middle whitespace-nowrap">
                                <div>{sbuYearSummaryData.sub1721.toLocaleString('en-US')}</div>
                                <div>({sbuYearSummaryData.pct1721}%)</div>
                              </td>
                            )}
                            <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{item.female.toLocaleString('en-US')}</td>
                            <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{item.secondSbu.toLocaleString('en-US')}</td>
                            <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{item.thirdSbu.toLocaleString('en-US')}</td>
                            <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{item.fourthSbu.toLocaleString('en-US')}</td>
                          </tr>
                        );
                      })}
                      <tr className="bg-[#D9E1F2] font-bold text-slate-950">
                        <td className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Total</td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center tabular-nums whitespace-nowrap">{sbuYearSummaryData.totalCohort.toLocaleString('en-US')}</td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center tabular-nums whitespace-nowrap">{sbuYearSummaryData.totalCohort > 0 ? '100%' : '0%'}</td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap"></td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center tabular-nums whitespace-nowrap">{sbuYearSummaryData.totalFemale.toLocaleString('en-US')}</td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center tabular-nums whitespace-nowrap">{sbuYearSummaryData.totalSecondSbu.toLocaleString('en-US')}</td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center tabular-nums whitespace-nowrap">{sbuYearSummaryData.totalThirdSbu.toLocaleString('en-US')}</td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center tabular-nums whitespace-nowrap">{sbuYearSummaryData.totalFourthSbu.toLocaleString('en-US')}</td>
                      </tr>
                    </tbody>
                  </table>
                  <table className="w-auto table-auto border-collapse text-xs text-slate-900">
                    <thead>
                      <tr className="bg-[#D9E1F2] font-bold text-slate-950">
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">CLM_Mapping</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">2017 - 2021</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">2022 - 2026</th>
                        <th className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Total</th>
                      </tr>
                    </thead>
                    <tbody>
                      {sbuYearSummaryData.clmRows.map((clm) => (
                        <tr key={clm.label} className="bg-white">
                          <td className="border border-slate-800 px-3.5 py-1.5 text-left whitespace-nowrap">{clm.label}</td>
                          <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{clm.y1721}</td>
                          <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{clm.y2226}</td>
                          <td className="border border-slate-800 px-3.5 py-1.5 text-center tabular-nums whitespace-nowrap">{clm.y1721 + clm.y2226}</td>
                        </tr>
                      ))}
                      <tr className="bg-[#D9E1F2] font-bold text-slate-950">
                        <td className="border border-slate-800 px-3.5 py-2 text-center whitespace-nowrap">Total</td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center tabular-nums whitespace-nowrap">{sbuYearSummaryData.clmTotal1721}</td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center tabular-nums whitespace-nowrap">{sbuYearSummaryData.clmTotal2226}</td>
                        <td className="border border-slate-800 px-3.5 py-2 text-center tabular-nums whitespace-nowrap">{sbuYearSummaryData.clmGrandTotal}</td>
                      </tr>
                    </tbody>
                  </table>
                </div>
              </div>
            ) : activePreviewTab === 'dndTab' && mainCohortFile ? (
              <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-200 font-bold text-slate-600 uppercase">
                        <th className="px-4 py-3 border-r border-slate-200">All DND</th>
                        <th className="px-4 py-3 border-r border-slate-200">Acquisition Called DND</th>
                        <th className="px-4 py-3 border-r border-slate-200">Retention Called DND</th>
                        <th className="px-4 py-3">Ordered Customer</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 font-mono text-slate-800">
                      {(() => {
                        const dndInfo = buildDndTabData();
                        const maxL = Math.max(
                          dndInfo.dndRows.length,
                          dndInfo.acqRows.length,
                          dndInfo.retRows.length,
                          dndInfo.orderedRows.length,
                          1
                        );
                        if (maxL === 0 || (dndInfo.dndRows.length === 0 && dndInfo.acqRows.length === 0 && dndInfo.retRows.length === 0 && dndInfo.orderedRows.length === 0)) {
                          return (
                            <tr>
                              <td colSpan={4} className="px-4 py-8 text-center text-slate-400 font-sans">
                                No DND tab data available.
                              </td>
                            </tr>
                          );
                        }
                        const sliceRows = Array.from({ length: maxL }).slice((currentPage - 1) * rowsPerPage, currentPage * rowsPerPage);
                        return sliceRows.map((_, sIdx) => {
                          const idx = (currentPage - 1) * rowsPerPage + sIdx;
                          const r1 = dndInfo.dndRows[idx];
                          const r2 = dndInfo.acqRows[idx];
                          const r3 = dndInfo.retRows[idx];
                          const r4 = dndInfo.orderedRows[idx];
                          return (
                            <tr key={idx} className="hover:bg-slate-50">
                              <td className="px-4 py-2 border-r border-slate-100">{r1 ? r1.msisdn : '—'}</td>
                              <td className="px-4 py-2 border-r border-slate-100">{r2 ? r2.msisdn : '—'}</td>
                              <td className="px-4 py-2 border-r border-slate-100">{r3 ? r3.msisdn : '—'}</td>
                              <td className="px-4 py-2">{r4 ? r4.msisdn : '—'}</td>
                            </tr>
                          );
                        });
                      })()}
                    </tbody>
                  </table>
                </div>
              </div>
            ) : activePreviewTab === 'mainCohort' && mainCohortFile ? (
              <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-600 uppercase tracking-wider">
                        <th className="px-5 py-3">Col A (MSISDN)</th>
                        <th className="px-5 py-3">CLM_Mapping</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-sm text-slate-700">
                      {mainCohortDataRows.length === 0 ? (
                        <tr>
                          <td colSpan={2} className="px-5 py-10 text-center text-sm text-slate-400">
                            No Retention Main Cohort rows available.
                          </td>
                        </tr>
                      ) : (
                        mainCohortDataRows.slice((currentPage - 1) * rowsPerPage, currentPage * rowsPerPage).map((row, idx) => (
                          <tr key={`${row.msisdn}-${idx}`} className="hover:bg-slate-50/80 transition">
                            <td className="px-5 py-2.5 font-mono font-medium text-slate-900">{row.msisdn}</td>
                            <td className="px-5 py-2.5 text-xs font-medium text-slate-600">{row.clmMapping || '—'}</td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
                {Math.ceil(mainCohortDataRows.length / rowsPerPage) > 1 && (
                  <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-between">
                    <span className="text-xs text-slate-500 tabular-nums">
                      Page {currentPage} of {Math.ceil(mainCohortDataRows.length / rowsPerPage)} ({mainCohortDataRows.length.toLocaleString()} ready MSISDNs)
                    </span>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => setCurrentPage(p => Math.max(p - 1, 1))}
                        disabled={currentPage === 1}
                        className="p-1.5 border border-slate-300 rounded-lg hover:bg-white disabled:opacity-40 transition"
                      >
                        <ChevronLeft className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => setCurrentPage(p => Math.min(p + 1, Math.ceil(mainCohortDataRows.length / rowsPerPage)))}
                        disabled={currentPage === Math.ceil(mainCohortDataRows.length / rowsPerPage)}
                        className="p-1.5 border border-slate-300 rounded-lg hover:bg-white disabled:opacity-40 transition"
                      >
                        <ChevronRight className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                )}
              </div>
            ) : (
              <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-600 uppercase tracking-wider">
                        {activePreviewTab === 'cohort' ? (
                          <>
                            <th className="px-5 py-3">Date</th>
                            <th className="px-5 py-3">MSISDN</th>
                            <th className="px-5 py-3">Status</th>
                            <th className="px-5 py-3">Matched Segment</th>
                            <th className="px-5 py-3">Sheet Source</th>
                          </>
                        ) : (
                          <>
                            <th className="px-5 py-3">MSISDN</th>
                            <th className="px-5 py-3">Status</th>
                            <th className="px-5 py-3">Priority Order</th>
                          </>
                        )}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-sm text-slate-700">
                      {(() => {
                        const list = activePreviewTab === 'cohort'
                          ? visibleCohortRows.slice((currentPage - 1) * rowsPerPage, currentPage * rowsPerPage).map(r => ({
                              col1: r.dateStr, col2: r.msisdn, col3: r.status, col4: r.matchedSegment, col5: r.sheetSource,
                            }))
                          : visibleMainRows.slice((currentPage - 1) * rowsPerPage, currentPage * rowsPerPage).map(r => ({
                              col1: r.msisdn, col2: r.status, col3: `Priority ${r.priority}`, col4: '', col5: '',
                            }));
                        if (list.length === 0) {
                          return (
                            <tr>
                              <td colSpan={activePreviewTab === 'cohort' ? 5 : 3} className="px-5 py-10 text-center text-sm text-slate-400">
                                No records processed yet. Select Folder and click Process in Import Data.
                              </td>
                            </tr>
                          );
                        }
                        return list.map((row, idx) => (
                          <tr key={`${row.col1}-${idx}`} className="hover:bg-slate-50/80 transition">
                            <td className="px-5 py-2.5 font-mono font-medium text-slate-900">{row.col1}</td>
                            <td className="px-5 py-2.5">
                              {row.col2 ? (
                                <span className="px-2.5 py-0.5 bg-blue-50 text-blue-700 rounded-md text-xs font-semibold">
                                  {row.col2}
                                </span>
                              ) : (
                                <span className="text-slate-300 text-xs">—</span>
                              )}
                            </td>
                            <td className="px-5 py-2.5 text-xs font-medium text-slate-600">{row.col3}</td>
                            {activePreviewTab === 'cohort' && (
                              <>
                                <td className="px-5 py-2.5">
                                  <span className="px-2.5 py-0.5 bg-emerald-50 text-emerald-700 rounded-md text-xs font-semibold">
                                    {row.col4}
                                  </span>
                                </td>
                                <td className="px-5 py-2.5 text-xs font-medium text-slate-600">{row.col5}</td>
                              </>
                            )}
                          </tr>
                        ));
                      })()}
                    </tbody>
                  </table>
                </div>
                {(() => {
                  const count = activePreviewTab === 'cohort' ? visibleCohortRows.length : visibleMainRows.length;
                  const pages = Math.ceil(count / rowsPerPage) || 1;
                  if (pages <= 1) return null;
                  return (
                    <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-between">
                      <span className="text-xs text-slate-500 tabular-nums">
                        Page {currentPage} of {pages} ({count.toLocaleString()} records)
                      </span>
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => setCurrentPage(p => Math.max(p - 1, 1))}
                          disabled={currentPage === 1}
                          className="p-1.5 border border-slate-300 rounded-lg hover:bg-white disabled:opacity-40 transition"
                        >
                          <ChevronLeft className="w-4 h-4" />
                        </button>
                        <button
                          type="button"
                          onClick={() => setCurrentPage(p => Math.min(p + 1, pages))}
                          disabled={currentPage === pages}
                          className="p-1.5 border border-slate-300 rounded-lg hover:bg-white disabled:opacity-40 transition"
                        >
                          <ChevronRight className="w-4 h-4" />
                        </button>
                      </div>
                    </div>
                  );
                })()}
              </div>
            )}
          </div>
        )}
      </main>

      {/* Settings Modal (3-Dot Menu) */}
      {showMappingModal && (
        <div
          onClick={() => setShowMappingModal(false)}
          className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 flex items-center justify-center p-4"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="bg-white rounded-2xl shadow-2xl max-w-5xl w-full p-5 sm:p-6 space-y-4 border border-slate-200 max-h-[90vh] overflow-y-auto"
          >
            <div className="flex items-center justify-between gap-3 border-b border-slate-100 pb-3">
              <h3 className="text-base font-bold text-slate-900">Settings</h3>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setShowMappingModal(false)}
                  className="text-slate-400 hover:text-slate-600 p-1.5 rounded-lg hover:bg-slate-100"
                  aria-label="Close Settings"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            {/* Modal Tabs: Path Mapping | Status Mapping | DND Mapping */}
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-2.5">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => setMappingModalTab('segments')}
                  className={`px-3.5 py-1.5 rounded-lg text-xs font-bold transition ${
                    mappingModalTab === 'segments'
                      ? 'bg-blue-600 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  Path Mapping
                </button>
                <button
                  type="button"
                  onClick={() => setMappingModalTab('rules')}
                  className={`px-3.5 py-1.5 rounded-lg text-xs font-bold transition ${
                    mappingModalTab === 'rules'
                      ? 'bg-blue-600 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  Status Mapping
                </button>
                <button
                  type="button"
                  onClick={() => setMappingModalTab('dndMapping')}
                  className={`px-3.5 py-1.5 rounded-lg text-xs font-bold transition ${
                    mappingModalTab === 'dndMapping'
                      ? 'bg-blue-600 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  DND Mapping
                </button>
              </div>

              {mappingModalTab === 'segments' && modalSegmentFocus !== 'all' && (
                <button
                  type="button"
                  onClick={() => setModalSegmentFocus('all')}
                  className="text-xs font-semibold text-blue-600 hover:text-blue-800"
                >
                  Show All
                </button>
              )}
            </div>

            {mappingModalTab === 'segments' ? (
              <div className="space-y-4">
                {/* Base Folder & Target Date */}
                <div className="grid grid-cols-1 md:grid-cols-12 gap-3">
                  <div className="md:col-span-8 space-y-1">
                    <label className="text-xs font-semibold text-slate-700 block">Base Folder</label>
                    <div className="flex items-center gap-2">
                      <input
                        type="text"
                        value={pathConfig.baseFolder}
                        onChange={(e) => setPathConfig(prev => ({ ...prev, baseFolder: e.target.value }))}
                        className="flex-1 min-w-0 px-3 py-1.5 border border-slate-300 rounded-lg text-xs font-mono bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
                      />
                      <button
                        type="button"
                        onClick={handleSelectBaseFolder}
                        disabled={isLoadingFromPath !== null}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold shrink-0"
                      >
                        <FolderOpen className="w-3.5 h-3.5" />
                        <span>Select Folder</span>
                      </button>
                    </div>
                  </div>
                  <div className="md:col-span-4 space-y-1">
                    <label className="text-xs font-semibold text-slate-700 block">Target Date</label>
                    <input
                      type="date"
                      value={pathConfig.targetDateYMD}
                      onChange={(e) => handleTargetDateChange(e.target.value)}
                      className="w-full px-3 py-1.5 border border-slate-300 rounded-lg text-xs bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>
                </div>

                {/* Source | File Name | Path Table */}
                {(() => {
                  const byKey = new Map(segmentValidation.localItems.map(it => [it.spec.key, it]));
                  const showMainCohort = modalSegmentFocus === 'all' || modalSegmentFocus === 'main_cohort';
                  const showExclude = modalSegmentFocus === 'all' || modalSegmentFocus === 'system_exclude';
                  const showCalled = modalSegmentFocus === 'all' || modalSegmentFocus === 'called_customers';

                  const mainCohortItem = byKey.get('main_cohort');
                  const excludeBeforeGsheet = (['metabase_DND', 'kam', 'recent_ordered_customer', 'manual_exclude_xlsx'] as SegmentLocalKey[])
                    .map(k => byKey.get(k))
                    .filter((x): x is NonNullable<typeof x> => Boolean(x));
                  const orderedCustomerItem = byKey.get('ordered_customer');
                  const calledItem = byKey.get('previous_month');

                  const renderLocalRowControls = (item: NonNullable<typeof mainCohortItem>) => (
                    <div className="flex items-center gap-1.5">
                      <input
                        type="text"
                        value={item.effectivePath}
                        onChange={(e) =>
                          setPathConfig(prev => ({
                            ...prev,
                            overrides: { ...prev.overrides, [item.spec.key]: e.target.value },
                          }))
                        }
                        className="flex-1 min-w-0 px-2.5 py-1 border border-slate-300 rounded text-xs font-mono bg-white text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500"
                      />
                      <button
                        type="button"
                        onClick={() => {
                          rowBrowseKeyRef.current = item.spec.key;
                          rowBrowseInputRef.current?.click();
                        }}
                        className="px-2 py-1 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-[11px] font-semibold text-slate-700 shrink-0"
                      >
                        Browse
                      </button>
                      {item.isOverridden && (
                        <button
                          type="button"
                          onClick={() => {
                            setManualOverrideFiles(prev => {
                              const next = { ...prev };
                              delete next[item.spec.key];
                              return next;
                            });
                            setPathConfig(prev => {
                              const nextOverrides = { ...prev.overrides };
                              delete nextOverrides[item.spec.key];
                              return { ...prev, overrides: nextOverrides };
                            });
                          }}
                          className="px-2 py-1 rounded border border-amber-200 bg-amber-50 hover:bg-amber-100 text-[11px] font-semibold text-amber-800 shrink-0"
                        >
                          Reset
                        </button>
                      )}
                    </div>
                  );

                  return (
                    <div className="overflow-x-auto border border-slate-300 rounded-lg">
                      <table className="w-full text-left border-collapse text-xs">
                        <thead>
                          <tr className="bg-slate-100 border-b border-slate-300 text-slate-900 font-bold">
                            <th className="px-3 py-2 border-r border-slate-300 whitespace-nowrap w-56">Source</th>
                            <th className="px-3 py-2 border-r border-slate-300 whitespace-nowrap w-48">File Name</th>
                            <th className="px-3 py-2">Path</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-300 bg-white">
                          {showMainCohort && mainCohortItem && (
                            <tr>
                              <td className="px-3 py-2 border-r border-slate-300 font-medium text-slate-900 align-middle whitespace-nowrap">
                                Main Cohort
                              </td>
                              <td className="px-3 py-2 border-r border-slate-300 font-mono text-slate-800 align-middle whitespace-nowrap">
                                Main Cohort
                              </td>
                              <td className="px-2.5 py-1.5 align-middle">
                                {renderLocalRowControls(mainCohortItem)}
                              </td>
                            </tr>
                          )}

                          {showExclude && (
                            <>
                              {excludeBeforeGsheet.map((item, idx) => (
                                <tr key={item.spec.key}>
                                  {idx === 0 && (
                                    <td
                                      rowSpan={excludeBeforeGsheet.length + 1 + (orderedCustomerItem ? 1 : 0)}
                                      className="px-3 py-2 border-r border-slate-300 font-medium text-slate-900 align-middle whitespace-nowrap bg-white"
                                    >
                                      Exclude File
                                    </td>
                                  )}
                                  <td className="px-3 py-2 border-r border-slate-300 font-mono text-slate-800 align-middle whitespace-nowrap">
                                    {item.spec.label}
                                  </td>
                                  <td className="px-2.5 py-1.5 align-middle">
                                    {renderLocalRowControls(item)}
                                  </td>
                                </tr>
                              ))}

                              <tr>
                                <td className="px-3 py-2 border-r border-slate-300 font-mono text-slate-800 align-middle whitespace-nowrap">
                                  manual_exclude
                                </td>
                                <td className="px-2.5 py-1.5 align-middle">
                                  <div className="flex items-center gap-1.5">
                                    <input
                                      type="url"
                                      value={pathConfig.manualExcludeUrl}
                                      onChange={(e) =>
                                        setPathConfig(prev => ({ ...prev, manualExcludeUrl: e.target.value }))
                                      }
                                      placeholder={DEFAULT_MANUAL_EXCLUDE_URL}
                                      className="flex-1 min-w-0 px-2.5 py-1 border border-slate-300 rounded text-xs font-mono bg-white text-blue-700 focus:outline-none focus:ring-2 focus:ring-blue-500"
                                    />
                                    <button
                                      type="button"
                                      onClick={() => void fetchGoogleSheetExcludeCsv()}
                                      disabled={!segmentValidation.isGsheetLinked || gsheetFetchState.status === 'fetching'}
                                      className="px-2.5 py-1 rounded bg-blue-600 hover:bg-blue-700 disabled:bg-slate-200 disabled:text-slate-400 text-white text-[11px] font-semibold shrink-0"
                                    >
                                      {gsheetFetchState.status === 'fetching' ? 'Fetching...' : 'Fetch CSV'}
                                    </button>
                                  </div>
                                </td>
                              </tr>

                              {orderedCustomerItem && (
                                <tr>
                                  <td className="px-3 py-2 border-r border-slate-300 font-mono text-slate-800 align-middle whitespace-nowrap">
                                    {orderedCustomerItem.spec.label}
                                  </td>
                                  <td className="px-2.5 py-1.5 align-middle">
                                    {renderLocalRowControls(orderedCustomerItem)}
                                  </td>
                                </tr>
                              )}
                            </>
                          )}

                          {showCalled && calledItem && (
                            <tr>
                              <td className="px-3 py-2 border-r border-slate-300 font-medium text-slate-900 align-middle whitespace-nowrap">
                                Telesales Called Customers File
                              </td>
                              <td className="px-3 py-2 border-r border-slate-300 font-mono text-slate-800 align-middle whitespace-nowrap">
                                Call_Details_For_TS_Cohort
                              </td>
                              <td className="px-2.5 py-1.5 align-middle">
                                {renderLocalRowControls(calledItem)}
                              </td>
                            </tr>
                          )}
                        </tbody>
                      </table>
                    </div>
                  );
                })()}

                <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
                  <button
                    type="button"
                    onClick={() => {
                      setManualOverrideFiles({});
                      setPathConfig({
                        baseFolder: DEFAULT_BASE_FOLDER,
                        targetDateYMD: DEFAULT_TARGET_DATE_YMD,
                        overrides: {},
                        manualExcludeUrl: DEFAULT_MANUAL_EXCLUDE_URL,
                      });
                    }}
                    className="px-3 py-2 text-xs font-semibold text-rose-600 hover:bg-rose-50 rounded-lg"
                  >
                    Reset Defaults
                  </button>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        setShowMappingModal(false);
                        setActiveStep(1);
                        if (cachedFolderFiles.length > 0) {
                          void applyBaseFolderAutoMatch(cachedFolderFiles, cachedFolderRootName, pathConfig, true);
                        } else {
                          void loadSlotFromConfiguredPath('all', false);
                        }
                      }}
                      className="px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-semibold transition"
                    >
                      Save &amp; Match
                    </button>
                    <button
                      type="button"
                      onClick={() => setShowMappingModal(false)}
                      className="px-4 py-2 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-semibold"
                    >
                      Done
                    </button>
                  </div>
                </div>
              </div>
            ) : mappingModalTab === 'rules' ? (
              <div className="space-y-4">
                <form onSubmit={handleAddRule} className="bg-slate-50 p-3.5 rounded-xl border border-slate-200">
                  <div className="grid grid-cols-1 sm:grid-cols-12 gap-2.5 items-center">
                    <input
                      type="text"
                      placeholder="Keyword"
                      value={newKeyword}
                      onChange={(e) => setNewKeyword(e.target.value)}
                      required
                      className="sm:col-span-4 px-3 py-1.5 border border-slate-300 rounded-lg text-xs bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                    <input
                      type="text"
                      placeholder="Assigned Status"
                      value={newStatus}
                      onChange={(e) => setNewStatus(e.target.value)}
                      required
                      className="sm:col-span-4 px-3 py-1.5 border border-slate-300 rounded-lg text-xs bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                    <input
                      type="number"
                      min={1}
                      placeholder="Priority"
                      value={newPriority}
                      onChange={(e) => setNewPriority(Number(e.target.value))}
                      required
                      className="sm:col-span-2 px-3 py-1.5 border border-slate-300 rounded-lg text-xs bg-white tabular-nums focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                    <button
                      type="submit"
                      className="sm:col-span-2 px-3 py-1.5 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-semibold transition"
                    >
                      Add
                    </button>
                  </div>
                </form>

                <div className="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden">
                  {[...mappingRules].sort((a, b) => a.priority - b.priority).map((rule) => (
                    <div key={rule.id} className="px-3.5 py-2.5 flex items-center justify-between gap-3 hover:bg-slate-50">
                      <div className="flex items-center gap-3 min-w-0">
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-[11px] font-semibold text-slate-500">Priority</span>
                          <input
                            type="number"
                            min={1}
                            value={rule.priority}
                            onChange={(e) => updateRulePriority(rule.id, Number(e.target.value))}
                            className="w-14 px-2 py-1 border border-slate-300 rounded-md text-xs font-bold text-center text-blue-700 bg-white tabular-nums focus:outline-none focus:ring-2 focus:ring-blue-500"
                            aria-label={`Priority for ${rule.status}`}
                          />
                        </div>
                        <div className="min-w-0">
                          <p className="text-xs font-semibold text-slate-900 truncate">{rule.status}</p>
                          <p className="text-[11px] text-slate-500 font-mono truncate">{rule.keyword}</p>
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => deleteRule(rule.id)}
                        className="text-slate-400 hover:text-rose-600 p-1.5 rounded-lg shrink-0"
                        title="Delete rule"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  ))}
                </div>

                <div className="flex items-center justify-between pt-2 border-t border-slate-100">
                  <button
                    type="button"
                    onClick={resetMappingRules}
                    className="px-3 py-2 text-xs font-semibold text-rose-600 hover:bg-rose-50 rounded-lg"
                  >
                    Reset Defaults
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowMappingModal(false)}
                    className="px-4 py-2 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-semibold"
                  >
                    Done
                  </button>
                </div>
              </div>
            ) : (
              <div className="space-y-3">
                {/* Target Lead Selector */}
                <div className="flex flex-wrap items-center gap-1.5">
                  {DND_MAPPING_TARGETS.map((targetKey) => {
                    const isSelected = activeDndMappingTarget === targetKey;
                    const cfg = dndMappingConfig[targetKey];
                    const totalChecked = (cfg?.dndLists.length ?? 0) + (cfg?.leadLists.length ?? 0);
                    return (
                      <button
                        key={targetKey}
                        type="button"
                        onClick={() => setActiveDndMappingTarget(targetKey)}
                        className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border text-xs font-mono transition ${
                          isSelected
                            ? 'bg-blue-50 border-blue-400 text-blue-800 font-bold'
                            : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50 hover:text-slate-900'
                        }`}
                      >
                        <span>{targetKey}</span>
                        <span className={`px-1.5 py-0.2 rounded text-[10px] font-sans font-semibold tabular-nums ${
                          isSelected ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-500'
                        }`}>
                          {totalChecked}
                        </span>
                      </button>
                    );
                  })}
                </div>

                {/* 2-Column DND Lists & Lead MSISDN List Matrix Card */}
                <div className="border border-slate-200 rounded-xl bg-white overflow-hidden shadow-xs">
                  {/* Top Header Bar: retention_lead | All Clear X */}
                  <div className="px-4 py-2.5 border-b border-slate-200 flex items-center justify-between gap-3 bg-white">
                    <div className="flex items-center gap-2 min-w-0">
                      <span className="font-mono text-sm font-bold text-slate-900 truncate">
                        {activeDndMappingTarget}
                      </span>
                      {dndMappingSavedFeedback && (
                        <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-700 text-[11px] font-semibold">
                          <Check className="w-3 h-3" />
                          <span>Saved</span>
                        </span>
                      )}
                    </div>
                    <div className="flex items-center gap-3 shrink-0 text-xs font-semibold">
                      <button
                        type="button"
                        onClick={() => {
                          setDndMappingSavedFeedback(false);
                          setDndMappingDraft({
                            dndLists: [...DND_LIST_KEYS],
                            leadLists: [...LEAD_MSISDN_LIST_KEYS],
                          });
                        }}
                        className="text-blue-600 hover:text-blue-800 transition"
                      >
                        All
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setDndMappingSavedFeedback(false);
                          setDndMappingDraft({
                            dndLists: [],
                            leadLists: [],
                          });
                        }}
                        className="text-slate-500 hover:text-slate-800 transition"
                      >
                        Clear
                      </button>
                      <button
                        type="button"
                        onClick={() => setShowMappingModal(false)}
                        className="text-slate-400 hover:text-slate-600 p-0.5 rounded hover:bg-slate-100 transition"
                        aria-label="Close"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    </div>
                  </div>

                  {/* Two Columns: DND Lists | Lead MSISDN List */}
                  <div className="grid grid-cols-1 md:grid-cols-2 max-h-[420px] overflow-y-auto">
                    {/* Left Column: DND Lists */}
                    <div className="md:border-r border-slate-200">
                      <div className="sticky top-0 z-10 px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-700">
                        DND Lists
                      </div>
                      <div className="divide-y divide-slate-100">
                        {DND_LIST_KEYS.map((itemKey) => {
                          const checked = dndMappingDraft.dndLists.includes(itemKey);
                          return (
                            <label
                              key={itemKey}
                              className={`flex items-center gap-3 px-4 py-2.5 cursor-pointer select-none transition ${
                                checked ? 'bg-blue-50/45 hover:bg-blue-50/75' : 'bg-white hover:bg-slate-50'
                              }`}
                            >
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={() => {
                                  setDndMappingSavedFeedback(false);
                                  setDndMappingDraft(prev => ({
                                    ...prev,
                                    dndLists: checked
                                      ? prev.dndLists.filter(x => x !== itemKey)
                                      : [...prev.dndLists, itemKey],
                                  }));
                                }}
                                className="w-4 h-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500 accent-blue-600 cursor-pointer shrink-0"
                              />
                              <span className="font-mono text-xs text-slate-800">{itemKey}</span>
                            </label>
                          );
                        })}
                      </div>
                    </div>

                    {/* Right Column: Lead MSISDN List */}
                    <div className="border-t md:border-t-0 border-slate-200">
                      <div className="sticky top-0 z-10 px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-700">
                        Lead MSISDN List
                      </div>
                      <div className="divide-y divide-slate-100">
                        {LEAD_MSISDN_LIST_KEYS.map((leadKey) => {
                          const checked = dndMappingDraft.leadLists.includes(leadKey);
                          return (
                            <label
                              key={leadKey}
                              className={`flex items-center gap-3 px-4 py-2.5 cursor-pointer select-none transition ${
                                checked ? 'bg-blue-50/45 hover:bg-blue-50/75' : 'bg-white hover:bg-slate-50'
                              }`}
                            >
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={() => {
                                  setDndMappingSavedFeedback(false);
                                  setDndMappingDraft(prev => ({
                                    ...prev,
                                    leadLists: checked
                                      ? prev.leadLists.filter(x => x !== leadKey)
                                      : [...prev.leadLists, leadKey],
                                  }));
                                }}
                                className="w-4 h-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500 accent-blue-600 cursor-pointer shrink-0"
                              />
                              <span className="font-mono text-xs text-slate-800">{leadKey}</span>
                            </label>
                          );
                        })}
                      </div>
                    </div>
                  </div>

                  {/* Footer: Reset Defaults | Cancel | Select */}
                  <div className="px-4 py-3 border-t border-slate-200 bg-white flex flex-wrap items-center justify-between gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        const fresh = cloneDefaultDndMappingConfig();
                        setDndMappingConfig(fresh);
                        setDndMappingDraft({
                          dndLists: [...fresh[activeDndMappingTarget].dndLists],
                          leadLists: [...fresh[activeDndMappingTarget].leadLists],
                        });
                        setDndMappingSavedFeedback(true);
                      }}
                      className="px-3 py-1.5 text-xs font-semibold text-rose-600 hover:bg-rose-50 rounded-lg transition"
                    >
                      Reset Defaults
                    </button>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          const savedRule = dndMappingConfig[activeDndMappingTarget];
                          setDndMappingDraft({
                            dndLists: [...savedRule.dndLists],
                            leadLists: [...savedRule.leadLists],
                          });
                          setDndMappingSavedFeedback(false);
                          setShowMappingModal(false);
                        }}
                        className="px-4 py-1.5 border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 rounded-lg text-xs font-semibold transition"
                      >
                        Cancel
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setDndMappingConfig(prev => ({
                            ...prev,
                            [activeDndMappingTarget]: {
                              dndLists: [...dndMappingDraft.dndLists],
                              leadLists: [...dndMappingDraft.leadLists],
                            },
                          }));
                          setDndMappingSavedFeedback(true);
                        }}
                        className="px-4 py-1.5 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-semibold transition shadow-xs"
                      >
                        Select
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            )}
          </div>
        </div>
      )}
      {/* File Preview Modal (accessible from Step 1 Selected & Uploaded files) */}
      {previewModalTarget && (
        <div
          onClick={() => setPreviewModalTarget(null)}
          className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 flex items-center justify-center p-4"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="bg-white rounded-2xl shadow-2xl max-w-6xl w-full p-5 space-y-4 border border-slate-200 max-h-[90vh] flex flex-col"
          >
            <div className="flex items-start justify-between gap-3 border-b border-slate-100 pb-3 shrink-0">
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="px-2 py-0.5 rounded bg-indigo-50 border border-indigo-200 text-indigo-700 text-[11px] font-bold uppercase">
                    {previewModalTarget.slotLabel}
                  </span>
                  <h3 className="text-base font-bold text-slate-900 truncate">{previewModalTarget.title}</h3>
                  {previewModalTarget.sizeBytes ? (
                    <span className="text-xs font-medium text-slate-400">
                      ({formatFileSize(previewModalTarget.sizeBytes)})
                    </span>
                  ) : null}
                </div>
                <p className="text-xs text-slate-500 mt-0.5">
                  {previewState.loading
                    ? 'Reading preview rows...'
                    : `Showing ${previewState.rows.length} rows${previewState.truncated ? ' (first 100 rows)' : ''}`}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setPreviewModalTarget(null)}
                className="text-slate-400 hover:text-slate-600 p-1.5 rounded-lg hover:bg-slate-100 shrink-0"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {previewState.sheetNames.length > 1 && (
              <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                {previewState.sheetNames.map(sName => (
                  <button
                    key={sName}
                    type="button"
                    onClick={() =>
                      void loadFilePreviewData(
                        { file: previewModalTarget.file, stored: previewModalTarget.stored },
                        sName
                      )
                    }
                    className={`px-3 py-1 rounded-md text-xs font-semibold transition ${
                      previewState.activeSheetName === sName
                        ? 'bg-indigo-600 text-white'
                        : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                    }`}
                  >
                    {sName}
                  </button>
                ))}
              </div>
            )}

            <div className="flex-1 min-h-0 overflow-hidden flex flex-col">
              {previewState.loading ? (
                <div className="py-16 flex items-center justify-center gap-2 text-sm text-slate-500">
                  <Loader2 className="w-5 h-5 animate-spin text-indigo-600" />
                  <span>Loading file preview...</span>
                </div>
              ) : previewState.error ? (
                <div className="p-4 rounded-xl bg-rose-50 border border-rose-200 text-sm text-rose-700">
                  {previewState.error}
                </div>
              ) : previewState.rows.length === 0 ? (
                <div className="py-12 text-center text-sm text-slate-400">
                  No previewable rows found in this sheet.
                </div>
              ) : (
                <div className="overflow-auto flex-1 border border-slate-200 rounded-xl">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="sticky top-0 bg-slate-100 z-10">
                      <tr className="border-b border-slate-200 text-slate-600 font-bold">
                        {Array.from({ length: previewState.maxCols }, (_, cIdx) => (
                          <th key={cIdx} className="px-3 py-2 whitespace-nowrap border-r border-slate-200 last:border-r-0">
                            {indexToColLetters(cIdx)}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-slate-700">
                      {previewState.rows.map((row, rIdx) => (
                        <tr key={rIdx} className={rIdx === 0 ? 'bg-indigo-50/50 font-semibold text-slate-900' : 'hover:bg-slate-50'}>
                          {Array.from({ length: previewState.maxCols }, (_, cIdx) => (
                            <td key={cIdx} className="px-3 py-1.5 whitespace-nowrap border-r border-slate-100 last:border-r-0 max-w-[280px] truncate" title={row[cIdx] || ''}>
                              {row[cIdx] || ''}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>

            <div className="flex items-center justify-end pt-2 border-t border-slate-100 shrink-0">
              <button
                type="button"
                onClick={() => setPreviewModalTarget(null)}
                className="px-4 py-2 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-sm font-medium"
              >
                Close
              </button>
            </div>
          </div>
        </div>
      )}
      {showRemovedRowsModal && (
        <div
          onClick={() => setShowRemovedRowsModal(false)}
          className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 flex items-center justify-center p-4"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-4xl max-h-[90vh] flex flex-col overflow-hidden"
          >
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between bg-slate-50">
              <div>
                <h3 className="text-base font-bold text-slate-900">DND Check Removed Rows Preview</h3>
                <p className="text-xs text-slate-500">Showing {dndCheckRemoveCount.toLocaleString()} removed MSISDN records</p>
              </div>
              <button
                onClick={() => setShowRemovedRowsModal(false)}
                className="p-1.5 hover:bg-slate-200 rounded-lg text-slate-600"
                aria-label="Close modal"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <div className="flex-1 overflow-auto p-6">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-100 border-b border-slate-200 font-bold text-slate-700">
                    <th className="px-4 py-2.5">#</th>
                    <th className="px-4 py-2.5">MSISDN</th>
                    <th className="px-4 py-2.5">CLM Mapping</th>
                    <th className="px-4 py-2.5">Removal Reason (Match)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 font-mono">
                  {mainCohortEnrichedRows.filter(r => !r.isHeader && (r.aa || r.ab || r.ac || r.ad)).length === 0 ? (
                    <tr>
                      <td colSpan={4} className="px-4 py-8 text-center text-slate-400">
                        No removed rows found.
                      </td>
                    </tr>
                  ) : (
                    mainCohortEnrichedRows
                      .filter(r => !r.isHeader && (r.aa || r.ab || r.ac || r.ad))
                      .slice(0, 500)
                      .map((row, idx) => {
                        const reasons = [row.aa, row.ab, row.ac, row.ad].filter(Boolean).join(', ');
                        return (
                          <tr key={`${row.msisdn}-${idx}`} className="hover:bg-slate-50">
                            <td className="px-4 py-2 text-slate-500">{idx + 1}</td>
                            <td className="px-4 py-2 font-semibold text-slate-900">{row.msisdn}</td>
                            <td className="px-4 py-2 text-slate-700">{row.clmMapping || '—'}</td>
                            <td className="px-4 py-2 text-rose-600 font-sans">{reasons || 'DND Excluded'}</td>
                          </tr>
                        );
                      })
                  )}
                </tbody>
              </table>
            </div>
            <div className="px-6 py-3 border-t border-slate-200 bg-slate-50 flex justify-end">
              <button
                onClick={() => setShowRemovedRowsModal(false)}
                className="px-4 py-2 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-semibold"
              >
                Close
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
