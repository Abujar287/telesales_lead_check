/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useRef, useEffect } from 'react';
import {
  FileSpreadsheet, Upload, Download,
  Trash2, FolderOpen, Layers, Settings,
  AlertCircle, ChevronLeft, ChevronRight, MoreVertical, X, Loader2,
  CheckCircle2, ArrowRight, ArrowLeft, ShieldBan, PhoneCall, ChevronDown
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

type UploadSlot = 'lead' | 'dnd' | 'call';

interface StoredFile {
  fileName: string;
  uploadSlot?: UploadSlot;
  isCohort: boolean;
  isMainCohort?: boolean;
  msisdns?: string[];
  cohortRows?: CohortCallRow[];
  mainCohortSheetName?: string;
  mainCohortRows?: MainCohortRow[];
  mainCohortBuffer?: ArrayBuffer;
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

const DEFAULT_MAPPING_RULES: MappingRule[] = [
  { id: '1', keyword: 'kam tagged customer list', status: 'KAM Tagged Customer', priority: 1 },
  { id: '2', keyword: 'metabase dnd list', status: 'Metabase DND', priority: 2 },
  { id: '3', keyword: 'manual exclude list', status: 'Manual Exclude List', priority: 3 },
  { id: '4', keyword: 'recent_ordered_customer', status: 'Recent Ordered Customer', priority: 4 },
  { id: '5', keyword: 'partner ordered customer list', status: 'Ordered Customer', priority: 5 },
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

export default function App() {
  const [mappingRules, setMappingRules] = useState<MappingRule[]>(() => {
    const saved = localStorage.getItem('msisdn_mapping_rules');
    if (saved) {
      try { return JSON.parse(saved); } catch { /* fallback */ }
    }
    return DEFAULT_MAPPING_RULES;
  });

  const [showMappingModal, setShowMappingModal] = useState<boolean>(false);
  const [showMenuDropdown, setShowMenuDropdown] = useState<boolean>(false);
  const [showExportDropdown, setShowExportDropdown] = useState<boolean>(false);
  const [newKeyword, setNewKeyword] = useState<string>('');
  const [newStatus, setNewStatus] = useState<string>('');
  const [newPriority, setNewPriority] = useState<number>(6);

  const [activeStep, setActiveStep] = useState<1 | 2 | 3>(1);
  const [hasSubmitted, setHasSubmitted] = useState<boolean>(false);

  const [uploadedFilesMap, setUploadedFilesMap] = useState<Map<string, StoredFile>>(new Map());
  const [pendingSlotFiles, setPendingSlotFiles] = useState<Record<UploadSlot, File[]>>({
    lead: [],
    dnd: [],
    call: [],
  });
  const [todayYMD, setTodayYMD] = useState<string>(() => getTodayYMD());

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

  // Non-custom date ranges auto-sync on calendar day rollover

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

  const [activePreviewTab, setActivePreviewTab] = useState<'main' | 'cohort' | 'mainCohort' | 'sbuSummary'>('main');
  const [segmentFilter, setSegmentFilter] = useState<string>('ALL');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [rowsPerPage] = useState<number>(25);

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
  const menuRef = useRef<HTMLDivElement>(null);
  const exportMenuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(event.target as Node)) {
        setShowMenuDropdown(false);
      }
      if (exportMenuRef.current && !exportMenuRef.current.contains(event.target as Node)) {
        setShowExportDropdown(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  useEffect(() => {
    localStorage.setItem('msisdn_mapping_rules', JSON.stringify(mappingRules));
  }, [mappingRules]);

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

  const getStatusAndPriority = (fileName: string): { status: string; priority: number } => {
    const lowerName = fileName.toLowerCase();
    const sortedRules = [...mappingRules].sort((a, b) => a.priority - b.priority);
    for (const rule of sortedRules) {
      if (lowerName.includes(rule.keyword.toLowerCase())) {
        return { status: rule.status, priority: rule.priority };
      }
    }
    const cleanName = fileName.replace(/\.[^/.]+$/, '').replace(/[_-_]/g, ' ').trim();
    return { status: cleanName || 'Unknown', priority: 6 };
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
    const bytes = new Uint8Array(data.slice(0));
    if (bytes.length < 30 || bytes[0] !== 0x50 || bytes[1] !== 0x4b || bytes[2] !== 0x03 || bytes[3] !== 0x04) {
      return bytes;
    }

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
            view.setUint16(localOffset + 6, lfhFlags & ~0x0008, true);
            view.setUint32(localOffset + 14, crc32, true);
            view.setUint32(localOffset + 18, csz, true);
            view.setUint32(localOffset + 22, usz, true);
          }
        }

        cursor += 46 + nameLen + extraLen + commentLen;
      }
    } catch {
      return new Uint8Array(data);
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

  const extractStandardMsisdns = (worksheet: XLSX.WorkSheet): string[] => {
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
    worksheet: XLSX.WorkSheet,
    sheetSource: 'Sheet1' | 'Sheet2',
    dateCache: Map<string | number, { ymd: string; utc: number } | null>,
    date1904 = false
  ): CohortCallRow[] => {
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

  const extractMainCohortRows = (worksheet: XLSX.WorkSheet): MainCohortRow[] => {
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
        if (!ws) continue;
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
    if (removed?.isMainCohort && (activePreviewTab === 'mainCohort' || activePreviewTab === 'sbuSummary')) {
      setActivePreviewTab('main');
      setCurrentPage(1);
    }
  };

  const clearAllFiles = () => {
    setUploadedFilesMap(new Map());
    setPendingSlotFiles({ lead: [], dnd: [], call: [] });
    setHasSubmitted(false);
    setNoticeMsg(null);
    setErrorMsg(null);
    if (activePreviewTab === 'mainCohort' || activePreviewTab === 'sbuSummary') {
      setActivePreviewTab('main');
      setCurrentPage(1);
    }
  };

  const stageSlotFiles = (slot: UploadSlot, fileList: FileList | File[] | null | undefined) => {
    if (!fileList || fileList.length === 0) return;
    const incoming = Array.from(fileList);
    const validXlsx: File[] = [];
    const invalidNames: string[] = [];

    for (let i = 0; i < incoming.length; i++) {
      const f = incoming[i];
      if (f.name.toLowerCase().endsWith('.xlsx')) {
        validXlsx.push(f);
      } else {
        invalidNames.push(f.name);
      }
    }

    if (invalidNames.length > 0) {
      setErrorMsg(`Only .xlsx files are supported. Skipped: ${invalidNames.join(', ')}`);
    } else {
      setErrorMsg(null);
    }

    if (validXlsx.length === 0) return;

    setPendingSlotFiles(prev => {
      if (slot === 'lead') {
        return { ...prev, lead: [validXlsx[validXlsx.length - 1]] };
      }
      const nextSlot = [...prev[slot]];
      const byNameLower = new Map<string, number>();
      for (let i = 0; i < nextSlot.length; i++) {
        byNameLower.set(nextSlot[i].name.toLowerCase(), i);
      }
      for (let i = 0; i < validXlsx.length; i++) {
        const f = validXlsx[i];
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
      setPendingSlotFiles({ lead: [], dnd: [], call: [] });
    }
  };

  const totalPendingCount =
    pendingSlotFiles.lead.length + pendingSlotFiles.dnd.length + pendingSlotFiles.call.length;

  const processPendingUpload = async () => {
    const queued: Array<{ slot: UploadSlot; file: File }> = [
      ...pendingSlotFiles.lead.map(file => ({ slot: 'lead' as const, file })),
      ...pendingSlotFiles.dnd.map(file => ({ slot: 'dnd' as const, file })),
      ...pendingSlotFiles.call.map(file => ({ slot: 'call' as const, file })),
    ];
    if (queued.length === 0) return;

    setIsLoading(true);
    setUploadProgress(0);
    setLoadingProgress(`Starting upload of ${queued.length} .xlsx file${queued.length > 1 ? 's' : ''}...`);
    setErrorMsg(null);
    setNoticeMsg(null);

    const yieldFrame = () => new Promise<void>(r => setTimeout(r, 16));
    const totalBytes = queued.reduce((acc, item) => acc + Math.max(item.file.size, 1), 0) || 1;
    let completedBytes = 0;

    try {
      await yieldFrame();
      const newMap = new Map(uploadedFilesMap);
      let hasCohortFile = false;
      let hasMainCohortFile = false;
      let hadFileError = false;
      const dateCache = new Map<string | number, { ymd: string; utc: number } | null>();

      for (let i = 0; i < queued.length; i++) {
        const { slot, file } = queued[i];
        const fileBytes = Math.max(file.size, 1);
        const setFileStageProgress = (fraction: number, message: string) => {
          const pct = Math.min(99, Math.max(0, Math.round(((completedBytes + fileBytes * fraction) / totalBytes) * 100)));
          setUploadProgress(prev => (prev === null ? pct : Math.max(prev, pct)));
          setLoadingProgress(message);
        };

        setFileStageProgress(0.05, `Reading file ${i + 1} of ${queued.length}: ${file.name}...`);
        await yieldFrame();

        const lowerName = file.name.toLowerCase();
        const isMcFile = slot === 'lead' || isMainCohortFileName(file.name);
        const data = await file.arrayBuffer();

        setFileStageProgress(0.25, `Parsing workbook ${i + 1} of ${queued.length}: ${file.name}...`);
        await yieldFrame();

        const workbook = readWorkbookSafely(data, isMcFile);
        const date1904 = Boolean((workbook as any).Workbook?.WBProps?.date1904);

        setFileStageProgress(0.55, `Extracting records from ${file.name}...`);
        await yieldFrame();

        if (isMcFile) {
          const mcSheetName =
            workbook.SheetNames.find(n => n.trim().toLowerCase() === 'main_cohort') ||
            workbook.SheetNames.find(n => n.trim().toLowerCase().replace(/[\s-]+/g, '_') === 'main_cohort') ||
            (slot === 'lead' ? workbook.SheetNames[0] : undefined);

          if (!mcSheetName) {
            setErrorMsg(`File "${file.name}" does not contain a "main_cohort" tab.`);
            hadFileError = true;
            completedBytes += fileBytes;
            continue;
          }

          setFileStageProgress(0.75, `Reading ${mcSheetName} tab from ${file.name}...`);
          await yieldFrame();

          const mcRows = extractMainCohortRows(workbook.Sheets[mcSheetName]);
          for (const [existingKey, existingStored] of Array.from(newMap.entries())) {
            if (existingStored.isMainCohort || existingStored.uploadSlot === 'lead') {
              newMap.delete(existingKey);
            }
          }

          newMap.set(lowerName, {
            fileName: file.name,
            uploadSlot: 'lead',
            isCohort: false,
            isMainCohort: true,
            mainCohortSheetName: mcSheetName,
            mainCohortRows: mcRows,
            mainCohortBuffer: data,
          });
          hasMainCohortFile = true;
          setFileStageProgress(0.95, `Loaded ${mcRows.length.toLocaleString()} rows from ${file.name}`);
        } else if (slot === 'call' || isCohortWorkbook(lowerName, workbook)) {
          hasCohortFile = true;
          setFileStageProgress(0.65, `Parsing Sheet1 for ${file.name}...`);
          await yieldFrame();

          const sheetNames = workbook.SheetNames;
          const s1Name =
            sheetNames.find(n => n.toLowerCase().trim() === 'sheet1') ||
            sheetNames.find(n => n.toLowerCase().includes('dial')) ||
            sheetNames[0];
          const s2Name =
            sheetNames.find(n => n.toLowerCase().trim() === 'sheet2') ||
            sheetNames.find(n => n.toLowerCase().includes('ans') && n !== s1Name) ||
            sheetNames.find(n => n !== s1Name);

          const s1Rows = s1Name ? extractCohortSheetRows(workbook.Sheets[s1Name], 'Sheet1', dateCache, date1904) : [];
          setFileStageProgress(0.82, `Parsing Sheet2 for ${file.name}...`);
          await yieldFrame();

          const s2Rows = s2Name && s2Name !== s1Name ? extractCohortSheetRows(workbook.Sheets[s2Name], 'Sheet2', dateCache, date1904) : [];

          newMap.set(lowerName, {
            fileName: file.name,
            uploadSlot: 'call',
            isCohort: true,
            cohortRows: s1Rows.concat(s2Rows)
          });
          setFileStageProgress(0.96, `Loaded ${(s1Rows.length + s2Rows.length).toLocaleString()} cohort rows from ${file.name}`);
        } else {
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const msisdns = worksheet ? extractStandardMsisdns(worksheet) : [];

          newMap.set(lowerName, {
            fileName: file.name,
            uploadSlot: 'dnd',
            isCohort: false,
            msisdns
          });
          setFileStageProgress(0.96, `Loaded ${msisdns.length.toLocaleString()} MSISDNs from ${file.name}`);
        }

        completedBytes += fileBytes;
      }

      setUploadProgress(100);
      setLoadingProgress('Finalizing uploaded files...');
      await new Promise<void>(r => setTimeout(r, 180));

      setUploadedFilesMap(newMap);
      setPendingSlotFiles({ lead: [], dnd: [], call: [] });
      if (hasMainCohortFile) {
        setActivePreviewTab('mainCohort');
        setCurrentPage(1);
      } else if (hasCohortFile) {
        setActivePreviewTab('cohort');
        setCurrentPage(1);

        const nextMasterSet = new Set<string>();
        const nextCohortRows: CohortCallRow[] = [];
        newMap.forEach((stored) => {
          if (stored.isCohort && stored.cohortRows) {
            for (let k = 0; k < stored.cohortRows.length; k++) {
              nextCohortRows.push(stored.cohortRows[k]);
            }
          } else if (!stored.isCohort && !stored.isMainCohort && stored.msisdns) {
            for (let k = 0; k < stored.msisdns.length; k++) {
              nextMasterSet.add(stored.msisdns[k]);
            }
          }
        });
        if (nextCohortRows.length === 0) {
          setNoticeMsg({
            type: 'warning',
            text: 'Call Details file was loaded, but 0 rows were found in Sheet1 / Sheet2.'
          });
        } else {
          const diag = getCohortMatchDiagnostic(nextCohortRows, submittedCohortSegments, todayYMD, nextMasterSet);
          if (diag) {
            setNoticeMsg({ type: 'warning', text: diag });
          }
        }
      }

      if (!hadFileError && newMap.size > 0) {
        setNoticeMsg(prev => prev ?? {
          type: 'success',
          text: `Uploaded ${queued.length} .xlsx file${queued.length > 1 ? 's' : ''}. Configure DND criteria and click Submit.`
        });
        setActiveStep(2);
      }
    } catch (err: any) {
      console.error(err);
      setErrorMsg('Error processing files: ' + (err.message || 'Unknown error'));
    } finally {
      setIsLoading(false);
      setUploadProgress(null);
      setLoadingProgress('');
      if (leadInputRef.current) leadInputRef.current.value = '';
      if (dndInputRef.current) dndInputRef.current.value = '';
      if (callInputRef.current) callInputRef.current.value = '';
    }
  };

  const { rawRowsCount, deduplicatedRecords, duplicatesRemovedCount, statusCategoriesCount } = useMemo(() => {
    let raw = 0;
    const allRecords: ProcessedRecord[] = [];

    uploadedFilesMap.forEach((stored) => {
      if (!stored.isCohort && !stored.isMainCohort && stored.msisdns) {
        const { status, priority } = getStatusAndPriority(stored.fileName);
        const list = stored.msisdns;
        for (let i = 0; i < list.length; i++) {
          raw++;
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
    const uniqueStatuses = new Set<string>();
    let dups = 0;

    for (let i = 0; i < allRecords.length; i++) {
      const rec = allRecords[i];
      if (msisdnMap.has(rec.msisdn)) {
        dups++;
      } else {
        msisdnMap.set(rec.msisdn, rec);
        uniqueStatuses.add(rec.status);
      }
    }

    return {
      rawRowsCount: raw,
      deduplicatedRecords: Array.from(msisdnMap.values()),
      duplicatesRemovedCount: dups,
      statusCategoriesCount: uniqueStatuses.size,
    };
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
      orderedCustomerCount,
      allDndUniqueCount,
      acquisitionCalledCount,
      retentionCalledCount,
    };
  }, [deduplicatedRecords, filteredCohortRows]);

  const mainCohortFile = useMemo(() => {
    let found: StoredFile | null = null;
    uploadedFilesMap.forEach((stored) => {
      if (stored.isMainCohort) {
        found = stored;
      }
    });
    return found as StoredFile | null;
  }, [uploadedFilesMap]);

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

  const mainCohortReportDateLabel = useMemo(() => {
    if (mainCohortFile?.fileName) {
      const base = mainCohortFile.fileName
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
  }, [mainCohortFile, submittedCohortSegments, todayYMD]);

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

  const mainCohortEnrichedRows = useMemo((): MainCohortEnrichedRow[] => {
    if (!mainCohortFile?.mainCohortRows || mainCohortFile.mainCohortRows.length === 0) {
      return [];
    }

    const allDndSet = new Set<string>();
    const orderedSet = new Set<string>();
    for (let i = 0; i < visibleMainRows.length; i++) {
      const rec = visibleMainRows[i];
      const key = rec.msisdn.trim();
      if (!key) continue;
      if (rec.status.trim().toLowerCase() === 'ordered customer') {
        orderedSet.add(key);
      } else {
        allDndSet.add(key);
      }
    }

    const acqSet = new Set<string>();
    const retSet = new Set<string>();
    for (let i = 0; i < filteredCohortRows.length; i++) {
      const r = filteredCohortRows[i];
      const key = r.msisdn.trim();
      if (!key) continue;
      if (r.matchedSegment.startsWith('Acquisition')) {
        acqSet.add(key);
      } else if (r.matchedSegment.startsWith('Retention')) {
        retSet.add(key);
      }
    }

    const { allDndLabel, acqLabel, retLabel, orderedLabel } = cohortLookupLabels;
    const lookupCache = new Map<string, { aa: string; ab: string; ac: string; ad: string }>();
    const srcRows = mainCohortFile.mainCohortRows;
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
        const scope = getClmDndScope(clmNorm);
        matched = {
          aa: allDndSet.has(key) ? allDndLabel : '',
          ab: scope.acq && acqSet.has(key) ? acqLabel : '',
          ac: scope.ret && retSet.has(key) ? retLabel : '',
          ad: scope.ordered && orderedSet.has(key) ? orderedLabel : '',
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

    return out;
  }, [mainCohortFile, visibleMainRows, filteredCohortRows, cohortLookupLabels]);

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

  const currentPreviewData = useMemo(() => {
    if (activePreviewTab === 'main') {
      return visibleMainRows.map((r, idx) => ({
        id: idx + 1,
        col1: r.msisdn,
        col2: r.status,
        col3: `Priority ${r.priority}`,
        col4: '',
        col5: '',
        col6: '',
        isDndMatched: false,
      }));
    }
    if (activePreviewTab === 'mainCohort') {
      return mainCohortDataRows.map((r, idx) => ({
        id: idx + 1,
        col1: r.msisdn,
        col2: r.clmMapping,
        col3: '',
        col4: '',
        col5: '',
        col6: '',
        isDndMatched: Boolean(r.aa || r.ab || r.ac || r.ad),
      }));
    }
    return visibleCohortRows.map((r, idx) => ({
      id: idx + 1,
      col1: r.dateStr,
      col2: r.msisdn,
      col3: r.status,
      col4: r.matchedSegment,
      col5: r.sheetSource,
      col6: '',
      isDndMatched: false,
    }));
  }, [activePreviewTab, visibleMainRows, mainCohortDataRows, visibleCohortRows]);

  const totalPages = Math.ceil(currentPreviewData.length / rowsPerPage) || 1;
  const paginatedPreviewData = useMemo(() => {
    const start = (currentPage - 1) * rowsPerPage;
    return currentPreviewData.slice(start, start + rowsPerPage);
  }, [currentPreviewData, currentPage, rowsPerPage]);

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
      const mcRows = mainCohortFile?.mainCohortRows ?? [];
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

      const diag = getCohortMatchDiagnostic(cohortRows, committed, todayYMD, masterMsisdnSet);
      if (diag) {
        setNoticeMsg({ type: 'warning', text: diag });
      } else {
        setNoticeMsg({
          type: 'success',
          text: 'DND criteria & date filters applied. Ready to review and export.'
        });
      }

      setCalcProgress(100);
      setCalcStatus('Calculation complete');
      await new Promise<void>(r => setTimeout(r, 260));
      setActiveStep(3);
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

  const computeCrc32 = (bytes: Uint8Array): number => {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  };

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

  const countSstEntries = (sharedStringsXml: string): number => {
    let pos = 0;
    let count = 0;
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
      count++;
      if (sharedStringsXml[siOpenEnd - 1] === '/') {
        pos = siOpenEnd + 1;
      } else {
        const siEnd = sharedStringsXml.indexOf('</si>', siOpenEnd + 1);
        pos = siEnd >= 0 ? siEnd + 5 : siOpenEnd + 1;
      }
    }
    return count;
  };

  const appendSharedStringsXml = (
    existingXmlRaw: string | null,
    stringsToAdd: string[]
  ): { xml: string; indices: number[]; emptySstSet: Set<string>; createdNew: boolean } => {
    const existingXml = existingXmlRaw ? existingXmlRaw.replace(/^\uFEFF/, '') : null;
    const addedSiXml = stringsToAdd.map(s => `<si><t>${escapeXmlText(s)}</t></si>`).join('');
    if (!existingXml) {
      const indices = stringsToAdd.map((_, idx) => idx);
      const xml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${stringsToAdd.length}" uniqueCount="${stringsToAdd.length}">` +
        addedSiXml +
        '</sst>';
      return { xml, indices, emptySstSet: new Set<string>(), createdNew: true };
    }

    const emptySstSet = parseEmptySstIndices(existingXml);
    const baseCount = countSstEntries(existingXml);
    const indices = stringsToAdd.map((_, idx) => baseCount + idx);

    const openIdx = existingXml.indexOf('<sst');
    if (openIdx < 0) {
      return { xml: existingXml, indices, emptySstSet, createdNew: false };
    }
    const openEnd = existingXml.indexOf('>', openIdx);
    if (openEnd < 0) {
      return { xml: existingXml, indices, emptySstSet, createdNew: false };
    }

    let openTag = existingXml.slice(openIdx, openEnd + 1);
    const isSelfClosing = openTag.endsWith('/>');
    const newUniqueCount = baseCount + stringsToAdd.length;
    const countMatch = /\bcount="(\d+)"/.exec(openTag);
    const nextTotalCount = countMatch ? Number(countMatch[1]) + stringsToAdd.length : newUniqueCount;

    if (countMatch) {
      openTag = openTag.replace(/\bcount="\d+"/, `count="${nextTotalCount}"`);
    } else if (isSelfClosing) {
      openTag = openTag.slice(0, -2) + ` count="${nextTotalCount}"/>`;
    } else {
      openTag = openTag.slice(0, -1) + ` count="${nextTotalCount}">`;
    }

    if (/\buniqueCount="\d+"/.test(openTag)) {
      openTag = openTag.replace(/\buniqueCount="\d+"/, `uniqueCount="${newUniqueCount}"`);
    } else if (openTag.endsWith('/>')) {
      openTag = openTag.slice(0, -2) + ` uniqueCount="${newUniqueCount}"/>`;
    } else {
      openTag = openTag.slice(0, -1) + ` uniqueCount="${newUniqueCount}">`;
    }

    let updatedXml: string;
    if (isSelfClosing) {
      updatedXml =
        existingXml.slice(0, openIdx) +
        openTag.slice(0, -2) + '>' +
        addedSiXml +
        '</sst>' +
        existingXml.slice(openEnd + 1);
    } else {
      const extIdx = existingXml.indexOf('<extLst', openEnd + 1);
      const closeIdx = existingXml.indexOf('</sst>', openEnd + 1);
      const insertAt = extIdx >= 0 && (closeIdx < 0 || extIdx < closeIdx) ? extIdx : closeIdx;
      if (insertAt < 0) {
        updatedXml = existingXml;
      } else {
        updatedXml =
          existingXml.slice(0, openIdx) +
          openTag +
          existingXml.slice(openEnd + 1, insertAt) +
          addedSiXml +
          existingXml.slice(insertAt);
      }
    }

    return { xml: updatedXml, indices, emptySstSet, createdNew: false };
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
    highlightLookupXfId: number;
    summaryYearXfId: number;
    summaryPctXfId: number;
    summarySubtotalXfId: number;
    summaryTotalNumCommaXfId: number;
    summaryTotalNumPlainXfId: number;
    summaryTotalPctXfId: number;
    summaryTitleXfId: number;
    getHighlightXf: (origXfId: number, forceIntFmt: boolean) => number;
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
        highlightLookupXfId: 0,
        summaryYearXfId: 0,
        summaryPctXfId: 0,
        summarySubtotalXfId: 0,
        summaryTotalNumCommaXfId: 0,
        summaryTotalNumPlainXfId: 0,
        summaryTotalPctXfId: 0,
        summaryTitleXfId: 0,
        getHighlightXf: () => 0,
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
    const highlightFillId = baseFillCount + 2;
    const thinBorderId = baseBorderCount;

    const appendedFonts =
      '<font><sz val="10.5"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="10.5"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="10.5"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="11"/><color rgb="FF1E1B4B"/><name val="Calibri"/><family val="2"/></font>';
    const appendedFills =
      '<fill><patternFill patternType="solid"><fgColor rgb="FF26105B"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>';
    const appendedBorders =
      '<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border>';

    const headerXfId = baseXfCount;
    const intDataXfId = baseXfCount + 1;
    const lookupCellXfId = baseXfCount + 2;
    const summaryDataXfId = baseXfCount + 3;
    const summaryNumXfId = baseXfCount + 4;
    const summaryTotalXfId = baseXfCount + 5;
    const highlightLookupXfId = baseXfCount + 6;
    const summaryYearXfId = baseXfCount + 7;
    const summaryPctXfId = baseXfCount + 8;
    const summarySubtotalXfId = baseXfCount + 9;
    const summaryTotalNumCommaXfId = baseXfCount + 10;
    const summaryTotalNumPlainXfId = baseXfCount + 11;
    const summaryTotalPctXfId = baseXfCount + 12;
    const summaryTitleXfId = baseXfCount + 13;

    const STATIC_XF_COUNT = 14;
    const appendedStaticXfs =
      `<xf numFmtId="0" fontId="${headerFontId}" fillId="${headerFillId}" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="1" fontId="${dataFontId}" fillId="0" borderId="0"${xfIdAttr} applyNumberFormat="1" applyFont="1"/>` +
      `<xf numFmtId="0" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyBorder="1"/>` +
      `<xf numFmtId="0" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>` +
      `<xf numFmtId="3" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="0" fontId="${totalFontId}" fillId="${totalFillId}" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="0" fontId="${dataFontId}" fillId="${highlightFillId}" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyFill="1" applyBorder="1"/>` +
      `<xf numFmtId="1" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="9" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="0" fontId="${totalFontId}" fillId="0" borderId="${thinBorderId}"${xfIdAttr} applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>` +
      `<xf numFmtId="3" fontId="${totalFontId}" fillId="${totalFillId}" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="1" fontId="${totalFontId}" fillId="${totalFillId}" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="9" fontId="${totalFontId}" fillId="${totalFillId}" borderId="${thinBorderId}"${xfIdAttr} applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
      `<xf numFmtId="0" fontId="${titleFontId}" fillId="0" borderId="0"${xfIdAttr} applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>`;

    const dynamicXfs: string[] = [];
    const highlightXfCache = new Map<string, number>();
    highlightXfCache.set(`0|${dataFontId}|`, highlightLookupXfId);

    const borderedXfCache = new Map<string, number>();
    borderedXfCache.set(`0|${dataFontId}|0|`, lookupCellXfId);

    const getHighlightXf = (origXfId: number, forceIntFmt: boolean): number => {
      const meta = origXfMeta[origXfId] || { numFmtId: 0, fontId: dataFontId, fillId: 0, alignmentXml: '' };
      const numFmtId = forceIntFmt && meta.numFmtId === 0 ? 1 : meta.numFmtId;
      const fontId = origXfId > 0 && meta.fontId < baseFontCount ? meta.fontId : dataFontId;
      const cacheKey = `${numFmtId}|${fontId}|${meta.alignmentXml}`;
      const existing = highlightXfCache.get(cacheKey);
      if (existing !== undefined) return existing;

      const newXfId = baseXfCount + STATIC_XF_COUNT + dynamicXfs.length;
      const numFmtAttr = numFmtId !== 0 ? ' applyNumberFormat="1"' : '';
      const alignAttr = meta.alignmentXml ? ' applyAlignment="1"' : '';
      const xfXml = meta.alignmentXml
        ? `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${highlightFillId}" borderId="${thinBorderId}"${xfIdAttr}${numFmtAttr} applyFont="1" applyFill="1" applyBorder="1"${alignAttr}>${meta.alignmentXml}</xf>`
        : `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${highlightFillId}" borderId="${thinBorderId}"${xfIdAttr}${numFmtAttr} applyFont="1" applyFill="1" applyBorder="1"/>`;

      dynamicXfs.push(xfXml);
      highlightXfCache.set(cacheKey, newXfId);
      return newXfId;
    };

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
      nextStylesXml = insertIntoXmlCollection(nextStylesXml, 'fills', appendedFills, baseFillCount + 3);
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
      highlightLookupXfId,
      summaryYearXfId,
      summaryPctXfId,
      summarySubtotalXfId,
      summaryTotalNumCommaXfId,
      summaryTotalNumPlainXfId,
      summaryTotalPctXfId,
      summaryTitleXfId,
      getHighlightXf,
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
      const tM = /<t[^>]*>([\s\S]*?)<\/t>/.exec(inner);
      return tM ? tM[1] : '';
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

  const patchMainCohortZipDirectly = async (
    buffer: ArrayBuffer,
    mainCohortSheetName: string,
    enrichedRows: MainCohortEnrichedRow[],
    reportDateLabel: string
  ): Promise<Uint8Array | null> => {
    if (typeof DecompressionStream === 'undefined' || typeof CompressionStream === 'undefined') {
      return null;
    }

    const zipEntries = await readZipEntries(buffer);
    if (!zipEntries) return null;

    const dec = new TextDecoder();
    const enc = new TextEncoder();

    const byNameLower = new Map<string, ZipEntryData>();
    const filteredEntries: ZipEntryData[] = [];
    const removedPartPaths: string[] = [];

    for (const entry of zipEntries) {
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
      filteredEntries.push(entry);
    }

    const workbookEntry = byNameLower.get('xl/workbook.xml');
    const relsEntry = byNameLower.get('xl/_rels/workbook.xml.rels');
    const contentTypesEntry = byNameLower.get('[Content_Types].xml'.toLowerCase());
    if (!workbookEntry || !relsEntry || !contentTypesEntry) return null;

    let workbookXml = dec.decode(workbookEntry.rawData).replace(/^\uFEFF/, '');
    let relsXml = dec.decode(relsEntry.rawData).replace(/^\uFEFF/, '');
    let contentTypesXml = dec.decode(contentTypesEntry.rawData).replace(/^\uFEFF/, '');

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
    const mainEntry = mainOrig?.path ? byNameLower.get(mainOrig.path.toLowerCase()) : undefined;
    if (!mainOrig || !mainOrig.path || !mainEntry) return null;

    const rawMainXmlCheck = dec.decode(mainEntry.rawData).replace(/^\uFEFF/, '');
    if (!/<sheetData[\s>/]/.test(rawMainXmlCheck)) return null;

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
    const stylesEntry = byNameLower.get('xl/styles.xml');
    const rawStylesText = stylesEntry ? dec.decode(stylesEntry.rawData).replace(/^\uFEFF/, '') : null;
    if (rawStylesText && !/<styleSheet[\s>]/.test(rawStylesText)) return null;
    const stylesManager = createStylesManager(rawStylesText);

    const sstEntry = byNameLower.get('xl/sharedstrings.xml');
    const sstRawText = sstEntry ? dec.decode(sstEntry.rawData) : null;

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

    // 1. Patch main_cohort XML (without AA:AD DND lookup columns)
    const cleanKeptSheetPr = (xml: string) =>
      xml.replace(/<pageSetup\b([^>]*)\br:id=["'][^"']*["']([^>]*)(?:\/>|>[\s\S]*?<\/pageSetup>)/g, '<pageSetup$1$2/>');
    mainEntry.rawData = enc.encode(
      cleanKeptSheetPr(
        patchMainCohortSheetXml(
          rawMainXmlCheck,
          enrichedRows,
          stylesManager,
          sstRawText
        )
      )
    );

    // 2. Build fresh SBU Year Summary after DND removal
    let sbuSheetId: string;
    let sbuRid: string;
    let sbuPath: string;
    const sbuBytes = buildSbuYearSummarySheetXml(enrichedRows, stylesManager, reportDateLabel);
    const sbuOrigEntry = sbuOrig?.path ? byNameLower.get(sbuOrig.path.toLowerCase()) : undefined;
    if (sbuOrig && sbuOrig.path && sbuOrigEntry) {
      sbuSheetId = sbuOrig.sheetId;
      sbuRid = sbuOrig.rid;
      sbuPath = sbuOrig.path;
      sbuOrigEntry.rawData = sbuBytes;
      const sbuFileName = sbuPath.split('/').pop() || '';
      if (sbuFileName) {
        const sbuRels = `xl/worksheets/_rels/${sbuFileName}.rels`;
        const sbuRelsLower = sbuRels.toLowerCase();
        for (let i = filteredEntries.length - 1; i >= 0; i--) {
          if (filteredEntries[i].name.toLowerCase() === sbuRelsLower) {
            filteredEntries.splice(i, 1);
            removedPartPaths.push('/' + sbuRels);
          }
        }
      }
    } else {
      const slot = allocateNewSheetSlot();
      sbuSheetId = slot.sheetId;
      sbuRid = slot.rid;
      sbuPath = slot.path;
      const sbuEntry: ZipEntryData = {
        versionMade: 20,
        versionNeed: 20,
        modTime: 0,
        modDate: 0x0021,
        intAttr: 0,
        extAttr: 0,
        name: sbuPath,
        nameBytes: enc.encode(sbuPath),
        rawData: sbuBytes,
      };
      byNameLower.set(sbuPath.toLowerCase(), sbuEntry);
      filteredEntries.push(sbuEntry);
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
      dndOrigEntry.rawData = dndBytes;
      const dndFileName = dndPath.split('/').pop() || '';
      if (dndFileName) {
        const dndRels = `xl/worksheets/_rels/${dndFileName}.rels`;
        const dndRelsLower = dndRels.toLowerCase();
        for (let i = filteredEntries.length - 1; i >= 0; i--) {
          if (filteredEntries[i].name.toLowerCase() === dndRelsLower) {
            filteredEntries.splice(i, 1);
            removedPartPaths.push('/' + dndRels);
          }
        }
      }
    } else {
      const slot = allocateNewSheetSlot();
      dndSheetId = slot.sheetId;
      dndRid = slot.rid;
      dndPath = slot.path;
      const dndEntry: ZipEntryData = {
        versionMade: 20,
        versionNeed: 20,
        modTime: 0,
        modDate: 0x0021,
        intAttr: 0,
        extAttr: 0,
        name: dndPath,
        nameBytes: enc.encode(dndPath),
        rawData: dndBytes,
      };
      byNameLower.set(dndPath.toLowerCase(), dndEntry);
      filteredEntries.push(dndEntry);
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

    // Finalize styles.xml AFTER all sheets (including highlight & bordered XFs) have been processed
    const finalizedStylesXml = stylesManager.finalize();
    if (stylesEntry) {
      stylesEntry.rawData = enc.encode(finalizedStylesXml);
    } else {
      const newStyles: ZipEntryData = {
        versionMade: 20,
        versionNeed: 20,
        modTime: 0,
        modDate: 0x0021,
        intAttr: 0,
        extAttr: 0,
        name: 'xl/styles.xml',
        nameBytes: enc.encode('xl/styles.xml'),
        rawData: enc.encode(finalizedStylesXml),
      };
      byNameLower.set('xl/styles.xml', newStyles);
      filteredEntries.push(newStyles);
    }

    // Strip all other tabs outside [main_cohort, SBU Year Summary, Dnd]
    const keptRids = new Set([mainOrig.rid, sbuRid, dndRid]);
    const keptPathsLower = new Set([mainOrig.path.toLowerCase(), sbuPath.toLowerCase(), dndPath.toLowerCase()]);
    const oldToNewIdx = new Map<number, number>();
    oldToNewIdx.set(mainOrig.origIdx, 0);

    const droppedNames: string[] = [];
    if (sbuOrig && sbuOrig.name) droppedNames.push(sbuOrig.name);
    if (dndOrig && dndOrig.name) droppedNames.push(dndOrig.name);
    const droppedZipPathsLower = new Set<string>();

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
    const rootRelsEntry = byNameLower.get('_rels/.rels');
    if (rootRelsEntry && removedPartPaths.some(p => p.toLowerCase().startsWith('/docprops/thumbnail.'))) {
      const cleanedRootRels = dec
        .decode(rootRelsEntry.rawData)
        .replace(/^\uFEFF/, '')
        .replace(/<Relationship\b[^>]*relationships\/metadata\/thumbnail[^>]*?(?:\/>|>\s*<\/Relationship>)/gi, '');
      rootRelsEntry.rawData = enc.encode(cleanedRootRels);
    }

    const finalEntries: ZipEntryData[] = [];
    for (const entry of filteredEntries) {
      const lower = entry.name.toLowerCase();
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
        const cleanedRel = dec
          .decode(entry.rawData)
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
        entry.rawData = enc.encode(cleanedRel);
      }
      finalEntries.push(entry);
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

    // Clean removed part overrides from [Content_Types].xml
    for (const partPath of removedPartPaths) {
      const escapedPart = partPath.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      contentTypesXml = contentTypesXml.replace(
        new RegExp(`<Override\\b[^>]*\\bPartName="${escapedPart}"[^>]*?(?:\\/>|>\\s*<\\/Override>)`, 'gi'),
        ''
      );
    }

    workbookEntry.rawData = enc.encode(workbookXml);
    relsEntry.rawData = enc.encode(relsXml);
    contentTypesEntry.rawData = enc.encode(contentTypesXml);

    return await buildZipBytes(finalEntries);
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

  const triggerBlobDownload = (bytes: Uint8Array, fileName: string) => {
    const blob = new Blob([new Uint8Array(bytes)], {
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

  const downloadMainCohortExcel = () => {
    setNoticeMsg(null);
    setErrorMsg(null);

    if (!mainCohortFile?.mainCohortBuffer || !mainCohortFile.mainCohortSheetName) {
      setNoticeMsg({
        type: 'warning',
        text: 'Please upload a "Main Cohort On..." Excel file containing a "main_cohort" tab first.'
      });
      return;
    }

    setIsLoading(true);
    setLoadingProgress(`Enriching ${mainCohortFile.fileName} (main_cohort, SBU Year Summary & Dnd)...`);
    setTimeout(async () => {
      try {
        const sheetName = mainCohortFile.mainCohortSheetName!;
        const exportFileName = mainCohortFile.fileName.toLowerCase().endsWith('.xlsx')
          ? mainCohortFile.fileName
          : `${mainCohortFile.fileName.replace(/\.[^/.]+$/, '')}.xlsx`;

        const patchedBytes = await patchMainCohortZipDirectly(
          mainCohortFile.mainCohortBuffer!,
          sheetName,
          mainCohortEnrichedRows,
          mainCohortReportDateLabel
        );
        if (patchedBytes) {
          triggerBlobDownload(patchedBytes, exportFileName);
          return;
        }

        // Fallback for legacy .xls or browsers without CompressionStream/DecompressionStream
        const wb = readWorkbookSafely(mainCohortFile.mainCohortBuffer!, true);
        const ws = wb.Sheets[sheetName];
        if (!ws) {
          throw new Error(`Sheet "${sheetName}" not found in workbook.`);
        }

        const currentRange = XLSX.utils.decode_range(ws['!ref'] || 'A1');
        let maxRow = currentRange.e.r;

        const removedRowIndices = new Set<number>();
        for (let i = 0; i < mainCohortEnrichedRows.length; i++) {
          const row = mainCohortEnrichedRows[i];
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
        const headerRowForDrop = mainCohortEnrichedRows.find(r => r.isHeader)?.rowIndex ?? currentRange.s.r;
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

        const s = computeSbuYearSummaryData(mainCohortEnrichedRows);
        const dateHeaderText = `Report Date: ${mainCohortReportDateLabel}`;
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

        setLoadingProgress('Applying formatting & compressing Main Cohort workbook...');
        const xlsxBytes = await recompressWorkbookZip(wb, 'main_cohort', mainCohortEnrichedRows, mainCohortReportDateLabel);
        triggerBlobDownload(xlsxBytes, exportFileName);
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
      dnd: [],
      call: [],
    };
    uploadedFilesMap.forEach((stored, key) => {
      const slot: UploadSlot =
        stored.uploadSlot ??
        (stored.isMainCohort ? 'lead' : stored.isCohort ? 'call' : 'dnd');
      grouped[slot].push([key, stored]);
    });
    return grouped;
  }, [uploadedFilesMap]);

  const stepsMeta = [
    {
      step: 1 as const,
      title: 'Step 1: Upload',
      subtitle: `${uploadedFilesMap.size} file${uploadedFilesMap.size === 1 ? '' : 's'} loaded`,
      done: uploadedFilesMap.size > 0,
    },
    {
      step: 2 as const,
      title: 'Step 2: DND Criteria & Submit',
      subtitle: hasSubmitted ? 'Calculated & ready' : 'Configure criteria & dates',
      done: hasSubmitted,
    },
    {
      step: 3 as const,
      title: 'Step 3: Export',
      subtitle: `${summaryStats.allDndUniqueCount.toLocaleString()} DND · ${dndCheckRemoveCount.toLocaleString()} removed`,
      done: hasSubmitted && uploadedFilesMap.size > 0,
    },
  ];

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans flex flex-col">
      {/* Minimal Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30">
        <div className="w-full px-4 sm:px-6 lg:px-8 h-14 flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-indigo-600 flex items-center justify-center text-white">
              <FileSpreadsheet className="w-4 h-4" />
            </div>
            <h1 className="text-base font-bold text-slate-900">Telesales Lead Management</h1>
          </div>

          <div className="relative" ref={menuRef}>
            <button
              onClick={() => setShowMenuDropdown(!showMenuDropdown)}
              className="p-2 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg transition"
              title="Options"
              aria-label="Mapping options"
            >
              <MoreVertical className="w-4 h-4" />
            </button>
            {showMenuDropdown && (
              <div className="absolute right-0 mt-1.5 w-44 bg-white rounded-xl shadow-lg border border-slate-200 py-1 z-40">
                <button
                  onClick={() => {
                    setShowMenuDropdown(false);
                    setShowMappingModal(true);
                  }}
                  className="w-full px-3.5 py-2 text-left text-sm text-slate-700 hover:bg-indigo-50 hover:text-indigo-700 flex items-center gap-2 font-medium"
                >
                  <Settings className="w-4 h-4" />
                  <span>Mapping Settings</span>
                </button>
              </div>
            )}
          </div>
        </div>
      </header>

      {/* Step Navigation Bar Below Header */}
      <nav aria-label="Workflow steps" className="bg-white border-b border-slate-200 sticky top-14 z-20">
        <div className="w-full px-4 sm:px-6 lg:px-8 py-2.5">
          <div className="grid grid-cols-1 md:grid-cols-3 gap-2.5">
            {stepsMeta.map((item) => {
              const isActive = activeStep === item.step;
              return (
                <button
                  key={item.step}
                  type="button"
                  onClick={() => setActiveStep(item.step)}
                  className={`flex items-center justify-between gap-3 px-4 py-2.5 rounded-xl border text-left transition ${
                    isActive
                      ? 'bg-indigo-600 border-indigo-600 text-white shadow-xs'
                      : item.done
                        ? 'bg-emerald-50/70 border-emerald-200 text-slate-800 hover:border-indigo-300 hover:bg-indigo-50/40'
                        : 'bg-slate-50 border-slate-200 text-slate-700 hover:border-slate-300 hover:bg-slate-100/70'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-0">
                    <span
                      className={`w-7 h-7 rounded-lg text-xs font-bold flex items-center justify-center shrink-0 ${
                        isActive
                          ? 'bg-white text-indigo-700'
                          : item.done
                            ? 'bg-emerald-600 text-white'
                            : 'bg-slate-200 text-slate-700'
                      }`}
                    >
                      {item.done && !isActive ? <CheckCircle2 className="w-4 h-4" /> : item.step}
                    </span>
                    <div className="min-w-0">
                      <p className={`text-sm font-bold truncate ${isActive ? 'text-white' : 'text-slate-900'}`}>
                        {item.title}
                      </p>
                      <p className={`text-[11px] truncate ${isActive ? 'text-indigo-100' : 'text-slate-500'}`}>
                        {item.subtitle}
                      </p>
                    </div>
                  </div>
                  <ChevronRight className={`w-4 h-4 shrink-0 ${isActive ? 'text-indigo-100' : 'text-slate-400'}`} />
                </button>
              );
            })}
          </div>
        </div>
      </nav>

      {/* Loading Overlay */}
      {isLoading && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 flex flex-col items-center justify-center p-4">
          <div className="bg-white text-slate-900 rounded-2xl shadow-2xl border border-slate-200 p-5 w-full max-w-md space-y-3">
            <div className="flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 min-w-0">
                <Loader2 className="w-5 h-5 animate-spin text-indigo-600 shrink-0" />
                <p className="text-sm font-semibold text-slate-800 truncate">
                  {loadingProgress || 'Processing...'}
                </p>
              </div>
              {uploadProgress !== null && (
                <span className="text-sm font-bold text-indigo-600 tabular-nums shrink-0">
                  {uploadProgress}%
                </span>
              )}
            </div>
            {uploadProgress !== null && (
              <div className="w-full h-2.5 bg-slate-100 rounded-full overflow-hidden border border-slate-200/70">
                <div
                  className="h-full bg-indigo-600 transition-all duration-150 ease-out rounded-full"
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
                : 'bg-indigo-50 border-indigo-200 text-indigo-800'
          }`}>
            <div className="flex items-center gap-2.5">
              <AlertCircle className="w-4 h-4 flex-shrink-0" />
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
              <AlertCircle className="w-4 h-4 flex-shrink-0 text-rose-500" />
              <span>{errorMsg}</span>
            </div>
            <button onClick={() => setErrorMsg(null)} className="p-1 hover:bg-black/5 rounded" aria-label="Dismiss error">
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {/* STEP 1: Upload .xlsx Files (Part 1: 3 Upload Slots | Part 2: Upload Action & Progress) */}
        {activeStep === 1 && (
          <div className="space-y-4">
            {/* Part 1: 3 Distinct .xlsx Upload Sections */}
            <div className="bg-white rounded-xl border border-slate-200 p-4 sm:p-5 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h2 className="text-sm font-bold text-slate-900">Part 1: Select .xlsx Files</h2>
                  <p className="text-xs text-slate-500">
                    Choose `.xlsx` files across the 3 sections below. Nothing is processed until you click Upload in Part 2.
                  </p>
                </div>
                {uploadedFilesMap.size > 0 && (
                  <button
                    type="button"
                    onClick={clearAllFiles}
                    className="text-xs text-rose-600 hover:text-rose-700 font-semibold"
                  >
                    Clear All Uploaded Files
                  </button>
                )}
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
                {/* Slot 1: Lead Raw File */}
                <div
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={(e) => {
                    e.preventDefault();
                    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
                      stageSlotFiles('lead', e.dataTransfer.files);
                    }
                  }}
                  className="rounded-xl border border-slate-200 bg-slate-50/70 p-4 flex flex-col justify-between gap-3 hover:border-indigo-400 transition"
                >
                  <div className="space-y-3">
                    <div className="flex items-start justify-between gap-2">
                      <div className="flex items-center gap-2.5">
                        <div className="w-9 h-9 rounded-lg bg-emerald-100 text-emerald-700 flex items-center justify-center shrink-0">
                          <FileSpreadsheet className="w-4 h-4" />
                        </div>
                        <div>
                          <h3 className="text-sm font-bold text-slate-900">1. Lead Raw File</h3>
                          <p className="text-[11px] text-slate-500">Main Cohort workbook (.xlsx only)</p>
                        </div>
                      </div>
                      <span className="text-[11px] font-semibold px-2 py-0.5 rounded bg-white border border-slate-200 text-slate-600">
                        {pendingSlotFiles.lead.length + uploadedBySlot.lead.length} file
                      </span>
                    </div>

                    <button
                      type="button"
                      onClick={() => leadInputRef.current?.click()}
                      className="w-full border border-dashed border-slate-300 hover:border-emerald-500 bg-white rounded-xl px-3 py-4 text-center transition cursor-pointer flex flex-col items-center gap-1.5"
                    >
                      <FolderOpen className="w-5 h-5 text-emerald-600" />
                      <span className="text-xs font-semibold text-slate-800">
                        {pendingSlotFiles.lead.length > 0 ? 'Replace Lead Raw .xlsx' : 'Select Lead Raw .xlsx'}
                      </span>
                      <span className="text-[11px] text-slate-400">Drag &amp; drop or browse (.xlsx)</span>
                    </button>

                    <input
                      type="file"
                      ref={leadInputRef}
                      onChange={handleSlotFilesSelected('lead')}
                      accept=".xlsx"
                      className="hidden"
                    />

                    {pendingSlotFiles.lead.length > 0 && (
                      <div className="space-y-1.5">
                        <div className="flex items-center justify-between text-[11px] font-semibold text-indigo-800">
                          <span>Selected (Pending Upload)</span>
                          <button
                            type="button"
                            onClick={() => clearPendingSlotFiles('lead')}
                            className="text-slate-500 hover:text-rose-600"
                          >
                            Clear
                          </button>
                        </div>
                        {pendingSlotFiles.lead.map((file, idx) => (
                          <div key={`${file.name}-${idx}`} className="bg-indigo-50 border border-indigo-200 rounded-lg px-2.5 py-1.5 flex items-center justify-between gap-2 text-xs">
                            <span className="font-medium text-indigo-950 truncate">{file.name}</span>
                            <button
                              type="button"
                              onClick={() => removePendingSlotFile('lead', idx)}
                              className="text-indigo-400 hover:text-rose-600 shrink-0"
                              title="Remove selection"
                            >
                              <X className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        ))}
                      </div>
                    )}

                    {uploadedBySlot.lead.length > 0 && (
                      <div className="space-y-1.5 pt-1 border-t border-slate-200/80">
                        <span className="text-[11px] font-semibold text-emerald-700 block">Uploaded</span>
                        {uploadedBySlot.lead.map(([key, stored]) => (
                          <div key={key} className="bg-white border border-emerald-200 rounded-lg px-2.5 py-1.5 flex items-center justify-between gap-2 text-xs">
                            <span className="font-medium text-slate-800 truncate">{stored.fileName}</span>
                            <button
                              type="button"
                              onClick={() => removeFile(key)}
                              className="text-slate-400 hover:text-rose-600 shrink-0"
                              title="Remove uploaded file"
                            >
                              <X className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                </div>

                {/* Slot 2: DND */}
                <div
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={(e) => {
                    e.preventDefault();
                    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
                      stageSlotFiles('dnd', e.dataTransfer.files);
                    }
                  }}
                  className="rounded-xl border border-slate-200 bg-slate-50/70 p-4 flex flex-col justify-between gap-3 hover:border-indigo-400 transition"
                >
                  <div className="space-y-3">
                    <div className="flex items-start justify-between gap-2">
                      <div className="flex items-center gap-2.5">
                        <div className="w-9 h-9 rounded-lg bg-rose-100 text-rose-700 flex items-center justify-center shrink-0">
                          <ShieldBan className="w-4 h-4" />
                        </div>
                        <div>
                          <h3 className="text-sm font-bold text-slate-900">2. DND</h3>
                          <p className="text-[11px] text-slate-500">KAM, Metabase, Ordered lists (.xlsx)</p>
                        </div>
                      </div>
                      <span className="text-[11px] font-semibold px-2 py-0.5 rounded bg-white border border-slate-200 text-slate-600">
                        {pendingSlotFiles.dnd.length + uploadedBySlot.dnd.length} files
                      </span>
                    </div>

                    <button
                      type="button"
                      onClick={() => dndInputRef.current?.click()}
                      className="w-full border border-dashed border-slate-300 hover:border-indigo-500 bg-white rounded-xl px-3 py-4 text-center transition cursor-pointer flex flex-col items-center gap-1.5"
                    >
                      <FolderOpen className="w-5 h-5 text-indigo-600" />
                      <span className="text-xs font-semibold text-slate-800">
                        {pendingSlotFiles.dnd.length > 0 ? 'Add More DND .xlsx Files' : 'Select DND .xlsx Files'}
                      </span>
                      <span className="text-[11px] text-slate-400">Multiple files supported (.xlsx)</span>
                    </button>

                    <input
                      type="file"
                      ref={dndInputRef}
                      onChange={handleSlotFilesSelected('dnd')}
                      multiple
                      accept=".xlsx"
                      className="hidden"
                    />

                    {pendingSlotFiles.dnd.length > 0 && (
                      <div className="space-y-1.5">
                        <div className="flex items-center justify-between text-[11px] font-semibold text-indigo-800">
                          <span>Selected ({pendingSlotFiles.dnd.length})</span>
                          <button
                            type="button"
                            onClick={() => clearPendingSlotFiles('dnd')}
                            className="text-slate-500 hover:text-rose-600"
                          >
                            Clear
                          </button>
                        </div>
                        <div className="max-h-36 overflow-y-auto space-y-1 pr-0.5">
                          {pendingSlotFiles.dnd.map((file, idx) => (
                            <div key={`${file.name}-${idx}`} className="bg-indigo-50 border border-indigo-200 rounded-lg px-2.5 py-1.5 flex items-center justify-between gap-2 text-xs">
                              <span className="font-medium text-indigo-950 truncate">{file.name}</span>
                              <button
                                type="button"
                                onClick={() => removePendingSlotFile('dnd', idx)}
                                className="text-indigo-400 hover:text-rose-600 shrink-0"
                                title="Remove selection"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          ))}
                        </div>
                      </div>
                    )}

                    {uploadedBySlot.dnd.length > 0 && (
                      <div className="space-y-1.5 pt-1 border-t border-slate-200/80">
                        <span className="text-[11px] font-semibold text-emerald-700 block">
                          Uploaded ({uploadedBySlot.dnd.length})
                        </span>
                        <div className="max-h-36 overflow-y-auto space-y-1 pr-0.5">
                          {uploadedBySlot.dnd.map(([key, stored]) => (
                            <div key={key} className="bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 flex items-center justify-between gap-2 text-xs">
                              <span className="font-medium text-slate-800 truncate">{stored.fileName}</span>
                              <button
                                type="button"
                                onClick={() => removeFile(key)}
                                className="text-slate-400 hover:text-rose-600 shrink-0"
                                title="Remove uploaded file"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          ))}
                        </div>
                      </div>
                    )}
                  </div>
                </div>

                {/* Slot 3: Call Details */}
                <div
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={(e) => {
                    e.preventDefault();
                    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
                      stageSlotFiles('call', e.dataTransfer.files);
                    }
                  }}
                  className="rounded-xl border border-slate-200 bg-slate-50/70 p-4 flex flex-col justify-between gap-3 hover:border-indigo-400 transition"
                >
                  <div className="space-y-3">
                    <div className="flex items-start justify-between gap-2">
                      <div className="flex items-center gap-2.5">
                        <div className="w-9 h-9 rounded-lg bg-blue-100 text-blue-700 flex items-center justify-center shrink-0">
                          <PhoneCall className="w-4 h-4" />
                        </div>
                        <div>
                          <h3 className="text-sm font-bold text-slate-900">3. Call Details</h3>
                          <p className="text-[11px] text-slate-500">Dial &amp; Answer logs (.xlsx only)</p>
                        </div>
                      </div>
                      <span className="text-[11px] font-semibold px-2 py-0.5 rounded bg-white border border-slate-200 text-slate-600">
                        {pendingSlotFiles.call.length + uploadedBySlot.call.length} files
                      </span>
                    </div>

                    <button
                      type="button"
                      onClick={() => callInputRef.current?.click()}
                      className="w-full border border-dashed border-slate-300 hover:border-blue-500 bg-white rounded-xl px-3 py-4 text-center transition cursor-pointer flex flex-col items-center gap-1.5"
                    >
                      <FolderOpen className="w-5 h-5 text-blue-600" />
                      <span className="text-xs font-semibold text-slate-800">
                        {pendingSlotFiles.call.length > 0 ? 'Add More Call Details .xlsx' : 'Select Call Details .xlsx'}
                      </span>
                      <span className="text-[11px] text-slate-400">Multiple files supported (.xlsx)</span>
                    </button>

                    <input
                      type="file"
                      ref={callInputRef}
                      onChange={handleSlotFilesSelected('call')}
                      multiple
                      accept=".xlsx"
                      className="hidden"
                    />

                    {pendingSlotFiles.call.length > 0 && (
                      <div className="space-y-1.5">
                        <div className="flex items-center justify-between text-[11px] font-semibold text-indigo-800">
                          <span>Selected ({pendingSlotFiles.call.length})</span>
                          <button
                            type="button"
                            onClick={() => clearPendingSlotFiles('call')}
                            className="text-slate-500 hover:text-rose-600"
                          >
                            Clear
                          </button>
                        </div>
                        <div className="max-h-36 overflow-y-auto space-y-1 pr-0.5">
                          {pendingSlotFiles.call.map((file, idx) => (
                            <div key={`${file.name}-${idx}`} className="bg-indigo-50 border border-indigo-200 rounded-lg px-2.5 py-1.5 flex items-center justify-between gap-2 text-xs">
                              <span className="font-medium text-indigo-950 truncate">{file.name}</span>
                              <button
                                type="button"
                                onClick={() => removePendingSlotFile('call', idx)}
                                className="text-indigo-400 hover:text-rose-600 shrink-0"
                                title="Remove selection"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          ))}
                        </div>
                      </div>
                    )}

                    {uploadedBySlot.call.length > 0 && (
                      <div className="space-y-1.5 pt-1 border-t border-slate-200/80">
                        <span className="text-[11px] font-semibold text-emerald-700 block">
                          Uploaded ({uploadedBySlot.call.length})
                        </span>
                        <div className="max-h-36 overflow-y-auto space-y-1 pr-0.5">
                          {uploadedBySlot.call.map(([key, stored]) => (
                            <div key={key} className="bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 flex items-center justify-between gap-2 text-xs">
                              <span className="font-medium text-slate-800 truncate">{stored.fileName}</span>
                              <button
                                type="button"
                                onClick={() => removeFile(key)}
                                className="text-slate-400 hover:text-rose-600 shrink-0"
                                title="Remove uploaded file"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          ))}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              </div>
            </div>

            {/* Part 2: Upload Action & Real-Time Progress Indicator */}
            <div className="bg-white rounded-xl border border-slate-200 p-4 sm:p-5 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-sm font-bold text-slate-900">Part 2: Upload &amp; Parse Files</h2>
                  <p className="text-xs text-slate-500">
                    {totalPendingCount > 0
                      ? `${totalPendingCount} .xlsx file${totalPendingCount > 1 ? 's' : ''} staged (Lead: ${pendingSlotFiles.lead.length}, DND: ${pendingSlotFiles.dnd.length}, Call Details: ${pendingSlotFiles.call.length})`
                      : uploadedFilesMap.size > 0
                        ? `${uploadedFilesMap.size} file${uploadedFilesMap.size > 1 ? 's' : ''} currently loaded and ready for Step 2.`
                        : 'Select .xlsx files in Part 1 above, then click Upload.'}
                  </p>
                </div>

                <div className="flex flex-wrap items-center gap-2.5">
                  {totalPendingCount > 0 && (
                    <button
                      type="button"
                      onClick={() => clearPendingSlotFiles()}
                      disabled={isLoading}
                      className="px-3.5 py-2 border border-slate-300 hover:border-rose-300 text-slate-600 hover:text-rose-600 rounded-lg text-xs font-semibold transition disabled:opacity-50"
                    >
                      Clear Selected
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={processPendingUpload}
                    disabled={isLoading || totalPendingCount === 0}
                    className="inline-flex items-center gap-2 px-5 py-2.5 bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-200 disabled:text-slate-400 text-white rounded-lg text-sm font-semibold transition shadow-xs"
                  >
                    <Upload className="w-4 h-4" />
                    <span>
                      {isLoading
                        ? `Uploading (${uploadProgress ?? 0}%)...`
                        : totalPendingCount > 0
                          ? `Upload (${totalPendingCount})`
                          : 'Upload'}
                    </span>
                  </button>

                  {uploadedFilesMap.size > 0 && (
                    <button
                      type="button"
                      onClick={() => setActiveStep(2)}
                      className="inline-flex items-center gap-1.5 px-4 py-2.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-sm font-semibold transition"
                    >
                      <span>Next: DND Criteria</span>
                      <ArrowRight className="w-4 h-4" />
                    </button>
                  )}
                </div>
              </div>

              {uploadProgress !== null && (
                <div className="bg-indigo-50/70 border border-indigo-200 rounded-xl p-3 space-y-1.5">
                  <div className="flex items-center justify-between gap-2 text-xs">
                    <span className="font-semibold text-indigo-900 truncate">
                      {loadingProgress || 'Uploading & parsing files...'}
                    </span>
                    <span className="font-bold text-indigo-700 tabular-nums shrink-0">
                      {uploadProgress}%
                    </span>
                  </div>
                  <div className="w-full h-2.5 bg-white rounded-full overflow-hidden border border-indigo-200/80">
                    <div
                      className="h-full bg-indigo-600 transition-all duration-150 ease-out rounded-full"
                      style={{ width: `${uploadProgress}%` }}
                    />
                  </div>
                </div>
              )}
            </div>
          </div>
        )}

        {/* STEP 2: Date Filter & Submit */}
        {activeStep === 2 && (
          <div className="space-y-4">
            {/* 1. Acquisition & 2. Retention Date Filters + Submit Button */}
            <div className="bg-white rounded-xl border border-slate-200 p-4 sm:p-5 space-y-4">
              <div className="flex flex-col lg:flex-row lg:items-start gap-5 xl:gap-8">
                {/* 1. Acquisition */}
                <div className="space-y-1.5 shrink-0">
                  <h2 className="text-xs font-bold uppercase tracking-wider text-slate-600">1. Acquisition</h2>
                  <div className="space-y-1.5">
                    {acquisitionSegments.map(seg => (
                      <div key={seg.id} className="flex flex-wrap sm:flex-nowrap items-center gap-2.5 bg-slate-50 border border-slate-200 rounded-lg px-3 py-1.5">
                        <span className="w-14 shrink-0 text-sm font-semibold text-slate-800">{seg.typeLabel}</span>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500">Days</span>
                          <input
                            type="number"
                            min={0}
                            value={seg.days}
                            onChange={(e) => updateSegmentDays(seg.id, e.target.value)}
                            className="w-14 px-1.5 py-1 border border-slate-300 rounded-md text-sm text-center font-medium bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                          />
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500 whitespace-nowrap">Start Date</span>
                          <input
                            type="date"
                            value={seg.startDate}
                            onChange={(e) => updateSegmentDate(seg.id, 'startDate', e.target.value)}
                            className="w-[134px] px-2 py-1 border border-slate-300 rounded-md text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                          />
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500 whitespace-nowrap">End Date</span>
                          <input
                            type="date"
                            value={seg.endDate}
                            onChange={(e) => updateSegmentDate(seg.id, 'endDate', e.target.value)}
                            className="w-[134px] px-2 py-1 border border-slate-300 rounded-md text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                          />
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                {/* 2. Retention */}
                <div className="space-y-1.5 shrink-0">
                  <h2 className="text-xs font-bold uppercase tracking-wider text-slate-600">2. Retention</h2>
                  <div className="space-y-1.5">
                    {retentionSegments.map(seg => (
                      <div key={seg.id} className="flex flex-wrap sm:flex-nowrap items-center gap-2.5 bg-slate-50 border border-slate-200 rounded-lg px-3 py-1.5">
                        <span className="w-14 shrink-0 text-sm font-semibold text-slate-800">{seg.typeLabel}</span>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500">Days</span>
                          <input
                            type="number"
                            min={0}
                            value={seg.days}
                            onChange={(e) => updateSegmentDays(seg.id, e.target.value)}
                            className="w-14 px-1.5 py-1 border border-slate-300 rounded-md text-sm text-center font-medium bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                          />
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500 whitespace-nowrap">Start Date</span>
                          <input
                            type="date"
                            value={seg.startDate}
                            onChange={(e) => updateSegmentDate(seg.id, 'startDate', e.target.value)}
                            className="w-[134px] px-2 py-1 border border-slate-300 rounded-md text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                          />
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-xs font-medium text-slate-500 whitespace-nowrap">End Date</span>
                          <input
                            type="date"
                            value={seg.endDate}
                            onChange={(e) => updateSegmentDate(seg.id, 'endDate', e.target.value)}
                            className="w-[134px] px-2 py-1 border border-slate-300 rounded-md text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                          />
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              </div>

              {/* Calculation Progress Bar on Submit */}
              {isCalculating && (
                <div className="bg-indigo-50/70 border border-indigo-200 rounded-xl p-3 space-y-1.5">
                  <div className="flex items-center justify-between gap-2 text-xs">
                    <div className="flex items-center gap-2 min-w-0">
                      <Loader2 className="w-3.5 h-3.5 animate-spin text-indigo-600 shrink-0" />
                      <span className="font-semibold text-indigo-900 truncate">
                        {calcStatus || 'Calculating...'}
                      </span>
                    </div>
                    <span className="font-bold text-indigo-700 tabular-nums shrink-0">
                      {calcProgress}%
                    </span>
                  </div>
                  <div className="w-full h-2.5 bg-white rounded-full overflow-hidden border border-indigo-200/80">
                    <div
                      className="h-full bg-indigo-600 transition-all duration-150 ease-out rounded-full"
                      style={{ width: `${calcProgress}%` }}
                    />
                  </div>
                </div>
              )}

              {/* Navigation & Submit Bar */}
              <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3">
                <button
                  type="button"
                  onClick={() => setActiveStep(1)}
                  className="inline-flex items-center gap-1.5 px-4 py-2 border border-slate-300 hover:bg-slate-50 text-slate-700 rounded-lg text-sm font-medium transition"
                >
                  <ArrowLeft className="w-4 h-4" />
                  <span>Back to Upload</span>
                </button>

                <div className="flex flex-wrap items-center gap-2.5">
                  {hasSubmitted && (
                    <button
                      type="button"
                      onClick={() => setActiveStep(3)}
                      className="inline-flex items-center gap-1.5 px-4 py-2 border border-indigo-300 text-indigo-700 hover:bg-indigo-50 rounded-lg text-sm font-semibold transition"
                    >
                      <span>View Export Step</span>
                      <ArrowRight className="w-4 h-4" />
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={handleGlobalSubmit}
                    disabled={isCalculating}
                    className="px-6 py-2 bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 text-white rounded-lg text-sm font-semibold transition shadow-xs"
                  >
                    {isCalculating ? `Calculating (${calcProgress}%)...` : 'Submit'}
                  </button>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* STEP 3: Summary, Preview Tabs & Export */}
        {activeStep === 3 && (
          <div className="space-y-4">
            {/* Summary KPI Cards + 3. Summary Table */}
            <div className="bg-white rounded-xl border border-slate-200 p-3.5 sm:p-4 space-y-3">
              <div className="flex flex-col xl:flex-row xl:items-start gap-5 xl:gap-8">
                {/* 5 KPI Summary Cards */}
                <div className="flex-1 min-w-0 flex flex-col justify-start gap-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h2 className="text-sm font-bold text-slate-900">Results Summary &amp; Export</h2>
                      <p className="text-xs text-slate-500">
                        Review deduplicated DND metrics, inspect tabs below, and export clean .xlsx workbooks.
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => setActiveStep(2)}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 border border-slate-300 hover:bg-slate-50 text-slate-700 rounded-lg text-xs font-semibold transition"
                    >
                      <ArrowLeft className="w-3.5 h-3.5" />
                      <span>Back to Date Filter</span>
                    </button>
                  </div>

                  <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
                    <div className="bg-slate-50/70 px-4 py-3 rounded-xl border border-slate-200">
                      <p className="text-[11px] font-semibold uppercase text-indigo-600">All DND</p>
                      <p className="text-xl font-bold text-indigo-600 mt-1 tabular-nums">
                        {summaryStats.allDndUniqueCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-slate-400 mt-0.5 truncate">KAM, Metabase, Manual &amp; Recent Ordered</p>
                    </div>
                    <div className="bg-slate-50/70 px-4 py-3 rounded-xl border border-slate-200">
                      <p className="text-[11px] font-semibold uppercase text-blue-600">Acquisition Called DND</p>
                      <p className="text-xl font-bold text-blue-600 mt-1 tabular-nums">
                        {summaryStats.acquisitionCalledCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-slate-400 mt-0.5 truncate">Unique count of Dial &amp; Answer</p>
                    </div>
                    <div className="bg-slate-50/70 px-4 py-3 rounded-xl border border-slate-200">
                      <p className="text-[11px] font-semibold uppercase text-purple-600">Retention Called DND</p>
                      <p className="text-xl font-bold text-purple-600 mt-1 tabular-nums">
                        {summaryStats.retentionCalledCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-slate-400 mt-0.5 truncate">Unique count of Dial &amp; Answer</p>
                    </div>
                    <div className="bg-slate-50/70 px-4 py-3 rounded-xl border border-slate-200">
                      <p className="text-[11px] font-semibold uppercase text-emerald-600">Ordered Customer Count</p>
                      <p className="text-xl font-bold text-emerald-600 mt-1 tabular-nums">
                        {summaryStats.orderedCustomerCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-slate-400 mt-0.5 truncate">Unique Ordered MSISDNs</p>
                    </div>
                    <div className="bg-rose-50/60 px-4 py-3 rounded-xl border border-rose-200/80">
                      <p className="text-[11px] font-semibold uppercase text-rose-600">DND Check Remove Count</p>
                      <p className="text-xl font-bold text-rose-600 mt-1 tabular-nums">
                        {dndCheckRemoveCount.toLocaleString()}
                      </p>
                      <p className="text-[11px] text-rose-400 mt-0.5 truncate">Removed from Main Cohort</p>
                    </div>
                  </div>
                </div>

                {/* 3. Summary Table */}
                <div className="space-y-1.5 w-full xl:w-[300px] shrink-0">
                  <h2 className="text-xs font-bold uppercase tracking-wider text-slate-600">3. Summary</h2>
                  <div className="rounded-lg border border-slate-200 overflow-hidden bg-slate-50/70">
                    <table className="w-full text-left border-collapse">
                      <thead>
                        <tr className="bg-slate-100/90 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                          <th className="px-3 py-1.5">Source</th>
                          <th className="px-3 py-1.5 text-right">DND Count</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200/70 text-xs">
                        <tr className="hover:bg-white/80 transition">
                          <td className="px-3 py-1.5 font-medium text-slate-700">KAM Tagged Customer</td>
                          <td className="px-3 py-1.5 text-right font-semibold tabular-nums text-slate-900">
                            {summaryStats.kamCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="hover:bg-white/80 transition">
                          <td className="px-3 py-1.5 font-medium text-slate-700">Metabase DND</td>
                          <td className="px-3 py-1.5 text-right font-semibold tabular-nums text-slate-900">
                            {summaryStats.metabaseCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="hover:bg-white/80 transition">
                          <td className="px-3 py-1.5 font-medium text-slate-700">Manual Exclude List</td>
                          <td className="px-3 py-1.5 text-right font-semibold tabular-nums text-slate-900">
                            {summaryStats.manualExcludeCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="hover:bg-white/80 transition">
                          <td className="px-3 py-1.5 font-medium text-slate-700">Recent Ordered Customer</td>
                          <td className="px-3 py-1.5 text-right font-semibold tabular-nums text-slate-900">
                            {summaryStats.recentOrderedCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="hover:bg-white/80 transition bg-indigo-50/40">
                          <td className="px-3 py-1.5 font-semibold text-indigo-800">Acquisition Called DND</td>
                          <td className="px-3 py-1.5 text-right font-bold tabular-nums text-indigo-700">
                            {summaryStats.acquisitionCalledCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="hover:bg-white/80 transition bg-purple-50/40">
                          <td className="px-3 py-1.5 font-semibold text-purple-800">Retention Called DND</td>
                          <td className="px-3 py-1.5 text-right font-bold tabular-nums text-purple-700">
                            {summaryStats.retentionCalledCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="hover:bg-white/80 transition bg-emerald-50/40">
                          <td className="px-3 py-1.5 font-semibold text-emerald-800">Ordered Customer Count</td>
                          <td className="px-3 py-1.5 text-right font-bold tabular-nums text-emerald-700">
                            {summaryStats.orderedCustomerCount.toLocaleString()}
                          </td>
                        </tr>
                        <tr className="hover:bg-white/80 transition bg-rose-50/50">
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

            {/* Tabs, Filter Segment, and Export to XLSX */}
            <div className="bg-white px-4 py-3 rounded-xl border border-slate-200 flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  onClick={() => { setActivePreviewTab('main'); setCurrentPage(1); }}
                  className={`px-3.5 py-2 rounded-lg text-sm font-medium transition flex items-center gap-2 ${
                    activePreviewTab === 'main'
                      ? 'bg-indigo-600 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  <Layers className="w-4 h-4" />
                  <span>Master Priority List ({deduplicatedRecords.length.toLocaleString()})</span>
                </button>

                <button
                  onClick={() => { setActivePreviewTab('cohort'); setCurrentPage(1); }}
                  className={`px-3.5 py-2 rounded-lg text-sm font-medium transition flex items-center gap-2 ${
                    activePreviewTab === 'cohort'
                      ? 'bg-indigo-600 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  <FileSpreadsheet className="w-4 h-4" />
                  <span>Filter Call Details ({filteredCohortRows.length.toLocaleString()})</span>
                </button>

                {mainCohortFile && (
                  <>
                    <button
                      onClick={() => { setActivePreviewTab('mainCohort'); setCurrentPage(1); }}
                      className={`px-3.5 py-2 rounded-lg text-sm font-medium transition flex items-center gap-2 ${
                        activePreviewTab === 'mainCohort'
                          ? 'bg-indigo-600 text-white'
                          : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                      }`}
                    >
                      <FileSpreadsheet className="w-4 h-4" />
                      <span>Main Cohort Lookup ({mainCohortDataRows.length.toLocaleString()})</span>
                    </button>
                    <button
                      onClick={() => { setActivePreviewTab('sbuSummary'); setCurrentPage(1); }}
                      className={`px-3.5 py-2 rounded-lg text-sm font-medium transition flex items-center gap-2 ${
                        activePreviewTab === 'sbuSummary'
                          ? 'bg-indigo-600 text-white'
                          : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                      }`}
                    >
                      <FileSpreadsheet className="w-4 h-4" />
                      <span>SBU Year Summary</span>
                    </button>
                  </>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-3">
                <select
                  value={segmentFilter}
                  onChange={(e) => {
                    setSegmentFilter(e.target.value);
                    setActivePreviewTab('cohort');
                    setCurrentPage(1);
                  }}
                  aria-label="Filter Segment"
                  className="px-3 py-2 border border-slate-300 rounded-lg text-sm bg-slate-50 focus:outline-none focus:ring-2 focus:ring-indigo-500"
                >
                  <option value="ALL">Filter Segment: All</option>
                  {submittedCohortSegments.map(seg => (
                    <option key={seg.id} value={seg.label}>{seg.label}</option>
                  ))}
                </select>

                <div className="relative" ref={exportMenuRef}>
                  <button
                    type="button"
                    onClick={() => setShowExportDropdown(prev => !prev)}
                    disabled={isLoading || uploadedFilesMap.size === 0 || (!mainCohortFile && visibleMainRows.length === 0 && filteredCohortRows.length === 0)}
                    aria-expanded={showExportDropdown}
                    aria-haspopup="menu"
                    title={uploadedFilesMap.size === 0 ? 'Upload files in Step 1 first' : 'Export Excel file'}
                    className="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 disabled:bg-slate-300 disabled:text-slate-500 disabled:opacity-60 disabled:cursor-not-allowed text-white rounded-lg text-sm font-medium transition flex items-center gap-2 shadow-xs"
                  >
                    <Download className="w-4 h-4" />
                    <span>Export</span>
                    <ChevronDown className={`w-4 h-4 transition-transform ${showExportDropdown ? 'rotate-180' : ''}`} />
                  </button>

                  {showExportDropdown && uploadedFilesMap.size > 0 && (
                    <div
                      role="menu"
                      className="absolute right-0 mt-1.5 w-72 bg-white rounded-xl shadow-xl border border-slate-200 py-1.5 z-40"
                    >
                      <div className="px-3.5 py-1.5 border-b border-slate-100">
                        <p className="text-[11px] font-bold uppercase tracking-wider text-slate-400">
                          Select File to Export
                        </p>
                      </div>

                      <button
                        type="button"
                        role="menuitem"
                        disabled={!mainCohortFile || isLoading}
                        onClick={() => {
                          setShowExportDropdown(false);
                          downloadMainCohortExcel();
                        }}
                        className="w-full px-3.5 py-2.5 text-left hover:bg-emerald-50 disabled:opacity-40 disabled:cursor-not-allowed disabled:hover:bg-transparent transition flex items-start gap-2.5"
                      >
                        <FileSpreadsheet className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                        <div className="min-w-0">
                          <p className="text-sm font-semibold text-slate-800 truncate">
                            {mainCohortFile ? mainCohortFile.fileName : 'Main Cohort File (Not uploaded)'}
                          </p>
                          <p className="text-[11px] text-slate-500">
                            {mainCohortFile
                              ? 'main_cohort, SBU Year Summary & Dnd (.xlsx)'
                              : 'Upload Lead Raw File in Step 1 first'}
                          </p>
                        </div>
                      </button>

                      <button
                        type="button"
                        role="menuitem"
                        disabled={isLoading || (visibleMainRows.length === 0 && filteredCohortRows.length === 0)}
                        onClick={() => {
                          setShowExportDropdown(false);
                          downloadFinalExcel();
                        }}
                        className="w-full px-3.5 py-2.5 text-left hover:bg-indigo-50 disabled:opacity-40 disabled:cursor-not-allowed disabled:hover:bg-transparent transition flex items-start gap-2.5 border-t border-slate-100"
                      >
                        <FileSpreadsheet className="w-4 h-4 text-indigo-600 shrink-0 mt-0.5" />
                        <div className="min-w-0">
                          <p className="text-sm font-semibold text-slate-800 truncate">
                            {visibleMainRows.length > 0 || filteredCohortRows.length > 0
                              ? 'DND File'
                              : 'DND File (Not uploaded)'}
                          </p>
                          <p className="text-[11px] text-slate-500 truncate">
                            {visibleMainRows.length > 0 || filteredCohortRows.length > 0
                              ? `TS_Cohort_Export_${todayYMD}.xlsx`
                              : 'Upload DND or Call Details files in Step 1 first'}
                          </p>
                        </div>
                      </button>
                    </div>
                  )}
                </div>
              </div>
            </div>

        {/* 6. Preview Data */}
        {activePreviewTab === 'sbuSummary' ? (
          <div className="bg-white rounded-xl border border-slate-200 p-6 overflow-x-auto">
            <div className="inline-block min-w-max space-y-5">
              {/* Row 1: Active Report / Filter Date Header */}
              <div className="text-[15px] font-bold text-[#1E1B4B] tracking-tight">
                Report Date: {mainCohortReportDateLabel}
              </div>

              {/* Table 1: Last_Served_Year Summary */}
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
                    const ratioPct =
                      sbuYearSummaryData.totalCohort > 0
                        ? `${Math.round((item.cohort / sbuYearSummaryData.totalCohort) * 100)}%`
                        : '0%';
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

              {/* Table 2: CLM_Mapping Summary */}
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
        ) : (
        <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-600 uppercase tracking-wider">
                  <th className="px-5 py-3.5 w-14 text-center">#</th>
                  {activePreviewTab === 'main' ? (
                    <>
                      <th className="px-5 py-3.5">MSISDN</th>
                      <th className="px-5 py-3.5">Status</th>
                      <th className="px-5 py-3.5">Priority Order</th>
                    </>
                  ) : activePreviewTab === 'mainCohort' ? (
                    <>
                      <th className="px-5 py-3.5">Col A (MSISDN)</th>
                      <th className="px-5 py-3.5">CLM_Mapping</th>
                    </>
                  ) : (
                    <>
                      <th className="px-5 py-3.5">Date</th>
                      <th className="px-5 py-3.5">MSISDN</th>
                      <th className="px-5 py-3.5">Status</th>
                      <th className="px-5 py-3.5">Matched Segment</th>
                      <th className="px-5 py-3.5">Sheet Source</th>
                    </>
                  )}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm text-slate-700">
                {paginatedPreviewData.length > 0 ? (
                  paginatedPreviewData.map((row, idx) => {
                    const globalIdx = (currentPage - 1) * rowsPerPage + idx + 1;
                    const isDndMatchedRow =
                      activePreviewTab === 'mainCohort' && Boolean(row.isDndMatched);
                    return (
                      <tr
                        key={globalIdx}
                        className={
                          isDndMatchedRow
                            ? 'bg-rose-50/90 hover:bg-rose-100/80 transition'
                            : 'hover:bg-slate-50/80 transition'
                        }
                      >
                        <td className="px-5 py-3 text-center text-xs font-semibold text-slate-400">{globalIdx}</td>
                        <td className="px-5 py-3 font-mono font-medium text-slate-900">{row.col1}</td>
                        {activePreviewTab === 'mainCohort' ? (
                          <td className="px-5 py-3 text-xs font-medium text-slate-600">
                            {row.col2 || <span className="text-slate-300">—</span>}
                          </td>
                        ) : (
                          <>
                            <td className="px-5 py-3">
                              {row.col2 ? (
                                <span className="px-2.5 py-0.5 bg-indigo-50 text-indigo-700 rounded-md text-xs font-semibold">
                                  {row.col2}
                                </span>
                              ) : (
                                <span className="text-slate-300 text-xs">—</span>
                              )}
                            </td>
                            <td className="px-5 py-3 text-xs font-medium text-slate-600">{row.col3}</td>
                          </>
                        )}
                        {activePreviewTab === 'cohort' && (
                          <>
                            <td className="px-5 py-3">
                              <span className="px-2.5 py-0.5 bg-emerald-50 text-emerald-700 rounded-md text-xs font-semibold">
                                {row.col4}
                              </span>
                            </td>
                            <td className="px-5 py-3 text-xs font-medium text-slate-600">{row.col5}</td>
                          </>
                        )}
                      </tr>
                    );
                  })
                ) : (
                  <tr>
                    <td colSpan={activePreviewTab === 'main' ? 4 : activePreviewTab === 'mainCohort' ? 3 : 6} className="px-5 py-10 text-center text-sm text-slate-400">
                      No preview data available.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>

          {totalPages > 1 && (
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-between">
              <span className="text-xs text-slate-500">
                Page {currentPage} of {totalPages} ({currentPreviewData.length.toLocaleString()} records)
              </span>
              <div className="flex items-center space-x-2">
                <button
                  onClick={() => setCurrentPage(p => Math.max(p - 1, 1))}
                  disabled={currentPage === 1}
                  className="p-1.5 border border-slate-300 rounded-lg hover:bg-white disabled:opacity-40 transition"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <button
                  onClick={() => setCurrentPage(p => Math.min(p + 1, totalPages))}
                  disabled={currentPage === totalPages}
                  className="p-1.5 border border-slate-300 rounded-lg hover:bg-white disabled:opacity-40 transition"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            </div>
          )}
        </div>
        )}
          </div>
        )}
      </main>

      {/* Mapping Settings Modal */}
      {showMappingModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl shadow-2xl max-w-2xl w-full p-6 space-y-5 border border-slate-200 max-h-[90vh] overflow-y-auto">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3">
              <h3 className="text-base font-bold text-slate-900">File-to-Status Mapping Settings</h3>
              <button
                onClick={() => setShowMappingModal(false)}
                className="text-slate-400 hover:text-slate-600 p-1.5 rounded-lg hover:bg-slate-100"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form onSubmit={handleAddRule} className="bg-slate-50 p-4 rounded-xl border border-slate-200 space-y-3">
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
                <input
                  type="text"
                  placeholder="Keyword"
                  value={newKeyword}
                  onChange={(e) => setNewKeyword(e.target.value)}
                  required
                  className="px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                />
                <input
                  type="text"
                  placeholder="Assigned Status"
                  value={newStatus}
                  onChange={(e) => setNewStatus(e.target.value)}
                  required
                  className="px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                />
                <div className="flex items-center gap-2">
                  <input
                    type="number"
                    min={1}
                    placeholder="Priority"
                    value={newPriority}
                    onChange={(e) => setNewPriority(Number(e.target.value))}
                    required
                    className="w-20 px-3 py-2 border border-slate-300 rounded-lg text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                  <button
                    type="submit"
                    className="flex-1 px-3 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-sm font-medium transition"
                  >
                    Add
                  </button>
                </div>
              </div>
            </form>

            <div className="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden">
              {[...mappingRules].sort((a, b) => a.priority - b.priority).map((rule) => (
                <div key={rule.id} className="p-3 flex items-center justify-between hover:bg-slate-50">
                  <div className="flex items-center gap-3">
                    <span className="w-6 h-6 rounded-lg bg-indigo-100 text-indigo-700 font-bold text-xs flex items-center justify-center">
                      P{rule.priority}
                    </span>
                    <div>
                      <p className="text-sm font-semibold text-slate-900">{rule.status}</p>
                      <p className="text-xs text-slate-500 font-mono">Keyword: &quot;{rule.keyword}&quot;</p>
                    </div>
                  </div>
                  <button
                    onClick={() => deleteRule(rule.id)}
                    className="text-slate-400 hover:text-rose-600 p-1.5 rounded-lg"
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
                className="px-3.5 py-2 text-sm font-medium text-rose-600 hover:bg-rose-50 rounded-lg"
              >
                Reset to Defaults
              </button>
              <button
                type="button"
                onClick={() => setShowMappingModal(false)}
                className="px-4 py-2 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-sm font-medium"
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
