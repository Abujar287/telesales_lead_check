/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useRef, useEffect } from 'react';
import {
  FileSpreadsheet, Upload, Download,
  Trash2, FolderOpen, Layers, Settings,
  AlertCircle, ChevronLeft, ChevronRight, MoreVertical, X, Loader2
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
  isHeader: boolean;
}

interface MainCohortEnrichedRow {
  rowIndex: number;
  msisdn: string;
  isHeader: boolean;
  aa: string;
  ab: string;
  ac: string;
  ad: string;
}

interface StoredFile {
  fileName: string;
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
  const [newKeyword, setNewKeyword] = useState<string>('');
  const [newStatus, setNewStatus] = useState<string>('');
  const [newPriority, setNewPriority] = useState<number>(6);

  const [uploadedFilesMap, setUploadedFilesMap] = useState<Map<string, StoredFile>>(new Map());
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

  const [activePreviewTab, setActivePreviewTab] = useState<'main' | 'cohort' | 'mainCohort'>('main');
  const [segmentFilter, setSegmentFilter] = useState<string>('ALL');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [rowsPerPage] = useState<number>(25);

  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [loadingProgress, setLoadingProgress] = useState<string>('');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [noticeMsg, setNoticeMsg] = useState<{ type: 'info' | 'warning' | 'success'; text: string } | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(event.target as Node)) {
        setShowMenuDropdown(false);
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
    let checkedHeader = false;

    for (let r = range.s.r; r <= range.e.r; r++) {
      const addr = XLSX.utils.encode_cell({ r, c: 0 });
      const text = extractExactCellText(worksheet[addr] as XLSX.CellObject | undefined);
      if (!text) continue;

      let isHeader = false;
      if (!checkedHeader) {
        checkedHeader = true;
        if (!/^\+?\d{6,}$/.test(text)) {
          isHeader = true;
        }
      }

      rows.push({
        rowIndex: r,
        msisdn: text,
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
    if (removed?.isMainCohort && activePreviewTab === 'mainCohort') {
      setActivePreviewTab('main');
      setCurrentPage(1);
    }
  };

  const clearAllFiles = () => {
    setUploadedFilesMap(new Map());
    setNoticeMsg(null);
    setErrorMsg(null);
    if (activePreviewTab === 'mainCohort') {
      setActivePreviewTab('main');
      setCurrentPage(1);
    }
  };

  const handleFilesSelected = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;

    setIsLoading(true);
    setErrorMsg(null);
    setNoticeMsg(null);

    try {
      const newMap = new Map(uploadedFilesMap);
      let hasCohortFile = false;
      let hasMainCohortFile = false;
      const dateCache = new Map<string | number, { ymd: string; utc: number } | null>();

      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        setLoadingProgress(`Reading file ${i + 1} of ${files.length}: ${file.name}...`);
        await new Promise(r => setTimeout(r, 10));

        const lowerName = file.name.toLowerCase();
        const isMcFile = isMainCohortFileName(file.name);
        const data = await file.arrayBuffer();
        const workbook = readWorkbookSafely(data, isMcFile);
        const date1904 = Boolean((workbook as any).Workbook?.WBProps?.date1904);

        if (isMainCohortFileName(file.name)) {
          const mcSheetName =
            workbook.SheetNames.find(n => n.trim().toLowerCase() === 'main_cohort') ||
            workbook.SheetNames.find(n => n.trim().toLowerCase().replace(/[\s-]+/g, '_') === 'main_cohort');

          if (!mcSheetName) {
            setErrorMsg(`File "${file.name}" does not contain a "main_cohort" tab.`);
            continue;
          }

          setLoadingProgress(`Reading main_cohort tab from ${file.name}...`);
          await new Promise(r => setTimeout(r, 10));

          const mcRows = extractMainCohortRows(workbook.Sheets[mcSheetName]);
          for (const [existingKey, existingStored] of Array.from(newMap.entries())) {
            if (existingStored.isMainCohort) {
              newMap.delete(existingKey);
            }
          }

          newMap.set(lowerName, {
            fileName: file.name,
            isCohort: false,
            isMainCohort: true,
            mainCohortSheetName: mcSheetName,
            mainCohortRows: mcRows,
            mainCohortBuffer: data,
          });
          hasMainCohortFile = true;
        } else if (isCohortWorkbook(lowerName, workbook)) {
          hasCohortFile = true;
          setLoadingProgress(`Parsing Sheet1 & Sheet2 for ${file.name}...`);
          await new Promise(r => setTimeout(r, 10));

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
          const s2Rows = s2Name && s2Name !== s1Name ? extractCohortSheetRows(workbook.Sheets[s2Name], 'Sheet2', dateCache, date1904) : [];

          newMap.set(lowerName, {
            fileName: file.name,
            isCohort: true,
            cohortRows: s1Rows.concat(s2Rows)
          });
        } else {
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const msisdns = worksheet ? extractStandardMsisdns(worksheet) : [];

          newMap.set(lowerName, {
            fileName: file.name,
            isCohort: false,
            msisdns
          });
        }
      }

      setUploadedFilesMap(newMap);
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
            text: 'Cohort file was loaded, but 0 rows were found in Sheet1 / Sheet2.'
          });
        } else {
          const diag = getCohortMatchDiagnostic(nextCohortRows, submittedCohortSegments, todayYMD, nextMasterSet);
          if (diag) {
            setNoticeMsg({ type: 'warning', text: diag });
          }
        }
      }
    } catch (err: any) {
      console.error(err);
      setErrorMsg('Error processing files: ' + (err.message || 'Unknown error'));
    } finally {
      setIsLoading(false);
      setLoadingProgress('');
      if (fileInputRef.current) fileInputRef.current.value = '';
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
          isHeader: true,
          aa: allDndLabel,
          ab: acqLabel,
          ac: retLabel,
          ad: orderedLabel,
        };
        continue;
      }

      const key = row.msisdn.trim();
      let matched = lookupCache.get(key);
      if (!matched) {
        matched = {
          aa: allDndSet.has(key) ? allDndLabel : '',
          ab: acqSet.has(key) ? acqLabel : '',
          ac: retSet.has(key) ? retLabel : '',
          ad: orderedSet.has(key) ? orderedLabel : '',
        };
        lookupCache.set(key, matched);
      }

      out[i] = {
        rowIndex: row.rowIndex,
        msisdn: row.msisdn,
        isHeader: false,
        aa: matched.aa,
        ab: matched.ab,
        ac: matched.ac,
        ad: matched.ad,
      };
    }

    return out;
  }, [mainCohortFile, visibleMainRows, filteredCohortRows, cohortLookupLabels]);

  const mainCohortDataRows = useMemo(
    () => mainCohortEnrichedRows.filter(r => !r.isHeader),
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
        col5: ''
      }));
    }
    if (activePreviewTab === 'mainCohort') {
      return mainCohortDataRows.map((r, idx) => ({
        id: idx + 1,
        col1: r.msisdn,
        col2: r.aa,
        col3: r.ab,
        col4: r.ac,
        col5: r.ad
      }));
    }
    return visibleCohortRows.map((r, idx) => ({
      id: idx + 1,
      col1: r.dateStr,
      col2: r.msisdn,
      col3: r.status,
      col4: r.matchedSegment,
      col5: r.sheetSource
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

  const handleGlobalSubmit = () => {
    const committed = cohortSegments.map(seg => ({ ...seg }));
    setSubmittedCohortSegments(committed);
    localStorage.setItem('ts_cohort_submitted_segments', JSON.stringify(committed));
    setCurrentPage(1);

    const diag = getCohortMatchDiagnostic(cohortRows, committed, todayYMD, masterMsisdnSet);
    if (diag) {
      setNoticeMsg({ type: 'warning', text: diag });
    } else {
      setNoticeMsg({
        type: 'success',
        text: 'Submitted all Acquisition and Retention date filters.'
      });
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
      await writer.write(copy);
    }
    await writer.close();
    const ab = await readPromise;
    return new Uint8Array(ab);
  };

  const escapeXmlText = (s: string): string =>
    s
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');

  const formatCellXml = (colLetter: string, rowNum: number, rawVal: string | undefined): string => {
    if (!rawVal) return '';
    const trimmed = rawVal.trim();
    if (!trimmed) return '';
    if (/^\d{1,15}$/.test(trimmed)) {
      const num = Number(trimmed);
      if (Number.isSafeInteger(num)) {
        return `<c r="${colLetter}${rowNum}" s="1"><v>${num}</v></c>`;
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
        if (/^\d{1,15}$/.test(trimmed)) {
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
      XLSX.utils.book_append_sheet(wb, ws, 'TS_Cohort_Summary');
      return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true }));
    }

    const totalRowCount = maxRows + 1;
    const xmlParts: string[] = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:D${totalRowCount}"/>` +
        '<cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="24" customWidth="1"/><col min="3" max="3" width="24" customWidth="1"/><col min="4" max="4" width="18" customWidth="1"/></cols>' +
        '<sheetData>' +
        `<row r="1"><c r="A1" t="inlineStr" s="2"><is><t>${escapeXmlText(headers[0])}</t></is></c><c r="B1" t="inlineStr" s="2"><is><t>${escapeXmlText(headers[1])}</t></is></c><c r="C1" t="inlineStr" s="2"><is><t>${escapeXmlText(headers[2])}</t></is></c><c r="D1" t="inlineStr" s="2"><is><t>${escapeXmlText(headers[3])}</t></is></c></row>`,
    ];

    let chunk = '';
    for (let i = 0; i < maxRows; i++) {
      const r = i + 2;
      const cA = formatCellXml('A', r, dndRows[i]?.msisdn);
      const cB = formatCellXml('B', r, acqRows[i]?.msisdn);
      const cC = formatCellXml('C', r, retRows[i]?.msisdn);
      const cD = formatCellXml('D', r, orderedRows[i]?.msisdn);
      chunk += `<row r="${r}">${cA}${cB}${cC}${cD}</row>`;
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
            '<sheets><sheet name="TS_Cohort_Summary" sheetId="1" r:id="rId1"/></sheets>' +
            '</workbook>'
        ),
      ],
      [
        'xl/styles.xml',
        enc.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<styleSheet xmlns="http://schemas.openxmlformats.org/package/2006/main">' +
            '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
            '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
            '<cellXfs count="3">' +
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
            '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
            '</cellXfs>' +
            '</styleSheet>'
        ),
      ],
      ['xl/worksheets/sheet1.xml', sheetRaw],
    ];

    interface FastZipEntry {
      nameBytes: Uint8Array;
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
      entries.push({ nameBytes, crc, usz: raw.length, csz: comp.length, method, comp, offset: 0 });
    }

    let totalLen = 22;
    for (const e of entries) {
      totalLen += 30 + e.nameBytes.length + e.csz + 46 + e.nameBytes.length;
    }

    const out = new Uint8Array(totalLen);
    const outView = new DataView(out.buffer);
    let pos = 0;

    for (const e of entries) {
      e.offset = pos;
      outView.setUint32(pos, 0x04034b50, true);
      outView.setUint16(pos + 4, 20, true);
      outView.setUint16(pos + 8, e.method, true);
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
      outView.setUint16(pos + 10, e.method, true);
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

  const resolveSheetXmlPath = (workbookXml: string, relsXml: string, targetSheetName: string): string | null => {
    try {
      const parser = new DOMParser();
      const wbDoc = parser.parseFromString(workbookXml, 'application/xml');
      const sheets = wbDoc.getElementsByTagName('sheet');
      let targetRid: string | null = null;
      for (let i = 0; i < sheets.length; i++) {
        const s = sheets[i];
        if (s.getAttribute('name') === targetSheetName) {
          targetRid =
            s.getAttribute('r:id') ||
            s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
          break;
        }
      }
      if (!targetRid) return null;

      const relsDoc = parser.parseFromString(relsXml, 'application/xml');
      const rels = relsDoc.getElementsByTagName('Relationship');
      for (let i = 0; i < rels.length; i++) {
        const rel = rels[i];
        if (rel.getAttribute('Id') === targetRid) {
          const target = (rel.getAttribute('Target') || '').replace(/^\/+/, '');
          if (!target) return null;
          return target.startsWith('xl/') ? target : `xl/${target}`;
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
      // Extract text inside <t ...>...</t> elements
      let hasText = false;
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

  const insertIntoXmlCollection = (xml: string, tagName: string, addedItemsXml: string, newCount: number): string => {
    if (!addedItemsXml) return xml;
    const openIdx = xml.indexOf(`<${tagName}`);
    if (openIdx < 0) return xml;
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
      const expanded = openTag.slice(0, -2) + '>' + addedItemsXml + `</${tagName}>`;
      return xml.slice(0, openIdx) + expanded + xml.slice(openEnd + 1);
    }

    const closeTag = `</${tagName}>`;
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

  const applyMainCohortOoxmlFormatting = (
    stylesXml: string,
    sheetXml: string,
    emptySstSet: Set<string>
  ): { stylesXml: string; sheetXml: string } => {
    const parser = new DOMParser();
    const stylesDoc = parser.parseFromString(stylesXml, 'application/xml');

    const fontsEl = stylesDoc.getElementsByTagName('fonts')[0];
    const fillsEl = stylesDoc.getElementsByTagName('fills')[0];
    const bordersEl = stylesDoc.getElementsByTagName('borders')[0];
    const cellXfsEl = stylesDoc.getElementsByTagName('cellXfs')[0];
    if (!fontsEl || !fillsEl || !bordersEl || !cellXfsEl) {
      return { stylesXml, sheetXml };
    }

    const baseFontCount = fontsEl.getElementsByTagName('font').length;
    const baseFillCount = fillsEl.getElementsByTagName('fill').length;
    const baseBorderCount = bordersEl.getElementsByTagName('border').length;
    const existingXfs = cellXfsEl.getElementsByTagName('xf');
    const origNumFmtIds: string[] = [];
    for (let i = 0; i < existingXfs.length; i++) {
      origNumFmtIds.push(existingXfs[i].getAttribute('numFmtId') || '0');
    }

    const dataFontId = baseFontCount;
    const headerFontId = baseFontCount + 1;
    const headerFillId = baseFillCount;
    const thinBorderId = baseBorderCount;

    const appendedFonts =
      '<font><sz val="10.5"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="10.5"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>';
    const appendedFills =
      '<fill><patternFill patternType="solid"><fgColor rgb="FF351C75"/><bgColor indexed="64"/></patternFill></fill>';
    const appendedBorders =
      '<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border>';

    let nextXfId = existingXfs.length;
    const defaultColXfId = nextXfId++;
    const appendedXfs: string[] = [
      `<xf numFmtId="0" fontId="${dataFontId}" fillId="0" borderId="0" xfId="0" applyFont="1"/>`,
    ];
    const xfCache = new Map<string, number>();

    const getOrCreateXf = (kind: 'header' | 'colA' | 'data', origStyleIdx: number): number => {
      const numFmtId = origNumFmtIds[origStyleIdx] || '0';
      const cacheKey = `${kind}|${numFmtId}`;
      const existing = xfCache.get(cacheKey);
      if (existing !== undefined) return existing;

      const id = nextXfId++;
      if (kind === 'header') {
        appendedXfs.push(
          `<xf numFmtId="${numFmtId}" fontId="${headerFontId}" fillId="${headerFillId}" borderId="${thinBorderId}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>`
        );
      } else if (kind === 'colA') {
        appendedXfs.push(
          `<xf numFmtId="${numFmtId}" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>`
        );
      } else {
        appendedXfs.push(
          `<xf numFmtId="${numFmtId}" fontId="${dataFontId}" fillId="0" borderId="${thinBorderId}" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1"/>`
        );
      }
      xfCache.set(cacheKey, id);
      return id;
    };

    const sdStart = sheetXml.indexOf('<sheetData');
    if (sdStart < 0) {
      return { stylesXml, sheetXml };
    }
    const sdOpenEnd = sheetXml.indexOf('>', sdStart);
    if (sdOpenEnd < 0) {
      return { stylesXml, sheetXml };
    }

    const isEmptySheetData = sheetXml[sdOpenEnd - 1] === '/';
    const sdEnd = isEmptySheetData ? sdOpenEnd + 1 : sheetXml.indexOf('</sheetData>', sdOpenEnd + 1);
    if (sdEnd < 0) {
      return { stylesXml, sheetXml };
    }

    let prefix = sheetXml.slice(0, sdOpenEnd + 1);
    const suffix = sheetXml.slice(sdEnd);

    const freezeSheetViewsXml =
      '<sheetViews><sheetView workbookViewId="0">' +
      '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>' +
      '<selection pane="bottomRight" activeCell="B2" sqref="B2"/>' +
      '</sheetView></sheetViews>';
    const formatAndColsXml =
      '<sheetFormatPr defaultColWidth="18" defaultRowHeight="15"/>' +
      `<cols><col min="1" max="16384" width="18" customWidth="1" style="${defaultColXfId}"/></cols>`;

    // Strip existing sheetViews, sheetFormatPr, and cols so ECMA-376 element order is exact
    prefix = prefix
      .replace(/<sheetViews\/>|<sheetViews>[\s\S]*?<\/sheetViews>/, '')
      .replace(/<sheetFormatPr\/>|<sheetFormatPr[^>]*>[\s\S]*?<\/sheetFormatPr>|<sheetFormatPr[^>]*\/>/, '')
      .replace(/<cols\/>|<cols>[\s\S]*?<\/cols>/, '');

    const sdPrefixIdx = prefix.indexOf('<sheetData');
    prefix =
      prefix.slice(0, sdPrefixIdx) +
      freezeSheetViewsXml +
      formatAndColsXml +
      prefix.slice(sdPrefixIdx);

    const outParts: string[] = [prefix];

    if (!isEmptySheetData) {
      let cursor = sdOpenEnd + 1;
      let chunk = '';

      while (cursor < sdEnd) {
        const cPos = sheetXml.indexOf('<c ', cursor);
        if (cPos < 0 || cPos >= sdEnd) {
          chunk += sheetXml.slice(cursor, sdEnd);
          break;
        }
        chunk += sheetXml.slice(cursor, cPos);

        const tagEnd = sheetXml.indexOf('>', cPos);
        if (tagEnd < 0 || tagEnd >= sdEnd) {
          chunk += sheetXml.slice(cPos, sdEnd);
          break;
        }

        if (sheetXml[tagEnd - 1] === '/') {
          chunk += sheetXml.slice(cPos, tagEnd + 1);
          cursor = tagEnd + 1;
        } else {
          const closePos = sheetXml.indexOf('</c>', tagEnd + 1);
          if (closePos < 0 || closePos >= sdEnd) {
            chunk += sheetXml.slice(cPos, sdEnd);
            break;
          }

          const openTag = sheetXml.slice(cPos, tagEnd + 1);
          const inner = sheetXml.slice(tagEnd + 1, closePos);

          if (!hasWorksheetCellData(openTag, inner, emptySstSet)) {
            chunk += sheetXml.slice(cPos, closePos + 4);
            cursor = closePos + 4;
          } else {
            const refMatch = /\br="([A-Z]+)(\d+)"/.exec(openTag);
            if (!refMatch) {
              chunk += sheetXml.slice(cPos, closePos + 4);
              cursor = closePos + 4;
            } else {
              const colLetters = refMatch[1];
              const rowNum = Number(refMatch[2]);
              const sMatch = /\bs="(\d+)"/.exec(openTag);
              const origStyleIdx = sMatch ? Number(sMatch[1]) : 0;
              const kind = rowNum === 1 ? 'header' : colLetters === 'A' ? 'colA' : 'data';
              const newStyleIdx = getOrCreateXf(kind, origStyleIdx);

              const newOpenTag = sMatch
                ? openTag.replace(/\bs="\d+"/, `s="${newStyleIdx}"`)
                : openTag.slice(0, -1) + ` s="${newStyleIdx}">`;

              chunk += newOpenTag + inner + '</c>';
              cursor = closePos + 4;
            }
          }
        }

        if (chunk.length >= 65536) {
          outParts.push(chunk);
          chunk = '';
        }
      }

      if (chunk) outParts.push(chunk);
    }

    outParts.push(suffix);

    let nextStylesXml = stylesXml;
    nextStylesXml = insertIntoXmlCollection(nextStylesXml, 'fonts', appendedFonts, baseFontCount + 2);
    nextStylesXml = insertIntoXmlCollection(nextStylesXml, 'fills', appendedFills, baseFillCount + 1);
    nextStylesXml = insertIntoXmlCollection(nextStylesXml, 'borders', appendedBorders, baseBorderCount + 1);
    nextStylesXml = insertIntoXmlCollection(nextStylesXml, 'cellXfs', appendedXfs.join(''), nextXfId);

    return {
      stylesXml: nextStylesXml,
      sheetXml: outParts.join(''),
    };
  };

  const recompressWorkbookZip = async (
    wb: XLSX.WorkBook,
    formatMainCohortSheetName?: string
  ): Promise<Uint8Array> => {
    if (typeof CompressionStream === 'undefined') {
      return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true, bookSST: true }));
    }
    try {
      const rawArr = XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: false, bookSST: true });
      const src = new Uint8Array(rawArr);
      const srcView = new DataView(src.buffer, src.byteOffset, src.byteLength);

      const minEocd = Math.max(0, src.length - 65557);
      let eocd = -1;
      for (let i = src.length - 22; i >= minEocd; i--) {
        if (src[i] === 0x50 && src[i + 1] === 0x4b && src[i + 2] === 0x05 && src[i + 3] === 0x06) {
          if (i + 22 + srcView.getUint16(i + 20, true) === src.length) {
            eocd = i;
            break;
          }
        }
      }
      if (eocd < 0) {
        return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true, bookSST: true }));
      }

      const totalEntries = srcView.getUint16(eocd + 10, true);
      let cdCursor = srcView.getUint32(eocd + 16, true);
      if (totalEntries === 0xffff || cdCursor === 0xffffffff) {
        return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true, bookSST: true }));
      }

      const dec = new TextDecoder();
      const enc = new TextEncoder();

      interface RawZipEntry {
        versionMade: number;
        versionNeed: number;
        modTime: number;
        modDate: number;
        crc32: number;
        usz: number;
        intAttr: number;
        extAttr: number;
        name: string;
        nameBytes: Uint8Array;
        rawData: Uint8Array;
      }

      const rawEntries: RawZipEntry[] = [];
      const rawByName = new Map<string, RawZipEntry>();

      for (let i = 0; i < totalEntries && cdCursor + 46 <= src.length; i++) {
        if (srcView.getUint32(cdCursor, true) !== 0x02014b50) break;
        const versionMade = srcView.getUint16(cdCursor + 4, true);
        const versionNeed = srcView.getUint16(cdCursor + 6, true);
        const modTime = srcView.getUint16(cdCursor + 12, true);
        const modDate = srcView.getUint16(cdCursor + 14, true);
        const crc32 = srcView.getUint32(cdCursor + 16, true);
        const usz = srcView.getUint32(cdCursor + 24, true);
        const nameLen = srcView.getUint16(cdCursor + 28, true);
        const extraLen = srcView.getUint16(cdCursor + 30, true);
        const commentLen = srcView.getUint16(cdCursor + 32, true);
        const intAttr = srcView.getUint16(cdCursor + 36, true);
        const extAttr = srcView.getUint32(cdCursor + 38, true);
        const localOff = srcView.getUint32(cdCursor + 42, true);

        const nameBytes = src.subarray(cdCursor + 46, cdCursor + 46 + nameLen);
        const name = dec.decode(nameBytes);
        const lfhNameLen = srcView.getUint16(localOff + 26, true);
        const lfhExtraLen = srcView.getUint16(localOff + 28, true);
        const dataStart = localOff + 30 + lfhNameLen + lfhExtraLen;
        if (dataStart + usz > src.length) {
          return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true, bookSST: true }));
        }
        const rawData = src.subarray(dataStart, dataStart + usz);

        const entry: RawZipEntry = {
          versionMade,
          versionNeed,
          modTime,
          modDate,
          crc32,
          usz,
          intAttr,
          extAttr,
          name,
          nameBytes,
          rawData,
        };
        rawEntries.push(entry);
        rawByName.set(name, entry);
        cdCursor += 46 + nameLen + extraLen + commentLen;
      }

      if (formatMainCohortSheetName) {
        const workbookEntry = rawByName.get('xl/workbook.xml');
        const relsEntry = rawByName.get('xl/_rels/workbook.xml.rels');
        const stylesEntry = rawByName.get('xl/styles.xml');
        const sstEntry = rawByName.get('xl/sharedStrings.xml');

        if (workbookEntry && relsEntry && stylesEntry) {
          const targetSheetPath = resolveSheetXmlPath(
            dec.decode(workbookEntry.rawData),
            dec.decode(relsEntry.rawData),
            formatMainCohortSheetName
          );
          const targetSheetEntry = targetSheetPath ? rawByName.get(targetSheetPath) : undefined;
          if (targetSheetEntry) {
            const emptySstSet = sstEntry ? parseEmptySstIndices(dec.decode(sstEntry.rawData)) : new Set<string>();
            const formatted = applyMainCohortOoxmlFormatting(
              dec.decode(stylesEntry.rawData),
              dec.decode(targetSheetEntry.rawData),
              emptySstSet
            );
            const nextStylesBytes = enc.encode(formatted.stylesXml);
            stylesEntry.rawData = nextStylesBytes;
            stylesEntry.usz = nextStylesBytes.length;
            stylesEntry.crc32 = computeCrc32(nextStylesBytes);

            const nextSheetBytes = enc.encode(formatted.sheetXml);
            targetSheetEntry.rawData = nextSheetBytes;
            targetSheetEntry.usz = nextSheetBytes.length;
            targetSheetEntry.crc32 = computeCrc32(nextSheetBytes);
          }
        }
      }

      const entries: Array<{
        versionMade: number;
        versionNeed: number;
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
        let comp = re.rawData;
        let method = 0;
        if (re.usz > 64) {
          const deflated = await deflateRawNative(re.rawData);
          if (deflated.length < re.usz) {
            comp = deflated;
            method = 8;
          }
        }
        entries.push({
          versionMade: re.versionMade,
          versionNeed: re.versionNeed,
          modTime: re.modTime,
          modDate: re.modDate,
          crc32: re.crc32,
          usz: re.usz,
          csz: comp.length,
          method,
          intAttr: re.intAttr,
          extAttr: re.extAttr,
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
        outView.setUint16(pos + 4, e.versionNeed || 20, true);
        outView.setUint16(pos + 6, 0, true);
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
        outView.setUint16(pos + 4, e.versionMade || 20, true);
        outView.setUint16(pos + 6, e.versionNeed || 20, true);
        outView.setUint16(pos + 8, 0, true);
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
    setTimeout(() => URL.revokeObjectURL(url), 5000);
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
    setLoadingProgress(`Enriching ${mainCohortFile.fileName} (AA–AD lookup & formatting)...`);
    setTimeout(async () => {
      try {
        const wb = readWorkbookSafely(mainCohortFile.mainCohortBuffer!, true);
        const sheetName = mainCohortFile.mainCohortSheetName!;
        const ws = wb.Sheets[sheetName];
        if (!ws) {
          throw new Error(`Sheet "${sheetName}" not found in workbook.`);
        }

        const currentRange = XLSX.utils.decode_range(ws['!ref'] || 'A1');
        let maxRow = currentRange.e.r;

        for (let i = 0; i < mainCohortEnrichedRows.length; i++) {
          const row = mainCohortEnrichedRows[i];
          if (row.rowIndex > maxRow) maxRow = row.rowIndex;

          const colAAddr = XLSX.utils.encode_cell({ r: row.rowIndex, c: 0 });
          const colACell = ws[colAAddr] as XLSX.CellObject | undefined;
          if (colACell && colACell.t === 'n' && typeof colACell.v === 'number' && Number.isInteger(colACell.v)) {
            if (!colACell.z || colACell.z === 'General') {
              colACell.z = '0';
            }
          }

          const colValues: Array<[number, string]> = [
            [26, row.aa], // AA
            [27, row.ab], // AB
            [28, row.ac], // AC
            [29, row.ad], // AD
          ];

          for (let k = 0; k < colValues.length; k++) {
            const [colIdx, val] = colValues[k];
            const addr = XLSX.utils.encode_cell({ r: row.rowIndex, c: colIdx });
            if (val) {
              ws[addr] = { t: 's', v: val };
            } else {
              delete ws[addr];
            }
          }
        }

        currentRange.e.c = Math.max(currentRange.e.c, 29);
        currentRange.e.r = maxRow;
        ws['!ref'] = XLSX.utils.encode_range(currentRange);

        const colCount = currentRange.e.c + 1;
        ws['!cols'] = Array.from({ length: colCount }, () => ({ wch: 18 }));

        setLoadingProgress('Applying formatting & compressing Main Cohort workbook...');
        const xlsxBytes = await recompressWorkbookZip(wb, sheetName);
        const exportFileName = mainCohortFile.fileName.toLowerCase().endsWith('.xlsx')
          ? mainCohortFile.fileName
          : `${mainCohortFile.fileName.replace(/\.[^/.]+$/, '')}.xlsx`;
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

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans flex flex-col">
      {/* Minimal Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30">
        <div className="w-full px-4 sm:px-6 lg:px-8 h-14 flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-indigo-600 flex items-center justify-center text-white">
              <FileSpreadsheet className="w-4 h-4" />
            </div>
            <h1 className="text-base font-bold text-slate-900">MSISDN Deduplicator Pro</h1>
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

      {/* Loading Overlay */}
      {isLoading && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 flex flex-col items-center justify-center p-4 text-white space-y-2">
          <Loader2 className="w-8 h-8 animate-spin text-indigo-400" />
          <p className="text-sm font-medium">{loadingProgress || 'Processing...'}</p>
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
          <div className="px-4 py-3 bg-rose-50 border border-rose-200 rounded-xl text-rose-700 text-sm flex items-center gap-2.5">
            <AlertCircle className="w-4 h-4 flex-shrink-0 text-rose-500" />
            <span>{errorMsg}</span>
          </div>
        )}

        {/* Compact File Upload */}
        <div className="bg-white rounded-xl border border-slate-200 p-4 space-y-3">
          <div
            className="border border-dashed border-slate-300 rounded-xl px-4 py-3 hover:border-indigo-500 transition cursor-pointer bg-slate-50/50 flex flex-wrap items-center justify-between gap-3"
            onClick={() => fileInputRef.current?.click()}
            onDragOver={(e) => e.preventDefault()}
            onDrop={(e) => {
              e.preventDefault();
              if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
                const event = { target: { files: e.dataTransfer.files } } as any;
                handleFilesSelected(event);
              }
            }}
          >
            <div className="flex items-center gap-3">
              <div className="w-9 h-9 bg-indigo-100 text-indigo-600 rounded-lg flex items-center justify-center">
                <Upload className="w-4 h-4" />
              </div>
              <div>
                <p className="text-sm font-semibold text-slate-800">Upload Excel / CSV Files</p>
                <p className="text-xs text-slate-500">Call Details For TS Cohort & Standard List Files</p>
              </div>
            </div>
            <span className="inline-flex items-center gap-1.5 px-3.5 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-xs font-semibold transition">
              <FolderOpen className="w-3.5 h-3.5" />
              <span>Select Files</span>
            </span>
          </div>

          <input
            type="file"
            ref={fileInputRef}
            onChange={handleFilesSelected}
            multiple
            accept=".xlsx, .xls, .csv"
            className="hidden"
          />

          {uploadedFilesMap.size > 0 && (
            <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
              <div className="flex flex-wrap gap-2">
                {Array.from(uploadedFilesMap.entries()).map(([key, stored]) => (
                  <div key={key} className="bg-slate-100 border border-slate-200 rounded-lg px-2.5 py-1 flex items-center gap-2 text-xs">
                    <span className="font-medium text-slate-700">{stored.fileName}</span>
                    <button
                      onClick={() => removeFile(key)}
                      className="text-slate-400 hover:text-rose-600 transition"
                      title="Remove file"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))}
              </div>
              <button
                onClick={clearAllFiles}
                className="text-xs text-rose-600 hover:text-rose-700 font-semibold"
              >
                Clear All
              </button>
            </div>
          )}
        </div>

        {/* 1. Acquisition, 2. Retention, 4 KPI Cards & 3. Summary + Single Submit Button */}
        <div className="bg-white rounded-xl border border-slate-200 p-3.5 sm:p-4 space-y-3">
          <div className="flex flex-col xl:flex-row xl:items-stretch gap-5 xl:gap-8">
            {/* Left Side: Acquisition & Retention + 4 Summary Cards underneath */}
            <div className="flex-1 min-w-0 flex flex-col justify-between gap-4">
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

              {/* 4 KPI Summary Cards under Acquisition & Retention */}
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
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
              </div>
            </div>

            {/* 3. Summary Table beside Retention */}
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
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          {/* Single Submit Button below all inputs */}
          <div className="pt-2.5 border-t border-slate-100 flex justify-end">
            <button
              type="button"
              onClick={handleGlobalSubmit}
              className="px-6 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-sm font-semibold transition shadow-xs"
            >
              Submit
            </button>
          </div>
        </div>

        {/* 5. Tabs, Filter Segment, and Export to XLSX in the same row */}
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

            {mainCohortFile && (
              <button
                onClick={downloadMainCohortExcel}
                disabled={isLoading}
                className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white rounded-lg text-sm font-medium transition flex items-center gap-2"
              >
                <Download className="w-4 h-4" />
                <span>Export Main Cohort</span>
              </button>
            )}

            <button
              onClick={downloadFinalExcel}
              disabled={isLoading}
              className="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 text-white rounded-lg text-sm font-medium transition flex items-center gap-2"
            >
              <Download className="w-4 h-4" />
              <span>Export to XLSX</span>
            </button>
          </div>
        </div>

        {/* 6. Preview Data */}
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
                      <th className="px-5 py-3.5">AA: {cohortLookupLabels.allDndLabel}</th>
                      <th className="px-5 py-3.5">AB: {cohortLookupLabels.acqLabel}</th>
                      <th className="px-5 py-3.5">AC: {cohortLookupLabels.retLabel}</th>
                      <th className="px-5 py-3.5">AD: {cohortLookupLabels.orderedLabel}</th>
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
                    return (
                      <tr key={globalIdx} className="hover:bg-slate-50/80 transition">
                        <td className="px-5 py-3 text-center text-xs font-semibold text-slate-400">{globalIdx}</td>
                        <td className="px-5 py-3 font-mono font-medium text-slate-900">{row.col1}</td>
                        <td className="px-5 py-3">
                          {row.col2 ? (
                            <span className="px-2.5 py-0.5 bg-indigo-50 text-indigo-700 rounded-md text-xs font-semibold">
                              {row.col2}
                            </span>
                          ) : (
                            <span className="text-slate-300 text-xs">—</span>
                          )}
                        </td>
                        <td className="px-5 py-3 text-xs font-medium text-slate-600">
                          {activePreviewTab === 'mainCohort' ? (
                            row.col3 ? (
                              <span className="px-2.5 py-0.5 bg-blue-50 text-blue-700 rounded-md text-xs font-semibold">
                                {row.col3}
                              </span>
                            ) : (
                              <span className="text-slate-300 text-xs">—</span>
                            )
                          ) : (
                            row.col3
                          )}
                        </td>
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
                        {activePreviewTab === 'mainCohort' && (
                          <>
                            <td className="px-5 py-3">
                              {row.col4 ? (
                                <span className="px-2.5 py-0.5 bg-purple-50 text-purple-700 rounded-md text-xs font-semibold">
                                  {row.col4}
                                </span>
                              ) : (
                                <span className="text-slate-300 text-xs">—</span>
                              )}
                            </td>
                            <td className="px-5 py-3">
                              {row.col5 ? (
                                <span className="px-2.5 py-0.5 bg-emerald-50 text-emerald-700 rounded-md text-xs font-semibold">
                                  {row.col5}
                                </span>
                              ) : (
                                <span className="text-slate-300 text-xs">—</span>
                              )}
                            </td>
                          </>
                        )}
                      </tr>
                    );
                  })
                ) : (
                  <tr>
                    <td colSpan={activePreviewTab === 'main' ? 4 : 6} className="px-5 py-10 text-center text-sm text-slate-400">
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
