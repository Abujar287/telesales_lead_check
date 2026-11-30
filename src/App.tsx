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

interface StoredFile {
  fileName: string;
  isCohort: boolean;
  msisdns?: string[];
  cohortRows?: CohortCallRow[];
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

  const [cohortSegments, setCohortSegments] = useState<CohortSegmentConfig[]>(() => {
    const today = getTodayYMD();
    const saved = localStorage.getItem('ts_cohort_submitted_segments');
    if (saved) {
      try {
        const parsed = JSON.parse(saved) as CohortSegmentConfig[];
        if (Array.isArray(parsed) && parsed.length === 4) {
          return parsed.map(seg => ({
            ...seg,
            typeLabel: seg.typeLabel === 'Dial' ? 'Dial' : 'Answer',
            ...(seg.useCustomDates
              ? {}
              : { startDate: shiftYMD(today, -Math.max(0, seg.days)), endDate: today }),
          }));
        }
      } catch { /* fallback */ }
    }
    return createDefaultSegments(today);
  });

  const [submittedCohortSegments, setSubmittedCohortSegments] = useState<CohortSegmentConfig[]>(() => {
    const today = getTodayYMD();
    const saved = localStorage.getItem('ts_cohort_submitted_segments');
    if (saved) {
      try {
        const parsed = JSON.parse(saved) as CohortSegmentConfig[];
        if (Array.isArray(parsed) && parsed.length === 4) {
          return parsed.map(seg => ({
            ...seg,
            typeLabel: seg.typeLabel === 'Dial' ? 'Dial' : 'Answer',
            ...(seg.useCustomDates
              ? {}
              : { startDate: shiftYMD(today, -Math.max(0, seg.days)), endDate: today }),
          }));
        }
      } catch { /* fallback */ }
    }
    return createDefaultSegments(today);
  });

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

  const [activePreviewTab, setActivePreviewTab] = useState<'main' | 'cohort'>('main');
  const [segmentFilter, setSegmentFilter] = useState<string>('ALL');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [rowsPerPage] = useState<number>(25);

  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [loadingProgress, setLoadingProgress] = useState<string>('');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [noticeMsg, setNoticeMsg] = useState<{ type: 'info' | 'warning' | 'success'; text: string } | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);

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
    cache: Map<string | number, { ymd: string; utc: number } | null>
  ): { ymd: string; utc: number } | null => {
    if (val === null || val === undefined || val === '') return null;

    if (typeof val === 'number') {
      const hit = cache.get(val);
      if (hit !== undefined) return hit;
      const d = XLSX.SSF.parse_date_code(val);
      const res = d && d.y >= 1900 && d.m >= 1 && d.d >= 1
        ? { ymd: formatYMD(d.y, d.m, d.d), utc: Date.UTC(d.y, d.m - 1, d.d) }
        : null;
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

    if (/^\d{5}(\.\d+)?$/.test(str)) {
      const serial = Number(str);
      if (serial > 20000 && serial < 90000) {
        const d = XLSX.SSF.parse_date_code(serial);
        if (d && d.y >= 1900 && d.m >= 1 && d.d >= 1) {
          res = { ymd: formatYMD(d.y, d.m, d.d), utc: Date.UTC(d.y, d.m - 1, d.d) };
        }
      }
    }

    if (!res) {
      const isoMatch = str.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:[T\s].*)?$/);
      if (isoMatch) {
        const y = Number(isoMatch[1]);
        const m = Number(isoMatch[2]);
        const d = Number(isoMatch[3]);
        if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
          res = { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
        }
      }
    }

    if (!res) {
      const ddMmmYyyy = str.match(/^(\d{1,2})[-\/\s]([A-Za-z]{3,9})[-\/\s](\d{2,4})(?:[T\s].*)?$/);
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

    if (!res) {
      const numDate = str.match(/^(\d{1,2})([-\/])(\d{1,2})\2(\d{2,4})(?:\s.*)?$/);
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
        } else if (sep === '-') {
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

  const readWorkbookSafely = (data: ArrayBuffer): XLSX.WorkBook => {
    const normalizedBytes = normalizeZipDataDescriptors(data);
    try {
      return XLSX.read(normalizedBytes, { type: 'array', cellDates: false, cellNF: false, cellStyles: false });
    } catch {
      const chunks: string[] = [];
      for (let i = 0; i < normalizedBytes.length; i += 8192) {
        chunks.push(String.fromCharCode(...normalizedBytes.subarray(i, i + 8192)));
      }
      return XLSX.read(chunks.join(''), { type: 'binary', cellDates: false, cellNF: false, cellStyles: false });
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

  const extractCohortSheetRows = (
    worksheet: XLSX.WorkSheet,
    sheetSource: 'Sheet1' | 'Sheet2',
    dateCache: Map<string | number, { ymd: string; utc: number } | null>
  ): CohortCallRow[] => {
    const aoa = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1, defval: '', blankrows: false });
    if (aoa.length <= 1) return [];

    const header = aoa[0].map(h => String(h ?? '').trim().toUpperCase());
    let dateIdx = header.findIndex(u => u === 'DATE' || u === 'DATETIME' || u.includes('DATE') || u.includes('TIME'));
    if (dateIdx < 0) dateIdx = 0;

    let msisdnIdx = header.findIndex(u => u === 'MSISDN' || u === 'MSSISDN' || u.includes('MSISDN') || u.includes('PHONE') || u.includes('MOBILE'));
    if (msisdnIdx < 0) msisdnIdx = 1;

    let statusIdx = header.findIndex(u => u === 'STATUS' || u === 'TYPE' || u === 'RESULT' || u.includes('STATUS') || u.includes('DISPOSITION'));
    if (statusIdx < 0) statusIdx = 2;

    const rows: CohortCallRow[] = [];
    const colCount = header.length;

    for (let i = 1; i < aoa.length; i++) {
      const row = aoa[i];
      if (!row) continue;

      const rawMsisdn = row[msisdnIdx];
      if (rawMsisdn === undefined || rawMsisdn === null) continue;
      const msisdn = String(rawMsisdn).trim();
      if (!msisdn) continue;

      const rawDate = row[dateIdx];
      const parsedDate = parseExcelDateCached(rawDate, dateCache);
      const statusStr = String(row[statusIdx] ?? '').trim();

      let segHint: 'aqn' | 'rtn' | 'any' = 'any';
      const statusLower = statusStr.toLowerCase();
      if (statusLower.includes('retention') || statusLower.includes('rtn')) {
        segHint = 'rtn';
      } else if (statusLower.includes('acquisition') || statusLower.includes('aqn')) {
        segHint = 'aqn';
      } else if (colCount > 3) {
        for (let c = 0; c < colCount; c++) {
          if (c === dateIdx || c === msisdnIdx || c === statusIdx) continue;
          const cellLower = String(row[c] ?? '').toLowerCase();
          if (cellLower.includes('retention') || cellLower.includes('rtn')) {
            segHint = 'rtn';
            break;
          }
          if (cellLower.includes('acquisition') || cellLower.includes('aqn')) {
            segHint = 'aqn';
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

  const removeFile = (key: string) => {
    const newMap = new Map(uploadedFilesMap);
    newMap.delete(key);
    setUploadedFilesMap(newMap);
  };

  const clearAllFiles = () => {
    setUploadedFilesMap(new Map());
    setNoticeMsg(null);
    setErrorMsg(null);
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
      const dateCache = new Map<string | number, { ymd: string; utc: number } | null>();

      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        setLoadingProgress(`Reading file ${i + 1} of ${files.length}: ${file.name}...`);
        await new Promise(r => setTimeout(r, 10));

        const lowerName = file.name.toLowerCase();
        const data = await file.arrayBuffer();
        const workbook = readWorkbookSafely(data);

        if (lowerName.includes('call_details_for_ts_cohort')) {
          hasCohortFile = true;
          setLoadingProgress(`Parsing Sheet1 & Sheet2 for ${file.name}...`);
          await new Promise(r => setTimeout(r, 10));

          const sheetNames = workbook.SheetNames;
          const s1Name = sheetNames.find(n => n.toLowerCase() === 'sheet1') || sheetNames[0];
          const s2Name = sheetNames.find(n => n.toLowerCase() === 'sheet2') || (sheetNames.length > 1 ? sheetNames[1] : undefined);

          const s1Rows = s1Name ? extractCohortSheetRows(workbook.Sheets[s1Name], 'Sheet1', dateCache) : [];
          const s2Rows = s2Name && s2Name !== s1Name ? extractCohortSheetRows(workbook.Sheets[s2Name], 'Sheet2', dateCache) : [];

          newMap.set(lowerName, {
            fileName: file.name,
            isCohort: true,
            cohortRows: [...s1Rows, ...s2Rows]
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
      if (hasCohortFile) {
        setActivePreviewTab('cohort');
        setCurrentPage(1);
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
      if (!stored.isCohort && stored.msisdns) {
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
    let rows: CohortCallRow[] = [];
    uploadedFilesMap.forEach((stored) => {
      if (stored.isCohort) {
        rows = stored.cohortRows || [];
      }
    });
    return rows;
  }, [uploadedFilesMap]);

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

    const result: FilteredCohortRow[] = [];

    for (let i = 0; i < cohortRows.length; i++) {
      const row = cohortRows[i];
      if (row.dayUTC === null) continue;

      for (let j = 0; j < activeRanges.length; j++) {
        const seg = activeRanges[j];
        if (row.sheetSource !== seg.sheet) continue;

        if (row.dayUTC >= seg.startUTC && row.dayUTC <= seg.endUTC) {
          if (seg.isAqn && row.segHint === 'rtn') continue;
          if (seg.isRtn && row.segHint === 'aqn') continue;

          result.push({ ...row, matchedSegment: seg.label });
        }
      }
    }

    return result;
  }, [cohortRows, submittedCohortSegments, todayYMD]);

  const visibleMainRows = deduplicatedRecords;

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
    return visibleCohortRows.map((r, idx) => ({
      id: idx + 1,
      col1: r.dateStr,
      col2: r.msisdn,
      col3: r.status,
      col4: r.matchedSegment,
      col5: r.sheetSource
    }));
  }, [activePreviewTab, visibleMainRows, visibleCohortRows]);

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
    setNoticeMsg({
      type: 'success',
      text: 'Submitted all Acquisition and Retention date filters.'
    });
  };

  const downloadFinalExcel = () => {
    setNoticeMsg(null);
    setErrorMsg(null);

    if (visibleMainRows.length === 0 && visibleCohortRows.length === 0) {
      setNoticeMsg({
        type: 'warning',
        text: 'No matching records found in Master Priority List or Filtered Call Details. Nothing exported.'
      });
      return;
    }

    setIsLoading(true);
    setLoadingProgress('Generating compact filtered Excel file...');
    setTimeout(() => {
      try {
        const wb = XLSX.utils.book_new();

        const mainAoa: any[][] = [['MSISDN', 'Status', 'Priority']];
        for (let i = 0; i < visibleMainRows.length; i++) {
          const r = visibleMainRows[i];
          mainAoa.push([r.msisdn, r.status, r.priority]);
        }
        const mainWs = XLSX.utils.aoa_to_sheet(mainAoa);
        XLSX.utils.book_append_sheet(wb, mainWs, 'Master_Priority_List');

        const cohortAoa: any[][] = [['Date', 'MSISDN', 'Status', 'Segment', 'Sheet']];
        for (let i = 0; i < visibleCohortRows.length; i++) {
          const r = visibleCohortRows[i];
          cohortAoa.push([r.dateStr, r.msisdn, r.status, r.matchedSegment, r.sheetSource]);
        }
        const cohortWs = XLSX.utils.aoa_to_sheet(cohortAoa);
        XLSX.utils.book_append_sheet(wb, cohortWs, 'Filtered_Call_Details');

        XLSX.writeFile(wb, `TS_Cohort_Filtered_Export_${todayYMD}.xlsx`, { compression: true, bookType: 'xlsx' });
      } catch (err: any) {
        setErrorMsg('Export failed: ' + err.message);
      } finally {
        setIsLoading(false);
        setLoadingProgress('');
      }
    }, 30);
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

          <div className="relative">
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

        {/* 1. Acquisition & 2. Retention Side-by-Side + 3. Single Submit Button */}
        <div className="bg-white rounded-xl border border-slate-200 p-4 sm:p-5 space-y-4">
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            {/* 1. Acquisition */}
            <div className="space-y-2.5 min-w-0">
              <h2 className="text-xs font-bold uppercase tracking-wider text-slate-500">1. Acquisition</h2>
              <div className="space-y-2">
                {acquisitionSegments.map(seg => (
                  <div key={seg.id} className="flex flex-wrap xl:flex-nowrap items-center gap-3 bg-slate-50 border border-slate-200 rounded-lg px-3.5 py-2.5">
                    <span className="w-14 shrink-0 text-sm font-semibold text-slate-800">{seg.typeLabel}</span>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <span className="text-xs font-medium text-slate-500">Days</span>
                      <input
                        type="number"
                        min={0}
                        value={seg.days}
                        onChange={(e) => updateSegmentDays(seg.id, e.target.value)}
                        className="w-16 px-2 py-1.5 border border-slate-300 rounded-lg text-sm text-center font-medium bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                    </div>
                    <div className="flex items-center gap-1.5 flex-1 min-w-[175px]">
                      <span className="text-xs font-medium text-slate-500 whitespace-nowrap">Start Date</span>
                      <input
                        type="date"
                        value={seg.startDate}
                        onChange={(e) => updateSegmentDate(seg.id, 'startDate', e.target.value)}
                        className="w-full min-w-0 px-2.5 py-1.5 border border-slate-300 rounded-lg text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                    </div>
                    <div className="flex items-center gap-1.5 flex-1 min-w-[170px]">
                      <span className="text-xs font-medium text-slate-500 whitespace-nowrap">End Date</span>
                      <input
                        type="date"
                        value={seg.endDate}
                        onChange={(e) => updateSegmentDate(seg.id, 'endDate', e.target.value)}
                        className="w-full min-w-0 px-2.5 py-1.5 border border-slate-300 rounded-lg text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                    </div>
                  </div>
                ))}
              </div>
            </div>

            {/* 2. Retention */}
            <div className="space-y-2.5 min-w-0">
              <h2 className="text-xs font-bold uppercase tracking-wider text-slate-500">2. Retention</h2>
              <div className="space-y-2">
                {retentionSegments.map(seg => (
                  <div key={seg.id} className="flex flex-wrap xl:flex-nowrap items-center gap-3 bg-slate-50 border border-slate-200 rounded-lg px-3.5 py-2.5">
                    <span className="w-14 shrink-0 text-sm font-semibold text-slate-800">{seg.typeLabel}</span>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <span className="text-xs font-medium text-slate-500">Days</span>
                      <input
                        type="number"
                        min={0}
                        value={seg.days}
                        onChange={(e) => updateSegmentDays(seg.id, e.target.value)}
                        className="w-16 px-2 py-1.5 border border-slate-300 rounded-lg text-sm text-center font-medium bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                    </div>
                    <div className="flex items-center gap-1.5 flex-1 min-w-[175px]">
                      <span className="text-xs font-medium text-slate-500 whitespace-nowrap">Start Date</span>
                      <input
                        type="date"
                        value={seg.startDate}
                        onChange={(e) => updateSegmentDate(seg.id, 'startDate', e.target.value)}
                        className="w-full min-w-0 px-2.5 py-1.5 border border-slate-300 rounded-lg text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                    </div>
                    <div className="flex items-center gap-1.5 flex-1 min-w-[170px]">
                      <span className="text-xs font-medium text-slate-500 whitespace-nowrap">End Date</span>
                      <input
                        type="date"
                        value={seg.endDate}
                        onChange={(e) => updateSegmentDate(seg.id, 'endDate', e.target.value)}
                        className="w-full min-w-0 px-2.5 py-1.5 border border-slate-300 rounded-lg text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>

          {/* 3. Single Submit Button below all inputs */}
          <div className="pt-2 border-t border-slate-100 flex justify-end">
            <button
              type="button"
              onClick={handleGlobalSubmit}
              className="px-6 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-sm font-semibold transition shadow-xs"
            >
              Submit
            </button>
          </div>
        </div>

        {/* 4. Summary (Single Row Only) */}
        <div className="grid grid-cols-2 sm:grid-cols-5 gap-3">
          <div className="bg-white px-4 py-3 rounded-xl border border-slate-200">
            <p className="text-[11px] font-semibold uppercase text-slate-400">Total Raw Rows</p>
            <p className="text-xl font-bold text-slate-900 mt-1">{rawRowsCount.toLocaleString()}</p>
          </div>
          <div className="bg-white px-4 py-3 rounded-xl border border-slate-200">
            <p className="text-[11px] font-semibold uppercase text-amber-600">Duplicates Removed</p>
            <p className="text-xl font-bold text-amber-600 mt-1">{duplicatesRemovedCount.toLocaleString()}</p>
          </div>
          <div className="bg-white px-4 py-3 rounded-xl border border-slate-200">
            <p className="text-[11px] font-semibold uppercase text-indigo-600">Final Unique MSISDNs</p>
            <p className="text-xl font-bold text-indigo-600 mt-1">{deduplicatedRecords.length.toLocaleString()}</p>
          </div>
          <div className="bg-white px-4 py-3 rounded-xl border border-slate-200">
            <p className="text-[11px] font-semibold uppercase text-emerald-600">Status Categories</p>
            <p className="text-xl font-bold text-emerald-600 mt-1">{statusCategoriesCount}</p>
          </div>
          <div className="bg-white px-4 py-3 rounded-xl border border-slate-200">
            <p className="text-[11px] font-semibold uppercase text-purple-600">Filtered Call Details</p>
            <p className="text-xl font-bold text-purple-600 mt-1">{filteredCohortRows.length.toLocaleString()}</p>
          </div>
        </div>

        {/* 5. Tabs, Filter Segment, and Export to XLSX in the same row */}
        <div className="bg-white px-4 py-3 rounded-xl border border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2">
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
          </div>

          <div className="flex items-center gap-3">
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

            <button
              onClick={downloadFinalExcel}
              className="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-sm font-medium transition flex items-center gap-2"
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
                          <span className="px-2.5 py-0.5 bg-indigo-50 text-indigo-700 rounded-md text-xs font-semibold">
                            {row.col2}
                          </span>
                        </td>
                        <td className="px-5 py-3 text-xs font-medium text-slate-600">{row.col3}</td>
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
                    <td colSpan={6} className="px-5 py-10 text-center text-sm text-slate-400">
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
