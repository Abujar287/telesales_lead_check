/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useRef, useEffect } from 'react';
import { 
  FileSpreadsheet, Upload, Download, 
  Search, Trash2, CheckCircle2, 
  FolderOpen, Sparkles, Layers, Settings,
  AlertCircle, ChevronLeft, ChevronRight, Check, MoreVertical, X, Loader2, Calendar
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
  label: string;
  sheet: 'Sheet1' | 'Sheet2';
  days: number;
}

interface SubmittedSegmentSnapshot {
  id: string;
  label: string;
  sheet: 'Sheet1' | 'Sheet2';
  days: number;
  startDate: string;
  endDate: string;
  matchedCount: number;
}

interface GlobalDaySubmission {
  id: string;
  submissionDate: string;
  submittedAt: string;
  segments: SubmittedSegmentSnapshot[];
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

  // Persistent in-memory store for uploaded files keyed by lowercase filename
  const [uploadedFilesMap, setUploadedFilesMap] = useState<Map<string, StoredFile>>(new Map());

  // Always track today's calendar date and automatically update when the calendar day changes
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

  const [cohortSegments, setCohortSegments] = useState<CohortSegmentConfig[]>([
    { id: 'seg1', label: 'Acquisition Dial', sheet: 'Sheet1', days: 7 },
    { id: 'seg2', label: 'Acquisition Ans', sheet: 'Sheet2', days: 7 },
    { id: 'seg3', label: 'Retention Dial', sheet: 'Sheet1', days: 7 },
    { id: 'seg4', label: 'Retention Ans', sheet: 'Sheet2', days: 7 },
  ]);

  const [daySubmissions, setDaySubmissions] = useState<GlobalDaySubmission[]>(() => {
    const saved = localStorage.getItem('ts_cohort_day_submissions');
    if (saved) {
      try { return JSON.parse(saved); } catch { /* fallback */ }
    }
    return [];
  });

  useEffect(() => {
    localStorage.setItem('ts_cohort_day_submissions', JSON.stringify(daySubmissions));
  }, [daySubmissions]);

  // UI state
  const [activePreviewTab, setActivePreviewTab] = useState<'main' | 'cohort'>('main');
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [statusFilter, setStatusFilter] = useState<string>('ALL');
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

    // 1. ISO YYYY-MM-DD or YYYY/MM/DD (with optional time)
    const isoMatch = str.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:[T\s].*)?$/);
    if (isoMatch) {
      const y = Number(isoMatch[1]);
      const m = Number(isoMatch[2]);
      const d = Number(isoMatch[3]);
      if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        res = { ymd: formatYMD(y, m, d), utc: Date.UTC(y, m - 1, d) };
      }
    }

    // 2. DD-MMM-YYYY or DD/MMM/YYYY or DD MMM YYYY (e.g., 29-Nov-2026)
    if (!res) {
      const ddMmmYyyy = str.match(/^(\d{1,2})[-\/\s]([A-Za-z]{3,9})[-\/\s](\d{2,4})(?:\s.*)?$/);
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

    // 3. Fallback native Date parser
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

  const readWorkbookSafely = (data: ArrayBuffer): XLSX.WorkBook => {
    try {
      return XLSX.read(data, { type: 'array', cellDates: false, cellNF: false, cellStyles: false });
    } catch {
      const bytes = new Uint8Array(data);
      const chunks: string[] = [];
      for (let i = 0; i < bytes.length; i += 8192) {
        chunks.push(String.fromCharCode(...bytes.subarray(i, i + 8192)));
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

  const loadSampleData = async () => {
    setIsLoading(true);
    setLoadingProgress('Loading sample dataset...');
    setNoticeMsg(null);
    setErrorMsg(null);
    try {
      await new Promise(r => setTimeout(r, 60));
      const sampleMap = new Map<string, StoredFile>();

      sampleMap.set('metabase dnd list.xlsx', {
        fileName: 'metabase dnd list.xlsx',
        isCohort: false,
        msisdns: ['8801711223344', '8801811556677']
      });

      sampleMap.set('kam tagged customer list.xlsx', {
        fileName: 'kam tagged customer list.xlsx',
        isCohort: false,
        msisdns: ['8801711223344', '8801911998877']
      });

      const d0 = todayYMD;
      const d2 = shiftYMD(todayYMD, -2);
      const d5 = shiftYMD(todayYMD, -5);
      const d10 = shiftYMD(todayYMD, -10);

      sampleMap.set('call_details_for_ts_cohort.xlsx', {
        fileName: 'Call_Details_For_TS_Cohort.xlsx',
        isCohort: true,
        cohortRows: [
          { dayUTC: ymdToUTC(d0), dateStr: d0, msisdn: '8801711223344', status: 'aqn_dial', sheetSource: 'Sheet1', segHint: 'aqn' },
          { dayUTC: ymdToUTC(d5), dateStr: d5, msisdn: '8801811556677', status: 'rtn_dial', sheetSource: 'Sheet1', segHint: 'rtn' },
          { dayUTC: ymdToUTC(d10), dateStr: d10, msisdn: '8801611009988', status: 'aqn_dial', sheetSource: 'Sheet1', segHint: 'aqn' },
          { dayUTC: ymdToUTC(d2), dateStr: d2, msisdn: '8801711223344', status: 'aqn_ans', sheetSource: 'Sheet2', segHint: 'aqn' },
          { dayUTC: ymdToUTC(d5), dateStr: d5, msisdn: '8801911998877', status: 'rtn_ans', sheetSource: 'Sheet2', segHint: 'rtn' },
        ]
      });

      setCohortSegments([
        { id: 'seg1', label: 'Acquisition Dial', sheet: 'Sheet1', days: 7 },
        { id: 'seg2', label: 'Acquisition Ans', sheet: 'Sheet2', days: 7 },
        { id: 'seg3', label: 'Retention Dial', sheet: 'Sheet1', days: 7 },
        { id: 'seg4', label: 'Retention Ans', sheet: 'Sheet2', days: 7 },
      ]);

      setUploadedFilesMap(sampleMap);
      setSegmentFilter('ALL');
      setActivePreviewTab('cohort');
      setCurrentPage(1);
    } catch (err: any) {
      setErrorMsg('Failed to load sample data: ' + err.message);
    } finally {
      setIsLoading(false);
      setLoadingProgress('');
    }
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

  const { rawRowsCount, deduplicatedRecords, duplicatesRemovedCount } = useMemo(() => {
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
    let dups = 0;

    for (let i = 0; i < allRecords.length; i++) {
      const rec = allRecords[i];
      if (msisdnMap.has(rec.msisdn)) {
        dups++;
      } else {
        msisdnMap.set(rec.msisdn, rec);
      }
    }

    const uniqueRecords = Array.from(msisdnMap.values());

    return {
      rawRowsCount: raw,
      deduplicatedRecords: uniqueRecords,
      duplicatesRemovedCount: dups
    };
  }, [uploadedFilesMap, mappingRules]);

  const { cohortFileName, cohortRows } = useMemo(() => {
    let foundName = '';
    let rows: CohortCallRow[] = [];

    uploadedFilesMap.forEach((stored) => {
      if (stored.isCohort) {
        foundName = stored.fileName;
        rows = stored.cohortRows || [];
      }
    });

    return { cohortFileName: foundName, cohortRows: rows };
  }, [uploadedFilesMap]);

  // Fixed Today-based date range filtering per segment (completely independent of DB dates or submissions)
  const { filteredCohortRows, segmentMatchedCounts } = useMemo(() => {
    const counts: Record<string, number> = {};
    for (const seg of cohortSegments) counts[seg.id] = 0;

    if (cohortRows.length === 0) {
      return { filteredCohortRows: [] as FilteredCohortRow[], segmentMatchedCounts: counts };
    }

    const endUTC = ymdToUTC(todayYMD);
    const segRanges = cohortSegments.map(seg => ({
      ...seg,
      startUTC: endUTC - Math.max(0, seg.days) * MS_PER_DAY,
      endUTC,
      isAqn: seg.label.includes('Acquisition'),
      isRtn: seg.label.includes('Retention'),
    }));

    const result: FilteredCohortRow[] = [];

    for (let i = 0; i < cohortRows.length; i++) {
      const row = cohortRows[i];
      if (row.dayUTC === null) continue;

      for (let j = 0; j < segRanges.length; j++) {
        const seg = segRanges[j];
        if (row.sheetSource !== seg.sheet) continue;

        if (row.dayUTC >= seg.startUTC && row.dayUTC <= seg.endUTC) {
          if (seg.isAqn && row.segHint === 'rtn') continue;
          if (seg.isRtn && row.segHint === 'aqn') continue;

          counts[seg.id] = (counts[seg.id] || 0) + 1;
          result.push({ ...row, matchedSegment: seg.label });
        }
      }
    }

    return { filteredCohortRows: result, segmentMatchedCounts: counts };
  }, [cohortRows, cohortSegments, todayYMD]);

  const statusBreakdown = useMemo(() => {
    const counts: Record<string, { count: number; priority: number }> = {};
    for (let i = 0; i < deduplicatedRecords.length; i++) {
      const r = deduplicatedRecords[i];
      if (!counts[r.status]) {
        counts[r.status] = { count: 0, priority: r.priority };
      }
      counts[r.status].count++;
    }

    return Object.entries(counts)
      .sort((a, b) => a[1].priority - b[1].priority)
      .map(([status, data]) => ({ status, count: data.count, priority: data.priority }));
  }, [deduplicatedRecords]);

  // Exact filtered datasets shared by BOTH preview table and Export to XLSX
  const visibleMainRows = useMemo(() => {
    let result = deduplicatedRecords;
    if (statusFilter !== 'ALL') {
      result = result.filter(r => r.status === statusFilter);
    }
    if (searchTerm.trim()) {
      const term = searchTerm.toLowerCase();
      result = result.filter(r => r.msisdn.toLowerCase().includes(term) || r.status.toLowerCase().includes(term));
    }
    return result;
  }, [deduplicatedRecords, statusFilter, searchTerm]);

  const visibleCohortRows = useMemo(() => {
    let result = filteredCohortRows;
    if (segmentFilter !== 'ALL') {
      result = result.filter(r => r.matchedSegment === segmentFilter);
    }
    if (searchTerm.trim()) {
      const term = searchTerm.toLowerCase();
      result = result.filter(r =>
        r.msisdn.toLowerCase().includes(term) ||
        r.status.toLowerCase().includes(term) ||
        r.matchedSegment.toLowerCase().includes(term) ||
        r.sheetSource.toLowerCase().includes(term) ||
        r.dateStr.toLowerCase().includes(term)
      );
    }
    return result;
  }, [filteredCohortRows, segmentFilter, searchTerm]);

  const currentPreviewData = useMemo(() => {
    if (activePreviewTab === 'main') {
      return visibleMainRows.map((r, idx) => ({ id: idx + 1, col1: r.msisdn, col2: r.status, col3: `Priority ${r.priority}`, col4: '', col5: '' }));
    } else {
      return visibleCohortRows.map((r, idx) => ({ id: idx + 1, col1: r.dateStr, col2: r.msisdn, col3: r.status, col4: r.matchedSegment, col5: r.sheetSource }));
    }
  }, [activePreviewTab, visibleMainRows, visibleCohortRows]);

  const totalPages = Math.ceil(currentPreviewData.length / rowsPerPage) || 1;
  const paginatedPreviewData = useMemo(() => {
    const start = (currentPage - 1) * rowsPerPage;
    return currentPreviewData.slice(start, start + rowsPerPage);
  }, [currentPreviewData, currentPage, rowsPerPage]);

  const isTodayAlreadySubmitted = useMemo(
    () => daySubmissions.some(sub => sub.submissionDate === todayYMD),
    [daySubmissions, todayYMD]
  );

  const handleGlobalDaySubmit = () => {
    if (daySubmissions.some(sub => sub.submissionDate === todayYMD)) {
      setNoticeMsg({
        type: 'warning',
        text: `Submission for ${todayYMD} is already recorded. Duplicate submissions are prevented.`
      });
      return;
    }

    const snapshot: SubmittedSegmentSnapshot[] = cohortSegments.map(seg => ({
      id: seg.id,
      label: seg.label,
      sheet: seg.sheet,
      days: seg.days,
      startDate: shiftYMD(todayYMD, -Math.max(0, seg.days)),
      endDate: todayYMD,
      matchedCount: segmentMatchedCounts[seg.id] || 0,
    }));

    const newSubmission: GlobalDaySubmission = {
      id: `${todayYMD}_${Date.now()}`,
      submissionDate: todayYMD,
      submittedAt: new Date().toLocaleTimeString(),
      segments: snapshot,
    };

    setDaySubmissions(prev => [newSubmission, ...prev]);
    setNoticeMsg({
      type: 'success',
      text: `All ${snapshot.length} segments submitted and saved for ${todayYMD}.`
    });
  };

  const removeDaySubmission = (id: string) => {
    setDaySubmissions(prev => prev.filter(s => s.id !== id));
    setNoticeMsg(null);
  };

  const downloadFinalExcel = () => {
    setNoticeMsg(null);
    setErrorMsg(null);

    if (activePreviewTab === 'main') {
      if (visibleMainRows.length === 0) {
        setNoticeMsg({
          type: 'warning',
          text: 'No matching records in Master Priority List for the active filters. Nothing exported.'
        });
        return;
      }
    } else {
      if (visibleCohortRows.length === 0) {
        setNoticeMsg({
          type: 'warning',
          text: 'No matching records in Filtered Call Details for the active date range and segment filters. Nothing exported.'
        });
        return;
      }
    }

    setIsLoading(true);
    setLoadingProgress('Generating compact filtered Excel file...');
    setTimeout(() => {
      try {
        const aoa: any[][] = [];
        let sheetName = 'Filtered_Output';

        if (activePreviewTab === 'main') {
          aoa.push(['MSISDN', 'Status', 'Priority']);
          for (let i = 0; i < visibleMainRows.length; i++) {
            const r = visibleMainRows[i];
            aoa.push([r.msisdn, r.status, r.priority]);
          }
          sheetName = 'Master_Priority_List';
        } else {
          aoa.push(['Date', 'MSISDN', 'Status', 'Segment', 'Sheet']);
          for (let i = 0; i < visibleCohortRows.length; i++) {
            const r = visibleCohortRows[i];
            aoa.push([r.dateStr, r.msisdn, r.status, r.matchedSegment, r.sheetSource]);
          }
          sheetName = 'Filtered_Call_Details';
        }

        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        XLSX.utils.book_append_sheet(wb, ws, sheetName);
        XLSX.writeFile(wb, `${sheetName}_${todayYMD}.xlsx`, { compression: true, bookType: 'xlsx' });
      } catch (err: any) {
        setErrorMsg('Export failed: ' + err.message);
      } finally {
        setIsLoading(false);
        setLoadingProgress('');
      }
    }, 30);
  };

  const downloadMasterCSV = () => {
    if (deduplicatedRecords.length === 0) return;
    const csvRows = ['MSISDN,Status'];
    for (let i = 0; i < deduplicatedRecords.length; i++) {
      const r = deduplicatedRecords[i];
      csvRows.push(`"${r.msisdn}","${r.status}"`);
    }
    const blob = new Blob([csvRows.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.setAttribute('href', url);
    link.setAttribute('download', `Master_Priority_List_${Date.now()}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const standaloneHtmlCode = `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>MSISDN Priority Deduplicator & TS Cohort Filter</title>
    <!-- Tailwind CSS CDN -->
    <script src="https://cdn.tailwindcss.com"></script>
    <!-- SheetJS (xlsx) CDN -->
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
</head>
<body class="bg-slate-50 text-slate-800 font-sans min-h-screen">
    <div class="max-w-7xl mx-auto px-4 py-8">
        <header class="mb-8 flex items-center justify-between">
            <div>
                <h1 class="text-3xl font-bold text-indigo-600 mb-1">MSISDN Priority Deduplicator & Cohort Processor</h1>
                <p class="text-slate-600 text-sm">Client-side static web application for GitHub Pages.</p>
            </div>
        </header>
    </div>
</body>
</html>`;

  const downloadStandaloneHtml = () => {
    const blob = new Blob([standaloneHtmlCode], { type: 'text/html;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.setAttribute('href', url);
    link.setAttribute('download', 'index.html');
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans flex flex-col">
      {/* Top Navbar */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30 shadow-xs">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center space-x-3">
            <div className="w-10 h-10 rounded-xl bg-indigo-600 flex items-center justify-center text-white shadow-md shadow-indigo-200">
              <FileSpreadsheet className="w-6 h-6" />
            </div>
            <div>
              <h1 className="text-lg font-bold text-slate-900 leading-tight">MSISDN Deduplicator Pro</h1>
              <p className="text-xs text-slate-500">4-Segment TS Cohort Filter & Multi-Sheet Excel Export</p>
            </div>
          </div>

          <div className="flex items-center space-x-3 relative">
            <button
              onClick={loadSampleData}
              disabled={isLoading}
              className="px-3.5 py-2 text-sm font-medium text-indigo-700 bg-indigo-50 hover:bg-indigo-100 rounded-lg transition flex items-center gap-2 disabled:opacity-50"
            >
              <Sparkles className="w-4 h-4 text-indigo-600" />
              <span>Load Sample Files</span>
            </button>

            {/* Prominent Export to XLSX Button */}
            <button
              onClick={downloadFinalExcel}
              disabled={deduplicatedRecords.length === 0 && cohortRows.length === 0}
              className="px-4 py-2 text-sm font-medium text-white bg-indigo-600 hover:bg-indigo-700 rounded-lg transition shadow-sm flex items-center gap-2 disabled:opacity-50"
            >
              <Download className="w-4 h-4" />
              <span>Export to XLSX ({currentPreviewData.length.toLocaleString()})</span>
            </button>

            {/* Three-dot Menu Button */}
            <div className="relative">
              <button
                onClick={() => setShowMenuDropdown(!showMenuDropdown)}
                className="p-2 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg transition"
                title="Options"
                aria-label="Mapping options"
              >
                <MoreVertical className="w-5 h-5" />
              </button>
              {showMenuDropdown && (
                <div className="absolute right-0 mt-2 w-48 bg-white rounded-xl shadow-lg border border-slate-200 py-1.5 z-40">
                  <button
                    onClick={() => {
                      setShowMenuDropdown(false);
                      setShowMappingModal(true);
                    }}
                    className="w-full px-4 py-2 text-left text-sm text-slate-700 hover:bg-indigo-50 hover:text-indigo-700 flex items-center gap-2 font-medium"
                  >
                    <Settings className="w-4 h-4" />
                    <span>Mapping Settings</span>
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>
      </header>

      {/* Loading Overlay */}
      {isLoading && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs z-50 flex flex-col items-center justify-center p-4 text-white space-y-3">
          <Loader2 className="w-10 h-10 animate-spin text-indigo-400" />
          <p className="text-base font-semibold">{loadingProgress || 'Processing files safely...'}</p>
        </div>
      )}

      {/* Main Content */}
      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8 flex-1 w-full space-y-8">
        {noticeMsg && (
          <div className={`p-4 rounded-xl border text-sm flex items-center justify-between gap-3 ${
            noticeMsg.type === 'warning'
              ? 'bg-amber-50 border-amber-200 text-amber-800'
              : noticeMsg.type === 'success'
                ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                : 'bg-indigo-50 border-indigo-200 text-indigo-800'
          }`}>
            <div className="flex items-center gap-3">
              <AlertCircle className="w-5 h-5 flex-shrink-0" />
              <span className="font-medium">{noticeMsg.text}</span>
            </div>
            <button
              onClick={() => setNoticeMsg(null)}
              className="p-1 hover:bg-black/5 rounded-lg transition"
              aria-label="Dismiss message"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        )}
        
        {/* Upload Box & Loaded Files Chips */}
        <div className="bg-white rounded-2xl shadow-xs border border-slate-200/80 p-8 space-y-6">
          <div className="max-w-xl mx-auto text-center">
            <div 
              className="border-2 border-dashed border-slate-300 rounded-2xl p-8 hover:border-indigo-500 transition cursor-pointer bg-slate-50/50"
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
              <div className="w-16 h-16 bg-indigo-100 text-indigo-600 rounded-2xl flex items-center justify-center mx-auto mb-4 shadow-inner">
                <Upload className="w-8 h-8" />
              </div>
              <h3 className="text-lg font-semibold text-slate-800 mb-1">Safe Incremental File Upload</h3>
              <p className="text-sm text-slate-500 mb-4">Upload Call Details For TS Cohort & Standard List Files</p>
              <div className="inline-flex items-center gap-2 px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl text-sm font-medium transition shadow-sm">
                <FolderOpen className="w-4 h-4" />
                <span>Select Files</span>
              </div>
            </div>

            <input 
              type="file" 
              ref={fileInputRef} 
              onChange={handleFilesSelected} 
              multiple 
              accept=".xlsx, .xls, .csv" 
              className="hidden" 
            />

            {errorMsg && (
              <div className="mt-4 p-4 bg-rose-50 border border-rose-200 rounded-xl text-rose-700 text-sm flex items-center gap-3 text-left">
                <AlertCircle className="w-5 h-5 flex-shrink-0 text-rose-500" />
                <span>{errorMsg}</span>
              </div>
            )}
          </div>

          {/* Currently Loaded Files Chips */}
          {uploadedFilesMap.size > 0 && (
            <div className="border-t border-slate-100 pt-6">
              <div className="flex items-center justify-between mb-3">
                <span className="text-xs font-bold uppercase tracking-wider text-slate-400">
                  Currently Loaded Files ({uploadedFilesMap.size}):
                </span>
                <button
                  onClick={clearAllFiles}
                  className="text-xs text-rose-600 hover:text-rose-700 font-semibold transition"
                >
                  Clear All Files
                </button>
              </div>
              <div className="flex flex-wrap gap-2">
                {Array.from(uploadedFilesMap.entries()).map(([key, stored]) => (
                  <div key={key} className="bg-slate-100 border border-slate-200 rounded-xl px-3.5 py-1.5 flex items-center gap-3 text-xs">
                    <span className="font-medium text-slate-700">{stored.fileName}</span>
                    {stored.isCohort && <span className="bg-indigo-100 text-indigo-700 px-2 py-0.5 rounded text-[10px] font-bold">Cohort (Sheet1 & Sheet2)</span>}
                    <button
                      onClick={() => removeFile(key)}
                      className="text-slate-400 hover:text-rose-600 transition p-0.5 rounded"
                      title="Remove file"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>

        {/* TS Cohort Call Filter Panel: Fixed Today Reference + 1 Global Day Submitted Button */}
        {cohortRows.length > 0 && (
          <div className="bg-gradient-to-br from-slate-900 to-indigo-950 text-white rounded-2xl p-6 shadow-xl space-y-6">
            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-white/10 pb-4">
              <div>
                <h3 className="text-lg font-bold flex items-center gap-2">
                  <Sparkles className="w-5 h-5 text-indigo-400" />
                  <span>TS Cohort Call Filter Panel</span>
                </h3>
                <p className="text-xs text-slate-300">
                  File: <span className="font-mono text-indigo-300">{cohortFileName}</span> ({cohortRows.length.toLocaleString()} total rows parsed)
                </p>
              </div>

              <div className="flex items-center gap-2 text-xs bg-white/10 px-3.5 py-2 rounded-xl border border-white/10">
                <Calendar className="w-4 h-4 text-indigo-300" />
                <span className="text-slate-300">Fixed Reference Date (Today):</span>
                <span className="font-mono font-bold text-white">{todayYMD}</span>
              </div>
            </div>

            {/* 4 Segment Inputs (No per-segment submit buttons) */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
              {cohortSegments.map((seg, idx) => {
                const startDateStr = shiftYMD(todayYMD, -Math.max(0, seg.days));
                const endDateStr = todayYMD;

                return (
                  <div key={seg.id} className="bg-white/10 backdrop-blur-xs p-4 rounded-xl border border-white/10 space-y-3">
                    <div className="flex items-center justify-between">
                      <span className="text-xs font-bold uppercase text-indigo-300">{seg.label} ({seg.sheet})</span>
                      <span className="text-[11px] font-mono text-emerald-300 font-semibold">
                        {(segmentMatchedCounts[seg.id] || 0).toLocaleString()} rows
                      </span>
                    </div>
                    <div>
                      <label className="block text-[11px] text-slate-300 mb-1">Previous X Days:</label>
                      <input
                        type="number"
                        min={0}
                        value={seg.days}
                        onChange={(e) => {
                          const updated = [...cohortSegments];
                          updated[idx] = { ...updated[idx], days: Math.max(0, Number(e.target.value)) };
                          setCohortSegments(updated);
                        }}
                        className="w-full px-3 py-1.5 bg-black/30 border border-white/25 rounded-lg text-sm font-bold text-white focus:outline-none focus:ring-2 focus:ring-indigo-400 mb-2"
                      />
                      <p className="text-[10px] text-indigo-200 font-mono leading-relaxed">
                        Start: {startDateStr}<br />
                        End: {endDateStr}
                      </p>
                    </div>
                  </div>
                );
              })}
            </div>

            {/* ONE Global Day Submitted Button + View Tab Action */}
            <div className="flex flex-wrap items-center justify-between gap-4 pt-2 border-t border-white/10">
              <span className="text-xs text-indigo-200 font-medium">
                Filtered Matching Call Rows: <strong className="text-white text-sm">{filteredCohortRows.length.toLocaleString()}</strong>
              </span>

              <div className="flex flex-wrap items-center gap-3">
                <button
                  type="button"
                  onClick={handleGlobalDaySubmit}
                  disabled={isTodayAlreadySubmitted}
                  className={`px-5 py-2.5 rounded-xl text-xs font-bold transition flex items-center gap-2 shadow-sm ${
                    isTodayAlreadySubmitted
                      ? 'bg-emerald-600/30 text-emerald-200 border border-emerald-400/30 cursor-not-allowed'
                      : 'bg-emerald-600 hover:bg-emerald-500 text-white'
                  }`}
                >
                  <CheckCircle2 className="w-4 h-4" />
                  <span>{isTodayAlreadySubmitted ? `Day Submitted (${todayYMD}) ✓` : 'Day Submitted'}</span>
                </button>

                <button
                  onClick={() => { setActivePreviewTab('cohort'); setCurrentPage(1); }}
                  className="px-4 py-2.5 bg-indigo-600 hover:bg-indigo-500 text-white rounded-xl text-xs font-semibold transition shadow-sm"
                >
                  View Filtered Call Details Tab ➔
                </button>
              </div>
            </div>

            {/* Submitted Previous Day Dates Display (independent of date filter) */}
            {daySubmissions.length > 0 && (
              <div className="bg-black/25 rounded-xl p-4 border border-white/10 space-y-2.5">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-bold uppercase tracking-wider text-emerald-300">
                    Submitted Previous Day History ({daySubmissions.length})
                  </span>
                  <span className="text-[10px] text-slate-400">
                    Submission log only (does not alter fixed Today − X Days filter range)
                  </span>
                </div>
                <div className="space-y-2 max-h-40 overflow-y-auto pr-1">
                  {daySubmissions.map(sub => (
                    <div key={sub.id} className="bg-white/5 border border-white/10 rounded-lg px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-xs">
                      <div className="space-y-1">
                        <div className="flex items-center gap-2">
                          <span className="px-2 py-0.5 bg-emerald-500/20 text-emerald-300 rounded font-mono font-bold text-[11px]">
                            {sub.submissionDate}
                          </span>
                          <span className="text-[10px] text-slate-400">Submitted at {sub.submittedAt}</span>
                        </div>
                        <div className="flex flex-wrap gap-2 text-[10px] font-mono text-indigo-200">
                          {sub.segments.map(seg => (
                            <span key={seg.id} className="bg-black/30 px-2 py-0.5 rounded">
                              {seg.label}: {seg.days}d ({seg.startDate} → {seg.endDate}) [{seg.matchedCount.toLocaleString()}]
                            </span>
                          ))}
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => removeDaySubmission(sub.id)}
                        className="text-rose-400 hover:text-rose-300 p-1 rounded hover:bg-white/10 transition"
                        title="Remove submission record"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        {/* Dashboard Summary Cards & Preview (shown whenever either standard lists OR cohort data is loaded) */}
        {(deduplicatedRecords.length > 0 || cohortRows.length > 0) && (
          <div className="space-y-6">
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
              <div className="bg-white p-5 rounded-2xl shadow-xs border border-slate-200">
                <p className="text-xs font-semibold uppercase text-slate-400">Total Raw Rows</p>
                <p className="text-2xl font-bold text-slate-900 mt-2">{rawRowsCount.toLocaleString()}</p>
                <p className="text-xs text-slate-500 mt-1">Uploaded list rows</p>
              </div>

              <div className="bg-white p-5 rounded-2xl shadow-xs border border-slate-200">
                <p className="text-xs font-semibold uppercase text-amber-600">Duplicates Removed</p>
                <p className="text-2xl font-bold text-amber-600 mt-2">{duplicatesRemovedCount.toLocaleString()}</p>
                <p className="text-xs text-slate-500 mt-1">Lower priority dropped</p>
              </div>

              <div className="bg-white p-5 rounded-2xl shadow-xs border border-slate-200">
                <p className="text-xs font-semibold uppercase text-indigo-600">Final Unique MSISDNs</p>
                <p className="text-2xl font-bold text-indigo-600 mt-2">{deduplicatedRecords.length.toLocaleString()}</p>
                <p className="text-xs text-slate-500 mt-1">Master priority deduplicated</p>
              </div>

              <div className="bg-white p-5 rounded-2xl shadow-xs border border-slate-200">
                <p className="text-xs font-semibold uppercase text-emerald-600">Status Categories</p>
                <p className="text-2xl font-bold text-emerald-600 mt-2">{statusBreakdown.length}</p>
                <p className="text-xs text-slate-500 mt-1">Mapped by priority</p>
              </div>

              <div className="bg-white p-5 rounded-2xl shadow-xs border border-slate-200">
                <p className="text-xs font-semibold uppercase text-purple-600">Filtered Call Details</p>
                <p className="text-2xl font-bold text-purple-600 mt-2">{filteredCohortRows.length.toLocaleString()}</p>
                <p className="text-xs text-slate-500 mt-1">TS Cohort match</p>
              </div>
            </div>

            {/* Status Breakdown Pills */}
            {statusBreakdown.length > 0 && (
              <div className="bg-white p-4 rounded-2xl shadow-xs border border-slate-200 flex flex-wrap items-center gap-3">
                <span className="text-xs font-bold uppercase text-slate-400 pl-2">Priority Status Breakdown:</span>
                {statusBreakdown.map(item => (
                  <div key={item.status} className="px-3.5 py-1.5 bg-slate-100 rounded-xl text-xs font-medium text-slate-700 flex items-center gap-2">
                    <span className="w-5 h-5 rounded-full bg-indigo-600 text-white flex items-center justify-center font-bold text-[10px]">
                      {item.priority}
                    </span>
                    <span className="font-bold text-slate-900">{item.status}</span>
                    <span className="px-2 py-0.5 bg-white rounded-md border border-slate-200 font-bold text-indigo-600">{item.count.toLocaleString()}</span>
                  </div>
                ))}
              </div>
            )}

            {/* Preview Tabs & Export Toolbar */}
            <div className="flex flex-wrap items-center justify-between gap-4 bg-white p-4 rounded-2xl shadow-xs border border-slate-200">
              <div className="flex items-center gap-3">
                <button
                  onClick={() => { setActivePreviewTab('main'); setCurrentPage(1); }}
                  className={`px-4 py-2 rounded-xl text-sm font-medium transition flex items-center gap-2 ${
                    activePreviewTab === 'main'
                      ? 'bg-indigo-600 text-white shadow-md shadow-indigo-100'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  <Layers className="w-4 h-4" />
                  <span>Master Priority List ({deduplicatedRecords.length.toLocaleString()})</span>
                </button>

                {cohortRows.length > 0 && (
                  <button
                    onClick={() => { setActivePreviewTab('cohort'); setCurrentPage(1); }}
                    className={`px-4 py-2 rounded-xl text-sm font-medium transition flex items-center gap-2 ${
                      activePreviewTab === 'cohort'
                        ? 'bg-indigo-600 text-white shadow-md shadow-indigo-100'
                        : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                    }`}
                  >
                    <FileSpreadsheet className="w-4 h-4" />
                    <span>Filtered Call Details ({filteredCohortRows.length.toLocaleString()})</span>
                  </button>
                )}
              </div>

              <div className="flex items-center gap-3">
                {deduplicatedRecords.length > 0 && (
                  <button
                    onClick={downloadMasterCSV}
                    className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-sm font-medium transition shadow-sm flex items-center gap-2"
                  >
                    <Download className="w-4 h-4" />
                    <span>Download Master CSV</span>
                  </button>
                )}

                <button
                  onClick={downloadFinalExcel}
                  className="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl text-sm font-medium transition shadow-sm flex items-center gap-2"
                >
                  <Download className="w-4 h-4" />
                  <span>Export to XLSX ({currentPreviewData.length.toLocaleString()})</span>
                </button>
              </div>
            </div>

            {/* Search & Filter Toolbar */}
            <div className="bg-white p-4 rounded-2xl shadow-xs border border-slate-200 flex flex-wrap items-center justify-between gap-4">
              <div className="relative flex-1 max-w-md">
                <Search className="absolute left-3.5 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                <input
                  type="text"
                  placeholder={activePreviewTab === 'main' ? "Search MSISDN or Status..." : "Search Date, MSISDN, Status, Segment, or Sheet..."}
                  value={searchTerm}
                  onChange={(e) => { setSearchTerm(e.target.value); setCurrentPage(1); }}
                  className="w-full pl-10 pr-4 py-2 border border-slate-300 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 bg-slate-50/50"
                />
              </div>

              {activePreviewTab === 'main' ? (
                <div className="flex items-center gap-3">
                  <span className="text-xs text-slate-500">Filter Status:</span>
                  <select
                    value={statusFilter}
                    onChange={(e) => { setStatusFilter(e.target.value); setCurrentPage(1); }}
                    className="px-3 py-2 border border-slate-300 rounded-xl text-sm bg-slate-50 focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  >
                    <option value="ALL">All Statuses</option>
                    {statusBreakdown.map(s => (
                      <option key={s.status} value={s.status}>{s.status}</option>
                    ))}
                  </select>
                </div>
              ) : (
                <div className="flex items-center gap-3">
                  <span className="text-xs text-slate-500">Filter Segment:</span>
                  <select
                    value={segmentFilter}
                    onChange={(e) => { setSegmentFilter(e.target.value); setCurrentPage(1); }}
                    className="px-3 py-2 border border-slate-300 rounded-xl text-sm bg-slate-50 focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  >
                    <option value="ALL">All Segments</option>
                    {cohortSegments.map(seg => (
                      <option key={seg.id} value={seg.label}>{seg.label} ({seg.sheet})</option>
                    ))}
                  </select>
                </div>
              )}
            </div>

            {/* Preview Table */}
            <div className="bg-white rounded-2xl shadow-xs border border-slate-200 overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-600 uppercase tracking-wider">
                      <th className="px-6 py-4 w-16 text-center">#</th>
                      {activePreviewTab === 'main' ? (
                        <>
                          <th className="px-6 py-4">MSISDN</th>
                          <th className="px-6 py-4">Status</th>
                          <th className="px-6 py-4">Priority Order</th>
                        </>
                      ) : (
                        <>
                          <th className="px-6 py-4">Date</th>
                          <th className="px-6 py-4">MSISDN</th>
                          <th className="px-6 py-4">Status</th>
                          <th className="px-6 py-4">Matched Segment</th>
                          <th className="px-6 py-4">Sheet Source</th>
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
                            <td className="px-6 py-4 text-center text-xs font-semibold text-slate-400">{globalIdx}</td>
                            <td className="px-6 py-4 font-mono font-medium text-slate-900">{row.col1}</td>
                            <td className="px-6 py-4">
                              <span className="px-3 py-1 bg-indigo-50 text-indigo-700 rounded-full text-xs font-bold">
                                {row.col2}
                              </span>
                            </td>
                            <td className="px-6 py-4 text-xs font-semibold text-slate-500">
                              {row.col3}
                            </td>
                            {activePreviewTab === 'cohort' && (
                              <>
                                <td className="px-6 py-4">
                                  <span className="px-2.5 py-1 bg-emerald-50 text-emerald-700 rounded-lg text-xs font-bold">
                                    {row.col4}
                                  </span>
                                </td>
                                <td className="px-6 py-4 text-xs font-semibold text-slate-600">
                                  {row.col5}
                                </td>
                              </>
                            )}
                          </tr>
                        );
                      })
                    ) : (
                      <tr>
                        <td colSpan={6} className="px-6 py-12 text-center text-slate-400">
                          No matching records found.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>

              {/* Pagination */}
              {totalPages > 1 && (
                <div className="px-6 py-4 bg-slate-50 border-t border-slate-200 flex items-center justify-between">
                  <span className="text-xs text-slate-500">
                    Page {currentPage} of {totalPages} ({currentPreviewData.length} total records)
                  </span>
                  <div className="flex items-center space-x-2">
                    <button
                      onClick={() => setCurrentPage(p => Math.max(p - 1, 1))}
                      disabled={currentPage === 1}
                      className="p-2 border border-slate-300 rounded-xl hover:bg-white disabled:opacity-40 transition"
                    >
                      <ChevronLeft className="w-4 h-4" />
                    </button>
                    <button
                      onClick={() => setCurrentPage(p => Math.min(p + 1, totalPages))}
                      disabled={currentPage === totalPages}
                      className="p-2 border border-slate-300 rounded-xl hover:bg-white disabled:opacity-40 transition"
                    >
                      <ChevronRight className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              )}
            </div>

          </div>
        )}

      </main>

      {/* Mapping Settings Modal */}
      {showMappingModal && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-3xl shadow-2xl max-w-2xl w-full p-6 space-y-6 border border-slate-200 max-h-[90vh] overflow-y-auto">
            <div className="flex items-center justify-between border-b border-slate-100 pb-4">
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 bg-indigo-100 text-indigo-600 rounded-2xl flex items-center justify-center">
                  <Settings className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-lg font-bold text-slate-900">File-to-Status Mapping Settings</h3>
                  <p className="text-xs text-slate-500">Configure keywords, assigned status, and strict priorities</p>
                </div>
              </div>
              <button 
                onClick={() => setShowMappingModal(false)}
                className="text-slate-400 hover:text-slate-600 p-2 rounded-xl hover:bg-slate-100 transition"
              >
                ✕
              </button>
            </div>

            <form onSubmit={handleAddRule} className="bg-slate-50 p-4 rounded-2xl border border-slate-200 space-y-3">
              <h4 className="text-xs font-bold uppercase text-slate-600">Add New Mapping Rule</h4>
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <input
                  type="text"
                  placeholder="Keyword (e.g. vip list)"
                  value={newKeyword}
                  onChange={(e) => setNewKeyword(e.target.value)}
                  required
                  className="px-3.5 py-2 border border-slate-300 rounded-xl text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                />
                <input
                  type="text"
                  placeholder="Assigned Status"
                  value={newStatus}
                  onChange={(e) => setNewStatus(e.target.value)}
                  required
                  className="px-3.5 py-2 border border-slate-300 rounded-xl text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                />
                <div className="flex items-center gap-2">
                  <input
                    type="number"
                    min={1}
                    placeholder="Priority"
                    value={newPriority}
                    onChange={(e) => setNewPriority(Number(e.target.value))}
                    required
                    className="w-20 px-3 py-2 border border-slate-300 rounded-xl text-sm bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  />
                  <button
                    type="submit"
                    className="flex-1 px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl text-sm font-medium transition shadow-sm"
                  >
                    Add Rule
                  </button>
                </div>
              </div>
            </form>

            <div className="space-y-2">
              <h4 className="text-xs font-bold uppercase text-slate-500">Active Rules (Sorted by Priority)</h4>
              <div className="divide-y divide-slate-100 border border-slate-200 rounded-2xl overflow-hidden">
                {[...mappingRules].sort((a, b) => a.priority - b.priority).map((rule) => (
                  <div key={rule.id} className="p-4 flex items-center justify-between hover:bg-slate-50/80 transition">
                    <div className="flex items-center gap-3">
                      <span className="w-7 h-7 rounded-xl bg-indigo-100 text-indigo-700 font-bold text-xs flex items-center justify-center">
                        P{rule.priority}
                      </span>
                      <div>
                        <p className="text-sm font-semibold text-slate-900">{rule.status}</p>
                        <p className="text-xs text-slate-500 font-mono">Keyword: &quot;{rule.keyword}&quot;</p>
                      </div>
                    </div>
                    <button
                      onClick={() => deleteRule(rule.id)}
                      className="text-slate-400 hover:text-rose-600 p-2 rounded-lg transition"
                      title="Delete rule"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                ))}
              </div>
            </div>

            <div className="flex items-center justify-between pt-4 border-t border-slate-100">
              <button
                type="button"
                onClick={resetMappingRules}
                className="px-4 py-2 text-sm font-medium text-rose-600 hover:bg-rose-50 rounded-xl transition"
              >
                Reset to Defaults
              </button>
              <button
                type="button"
                onClick={() => setShowMappingModal(false)}
                className="px-5 py-2.5 bg-slate-900 hover:bg-slate-800 text-white rounded-xl text-sm font-medium transition shadow-sm"
              >
                Save & Close
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Footer */}
      <footer className="bg-white border-t border-slate-200 py-6 mt-auto">
        <div className="max-w-7xl mx-auto px-4 text-center text-xs text-slate-500">
          MSISDN Deduplicator Pro • Built with React, Tailwind CSS, and SheetJS. GitHub Pages Ready.
        </div>
      </footer>
    </div>
  );
}
