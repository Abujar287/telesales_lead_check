/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useRef, useEffect, useTransition } from 'react';
import { 
  FileSpreadsheet, Upload, Download, Table, Calculator, 
  Search, Trash2, Plus, RefreshCw, FileCode, CheckCircle2, 
  FolderOpen, Sparkles, Filter, ArrowUpDown, Layers, Settings,
  AlertCircle, ChevronLeft, ChevronRight, HelpCircle, Code2, Copy, Check, MoreVertical, X, Loader2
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
  date: Date | null;
  dateStr: string;
  msisdn: string;
  status: string;
  sheetSource: string; // 'Sheet1' or 'Sheet2'
  matchedSegment: string;
  rawRow: Record<string, any>;
}

interface StoredFile {
  fileName: string;
  isCohort: boolean;
  rows: Record<string, any>[];
  sheet2Rows?: Record<string, any>[];
}

interface CohortSegmentConfig {
  id: string;
  label: string;
  sheet: 'Sheet1' | 'Sheet2';
  days: number;
}

const DEFAULT_MAPPING_RULES: MappingRule[] = [
  { id: '1', keyword: 'kam tagged customer list', status: 'KAM Tagged Customer', priority: 1 },
  { id: '2', keyword: 'metabase dnd list', status: 'Metabase DND', priority: 2 },
  { id: '3', keyword: 'manual exclude list', status: 'Manual Exclude List', priority: 3 },
  { id: '4', keyword: 'recent_ordered_customer', status: 'Recent Ordered Customer', priority: 4 },
  { id: '5', keyword: 'partner ordered customer list', status: 'Ordered Customer', priority: 5 },
];

export default function App() {
  const [mappingRules, setMappingRules] = useState<MappingRule[]>(() => {
    const saved = localStorage.getItem('msisdn_mapping_rules');
    if (saved) {
      try { return JSON.parse(saved); } catch (e) { /* fallback */ }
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

  const [cohortSegments, setCohortSegments] = useState<CohortSegmentConfig[]>([
    { id: 'seg1', label: 'Acquisition Dial', sheet: 'Sheet1', days: 365 },
    { id: 'seg2', label: 'Acquisition Ans', sheet: 'Sheet2', days: 365 },
    { id: 'seg3', label: 'Retention Dial', sheet: 'Sheet1', days: 365 },
    { id: 'seg4', label: 'Retention Ans', sheet: 'Sheet2', days: 365 },
  ]);

  const [useTodayForCohort, setUseTodayForCohort] = useState<boolean>(false);

  // UI state
  const [activePreviewTab, setActivePreviewTab] = useState<'main' | 'cohort'>('main');
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [statusFilter, setStatusFilter] = useState<string>('ALL');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [rowsPerPage, setRowsPerPage] = useState<number>(25);
  
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [loadingProgress, setLoadingProgress] = useState<string>('');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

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

  const parseExcelDate = (val: any): Date | null => {
    if (val === null || val === undefined || val === '') return null;
    if (typeof val === 'number') {
      const d = XLSX.SSF.parse_date_code(val);
      if (d) {
        return new Date(Date.UTC(d.y, d.m - 1, d.d, d.H || 0, d.M || 0, d.S || 0));
      }
    }
    if (val instanceof Date) {
      return !isNaN(val.getTime()) ? val : null;
    }
    
    const str = String(val).trim();
    let parsed = new Date(str);
    if (!isNaN(parsed.getTime())) {
      return parsed;
    }
    
    const ddmmyyyy = str.match(/^(\d{1,2})[-\/](\w{3,9})[-\/](\d{2,4})$/);
    if (ddmmyyyy) {
      const day = ddmmyyyy[1];
      const month = ddmmyyyy[2];
      const year = ddmmyyyy[3].length === 2 ? '20' + ddmmyyyy[3] : ddmmyyyy[3];
      parsed = new Date(`${month} ${day}, ${year}`);
      if (!isNaN(parsed.getTime())) return parsed;
    }

    return null;
  };

  const readWorkbookSafely = (data: ArrayBuffer): XLSX.WorkBook => {
    try {
      return XLSX.read(data, { type: 'array', cellDates: true, cellNF: false, cellStyles: false });
    } catch (err) {
      const binaryStr = new Uint8Array(data).reduce((acc, byte) => acc + String.fromCharCode(byte), '');
      return XLSX.read(binaryStr, { type: 'binary', cellDates: true, cellNF: false, cellStyles: false });
    }
  };

  const loadSampleData = async () => {
    setIsLoading(true);
    setLoadingProgress('Loading sample dataset...');
    try {
      await new Promise(r => setTimeout(r, 100));
      const sampleMap = new Map<string, StoredFile>();
      
      sampleMap.set('metabase_dnd_list.xlsx', {
        fileName: 'metabase dnd list.xlsx',
        isCohort: false,
        rows: [
          { MSISDN: '8801711223344', Reason: 'Opt-out' },
          { MSISDN: '8801811556677', Reason: 'DND' }
        ]
      });

      sampleMap.set('kam_tagged_customer_list.xlsx', {
        fileName: 'kam tagged customer list.xlsx',
        isCohort: false,
        rows: [
          { MSISDN: '8801711223344', KAM: 'Tanvir' },
          { MSISDN: '8801911998877', KAM: 'Rahim' }
        ]
      });

      const now = new Date();
      sampleMap.set('call_details_for_ts_cohort.xlsx', {
        fileName: 'Call_Details_For_TS_Cohort.xlsx',
        isCohort: true,
        rows: [
          { Date: new Date(now.getTime() - 2 * 86400000), MSISDN: '8801711223344', Status: 'Answered' },
          { Date: new Date(now.getTime() - 5 * 86400000), MSISDN: '8801811556677', Status: 'Answered' }
        ],
        sheet2Rows: [
          { Date: new Date(now.getTime() - 1 * 86400000), MSISDN: '8801711223344', Status: 'Answered' },
          { Date: new Date(now.getTime() - 3 * 86400000), MSISDN: '8801911998877', Status: 'Answered' }
        ]
      });

      setCohortSegments([
        { id: 'seg1', label: 'Acquisition Dial', sheet: 'Sheet1', days: 365 },
        { id: 'seg2', label: 'Acquisition Ans', sheet: 'Sheet2', days: 365 },
        { id: 'seg3', label: 'Retention Dial', sheet: 'Sheet1', days: 365 },
        { id: 'seg4', label: 'Retention Ans', sheet: 'Sheet2', days: 365 },
      ]);

      setUploadedFilesMap(sampleMap);
      setActivePreviewTab('cohort');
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
  };

  const handleFilesSelected = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;

    setIsLoading(true);
    setErrorMsg(null);

    try {
      const newMap = new Map(uploadedFilesMap);
      let hasCohortFile = false;

      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        setLoadingProgress(`Reading file ${i + 1} of ${files.length}: ${file.name}...`);
        await new Promise(r => setTimeout(r, 20));

        const lowerName = file.name.toLowerCase();
        const data = await file.arrayBuffer();
        const workbook = readWorkbookSafely(data);

        if (lowerName.includes('call_details_for_ts_cohort')) {
          hasCohortFile = true;
          setLoadingProgress(`Parsing Sheet1 & Sheet2 for ${file.name}...`);
          await new Promise(r => setTimeout(r, 10));

          const sheetNames = workbook.SheetNames;
          const s1Name = sheetNames[0];
          const s2Name = sheetNames.length > 1 ? sheetNames[1] : s1Name;

          const sheet1Rows = s1Name ? XLSX.utils.sheet_to_json<Record<string, any>>(workbook.Sheets[s1Name], { defval: '' }) : [];
          const sheet2Rows = s2Name && s2Name !== s1Name ? XLSX.utils.sheet_to_json<Record<string, any>>(workbook.Sheets[s2Name], { defval: '' }) : [];

          newMap.set(lowerName, {
            fileName: file.name,
            isCohort: true,
            rows: sheet1Rows,
            sheet2Rows
          });
        } else {
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const jsonRows = XLSX.utils.sheet_to_json<Record<string, any>>(worksheet, { defval: '' });

          newMap.set(lowerName, {
            fileName: file.name,
            isCohort: false,
            rows: jsonRows
          });
        }
      }

      setLoadingProgress('Optimizing records...');
      await new Promise(r => setTimeout(r, 20));

      setUploadedFilesMap(newMap);
      if (hasCohortFile) {
        setActivePreviewTab('cohort');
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
      if (!stored.isCohort) {
        const { status, priority } = getStatusAndPriority(stored.fileName);
        const rows = stored.rows;
        for (let i = 0; i < rows.length; i++) {
          const row = rows[i];
          const keys = Object.keys(row);
          const msisdnKey = keys.find(k => {
            const upper = k.trim().toUpperCase();
            return upper === 'MSISDN' || upper === 'MSSISDN' || upper.includes('MSISDN');
          }) || keys[0];

          if (msisdnKey && row[msisdnKey] !== undefined && row[msisdnKey] !== null) {
            const val = String(row[msisdnKey]).trim();
            if (val !== '') {
              raw++;
              allRecords.push({
                msisdn: val,
                status,
                priority,
                fileName: stored.fileName
              });
            }
          }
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
    uniqueRecords.sort((a, b) => a.priority - b.priority);

    return {
      rawRowsCount: raw,
      deduplicatedRecords: uniqueRecords,
      duplicatesRemovedCount: dups
    };
  }, [uploadedFilesMap, mappingRules]);

  const { cohortFileName, cohortRows, maxCohortDateSheet1, maxCohortDateSheet2 } = useMemo(() => {
    let foundName = '';
    let s1Rows: Record<string, any>[] = [];
    let s2Rows: Record<string, any>[] = [];
    let maxD1: Date | null = null;
    let maxD2: Date | null = null;

    uploadedFilesMap.forEach((stored) => {
      if (stored.isCohort) {
        foundName = stored.fileName;
        s1Rows = stored.rows;
        s2Rows = stored.sheet2Rows || [];
      }
    });

    const parsedRows: CohortCallRow[] = [];

    const parseRowFields = (row: Record<string, any>) => {
      const keys = Object.keys(row);
      const dateKey = keys.find(k => {
        const u = k.trim().toUpperCase();
        return u === 'DATE' || u === 'DATETIME' || u.includes('DATE') || u.includes('TIME');
      }) || keys[0];

      const msisdnKey = keys.find(k => {
        const u = k.trim().toUpperCase();
        return u === 'MSISDN' || u === 'MSSISDN' || u.includes('MSISDN') || u.includes('PHONE') || u.includes('MOBILE');
      }) || keys[1];

      const statusKey = keys.find(k => {
        const u = k.trim().toUpperCase();
        return u === 'STATUS' || u === 'TYPE' || u === 'RESULT' || u.includes('STATUS') || u.includes('DISPOSITION');
      }) || keys[2];

      const dateVal = row[dateKey!];
      const msisdnVal = row[msisdnKey!];
      const statusVal = row[statusKey!];

      return { dateVal, msisdnVal, statusVal };
    };

    for (let i = 0; i < s1Rows.length; i++) {
      const r = s1Rows[i];
      const { dateVal, msisdnVal, statusVal } = parseRowFields(r);
      const parsedDate = parseExcelDate(dateVal);
      if (parsedDate) {
        if (!maxD1 || parsedDate > maxD1) maxD1 = parsedDate;
      }

      if (msisdnVal !== undefined && msisdnVal !== null && String(msisdnVal).trim() !== '') {
        parsedRows.push({
          date: parsedDate,
          dateStr: parsedDate ? parsedDate.toISOString().split('T')[0] : String(dateVal || ''),
          msisdn: String(msisdnVal).trim(),
          status: String(statusVal || '').trim(),
          sheetSource: 'Sheet1',
          matchedSegment: '',
          rawRow: r
        });
      }
    }

    for (let i = 0; i < s2Rows.length; i++) {
      const r = s2Rows[i];
      const { dateVal, msisdnVal, statusVal } = parseRowFields(r);
      const parsedDate = parseExcelDate(dateVal);
      if (parsedDate) {
        if (!maxD2 || parsedDate > maxD2) maxD2 = parsedDate;
      }

      if (msisdnVal !== undefined && msisdnVal !== null && String(msisdnVal).trim() !== '') {
        parsedRows.push({
          date: parsedDate,
          dateStr: parsedDate ? parsedDate.toISOString().split('T')[0] : String(dateVal || ''),
          msisdn: String(msisdnVal).trim(),
          status: String(statusVal || '').trim(),
          sheetSource: 'Sheet2',
          matchedSegment: '',
          rawRow: r
        });
      }
    }

    return {
      cohortFileName: foundName,
      cohortRows: parsedRows,
      maxCohortDateSheet1: maxD1,
      maxCohortDateSheet2: maxD2
    };
  }, [uploadedFilesMap]);

  // Filtered Cohort Call Details based on the 4 exact segments with UTC midnight normalized date filtering
  const filteredCohortRows = useMemo(() => {
    if (cohortRows.length === 0) return [];

    const now = new Date();
    const refDateS1 = (!useTodayForCohort && maxCohortDateSheet1) ? new Date(maxCohortDateSheet1) : now;
    const refDateS2 = (!useTodayForCohort && maxCohortDateSheet2) ? new Date(maxCohortDateSheet2) : now;

    const refUTCS1 = Date.UTC(refDateS1.getFullYear(), refDateS1.getMonth(), refDateS1.getDate());
    const refUTCS2 = Date.UTC(refDateS2.getFullYear(), refDateS2.getMonth(), refDateS2.getDate());

    const result: (CohortCallRow & { matchedSegment: string })[] = [];
    const segs = cohortSegments;

    for (let i = 0; i < cohortRows.length; i++) {
      const row = cohortRows[i];
      const isSheet1 = row.sheetSource === 'Sheet1';
      const refUTC = isSheet1 ? refUTCS1 : refUTCS2;
      
      let diffDays = 0;
      if (row.date) {
        const rowUTC = Date.UTC(row.date.getFullYear(), row.date.getMonth(), row.date.getDate());
        const diffMs = refUTC - rowUTC;
        diffDays = Math.floor(diffMs / (1000 * 60 * 60 * 24));
      }

      const rowText = Object.values(row.rawRow).join(' ').toLowerCase();
      const isRetention = rowText.includes('retention') || rowText.includes('rtn');
      const isAcquisition = rowText.includes('acquisition') || rowText.includes('aqn');

      for (let j = 0; j < segs.length; j++) {
        const seg = segs[j];
        if (row.sheetSource === seg.sheet) {
          // diffDays >= 0 (not in future) and diffDays <= seg.days (inclusive of X days prior up to refDate)
          const satisfiesDays = !row.date || seg.days <= 0 || (diffDays >= 0 && diffDays <= seg.days);
          if (satisfiesDays) {
            if (seg.label.includes('Acquisition')) {
              if (!isRetention || isAcquisition || (!isRetention && !isAcquisition)) {
                result.push({ ...row, matchedSegment: seg.label });
              }
            } else if (seg.label.includes('Retention')) {
              if (!isAcquisition || isRetention || (!isRetention && !isAcquisition)) {
                result.push({ ...row, matchedSegment: seg.label });
              }
            } else {
              result.push({ ...row, matchedSegment: seg.label });
            }
          }
        }
      }
    }

    return result;
  }, [cohortRows, cohortSegments, maxCohortDateSheet1, maxCohortDateSheet2, useTodayForCohort]);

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

  const currentPreviewData = useMemo(() => {
    if (activePreviewTab === 'main') {
      let result = deduplicatedRecords;
      if (statusFilter !== 'ALL') {
        result = result.filter(r => r.status === statusFilter);
      }
      if (searchTerm.trim()) {
        const term = searchTerm.toLowerCase();
        result = result.filter(r => r.msisdn.toLowerCase().includes(term));
      }
      return result.map((r, idx) => ({ id: idx + 1, col1: r.msisdn, col2: r.status, col3: `Priority ${r.priority}`, col4: '', col5: '' }));
    } else {
      let result = filteredCohortRows;
      if (searchTerm.trim()) {
        const term = searchTerm.toLowerCase();
        result = result.filter(r => r.msisdn.toLowerCase().includes(term) || r.matchedSegment.toLowerCase().includes(term) || r.sheetSource.toLowerCase().includes(term));
      }
      return result.map((r, idx) => ({ id: idx + 1, col1: r.dateStr, col2: r.msisdn, col3: r.status, col4: r.matchedSegment, col5: r.sheetSource }));
    }
  }, [activePreviewTab, deduplicatedRecords, filteredCohortRows, statusFilter, searchTerm]);

  const totalPages = Math.ceil(currentPreviewData.length / rowsPerPage) || 1;
  const paginatedPreviewData = useMemo(() => {
    const start = (currentPage - 1) * rowsPerPage;
    return currentPreviewData.slice(start, start + rowsPerPage);
  }, [currentPreviewData, currentPage, rowsPerPage]);

  const downloadFinalExcel = () => {
    setIsLoading(true);
    setLoadingProgress('Generating Final Excel workbook...');
    setTimeout(() => {
      try {
        const wb = XLSX.utils.book_new();

        const masterDeduplicatedData = deduplicatedRecords.map(r => ({
          MSISDN: r.msisdn,
          Status: r.status
        }));
        const ws1 = XLSX.utils.json_to_sheet(masterDeduplicatedData);
        XLSX.utils.book_append_sheet(wb, ws1, "Master_Priority_List");

        const filteredCallDetailsData = filteredCohortRows.map(r => ({
          Date: r.dateStr,
          MSISDN: r.msisdn,
          Status: r.status,
          Segment: r.matchedSegment,
          Sheet: r.sheetSource
        }));
        const ws2 = XLSX.utils.json_to_sheet(filteredCallDetailsData);
        XLSX.utils.book_append_sheet(wb, ws2, "Filtered_Call_Details");

        XLSX.writeFile(wb, "Final_Processed_Output.xlsx");
      } catch (err: any) {
        setErrorMsg('Export failed: ' + err.message);
      } finally {
        setIsLoading(false);
        setLoadingProgress('');
      }
    }, 50);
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

          <div className="flex items-center space-x-3">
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
              <span>Export to XLSX</span>
            </button>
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

        {/* TS Cohort Call Filter Panel: Exactly 4 Options */}
        {cohortRows.length > 0 && (
          <div className="bg-gradient-to-br from-slate-900 to-indigo-950 text-white rounded-2xl p-6 shadow-xl space-y-6">
            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-white/10 pb-4">
              <div>
                <h3 className="text-lg font-bold flex items-center gap-2">
                  <Sparkles className="w-5 h-5 text-indigo-400" />
                  <span>TS Cohort Call Filter Panel</span>
                </h3>
                <p className="text-xs text-slate-300">File: <span className="font-mono text-indigo-300">{cohortFileName}</span> ({cohortRows.length} total rows parsed)</p>
              </div>

              <div className="flex items-center gap-3 text-xs">
                <span className="text-slate-300">Reference Date Basis:</span>
                <button
                  onClick={() => setUseTodayForCohort(!useTodayForCohort)}
                  className={`px-3 py-1.5 rounded-xl font-semibold transition ${
                    useTodayForCohort ? 'bg-indigo-600 text-white' : 'bg-white/10 text-slate-300 hover:bg-white/20'
                  }`}
                >
                  {useTodayForCohort ? 'Calculated from Today' : 'Calculated from Max Date in Sheet'}
                </button>
              </div>
            </div>

            {/* Exactly 4 Options: Acquisition Dial, Acquisition Ans, Retention Dial, Retention Ans */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
              {cohortSegments.map((seg, idx) => (
                <div key={seg.id} className="bg-white/10 backdrop-blur-xs p-4 rounded-xl border border-white/10 space-y-3">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-bold uppercase text-indigo-300">{seg.label} ({seg.sheet})</span>
                  </div>
                  <div>
                    <label className="block text-[11px] text-slate-300 mb-1">Previous X Days:</label>
                    <input
                      type="number"
                      min={0}
                      value={seg.days}
                      onChange={(e) => {
                        const updated = [...cohortSegments];
                        updated[idx].days = Math.max(0, Number(e.target.value));
                        setCohortSegments(updated);
                      }}
                      className="w-full px-3 py-1.5 bg-black/30 border border-white/25 rounded-lg text-sm font-bold text-white focus:outline-none focus:ring-2 focus:ring-indigo-400"
                    />
                  </div>
                </div>
              ))}
            </div>

            <div className="flex items-center justify-between pt-2">
              <span className="text-xs text-indigo-200 font-medium">
                Filtered Matching Call Rows: <strong className="text-white text-sm">{filteredCohortRows.length}</strong>
              </span>
              <button
                onClick={() => { setActivePreviewTab('cohort'); setCurrentPage(1); }}
                className="px-4 py-2 bg-indigo-600 hover:bg-indigo-500 text-white rounded-xl text-xs font-semibold transition shadow-sm"
              >
                View Filtered Call Details Tab ➔
              </button>
            </div>
          </div>
        )}

        {/* Dashboard Summary Cards */}
        {deduplicatedRecords.length > 0 && (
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
            <div className="bg-white p-4 rounded-2xl shadow-xs border border-slate-200 flex flex-wrap items-center gap-3">
              <span className="text-xs font-bold uppercase text-slate-400 pl-2">Priority Status Breakdown:</span>
              {statusBreakdown.map(item => (
                <div key={item.status} className="px-3.5 py-1.5 bg-slate-100 rounded-xl text-xs font-medium text-slate-700 flex items-center gap-2">
                  <span className="w-5 h-5 rounded-full bg-indigo-600 text-white flex items-center justify-center font-bold text-[10px]">
                    {item.priority}
                  </span>
                  <span className="font-bold text-slate-900">{item.status}</span>
                  <span className="px-2 py-0.5 bg-white rounded-md border border-slate-200 font-bold text-indigo-600">{item.count}</span>
                </div>
              ))}
            </div>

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
                  <span>Master Priority List ({deduplicatedRecords.length})</span>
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
                    <span>Filtered Call Details ({filteredCohortRows.length})</span>
                  </button>
                )}
              </div>

              <div className="flex items-center gap-3">
                <button
                  onClick={downloadMasterCSV}
                  className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-sm font-medium transition shadow-sm flex items-center gap-2"
                >
                  <Download className="w-4 h-4" />
                  <span>Download Master CSV</span>
                </button>

                <button
                  onClick={downloadFinalExcel}
                  className="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl text-sm font-medium transition shadow-sm flex items-center gap-2"
                >
                  <Download className="w-4 h-4" />
                  <span>Export to XLSX</span>
                </button>
              </div>
            </div>

            {/* Search & Filter Toolbar */}
            <div className="bg-white p-4 rounded-2xl shadow-xs border border-slate-200 flex flex-wrap items-center justify-between gap-4">
              <div className="relative flex-1 max-w-md">
                <Search className="absolute left-3.5 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                <input
                  type="text"
                  placeholder={activePreviewTab === 'main' ? "Search MSISDN..." : "Search MSISDN, Status, or Sheet..."}
                  value={searchTerm}
                  onChange={(e) => { setSearchTerm(e.target.value); setCurrentPage(1); }}
                  className="w-full pl-10 pr-4 py-2 border border-slate-300 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 bg-slate-50/50"
                />
              </div>

              {activePreviewTab === 'main' && (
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
