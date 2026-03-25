import React, { useState, useMemo, useCallback, useRef } from 'react';
import { 
  UploadCloud, 
  FileText, 
  Users, 
  Clock, 
  Calendar, 
  Search, 
  BarChart2,
  PieChart as PieChartIcon,
  TrendingUp,
  Award,
  Trash2,
  Download,
  List,
  Database,
  Lock,
  Unlock,
  ShieldAlert,
  CheckCircle,
  XCircle,
  Sliders
} from 'lucide-react';
import { 
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip as RechartsTooltip, ResponsiveContainer, 
  PieChart, Pie, Cell, LineChart, Line, Legend 
} from 'recharts';

// --- Configuration & Constants ---
const COLORS = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899', '#06b6d4'];
const PASSCODE = '0000'; // รหัสผ่านสำหรับเข้าหน้าประเมิน

// --- Helper Functions ---
const loadXLSX = () => {
  return new Promise((resolve, reject) => {
    if (window.XLSX) {
      resolve(window.XLSX);
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
    script.onload = () => resolve(window.XLSX);
    script.onerror = () => reject(new Error('Failed to load XLSX'));
    document.head.appendChild(script);
  });
};

const parseDate = (dateVal) => {
  if (!dateVal) return null;
  
  if (typeof dateVal === 'number') {
    const excelEpoch = new Date(1899, 11, 30);
    return new Date(excelEpoch.getTime() + dateVal * 86400000);
  }

  const dateStr = String(dateVal).trim();
  const parts = dateStr.split(/[-/]/);
  
  if (parts.length === 3) {
    if (parts[0].length === 4) {
      return new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
    }
    
    let year = parseInt(parts[2], 10);
    if (year < 100) year += 2000;
    if (year > 2500) year -= 543;
    
    return new Date(year, parseInt(parts[1], 10) - 1, parseInt(parts[0], 10));
  }
  
  const fallbackDate = new Date(dateStr);
  return isNaN(fallbackDate.getTime()) ? null : fallbackDate;
};

const getMonthName = (dateVal) => {
  const d = parseDate(dateVal);
  if (!d || isNaN(d.getTime())) return 'Unknown';
  return d.toLocaleString('th-TH', { month: 'short', year: '2-digit' });
};

// ฟังก์ชันแปลประเภทการลาเป็นภาษาไทย
const translateLeaveType = (text) => {
  if (!text) return 'ไม่ระบุ';
  const lower = text.toLowerCase();
  if (lower.includes('sick')) return 'ลาป่วย';
  if (lower.includes('personal') || lower.includes('business')) return 'ลากิจ';
  if (lower.includes('vacation') || lower.includes('annual')) return 'ลาพักร้อน';
  if (lower.includes('maternity')) return 'ลาคลอด';
  if (lower.includes('ordination')) return 'ลาอุปสมบท';
  if (lower.includes('marriage')) return 'ลาแต่งงาน';
  if (lower.includes('military')) return 'ลาเกณฑ์ทหาร';
  if (lower.includes('without pay')) return 'ลาไม่รับค่าจ้าง';
  return text; // หากไม่ตรงกับเงื่อนไข ให้แสดงข้อความเดิม
};

const parseCSV = (csvText) => {
  const lines = csvText.split(/\r?\n/);
  if (lines.length === 0) return [];
  
  const headers = lines[0].split(',').map(h => h.trim());
  const result = [];

  for (let i = 1; i < lines.length; i++) {
    const line = lines[i];
    if (!line.trim()) continue;

    const row = [];
    let inQuotes = false;
    let currentVal = '';

    for (let char of line) {
      if (char === '"') {
        inQuotes = !inQuotes;
      } else if (char === ',' && !inQuotes) {
        row.push(currentVal);
        currentVal = '';
      } else {
        currentVal += char;
      }
    }
    row.push(currentVal);

    if (row.length === headers.length) {
      const obj = {};
      headers.forEach((h, index) => {
        obj[h] = row[index] ? row[index].trim().replace(/^"|"$/g, '') : '';
      });
      result.push(obj);
    }
  }
  return result;
};

const processUploadedFile = (file, callback) => {
  const extension = file.name.split('.').pop().toLowerCase();

  if (extension === 'csv') {
    const reader = new FileReader();
    reader.onload = (e) => {
      callback(parseCSV(e.target.result));
    };
    reader.readAsText(file);
  } else if (extension === 'xlsx' || extension === 'xls') {
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const XLSX_LIB = await loadXLSX();
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX_LIB.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const json = XLSX_LIB.utils.sheet_to_json(worksheet, { defval: '' });
        callback(json);
      } catch (error) {
        console.error(error);
        alert('เกิดข้อผิดพลาดในการโหลดไลบรารี Excel กรุณาตรวจสอบอินเทอร์เน็ตของท่าน');
      }
    };
    reader.readAsArrayBuffer(file);
  } else {
    alert('ระบบรองรับเฉพาะไฟล์ .csv และ .xlsx เท่านั้นครับ');
  }
};

// --- Components ---
const StatCard = ({ title, value, subtitle, icon: Icon, colorClass }) => (
  <div className="bg-white rounded-2xl p-6 shadow-sm border border-slate-100 flex items-start space-x-4 transition-all hover:shadow-md hover:-translate-y-1">
    <div className={`p-3.5 rounded-xl ${colorClass} bg-opacity-10`}>
      <Icon className={`w-7 h-7 ${colorClass.replace('bg-', 'text-')}`} />
    </div>
    <div>
      <p className="text-sm font-bold text-slate-500 mb-1">{title}</p>
      <h3 className="text-3xl font-black text-slate-800">{value}</h3>
      {subtitle && <p className="text-xs font-medium text-slate-400 mt-1">{subtitle}</p>}
    </div>
  </div>
);

export default function HRDashboard() {
  const [rawData, setRawData] = useState([]);
  const [nameMapping, setNameMapping] = useState({});
  const [isDragging, setIsDragging] = useState(false);
  
  // Tab & Auth State
  const [activeTab, setActiveTab] = useState('dashboard'); // 'dashboard' | 'assessment'
  const [isUnlocked, setIsUnlocked] = useState(false);
  const [passcodeInput, setPasscodeInput] = useState('');
  
  // Assessment State
  const [maxLeaveHours, setMaxLeaveHours] = useState(30);

  const [filters, setFilters] = useState({
    search: '',
    department: 'All',
    plGroup: 'All',
    type: 'All'
  });

  const fileInputRef = useRef(null);
  const nameMappingRef = useRef(null);

  // --- Data Processing ---
  const processData = useCallback((data) => {
    return data.map(row => {
      const getVal = (keys) => {
        const rowKeys = Object.keys(row);
        for (let key of keys) {
          const foundKey = rowKeys.find(k => k.toLowerCase() === key.toLowerCase());
          if (foundKey && row[foundKey] !== undefined && row[foundKey] !== '') return row[foundKey];
        }
        return undefined;
      };

      let rawDate = getVal(['Abs./Att. Start Date', 'Start Date', 'วันที่ลา', 'วันที่']) || '';
      
      if (typeof rawDate === 'number') {
        const d = parseDate(rawDate);
        if (d) rawDate = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth()+1).padStart(2, '0')}/${d.getFullYear()}`;
      }

      const hours = parseFloat(getVal(['Hour', 'ชั่วโมง', 'จำนวนชั่วโมง'])) || 0;
      const id = getVal(['SCG EMP ID', 'SCG Employee ID', 'รหัสพนักงาน', 'Person ID']) || '-';
      const rawType = getVal(['Abs./Att. Type Text', 'Leave Type', 'ประเภทการลา']) || 'Unknown';
      const serviceYear = getVal(['Service Year(at Abs./Att. Start date)', 'Service Year', 'อายุงาน']) || '-';

      return {
        id: id.toString().trim(),
        originalName: getVal(['Name', 'ชื่อ', 'ชื่อ-นามสกุล']) || 'Unknown',
        pl: getVal(['PL Group', 'PL']) || '-',
        dept: getVal(['Department', 'Division', 'แผนก', 'ส่วน', 'Section', 'Organization']) || 'Unknown',
        type: translateLeaveType(rawType),
        hours: hours,
        date: rawDate,
        month: getMonthName(rawDate),
        status: getVal(['Overall Status', 'Status', 'สถานะ']) || '',
        serviceYear: serviceYear // เก็บข้อมูลอายุงาน
      };
    }).filter(d => d.hours > 0 && d.id !== '-');
  }, []);

  const handleFileUpload = (e) => {
    const file = e.target.files?.[0] || e.dataTransfer?.files?.[0];
    if (!file) return;

    processUploadedFile(file, (parsedData) => {
      const processed = processData(parsedData);
      
      if (processed.length === 0) {
        alert('❌ ไม่พบข้อมูลการลาในไฟล์นี้!\n\nสาเหตุที่เป็นไปได้:\n1. ระบบอาจจะหาคอลัมน์ไม่เจอ หรือไม่มีรายการที่จำนวนชั่วโมง > 0\n2. หากนี่คือไฟล์ "รายชื่อพนักงาน" ให้อัปโหลดไฟล์การลาก่อน แล้วค่อยไปอัปเดตชื่อด้านในครับ');
        if (fileInputRef.current) fileInputRef.current.value = '';
        return;
      }
      
      setRawData(processed);
    });
  };

  const handleNameMappingUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    processUploadedFile(file, (parsed) => {
      const newMapping = {};
      if (parsed.length > 0) {
        const headers = Object.keys(parsed[0]);
        
        const idCol = headers.find(h => /scg emp id|scg employee id/i.test(h)) 
                   || headers.find(h => /รหัสพนักงาน/i.test(h))
                   || headers.find(h => /id|รหัส/i.test(h)) 
                   || headers[0];
        
        // บังคับหาคอลัมน์ที่เป็นภาษาไทยเท่านั้น
        const prefixCol = headers.find(h => /prefix \(thai\)|คำนำหน้า/i.test(h)) || headers.find(h => /prefix/i.test(h));
        const firstNameCol = headers.find(h => /first name \(thai\)|ชื่อ/i.test(h) && !/last|นามสกุล|eng/i.test(h)) || headers.find(h => /first/i.test(h) && !/last/i.test(h));
        const lastNameCol = headers.find(h => /last name \(thai\)|นามสกุล/i.test(h) && !/eng/i.test(h)) || headers.find(h => /last/i.test(h));
        const singleNameCol = headers.find(h => (/name \(thai\)|ชื่อ-สกุล/i.test(h) || /name|ชื่อ/i.test(h)) && !/eng/i.test(h) && h !== prefixCol && h !== firstNameCol && h !== lastNameCol) || headers[1];

        parsed.forEach(row => {
          const empId = row[idCol];
          if (!empId) return;

          let empName = '';
          if (firstNameCol && lastNameCol) {
            const prefix = prefixCol ? (row[prefixCol] || '').toString().trim() : '';
            const fname = (row[firstNameCol] || '').toString().trim();
            const lname = (row[lastNameCol] || '').toString().trim();
            empName = `${prefix}${fname} ${lname}`.trim();
          } else if (singleNameCol) {
            empName = (row[singleNameCol] || '').toString().trim();
          }

          if (empName) {
            newMapping[empId.toString().trim()] = empName;
          }
        });
      }
      
      if (Object.keys(newMapping).length === 0) {
        alert('❌ ไม่พบข้อมูลรหัสพนักงานและชื่อในไฟล์นี้ กรุณาตรวจสอบไฟล์อีกครั้ง');
      } else {
        setNameMapping(prev => ({...prev, ...newMapping}));
        alert(`✅ อัปเดตรายชื่อภาษาไทยสำเร็จ (${Object.keys(newMapping).length} รายการ)`);
      }
      
      if (nameMappingRef.current) nameMappingRef.current.value = '';
    });
  };

  const mappedData = useMemo(() => {
    return rawData.map(item => ({
      ...item,
      name: nameMapping[item.id] || item.originalName,
      isMapped: !!nameMapping[item.id]
    }));
  }, [rawData, nameMapping]);

  const filteredData = useMemo(() => {
    return mappedData.filter(item => {
      const matchSearch = item.name.toLowerCase().includes(filters.search.toLowerCase()) || 
                          item.id.toLowerCase().includes(filters.search.toLowerCase());
      const matchDept = filters.department === 'All' || item.dept === filters.department;
      const matchPL = filters.plGroup === 'All' || item.pl === filters.plGroup;
      const matchType = filters.type === 'All' || item.type === filters.type;
      
      return matchSearch && matchDept && matchPL && matchType;
    });
  }, [mappedData, filters]);

  const options = useMemo(() => ({
    departments: ['All', ...new Set(mappedData.map(d => d.dept))].filter(Boolean).sort(),
    plGroups: ['All', ...new Set(mappedData.map(d => d.pl))].filter(Boolean).sort(),
    types: ['All', ...new Set(mappedData.map(d => d.type))].filter(Boolean).sort()
  }), [mappedData]);

  // --- Dashboard Analytics ---
  const kpis = useMemo(() => {
    const totalHours = filteredData.reduce((sum, item) => sum + item.hours, 0);
    const uniqueEmployees = new Set(filteredData.map(item => item.id)).size;
    const avgHours = uniqueEmployees > 0 ? (totalHours / uniqueEmployees).toFixed(1) : 0;
    
    return {
      totalHours: totalHours.toLocaleString(),
      employees: uniqueEmployees.toLocaleString(),
      avgHours
    };
  }, [filteredData]);

  const charts = useMemo(() => {
    const byTypeObj = filteredData.reduce((acc, item) => {
      acc[item.type] = (acc[item.type] || 0) + item.hours;
      return acc;
    }, {});
    const byType = Object.entries(byTypeObj).map(([name, value]) => ({ name, value })).sort((a, b) => b.value - a.value);

    const byDeptObj = filteredData.reduce((acc, item) => {
      acc[item.dept] = (acc[item.dept] || 0) + item.hours;
      return acc;
    }, {});
    const byDept = Object.entries(byDeptObj).map(([name, value]) => ({ name, value: Math.round(value) })).sort((a, b) => b.value - a.value).slice(0, 10);

    const byMonthObj = filteredData.reduce((acc, item) => {
      if (item.month !== 'Unknown') {
        acc[item.month] = (acc[item.month] || 0) + item.hours;
      }
      return acc;
    }, {});
    
    const monthOrder = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."];
    const byMonth = Object.entries(byMonthObj)
      .map(([name, hours]) => ({ name, hours: Math.round(hours) }))
      .sort((a, b) => {
        const aMonth = a.name.split(' ')[0];
        const bMonth = b.name.split(' ')[0];
        const aYear = a.name.split(' ')[1];
        const bYear = b.name.split(' ')[1];
        if (aYear !== bYear) return (aYear || '') > (bYear || '') ? 1 : -1;
        return monthOrder.indexOf(aMonth) - monthOrder.indexOf(bMonth);
      });

    const topEmpsObj = filteredData.reduce((acc, item) => {
      if (!acc[item.type]) acc[item.type] = {};
      if (!acc[item.type][item.id]) {
        acc[item.type][item.id] = { id: item.id, name: item.name, dept: item.dept, pl: item.pl, hours: 0, isMapped: item.isMapped };
      }
      acc[item.type][item.id].hours += item.hours;
      return acc;
    }, {});

    const topEmployees = Object.entries(topEmpsObj).map(([type, emps]) => ({
      type,
      employees: Object.values(emps).sort((a, b) => b.hours - a.hours).slice(0, 3)
    })).sort((a, b) => b.employees[0]?.hours - a.employees[0]?.hours);

    return { byType, byDept, byMonth, topEmployees };
  }, [filteredData]);

  // --- Assessment Analytics ---
  const assessmentData = useMemo(() => {
    const summaryObj = filteredData.reduce((acc, item) => {
      if (!acc[item.id]) {
        acc[item.id] = { 
          id: item.id, 
          name: item.name, 
          dept: item.dept, 
          pl: item.pl, 
          serviceYear: item.serviceYear, // เก็บอายุงาน
          totalHours: 0, 
          isMapped: item.isMapped 
        };
      }
      // ไม่นำ "ลาพักร้อน" มารวมในการตัดเกรด
      if (item.type !== 'ลาพักร้อน') {
        acc[item.id].totalHours += item.hours;
      }
      return acc;
    }, {});

    const evaluated = Object.values(summaryObj).map(emp => ({
      ...emp,
      isPassed: emp.totalHours <= maxLeaveHours
    })).sort((a, b) => {
      if (a.isPassed === b.isPassed) {
        return b.totalHours - a.totalHours;
      }
      return a.isPassed ? -1 : 1;
    });

    const passedCount = evaluated.filter(e => e.isPassed).length;
    const failedCount = evaluated.length - passedCount;

    return { list: evaluated, passedCount, failedCount, totalCount: evaluated.length };
  }, [filteredData, maxLeaveHours]);

  const tableData = useMemo(() => {
    return filteredData.slice(0, 500);
  }, [filteredData]);

  // --- Actions ---
  const handleExportMonthly = () => {
    const sortedData = [...charts.byMonth].sort((a, b) => b.hours - a.hours);
    const headers = ['เดือน', 'จำนวนชั่วโมงลารวม (ชม.)'];
    const csvRows = [headers.join(','), ...sortedData.map(row => `"${row.name}",${row.hours}`)];
    const blob = new Blob(['\uFEFF' + csvRows.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.setAttribute('download', 'สรุปการลารายเดือน.csv');
    link.click();
  };

  const handleExportIndividual = () => {
    const summaryObj = filteredData.reduce((acc, item) => {
      const key = `${item.id}_${item.type}_${item.month}`;
      if (!acc[key]) {
        acc[key] = { id: item.id, name: item.name, dept: item.dept, type: item.type, month: item.month, hours: 0, isMapped: item.isMapped };
      }
      acc[key].hours += item.hours;
      return acc;
    }, {});

    const sortedData = Object.values(summaryObj).sort((a, b) => {
      if (a.name !== b.name) return a.name.localeCompare(b.name);
      if (a.month !== b.month) return a.month.localeCompare(b.month);
      return b.hours - a.hours;
    });
    
    const headers = ['รหัสพนักงาน', 'ชื่อ-นามสกุล', 'แผนก', 'ประเภทการลา', 'เดือน', 'จำนวนชั่วโมงรวม (ชม.)'];
    const csvRows = [
      headers.join(','),
      ...sortedData.map(row => `"${row.id}","${row.name}${row.isMapped ? '' : ' (ลาออก/เข้าใหม่)'}","${row.dept}","${row.type}","${row.month}",${row.hours}`)
    ];
    
    const blob = new Blob(['\uFEFF' + csvRows.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.setAttribute('download', 'สรุปการลารายบุคคล.csv');
    link.click();
  };

  const handleExportAssessment = () => {
    // เพิ่มคอลัมน์อายุงานในไฟล์นำออก (Export)
    const headers = ['รหัสพนักงาน', 'ชื่อ-นามสกุล', 'แผนก', 'อายุงาน', 'ชั่วโมงลารวม (ไม่นับพักร้อน)', 'สถานะการประเมิน', `(เกณฑ์: ไม่เกิน ${maxLeaveHours} ชม.)`];
    const csvRows = [
      headers.join(','),
      ...assessmentData.list.map(row => `"${row.id}","${row.name}${row.isMapped ? '' : ' (ลาออก/เข้าใหม่)'}","${row.dept}","${row.serviceYear}",${row.totalHours},"${row.isPassed ? 'ผ่านเกณฑ์' : 'เกินเกณฑ์/พิจารณา'}"`)
    ];
    
    const blob = new Blob(['\uFEFF' + csvRows.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.setAttribute('download', 'ผลประเมินการลา.csv');
    link.click();
  };

  const handleLogin = (e) => {
    e.preventDefault();
    if (passcodeInput === PASSCODE) {
      setIsUnlocked(true);
      setPasscodeInput('');
    } else {
      alert('❌ รหัสผ่านไม่ถูกต้อง');
      setPasscodeInput('');
    }
  };

  // --- Renderers ---
  if (rawData.length === 0) {
    return (
      <div className="min-h-screen bg-slate-50 flex flex-col items-center justify-center p-6 font-sans">
        <style dangerouslySetInnerHTML={{__html: "@import url('https://fonts.googleapis.com/css2?family=Sarabun:wght@300;400;500;600;700&display=swap'); body { font-family: 'Sarabun', sans-serif; }"}} />
        <div className="max-w-md w-full text-center">
          <div className="bg-white rounded-3xl shadow-xl p-10 border border-slate-100">
            <div className="w-20 h-20 bg-blue-50 text-blue-600 rounded-full flex items-center justify-center mx-auto mb-6 shadow-sm">
              <BarChart2 className="w-10 h-10" />
            </div>
            <h1 className="text-2xl font-black text-slate-800 mb-2 tracking-tight">HR Leave Analytics</h1>
            <p className="text-slate-500 mb-8 text-sm font-medium">อัปโหลดไฟล์ "ข้อมูลการลา" ของคุณเพื่อเริ่มวิเคราะห์</p>
            
            <div 
              className={`border-2 border-dashed rounded-2xl p-8 transition-all cursor-pointer flex flex-col items-center justify-center
                ${isDragging ? 'border-blue-500 bg-blue-50 scale-105' : 'border-slate-300 hover:border-blue-400 hover:bg-slate-50'}`}
              onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={(e) => { e.preventDefault(); setIsDragging(false); handleFileUpload(e); }}
              onClick={() => fileInputRef.current?.click()}
            >
              <UploadCloud className={`w-12 h-12 mb-4 transition-colors ${isDragging ? 'text-blue-600' : 'text-slate-400'}`} />
              <p className="font-bold text-slate-700">ลากไฟล์ข้อมูลหลักมาวางที่นี่</p>
              <p className="text-xs font-medium text-slate-400 mt-2">รองรับไฟล์ .csv และ .xlsx</p>
              <input type="file" ref={fileInputRef} onChange={handleFileUpload} accept=".csv, .xlsx, .xls" className="hidden" />
            </div>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50/80 font-sans pb-12">
      <style dangerouslySetInnerHTML={{__html: "@import url('https://fonts.googleapis.com/css2?family=Sarabun:wght@300;400;500;600;700;800&display=swap'); body { font-family: 'Sarabun', sans-serif; }"}} />
      
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-20 shadow-sm overflow-x-auto">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between min-w-[800px]">
          <div className="flex items-center space-x-3">
            <div className="bg-blue-700 p-2.5 rounded-xl shadow-md shadow-blue-200">
              <BarChart2 className="w-5 h-5 text-white" />
            </div>
            <h1 className="text-xl font-black text-slate-800 tracking-tight">HR Analytics Dashboard</h1>
          </div>
          
          <div className="flex items-center space-x-2">
            <input type="file" ref={nameMappingRef} onChange={handleNameMappingUpload} accept=".csv, .xlsx, .xls" className="hidden" />
            <button 
              onClick={() => nameMappingRef.current?.click()}
              className="flex items-center space-x-2 text-sm font-bold text-purple-700 hover:text-purple-800 transition-colors bg-purple-50 hover:bg-purple-100 px-4 py-2 rounded-xl border border-purple-200 shadow-sm"
              title="อัปโหลดไฟล์ที่มี รหัสพนักงาน และ ชื่อภาษาไทย (.csv หรือ .xlsx)"
            >
              <Database className="w-4 h-4" />
              <span>อัปเดตรายชื่อ (ไทย)</span>
            </button>
            <div className="w-px h-6 bg-slate-200 mx-2"></div>
            
            {activeTab === 'assessment' && isUnlocked ? (
               <button 
                onClick={handleExportAssessment}
                className="flex items-center space-x-2 text-sm font-bold text-amber-700 hover:text-amber-800 transition-colors bg-amber-50 hover:bg-amber-100 px-4 py-2 rounded-xl shadow-sm border border-amber-100"
              >
                <Download className="w-4 h-4" />
                <span>โหลดผลประเมิน</span>
              </button>
            ) : (
              <>
                <button 
                  onClick={handleExportIndividual}
                  className="flex items-center space-x-2 text-sm font-bold text-blue-700 hover:text-blue-800 transition-colors bg-blue-50 hover:bg-blue-100 px-4 py-2 rounded-xl shadow-sm border border-blue-100"
                >
                  <FileText className="w-4 h-4" />
                  <span>สรุปรายบุคคล</span>
                </button>
                <button 
                  onClick={handleExportMonthly}
                  className="flex items-center space-x-2 text-sm font-bold text-emerald-700 hover:text-emerald-800 transition-colors bg-emerald-50 hover:bg-emerald-100 px-4 py-2 rounded-xl shadow-sm border border-emerald-100"
                >
                  <Download className="w-4 h-4" />
                  <span>สรุปรายเดือน</span>
                </button>
              </>
            )}

            <button 
              onClick={() => {setRawData([]); setNameMapping({}); setIsUnlocked(false); setActiveTab('dashboard');}}
              className="flex items-center space-x-2 text-sm font-bold text-slate-600 hover:text-red-600 transition-colors bg-slate-100 hover:bg-red-50 px-4 py-2 rounded-xl ml-2 border border-slate-200"
            >
              <Trash2 className="w-4 h-4" />
              <span>ล้างข้อมูล</span>
            </button>
          </div>
        </div>
      </header>

      {/* Tabs Navigation */}
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 mt-6">
        <div className="flex space-x-1 bg-slate-200/50 p-1 rounded-xl w-fit border border-slate-200">
          <button
            onClick={() => setActiveTab('dashboard')}
            className={`px-6 py-2.5 rounded-lg text-sm font-bold transition-all flex items-center space-x-2
              ${activeTab === 'dashboard' ? 'bg-white text-blue-700 shadow-sm' : 'text-slate-500 hover:text-slate-700 hover:bg-slate-200'}`}
          >
            <BarChart2 className="w-4 h-4" />
            <span>แดชบอร์ดสถิติ</span>
          </button>
          <button
            onClick={() => setActiveTab('assessment')}
            className={`px-6 py-2.5 rounded-lg text-sm font-bold transition-all flex items-center space-x-2
              ${activeTab === 'assessment' ? 'bg-white text-amber-600 shadow-sm' : 'text-slate-500 hover:text-slate-700 hover:bg-slate-200'}`}
          >
            {isUnlocked ? <Unlock className="w-4 h-4" /> : <Lock className="w-4 h-4" />}
            <span>ประเมินผลงาน (ตัดเกรด)</span>
          </button>
        </div>
      </div>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 mt-6 space-y-8">
        
        {/* ========================================== */}
        {/* TAB 1: DASHBOARD VIEW */}
        {/* ========================================== */}
        {activeTab === 'dashboard' && (
          <>
            {/* Filters Section */}
            <div className="bg-white p-5 rounded-2xl shadow-sm border border-slate-200 grid grid-cols-1 md:grid-cols-4 gap-4">
              <div className="relative">
                <Search className="w-4 h-4 absolute left-3.5 top-1/2 transform -translate-y-1/2 text-slate-400" />
                <input 
                  type="text" 
                  placeholder="ค้นหาชื่อ หรือ รหัสพนักงาน..." 
                  className="w-full pl-10 pr-4 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-medium focus:outline-none focus:ring-2 focus:ring-blue-500 focus:bg-white transition-all text-slate-800 placeholder-slate-400"
                  value={filters.search}
                  onChange={(e) => setFilters({...filters, search: e.target.value})}
                />
              </div>
              
              <select 
                className="w-full px-4 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-medium focus:outline-none focus:ring-2 focus:ring-blue-500 transition-all text-slate-700 cursor-pointer"
                value={filters.department}
                onChange={(e) => setFilters({...filters, department: e.target.value})}
              >
                <option value="All">แผนกทั้งหมด</option>
                {options.departments.filter(d => d !== 'All').map(d => <option key={d} value={d}>{d}</option>)}
              </select>

              <select 
                className="w-full px-4 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-medium focus:outline-none focus:ring-2 focus:ring-blue-500 transition-all text-slate-700 cursor-pointer"
                value={filters.type}
                onChange={(e) => setFilters({...filters, type: e.target.value})}
              >
                <option value="All">ประเภทการลาทั้งหมด</option>
                {options.types.filter(d => d !== 'All').map(d => <option key={d} value={d}>{d}</option>)}
              </select>

              <select 
                className="w-full px-4 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-medium focus:outline-none focus:ring-2 focus:ring-blue-500 transition-all text-slate-700 cursor-pointer"
                value={filters.plGroup}
                onChange={(e) => setFilters({...filters, plGroup: e.target.value})}
              >
                <option value="All">PL Group ทั้งหมด</option>
                {options.plGroups.filter(d => d !== 'All').map(d => <option key={d} value={d}>{d}</option>)}
              </select>
            </div>

            {/* KPIs */}
            <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
              <StatCard title="จำนวนชั่วโมงลาทั้งหมด" value={`${kpis.totalHours} ชม.`} icon={Clock} colorClass="bg-blue-600" />
              <StatCard title="จำนวนพนักงานที่ลา" value={`${kpis.employees} คน`} icon={Users} colorClass="bg-emerald-600" />
              <StatCard title="ค่าเฉลี่ยการลาต่อคน" value={`${kpis.avgHours} ชม./คน`} icon={TrendingUp} colorClass="bg-amber-500" />
            </div>

            {/* Charts Row 1 */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              {/* Pie Chart */}
              <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-200">
                <div className="flex items-center space-x-3 mb-6">
                  <div className="p-2 bg-indigo-50 rounded-lg">
                    <PieChartIcon className="w-5 h-5 text-indigo-600" />
                  </div>
                  <h2 className="text-lg font-black text-slate-800 tracking-tight">สัดส่วนประเภทการลา <span className="text-sm font-medium text-slate-400 ml-1">(ชั่วโมง)</span></h2>
                </div>
                <div className="h-[300px] w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie data={charts.byType} cx="50%" cy="50%" innerRadius={85} outerRadius={120} paddingAngle={4} dataKey="value" stroke="none">
                        {charts.byType.map((entry, index) => <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />)}
                      </Pie>
                      <RechartsTooltip formatter={(value) => [`${value.toLocaleString()} ชม.`, 'จำนวน']} contentStyle={{ borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }} />
                      <Legend verticalAlign="bottom" height={36} iconType="circle" wrapperStyle={{ fontSize: '12px', fontWeight: '600', color: '#475569' }} />
                    </PieChart>
                  </ResponsiveContainer>
                </div>
              </div>

              {/* Line Chart */}
              <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-200">
                <div className="flex items-center space-x-3 mb-6">
                  <div className="p-2 bg-emerald-50 rounded-lg">
                    <Calendar className="w-5 h-5 text-emerald-600" />
                  </div>
                  <h2 className="text-lg font-black text-slate-800 tracking-tight">แนวโน้มการลาในแต่ละเดือน</h2>
                </div>
                <div className="h-[300px] w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <LineChart data={charts.byMonth}>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                      <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 12, fontWeight: 600}} dy={10} />
                      <YAxis axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 12, fontWeight: 600}} dx={-10} />
                      <RechartsTooltip formatter={(value) => [`${value.toLocaleString()} ชม.`, 'ชั่วโมงการลา']} contentStyle={{ borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }} />
                      <Line type="monotone" dataKey="hours" stroke="#10b981" strokeWidth={4} dot={{ r: 6, fill: '#10b981', strokeWidth: 3, stroke: '#fff' }} activeDot={{ r: 8, strokeWidth: 0, fill: '#059669' }} />
                    </LineChart>
                  </ResponsiveContainer>
                </div>
              </div>
            </div>

            {/* LEADERBOARD TABLE */}
            <div className="bg-white rounded-2xl shadow-md border border-slate-200 overflow-hidden">
              <div className="p-6 border-b border-slate-200 flex items-center justify-between bg-gradient-to-r from-slate-50 to-white">
                <div className="flex items-center space-x-3">
                  <div className="p-2 bg-amber-100 rounded-lg shadow-sm border border-amber-200">
                    <Award className="w-6 h-6 text-amber-600" />
                  </div>
                  <h2 className="text-xl font-black text-slate-800 tracking-tight">
                    Top 3 พนักงานที่ลาเยอะสุด 
                    <span className="text-sm font-semibold text-slate-500 ml-3 bg-white px-2 py-1 rounded border border-slate-200 shadow-sm">(แยกตามประเภท)</span>
                  </h2>
                </div>
              </div>
              
              <div className="overflow-x-auto">
                <table className="min-w-full text-left border-collapse whitespace-nowrap">
                  <thead className="bg-slate-50 border-b border-slate-200">
                    <tr>
                      <th className="px-6 py-4 text-center text-xs font-bold text-slate-500 tracking-wider w-24">อันดับ</th>
                      <th className="px-6 py-4 text-left text-xs font-bold text-slate-500 tracking-wider">รหัสพนักงาน</th>
                      <th className="px-6 py-4 text-left text-xs font-bold text-slate-500 tracking-wider">ชื่อ-นามสกุล</th>
                      <th className="px-6 py-4 text-left text-xs font-bold text-slate-500 tracking-wider">PL Group</th>
                      <th className="px-6 py-4 text-left text-xs font-bold text-slate-500 tracking-wider">แผนก</th>
                      <th className="px-8 py-4 text-right text-xs font-bold text-slate-500 tracking-wider">รวม (ชม.)</th>
                    </tr>
                  </thead>
                  <tbody className="bg-white">
                    {charts.topEmployees.slice(0, 6).map((typeGroup, idx) => (
                      <React.Fragment key={idx}>
                        <tr className="bg-slate-50/80 border-y border-slate-200">
                          <td colSpan="6" className="px-6 py-3">
                            <div className="flex items-center space-x-2">
                              <span className="w-2 h-2 rounded-full bg-blue-500"></span>
                              <span className="font-bold text-blue-800 text-sm">{typeGroup.type}</span>
                            </div>
                          </td>
                        </tr>
                        {typeGroup.employees.map((emp, empIdx) => {
                          const rankColor = empIdx === 0 ? 'bg-blue-900 text-white' : 'bg-slate-100 text-slate-500';
                          return (
                            <tr key={emp.id} className="hover:bg-slate-50 transition-all border-b border-slate-100 last:border-0">
                              <td className="px-8 py-4 text-center">
                                <span className={`inline-flex items-center justify-center w-7 h-7 rounded-lg text-[10px] font-black ${rankColor}`}>
                                  #{empIdx + 1}
                                </span>
                              </td>
                              <td className="px-6 py-4 font-mono text-[11px] text-slate-500 font-bold">{emp.id}</td>
                              <td className="px-6 py-4 font-black text-slate-800">
                                {emp.name}
                                {!emp.isMapped && (
                                  <span className="ml-2 inline-block bg-rose-50 border border-rose-200 text-rose-600 px-2 py-0.5 rounded text-[10px] font-bold" title="ไม่มีข้อมูลในไฟล์รายชื่อ">ลาออก / เข้าใหม่</span>
                                )}
                              </td>
                              <td className="px-6 py-4">
                                <span className="px-3 py-1 bg-slate-100 rounded-full text-[10px] font-bold text-slate-600">{emp.pl}</span>
                              </td>
                              <td className="px-6 py-4 text-slate-500 text-[11px] font-bold italic">{emp.dept}</td>
                              <td className="px-8 py-4 text-right font-black text-blue-900">{emp.hours}</td>
                            </tr>
                          );
                        })}
                      </React.Fragment>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* DATA TABLE */}
            <div className="bg-white rounded-2xl shadow-md border border-slate-200 overflow-hidden">
              <div className="p-6 border-b border-slate-200 flex items-center justify-between bg-gradient-to-r from-slate-50 to-white">
                <div className="flex items-center space-x-3">
                  <div className="p-2 bg-indigo-100 rounded-lg shadow-sm border border-indigo-200">
                    <List className="w-5 h-5 text-indigo-600" />
                  </div>
                  <h2 className="text-xl font-black text-slate-800 tracking-tight">ตารางข้อมูลการลาทั้งหมด</h2>
                </div>
                <div className="text-right bg-white px-4 py-1.5 rounded-lg border border-slate-200 shadow-sm">
                  <span className="text-sm font-black text-blue-600">{filteredData.length.toLocaleString()} </span>
                  <span className="text-xs font-bold text-slate-500">รายการที่พบ </span>
                </div>
              </div>
              
              <div className="overflow-x-auto overflow-y-auto max-h-[500px]">
                <table className="min-w-full text-left border-collapse whitespace-nowrap">
                  <thead className="bg-slate-50 sticky top-0 z-10 shadow-sm border-b border-slate-200">
                    <tr>
                      <th className="px-6 py-4 text-left text-xs font-bold text-slate-500 tracking-wider">วันที่ลา</th>
                      <th className="px-6 py-4 text-left text-xs font-bold text-slate-500 tracking-wider">รหัสพนักงาน</th>
                      <th className="px-6 py-4 text-left text-xs font-bold text-slate-500 tracking-wider">ชื่อ-นามสกุล</th>
                      <th className="px-6 py-4 text-left text-xs font-bold text-slate-500 tracking-wider">แผนก</th>
                      <th className="px-6 py-4 text-left text-xs font-bold text-slate-500 tracking-wider">ประเภทการลา</th>
                      <th className="px-8 py-4 text-right text-xs font-bold text-slate-500 tracking-wider">จำนวน (ชม.)</th>
                    </tr>
                  </thead>
                  <tbody className="bg-white divide-y divide-slate-100">
                    {tableData.map((item, idx) => (
                      <tr key={idx} className="hover:bg-slate-50 transition-colors">
                        <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-600">{item.date}</td>
                        <td className="px-6 py-4 whitespace-nowrap font-mono text-[11px] text-slate-500 font-bold">{item.id}</td>
                        <td className="px-6 py-4 whitespace-nowrap text-sm font-black text-slate-800">
                          {item.name}
                          {!item.isMapped && (
                            <span className="ml-2 inline-block bg-rose-50 border border-rose-200 text-rose-600 px-2 py-0.5 rounded text-[10px] font-bold" title="ไม่มีข้อมูลในไฟล์รายชื่อ">ลาออก / เข้าใหม่</span>
                          )}
                        </td>
                        <td className="px-6 py-4 whitespace-nowrap text-sm text-slate-600">{item.dept}</td>
                        <td className="px-6 py-4 whitespace-nowrap">
                          <span className="bg-slate-100 text-slate-600 px-3 py-1 rounded-full text-[11px] font-bold">
                            {item.type}
                          </span>
                        </td>
                        <td className="px-8 py-4 whitespace-nowrap text-sm font-black text-blue-900 text-right">{item.hours}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </>
        )}

        {/* ========================================== */}
        {/* TAB 2: ASSESSMENT (ตัดเกรด) VIEW */}
        {/* ========================================== */}
        {activeTab === 'assessment' && (
          !isUnlocked ? (
            /* Login Screen */
            <div className="bg-white rounded-3xl shadow-lg border border-slate-200 max-w-md mx-auto p-10 text-center mt-12">
              <div className="w-20 h-20 bg-slate-100 rounded-full flex items-center justify-center mx-auto mb-6">
                <Lock className="w-10 h-10 text-slate-400" />
              </div>
              <h2 className="text-2xl font-black text-slate-800 mb-2">ระบบประเมินผลงาน</h2>
              <p className="text-sm font-medium text-slate-500 mb-8">ส่วนนี้เป็นข้อมูลความลับ กรุณายืนยันสิทธิ์</p>
              
              <form onSubmit={handleLogin} className="space-y-4">
                <input 
                  type="password" 
                  placeholder="ป้อนรหัสผ่าน..." 
                  className="w-full text-center px-4 py-3 bg-slate-50 border border-slate-200 rounded-xl font-bold tracking-[0.2em] focus:outline-none focus:ring-2 focus:ring-amber-500 transition-all"
                  value={passcodeInput}
                  onChange={(e) => setPasscodeInput(e.target.value)}
                  autoFocus
                />
                <button type="submit" className="w-full bg-amber-500 hover:bg-amber-600 text-white font-bold py-3 rounded-xl transition-colors shadow-sm">
                  เข้าสู่ระบบ
                </button>
              </form>
            </div>
          ) : (
            /* Assessment Dashboard */
            <div className="space-y-6">
              
              {/* Setup Criteria */}
              <div className="bg-white p-6 rounded-2xl shadow-sm border border-amber-200 bg-gradient-to-r from-amber-50/50 to-white">
                <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
                  <div className="flex items-center space-x-3">
                    <div className="p-3 bg-amber-100 text-amber-600 rounded-xl">
                      <Sliders className="w-6 h-6" />
                    </div>
                    <div>
                      <h2 className="text-lg font-black text-slate-800">ตั้งค่าเกณฑ์การประเมิน</h2>
                      <p className="text-sm font-medium text-slate-500">
                        ปรับตัวเลขเพื่อดูผลกระทบทันที <span className="text-amber-600 font-bold">(*ระบบไม่นำ "ลาพักร้อน" มาคำนวณ)</span>
                      </p>
                    </div>
                  </div>
                  
                  <div className="flex items-center space-x-4 bg-white p-2.5 px-4 rounded-xl border border-slate-200 shadow-sm">
                    <label className="text-sm font-bold text-slate-700 whitespace-nowrap">เกณฑ์ชั่วโมงลาสูงสุด:</label>
                    <input 
                      type="number" 
                      min="0"
                      className="w-24 text-right px-3 py-1.5 bg-slate-50 border border-slate-300 rounded-lg font-black text-amber-700 focus:outline-none focus:ring-2 focus:ring-amber-500"
                      value={maxLeaveHours}
                      onChange={(e) => setMaxLeaveHours(Number(e.target.value))}
                    />
                    <span className="text-sm font-bold text-slate-500">ชม./คน</span>
                  </div>
                </div>
              </div>

              {/* Assessment KPIs */}
              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                <StatCard 
                  title="พนักงานที่ถูกประเมินทั้งหมด" 
                  value={`${assessmentData.totalCount} คน`} 
                  icon={Users} 
                  colorClass="bg-blue-600" 
                />
                <StatCard 
                  title="ผ่านเกณฑ์การประเมิน" 
                  value={`${assessmentData.passedCount} คน`} 
                  subtitle={`ยอดลา (ไม่รวมพักร้อน) ไม่เกิน ${maxLeaveHours} ชม.`}
                  icon={CheckCircle} 
                  colorClass="bg-emerald-500" 
                />
                <StatCard 
                  title="ไม่ผ่าน / ต้องพิจารณา" 
                  value={`${assessmentData.failedCount} คน`} 
                  subtitle={`ยอดลา (ไม่รวมพักร้อน) เกิน ${maxLeaveHours} ชม.`}
                  icon={ShieldAlert} 
                  colorClass="bg-rose-500" 
                />
              </div>

              {/* Assessment Table - EXCEL STYLE */}
              <div className="bg-white rounded-xl shadow-md border border-slate-300 overflow-hidden">
                <div className="p-5 border-b border-slate-300 flex items-center justify-between bg-white">
                  <h2 className="text-lg font-black text-slate-800 tracking-tight">รายละเอียดผลการประเมินรายบุคคล</h2>
                  <button 
                    onClick={handleExportAssessment}
                    className="flex items-center space-x-2 text-xs font-bold text-slate-700 hover:text-amber-800 transition-colors bg-white hover:bg-amber-50 px-3 py-1.5 rounded-lg shadow-sm border border-slate-300 hover:border-amber-300"
                    title="ดาวน์โหลดผลประเมินเป็นไฟล์ CSV"
                  >
                    <Download className="w-3.5 h-3.5" />
                    <span>นำออกไฟล์ (CSV)</span>
                  </button>
                </div>
                
                <div className="overflow-x-auto overflow-y-auto max-h-[600px] border-t border-slate-300">
                  <table className="min-w-full text-left border-collapse whitespace-nowrap text-sm">
                    <thead className="bg-slate-200 sticky top-0 z-10 shadow-sm">
                      <tr>
                        <th className="border border-slate-300 px-3 py-2 text-center font-bold text-slate-700 w-16">ลำดับ</th>
                        <th className="border border-slate-300 px-3 py-2 text-center font-bold text-slate-700">รหัสพนักงาน</th>
                        <th className="border border-slate-300 px-3 py-2 text-center font-bold text-slate-700">ชื่อ-นามสกุล</th>
                        <th className="border border-slate-300 px-3 py-2 text-center font-bold text-slate-700">แผนก</th>
                        <th className="border border-slate-300 px-3 py-2 text-center font-bold text-slate-700">อายุงาน</th>
                        <th className="border border-slate-300 px-3 py-2 text-center font-bold text-slate-700 leading-tight">
                          ชั่วโมงลารวม<br/>
                          <span className="text-[10px] text-amber-700 font-normal">*(ไม่นับพักร้อน)</span>
                        </th>
                        <th className="border border-slate-300 px-3 py-2 text-center font-bold text-slate-700">สถานะประเมิน</th>
                      </tr>
                    </thead>
                    <tbody className="bg-white">
                      {assessmentData.list.map((item, idx) => (
                        <tr key={item.id} className="hover:bg-blue-50/50 transition-colors">
                          <td className="border border-slate-300 px-3 py-1.5 text-center font-medium text-slate-500 bg-slate-100">{idx + 1}</td>
                          <td className="border border-slate-300 px-3 py-1.5 text-center font-mono text-xs text-slate-600">{item.id}</td>
                          <td className="border border-slate-300 px-3 py-1.5 font-medium text-slate-800">
                            {item.name}
                            {!item.isMapped && (
                              <span className="ml-2 inline-block bg-rose-50 border border-rose-200 text-rose-600 px-1.5 py-0.5 rounded text-[10px] font-bold" title="ไม่มีข้อมูลในไฟล์รายชื่อ">ลาออก/เข้าใหม่</span>
                            )}
                          </td>
                          <td className="border border-slate-300 px-3 py-1.5 text-slate-600 text-xs">{item.dept}</td>
                          <td className="border border-slate-300 px-3 py-1.5 text-center text-slate-600 text-xs">{item.serviceYear}</td>
                          <td className="border border-slate-300 px-3 py-1.5 text-center font-bold text-slate-800">{item.totalHours}</td>
                          <td className="border border-slate-300 px-3 py-1.5 text-center">
                            {item.isPassed ? (
                              <span className="inline-flex items-center justify-center space-x-1 text-emerald-600 font-bold text-xs">
                                <CheckCircle className="w-3.5 h-3.5" />
                                <span>ผ่านเกณฑ์</span>
                              </span>
                            ) : (
                              <span className="inline-flex items-center justify-center space-x-1 text-rose-600 font-bold text-xs">
                                <XCircle className="w-3.5 h-3.5" />
                                <span>เกินเกณฑ์ / พิจารณา</span>
                              </span>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

            </div>
          )
        )}

      </main>
    </div>
  );
}