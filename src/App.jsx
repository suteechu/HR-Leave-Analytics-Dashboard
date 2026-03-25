import React, { useState, useMemo, useCallback, useRef } from 'react';
import { 
  UploadCloud, FileText, Users, Clock, Calendar, Search, BarChart2,
  TrendingUp, Award, Trash2, Download, Database, Lock, Unlock,
  CheckCircle, XCircle, Sliders
} from 'lucide-react';

// --- Configuration ---
const COLORS = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899'];
const PASSCODE = '0000'; 

// --- Utilities ---
const loadXLSX = () => {
  return new Promise((resolve) => {
    if (window.XLSX) { resolve(window.XLSX); return; }
    const script = document.createElement('script');
    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
    script.onload = () => resolve(window.XLSX);
    document.head.appendChild(script);
  });
};

const translateLeaveType = (text) => {
  if (!text) return 'ไม่ระบุ';
  const lower = String(text).toLowerCase();
  if (lower.includes('sick')) return 'ลาป่วย';
  if (lower.includes('personal') || lower.includes('business')) return 'ลากิจ';
  if (lower.includes('vacation') || lower.includes('annual')) return 'ลาพักร้อน';
  if (lower.includes('maternity')) return 'ลาคลอด';
  return text;
};

export default function App() {
  const [rawData, setRawData] = useState([]);
  const [nameMapping, setNameMapping] = useState({});
  const [activeTab, setActiveTab] = useState('dashboard');
  const [isUnlocked, setIsUnlocked] = useState(false);
  const [passcodeInput, setPasscodeInput] = useState('');
  const [maxLeaveHours, setMaxLeaveHours] = useState(30);
  const [filters, setFilters] = useState({ search: '', department: 'All' });

  const fileInputRef = useRef(null);
  const nameMappingRef = useRef(null);

  const processData = useCallback((data) => {
    return data.map(row => {
      const getVal = (keys) => {
        const rowKeys = Object.keys(row);
        for (let key of keys) {
          const foundKey = rowKeys.find(k => k.toLowerCase() === key.toLowerCase());
          if (foundKey && row[foundKey] !== undefined) return row[foundKey];
        }
        return undefined;
      };
      return {
        id: (getVal(['SCG EMP ID', 'SCG Employee ID', 'รหัสพนักงาน']) || '-').toString().trim(),
        originalName: String(getVal(['Name', 'ชื่อ']) || 'Unknown'),
        dept: String(getVal(['Department', 'แผนก', 'Section']) || 'Unknown'),
        type: translateLeaveType(getVal(['Abs./Att. Type Text', 'ประเภทการลา'])),
        hours: parseFloat(getVal(['Hour', 'ชั่วโมง'])) || 0,
        serviceYear: String(getVal(['Service Year(at Abs./Att. Start date)', 'Service Year', 'อายุงาน']) || '-'),
        date: String(getVal(['Abs./Att. Start Date', 'วันที่ลา']) || '')
      };
    }).filter(d => d.hours > 0 && d.id !== '-');
  }, []);

  // --- Logic Ordering (FIXED: Declarations must be in this specific order) ---
  
  // 1. Map Names
  const mappedData = useMemo(() => {
    return rawData.map(item => ({
      ...item,
      name: nameMapping[item.id] || item.originalName,
      isMapped: !!nameMapping[item.id]
    }));
  }, [rawData, nameMapping]);

  // 2. Filter Data
  const filteredData = useMemo(() => {
    return mappedData.filter(item => 
      (item.name.toLowerCase().includes(filters.search.toLowerCase()) || item.id.includes(filters.search)) &&
      (filters.department === 'All' || item.dept === filters.department)
    );
  }, [mappedData, filters]);

  // 3. Process Assessment (Depends on filteredData)
  const assessmentData = useMemo(() => {
    const summary = filteredData.reduce((acc, item) => {
      if (!acc[item.id]) acc[item.id] = { ...item, totalHours: 0 };
      if (item.type !== 'ลาพักร้อน') acc[item.id].totalHours += item.hours;
      return acc;
    }, {});
    return Object.values(summary).map(emp => ({
      ...emp,
      isPassed: emp.totalHours <= maxLeaveHours
    })).sort((a, b) => a.isPassed === b.isPassed ? b.totalHours - a.totalHours : a.isPassed ? -1 : 1);
  }, [filteredData, maxLeaveHours]);

  // 4. Calculate KPIs (Depends on filteredData)
  const kpis = useMemo(() => ({
    total: filteredData.reduce((s, i) => s + i.hours, 0).toLocaleString(),
    count: new Set(filteredData.map(i => i.id)).size.toLocaleString()
  }), [filteredData]);

  const handleFileUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const XLSX_LIB = await loadXLSX();
        const workbook = XLSX_LIB.read(new Uint8Array(event.target.result), { type: 'array' });
        const json = XLSX_LIB.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { defval: '' });
        setRawData(processData(json));
      } catch (err) {
        alert('เกิดข้อผิดพลาดในการอ่านไฟล์');
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleNameMappingUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const XLSX_LIB = await loadXLSX();
        const workbook = XLSX_LIB.read(new Uint8Array(event.target.result), { type: 'array' });
        const json = XLSX_LIB.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]]);
        const mapping = {};
        json.forEach(row => {
          const id = row['SCG Employee ID'] || row['รหัสพนักงาน'];
          const name = row['Name (Thai)'] || row['ชื่อ-นามสกุล'] || `${row['First Name (Thai)'] || ''} ${row['Last Name (Thai)'] || ''}`;
          if (id && name) mapping[String(id).trim()] = String(name).trim();
        });
        setNameMapping(mapping);
        alert('✅ อัปเดตรายชื่อไทยเรียบร้อย');
      } catch (err) {
        alert('เกิดข้อผิดพลาดในการอัปเดตรายชื่อ');
      }
    };
    reader.readAsArrayBuffer(file);
  };

  return (
    <div className="min-h-screen bg-slate-50 font-sans pb-10">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30 px-6 h-16 flex items-center justify-between shadow-sm">
        <div className="flex items-center space-x-3">
          <div className="bg-blue-600 p-2 rounded-xl text-white shadow-md"><BarChart2 className="w-5 h-5" /></div>
          <h1 className="text-xl font-black text-slate-800 tracking-tight">HR Analytics</h1>
        </div>
        <div className="flex items-center space-x-2">
          <button onClick={() => nameMappingRef.current.click()} className="flex items-center space-x-2 text-sm font-bold text-purple-700 bg-purple-50 px-4 py-2 rounded-xl border border-purple-200 hover:bg-purple-100 transition-colors shadow-sm">
            <Database className="w-4 h-4" /><span>อัปเดตชื่อไทย</span>
          </button>
          <input type="file" ref={nameMappingRef} onChange={handleNameMappingUpload} accept=".xlsx, .csv" className="hidden" />
          <button onClick={() => {setRawData([]); setNameMapping({}); setIsUnlocked(false);}} className="p-2 text-slate-300 hover:text-red-600 transition-colors" title="ล้างข้อมูล"><Trash2 className="w-5 h-5" /></button>
        </div>
      </header>

      {rawData.length === 0 ? (
        <div className="flex flex-col items-center justify-center h-[80vh] p-6 text-center animate-in fade-in duration-500">
          <div className="bg-white p-10 rounded-3xl shadow-xl border border-slate-200 max-w-md w-full">
            <UploadCloud className="w-16 h-16 text-blue-500 mx-auto mb-6" />
            <h2 className="text-2xl font-black mb-2 text-slate-800">เริ่มใช้งานแดชบอร์ด</h2>
            <p className="text-slate-500 mb-8 font-medium">ลากไฟล์ข้อมูลการลา (.xlsx) มาวางที่นี่</p>
            <input type="file" ref={fileInputRef} onChange={handleFileUpload} accept=".xlsx" className="hidden" />
            <button onClick={() => fileInputRef.current.click()} className="w-full bg-blue-600 hover:bg-blue-700 text-white font-black py-4 rounded-2xl shadow-lg transition-all active:scale-95">เลือกไฟล์ข้อมูลหลัก</button>
          </div>
        </div>
      ) : (
        <div className="max-w-7xl mx-auto px-6 mt-8 animate-in fade-in duration-500">
          <div className="flex space-x-1 bg-slate-200/60 p-1 rounded-xl w-fit mb-8 border border-slate-200 shadow-sm">
            <button onClick={() => setActiveTab('dashboard')} className={`px-6 py-2 rounded-lg text-sm font-bold transition-all ${activeTab === 'dashboard' ? 'bg-white text-blue-700 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}>แดชบอร์ด</button>
            <button onClick={() => setActiveTab('assessment')} className={`px-6 py-2 rounded-lg text-sm font-bold transition-all ${activeTab === 'assessment' ? 'bg-white text-amber-600 shadow-sm' : 'text-slate-500'}`}>
              {isUnlocked ? <Unlock className="w-4 h-4 inline mr-2" /> : <Lock className="w-4 h-4 inline mr-2" />}ประเมินผลงาน
            </button>
          </div>

          {activeTab === 'dashboard' ? (
            <div className="space-y-6">
              <div className="grid grid-cols-1 md:grid-cols-4 gap-4 bg-white p-4 rounded-2xl border border-slate-200 shadow-sm">
                <div className="relative col-span-2">
                  <Search className="w-4 h-4 absolute left-3 top-3 text-slate-400" />
                  <input type="text" placeholder="ค้นหาพนักงาน..." className="w-full pl-10 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-blue-500 transition-all" value={filters.search} onChange={(e) => setFilters({...filters, search: e.target.value})} />
                </div>
                <select className="px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-600 cursor-pointer focus:outline-none focus:ring-2 focus:ring-blue-500" value={filters.department} onChange={(e) => setFilters({...filters, department: e.target.value})}>
                  <option value="All">ทุกแผนก</option>
                  {[...new Set(mappedData.map(d => d.dept))].map(d => <option key={d} value={d}>{d}</option>)}
                </select>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm flex items-center space-x-4"><div className="p-4 bg-blue-50 text-blue-600 rounded-2xl shadow-inner"><Clock className="w-8 h-8" /></div><div><p className="text-sm font-bold text-slate-400 uppercase">ยอดลารวม (ชม.)</p><h3 className="text-3xl font-black text-slate-800">{kpis.total}</h3></div></div>
                <div className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm flex items-center space-x-4"><div className="p-4 bg-emerald-50 text-emerald-600 rounded-2xl shadow-inner"><Users className="w-8 h-8" /></div><div><p className="text-sm font-bold text-slate-400 uppercase">พนักงานที่ลา (คน)</p><h3 className="text-3xl font-black text-slate-800">{kpis.count}</h3></div></div>
              </div>
            </div>
          ) : !isUnlocked ? (
            <div className="max-w-md mx-auto bg-white p-12 rounded-[2.5rem] shadow-2xl border border-slate-100 text-center mt-12 animate-in zoom-in-95 duration-300">
              <div className="bg-amber-50 w-20 h-20 rounded-3xl flex items-center justify-center mx-auto mb-6 text-amber-500"><Lock className="w-10 h-10" /></div>
              <h2 className="text-2xl font-black text-slate-800 mb-2">ยืนยันรหัสผ่าน</h2>
              <p className="text-slate-400 mb-8 text-sm font-medium">ส่วนนี้เป็นข้อมูลประเมินผลงานเฉพาะ HR เท่านั้น</p>
              <form onSubmit={(e) => { e.preventDefault(); if(passcodeInput === PASSCODE) setIsUnlocked(true); else alert('รหัสผ่านไม่ถูกต้อง'); }} className="space-y-4">
                <input type="password" placeholder="••••" className="w-full text-center py-4 bg-slate-50 border-2 border-slate-100 rounded-2xl font-black text-3xl tracking-[0.5em] focus:border-amber-400 focus:outline-none transition-all shadow-inner" value={passcodeInput} onChange={(e) => setPasscodeInput(e.target.value)} autoFocus />
                <button className="w-full bg-amber-500 hover:bg-amber-600 text-white font-black py-4 rounded-2xl shadow-lg shadow-amber-200 transition-all active:scale-95">เข้าสู่ระบบ</button>
              </form>
            </div>
          ) : (
            <div className="space-y-6 animate-in slide-in-from-bottom-4 duration-500">
              <div className="bg-white p-8 rounded-3xl border border-amber-200 bg-gradient-to-br from-amber-50/20 to-white flex flex-col md:flex-row justify-between items-center gap-6 shadow-sm">
                <div><h2 className="font-black text-xl text-slate-800 flex items-center"><Sliders className="w-5 h-5 mr-2 text-amber-500" />เกณฑ์ชั่วโมงลาสูงสุด</h2><p className="text-sm text-slate-500 mt-1">กำหนดชั่วโมงลา <span className="font-bold text-amber-600">*(ไม่นับพักร้อน)</span> เพื่อตัดเกรดผ่าน/ไม่ผ่าน</p></div>
                <div className="flex items-center space-x-4 bg-white p-3 px-6 rounded-2xl border border-slate-200 shadow-inner"><input type="number" className="w-24 text-center text-xl bg-transparent font-black text-amber-700 outline-none" value={maxLeaveHours} onChange={(e) => setMaxLeaveHours(Number(e.target.value))} /><span className="text-sm font-black text-slate-400 uppercase">ชั่วโมง</span></div>
              </div>

              <div className="bg-white rounded-2xl shadow-xl border border-slate-300 overflow-hidden">
                <div className="p-5 border-b border-slate-300 flex justify-between items-center bg-slate-50/80">
                  <h3 className="font-black text-slate-700 text-sm flex items-center uppercase tracking-wider"><FileText className="w-4 h-4 mr-2 text-slate-400" />รายละเอียดผลการประเมิน (Excel Style)</h3>
                  <button onClick={() => {
                    const csvHeaders = 'ลำดับ,รหัสพนักงาน,ชื่อ-นามสกุล,แผนก,อายุงาน,ชั่วโมงลา*(ไม่นับพักร้อน),สถานะ';
                    const csvRows = assessmentData.map((r, i) => `${i+1},${r.id},${r.name}${r.isMapped ? '' : ' (ลาออก/เข้าใหม่)'},${r.dept},${r.serviceYear},${r.totalHours},${r.isPassed ? 'ผ่าน' : 'เกินเกณฑ์'}`);
                    const blob = new Blob(['\ufeff' + [csvHeaders, ...csvRows].join('\n')], { type: 'text/csv;charset=utf-8;' });
                    const link = document.createElement('a');
                    link.href = URL.createObjectURL(blob);
                    link.download = 'ผลประเมินการลา.csv';
                    link.click();
                  }} className="text-xs font-black text-blue-600 flex items-center bg-white px-3 py-2 rounded-lg border border-slate-200 shadow-sm hover:bg-blue-50 transition-colors"><Download className="w-3.5 h-3.5 mr-1.5" />นำออกข้อมูล CSV</button>
                </div>
                <div className="overflow-x-auto max-h-[550px]">
                  <table className="min-w-full text-left border-collapse text-[13px]">
                    <thead className="bg-slate-200 sticky top-0 z-10 border-b border-slate-300 shadow-sm">
                      <tr>{['ลำดับ','รหัสพนักงาน','ชื่อ-นามสกุล','แผนก','อายุงาน','ชั่วโมงลารวม*','สถานะประเมิน'].map(h => <th key={h} className="border border-slate-300 px-3 py-2.5 font-bold text-slate-600 text-center uppercase whitespace-nowrap">{h}</th>)}</tr>
                    </thead>
                    <tbody className="bg-white">
                      {assessmentData.map((item, idx) => (
                        <tr key={item.id} className="hover:bg-blue-50/40 border-b border-slate-200 transition-colors">
                          <td className="border border-slate-300 px-2 py-1.5 text-center bg-slate-50 font-bold text-slate-400 w-12">{idx + 1}</td>
                          <td className="border border-slate-300 px-3 py-1.5 text-center font-mono text-xs text-slate-500 w-28">{item.id}</td>
                          <td className="border border-slate-300 px-4 py-1.5 font-black text-slate-800">
                            {item.name}
                            {!item.isMapped && <span className="ml-2 text-[9px] text-red-600 bg-red-50 border border-red-100 px-1.5 py-0.5 rounded-md font-black italic shadow-sm">ลาออก / เข้าใหม่</span>}
                          </td>
                          <td className="border border-slate-300 px-4 py-1.5 text-slate-500 italic truncate max-w-xs">{item.dept}</td>
                          <td className="border border-slate-300 px-3 py-1.5 text-center font-medium text-slate-600 w-20">{item.serviceYear}</td>
                          <td className="border border-slate-300 px-3 py-1.5 text-center font-black text-slate-700 w-24 bg-slate-50/50">{item.totalHours}</td>
                          <td className="border border-slate-300 px-3 py-1.5 text-center w-32">
                            {item.isPassed ? 
                              <span className="inline-flex items-center text-emerald-600 font-black text-xs"><CheckCircle className="w-3.5 h-3.5 mr-1" />ผ่านเกณฑ์</span> : 
                              <span className="inline-flex items-center text-red-500 font-black text-xs"><XCircle className="w-3.5 h-3.5 mr-1" />เกินเกณฑ์</span>}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
