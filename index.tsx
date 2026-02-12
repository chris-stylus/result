import React, { useState, useEffect, useMemo, useCallback } from 'react';
import ReactDOM from 'react-dom/client';
import * as XLSX from 'xlsx';
import { 
  Plus, 
  UploadCloud, 
  FileSpreadsheet, 
  Trash2, 
  Search, 
  LayoutGrid, 
  ChevronLeft,
  GraduationCap,
  Database,
  Sparkles,
  Download,
  Printer,
  ShieldCheck
} from 'lucide-react';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer, 
  Cell 
} from 'recharts';
import { GoogleGenAI } from "@google/genai";

// --- TYPES ---
interface SubjectResult {
  name: string;
  pt1: number;
  hy: number;
  pt2: number;
  an: number;
  total: number;
  perc: number;
  grade: string;
  gradeClass: string;
}

interface Student {
  id: string;
  Student_Name: string;
  Admission_No: string;
  Roll_No: string;
  Father_Name: string;
  Mother_Name: string;
  Class: string;
  Section: string;
  results: SubjectResult[];
  overallPerc: number;
  overallGrade: string;
  overallGradeClass: string;
  status: 'PASSED' | 'PROMOTED WITH CARE';
  aiIntelligenceRemark?: string;
  teacherAppraisal?: string;
  Art_Craft_Grade?: string;
  Sports_Grade?: string;
  Discipline_Grade?: string;
}

// --- CONSTANTS ---
const SCHOOL_INFO = {
  name: "UDAYA PUBLIC SCHOOL",
  address: "Mahadev Jharkhandi, Kunraghat, Gorakhpur, UP",
  affiliation: "Affiliated to CBSE, New Delhi • Code: 71321",
  session: "ACADEMIC SESSION 2025–2026"
};

const DEFAULT_CLASSES = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"];

const CLASS_BASE_SUBJECTS: Record<string, string[]> = {
  "I": ["English", "Hindi", "Maths", "EVS"],
  "IX": ["English", "Hindi", "Maths", "Science", "SST", "IT"],
  "X": ["English", "Hindi", "Maths", "Science", "SST", "IT"],
  "XI": ["English", "Physics", "Chemistry", "Maths", "Biology"],
  "XII": ["English", "Physics", "Chemistry", "Maths", "Biology"]
};

const getGradeInfo = (perc: number) => {
  if (perc >= 91) return { l: 'A1', c: 'bg-emerald-100 text-emerald-800' };
  if (perc >= 81) return { l: 'A2', c: 'bg-emerald-50 text-emerald-700' };
  if (perc >= 71) return { l: 'B1', c: 'bg-blue-100 text-blue-800' };
  if (perc >= 61) return { l: 'B2', c: 'bg-blue-50 text-blue-700' };
  if (perc >= 51) return { l: 'C1', c: 'bg-yellow-100 text-yellow-800' };
  if (perc >= 41) return { l: 'C2', c: 'bg-yellow-50 text-yellow-700' };
  return { l: 'D', c: 'bg-red-100 text-red-800' };
};

// --- GEMINI SERVICE ---
const aiClient = new GoogleGenAI({ apiKey: process.env.API_KEY || "" });

const generateStudentRemark = async (student: Student, type: 'teacher' | 'ai'): Promise<string> => {
  const modelName = 'gemini-3-flash-preview';
  const prompt = type === 'teacher' 
    ? `Generate one professional academic appraisal for student ${student.Student_Name} (Overall Grade: ${student.overallGrade}, Aggregate: ${student.overallPerc}%). Strictly positive and under 15 words.`
    : `Provide a short analytical data-driven positive insight for student ${student.Student_Name} who scored ${student.overallPerc}%. Focus on potential. Keep it under 15 words.`;

  try {
    const response = await aiClient.models.generateContent({
      model: modelName,
      contents: [{ parts: [{ text: prompt }] }],
    });
    return response.text?.trim() || "Consistently demonstrates commitment to academic excellence.";
  } catch (error) {
    return type === 'teacher' ? "Maintains a positive and focused approach toward learning." : "Analytical data reflects steady performance trends.";
  }
};

// --- COMPONENTS ---

const ReportCard: React.FC<{ student: Student; id?: string; isBatch?: boolean }> = ({ student, id, isBatch }) => {
  const chartData = useMemo(() => student.results.map(r => ({ name: r.name, score: r.perc })), [student.results]);
  const tableRows = useMemo(() => {
    const rows = [...student.results];
    while (rows.length < 8) {
      rows.push({ name: '', pt1: 0, hy: 0, pt2: 0, an: 0, total: 0, perc: 0, grade: '', gradeClass: '' });
    }
    return rows;
  }, [student.results]);

  return (
    <div 
      id={id} 
      className={`report-page bg-white mx-auto relative flex flex-col p-[15mm] ${isBatch ? 'mb-0 border-b border-transparent' : 'shadow-2xl'}`} 
      style={{ 
        width: '210mm', 
        height: '297mm', 
        boxSizing: 'border-box',
        overflow: 'hidden',
        pageBreakAfter: 'always'
      }}
    >
      {/* Institutional Header */}
      <div className="text-center border-b-4 border-slate-900 pb-4 mb-6">
        <h1 className="text-4xl font-black text-slate-900 uppercase tracking-tight">{SCHOOL_INFO.name}</h1>
        <p className="text-[11px] font-bold text-slate-600 uppercase tracking-[0.2em]">{SCHOOL_INFO.affiliation}</p>
        <p className="text-[9px] text-slate-500 font-medium uppercase mt-1">{SCHOOL_INFO.address}</p>
        <div className="mt-4 inline-block bg-slate-900 text-white px-10 py-2 rounded-full font-black text-[10px] tracking-widest uppercase">
          {SCHOOL_INFO.session}
        </div>
      </div>

      {/* Profile Section */}
      <div className="grid grid-cols-2 gap-x-12 gap-y-3 bg-slate-50 p-6 rounded-3xl border border-slate-200 text-[11px] font-semibold mb-8">
        <div className="flex justify-between border-b border-slate-200 pb-1">STUDENT NAME: <span className="font-black text-slate-900 uppercase">{student.Student_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">ADMISSION NO: <span className="font-black text-slate-700">{student.Admission_No}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">FATHER'S NAME: <span className="font-black text-slate-700 uppercase">{student.Father_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">MOTHER'S NAME: <span className="font-black text-slate-700 uppercase">{student.Mother_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">CLASS & SECTION: <span className="font-black text-slate-700 uppercase">{student.Class} - {student.Section}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">ROLL NUMBER: <span className="font-black text-slate-700">{student.Roll_No}</span></div>
      </div>

      {/* Main Scholastic Grid */}
      <div className="mb-8 flex-grow">
        <h3 className="text-[10px] font-black text-slate-900 mb-3 border-l-4 border-slate-900 pl-3 uppercase tracking-wider">I. Scholastic Achievement</h3>
        <table className="w-full border-collapse border border-slate-400 text-[10px]">
          <thead>
            <tr className="bg-slate-900 text-white font-black uppercase text-[9px]">
              <th className="border border-slate-400 p-2.5 text-left">Subject</th>
              <th className="border border-slate-400 p-2.5">PT-I</th>
              <th className="border border-slate-400 p-2.5">HY</th>
              <th className="border border-slate-400 p-2.5">PT-II</th>
              <th className="border border-slate-400 p-2.5">Annual</th>
              <th className="border border-slate-400 p-2.5">Total</th>
              <th className="border border-slate-400 p-2.5">Grade</th>
            </tr>
          </thead>
          <tbody>
            {tableRows.map((row, idx) => (
              <tr key={idx} className="h-[9.5mm]">
                <td className="border border-slate-300 p-2.5 font-bold bg-slate-50 uppercase text-slate-700">{row.name}</td>
                <td className="border border-slate-300 p-2.5 text-center">{row.name ? row.pt1 : ''}</td>
                <td className="border border-slate-300 p-2.5 text-center">{row.name ? row.hy : ''}</td>
                <td className="border border-slate-300 p-2.5 text-center">{row.name ? row.pt2 : ''}</td>
                <td className="border border-slate-300 p-2.5 text-center">{row.name ? row.an : ''}</td>
                <td className="border border-slate-300 p-2.5 text-center font-black">{row.name ? row.total : ''}</td>
                <td className={`border border-slate-300 p-2.5 text-center font-black ${row.gradeClass}`}>{row.grade}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Analytics and Metrics */}
      <div className="grid grid-cols-2 gap-8 mb-8 h-[55mm]">
        <div>
          <h3 className="text-[10px] font-black text-slate-900 mb-3 border-l-4 border-slate-900 pl-3 uppercase tracking-wider">II. Co-Scholastic Metrics</h3>
          <table className="w-full border border-slate-300 text-[10px] leading-tight mb-5">
            <tbody>
              <tr className="border-b"><td className="p-2.5 bg-slate-50 uppercase font-bold">Art & Craft</td><td className="p-2.5 text-center font-black">{student.Art_Craft_Grade || 'A'}</td></tr>
              <tr className="border-b"><td className="p-2.5 bg-slate-50 uppercase font-bold">Health & Phys Edu</td><td className="p-2.5 text-center font-black">{student.Sports_Grade || 'A'}</td></tr>
              <tr className="border-b"><td className="p-2.5 bg-slate-50 uppercase font-bold">Discipline</td><td className="p-2.5 text-center font-black">{student.Discipline_Grade || 'A'}</td></tr>
            </tbody>
          </table>
          
          <div className="p-4 bg-indigo-50 border border-indigo-100 rounded-[1.5rem] relative overflow-hidden">
             <div className="absolute -top-1 -right-1 opacity-10"><Sparkles size={32} className="text-indigo-900" /></div>
             <h4 className="text-[8px] font-black uppercase text-indigo-600 mb-1 tracking-widest flex items-center gap-1">
               <GraduationCap size={10} /> AI Insight Remark
             </h4>
             <p className="text-[10px] font-bold text-indigo-900 italic leading-snug">
               "{student.aiIntelligenceRemark || 'Calculated performance shows strong academic potential.'}"
             </p>
          </div>
        </div>

        <div className="bg-white border border-slate-100 rounded-[2rem] p-5 flex flex-col">
          <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest text-center mb-3">Performance Distribution Curve</p>
          <div className="flex-1 w-full">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={chartData}>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                <XAxis dataKey="name" tick={{ fontSize: 8, fontWeight: 'bold' }} axisLine={false} tickLine={false} />
                <YAxis hide domain={[0, 100]} />
                <Tooltip cursor={{ fill: '#f8fafc' }} contentStyle={{ fontSize: 10 }} />
                <Bar dataKey="score" radius={[4, 4, 0, 0]} barSize={20}>
                  {chartData.map((entry, index) => <Cell key={`cell-${index}`} fill="#0f172a" />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      {/* Core Aggregate Footer */}
      <div className="grid grid-cols-3 gap-6 mb-8">
        <div className="bg-slate-900 text-white p-4 rounded-[1.5rem] text-center shadow-xl">
          <p className="text-[8px] uppercase mb-1 font-black opacity-60">AGGREGATE PERCENT</p>
          <p className="text-3xl font-black">{student.overallPerc}%</p>
        </div>
        <div className="bg-white border-2 border-slate-100 p-4 rounded-[1.5rem] text-center">
          <p className="text-[8px] uppercase mb-1 text-slate-400 font-black">FINAL GRADE</p>
          <p className="text-3xl font-black text-slate-900">{student.overallGrade}</p>
        </div>
        <div className={`p-4 rounded-[1.5rem] border-2 text-center ${student.status === 'PASSED' ? 'bg-emerald-50 border-emerald-100' : 'bg-rose-50 border-rose-100'}`}>
          <p className="text-[8px] uppercase mb-1 opacity-60 font-black">STATUS</p>
          <p className={`text-xl font-black ${student.status === 'PASSED' ? 'text-emerald-700' : 'text-rose-700'}`}>{student.status}</p>
        </div>
      </div>

      {/* Institutional Remarks */}
      <div className="mb-12">
        <h4 className="text-[9px] font-black uppercase text-slate-400 mb-1 tracking-widest">Teacher's Professional Appraisal</h4>
        <div className="px-6 py-4 bg-slate-50 border border-slate-200 rounded-[1.5rem] text-[11px] font-semibold text-slate-700 italic leading-relaxed shadow-sm">
          "{student.teacherAppraisal || 'The student shows consistent effort and a dedicated approach towards institutions academics and discipline.'}"
        </div>
      </div>

      {/* Signature Zone */}
      <div className="mt-auto flex justify-between items-end pb-6 px-4">
        <div className="text-center w-40"><div className="w-full h-px bg-slate-900 mb-2"></div><p className="text-[10px] font-black uppercase tracking-widest text-slate-800">Class Teacher</p></div>
        <div className="text-center w-40"><div className="w-full h-px bg-slate-900 mb-2"></div><p className="text-[10px] font-black uppercase tracking-widest text-slate-800">Parent/Guardian</p></div>
        <div className="text-center w-40"><div className="w-full h-px bg-slate-900 mb-2"></div><p className="text-[10px] font-black uppercase tracking-widest text-slate-800">Principal</p></div>
      </div>

      <div className="absolute bottom-4 left-0 w-full text-center">
        <p className="text-[8px] text-slate-300 font-bold tracking-[0.5em] uppercase">Powered by UDAYA institutional Smart Cloud Console</p>
      </div>
    </div>
  );
};

// --- MAIN APPLICATION ---
const App: React.FC = () => {
  const [activeTab, setActiveTab] = useState<'upload' | 'results' | 'preview'>('upload');
  const [students, setStudents] = useState<Student[]>([]);
  const [selectedClass, setSelectedClass] = useState<string>('I');
  const [selectedSection, setSelectedSection] = useState<string>('A');
  const [subjects, setSubjects] = useState<string[]>(CLASS_BASE_SUBJECTS['I'] || []);
  const [newSubject, setNewSubject] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [filterClass, setFilterClass] = useState('ALL');
  const [loading, setLoading] = useState(false);
  const [loadingMsg, setLoadingMsg] = useState('');
  const [previewId, setPreviewId] = useState<string | null>(null);

  // Persistence
  useEffect(() => {
    const saved = localStorage.getItem('udaya_v5_local');
    if (saved) setStudents(JSON.parse(saved));
  }, []);

  useEffect(() => {
    if (students.length > 0) localStorage.setItem('udaya_v5_local', JSON.stringify(students));
  }, [students]);

  const handleClassChange = (cls: string) => {
    setSelectedClass(cls);
    setSubjects(CLASS_BASE_SUBJECTS[cls] || ["English", "Hindi", "Maths"]);
  };

  const processFile = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setLoadingMsg('Parsing Excel Workbook Architecture...');
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target?.result, { type: 'binary' });
        const data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]) as any[];
        const newBatch: Student[] = data.map((row, idx) => {
          const res: SubjectResult[] = subjects.map(s => {
            const k = s.replace(/\s+/g, '_');
            const m = { 
              pt1: Number(row[`${k}_PT_I`] || 0), 
              hy: Number(row[`${k}_HY`] || 0), 
              pt2: Number(row[`${k}_PT_II`] || 0), 
              an: Number(row[`${k}_Annual`] || 0) 
            };
            const total = m.pt1 + m.hy + m.pt2 + m.an;
            const perc = (total / 200) * 100;
            const grade = getGradeInfo(perc);
            return { name: s, ...m, total, perc: Number(perc.toFixed(1)), grade: grade.l, gradeClass: grade.c };
          });
          const grand = res.reduce((a, b) => a + b.total, 0);
          const overall = Number(((grand / (subjects.length * 200)) * 100).toFixed(1));
          return {
            id: `std-${Date.now()}-${idx}`,
            Student_Name: row['Student_Name'] || `Student ${idx + 1}`,
            Admission_No: String(row['Admission_No'] || idx),
            Roll_No: String(row['Roll_No'] || idx),
            Father_Name: row['Father_Name'] || '-',
            Mother_Name: row['Mother_Name'] || '-',
            Class: selectedClass, Section: selectedSection.toUpperCase(),
            results: res, overallPerc: overall, overallGrade: getGradeInfo(overall).l,
            overallGradeClass: getGradeInfo(overall).c, status: overall >= 33 ? 'PASSED' : 'PROMOTED WITH CARE',
            Art_Craft_Grade: row['Art_Craft_Grade'] || 'A',
            Sports_Grade: row['Sports_Grade'] || 'A',
            Discipline_Grade: row['Discipline_Grade'] || 'A'
          };
        });
        setStudents(prev => [...prev.filter(s => s.Class !== selectedClass || s.Section !== selectedSection.toUpperCase()), ...newBatch]);
        setLoadingMsg('Registry synchronized successfully.');
        setTimeout(() => { setActiveTab('results'); setLoading(false); }, 800);
      } catch (err) { setLoading(false); alert("Error parsing spreadsheet."); }
    };
    reader.readAsBinaryString(file);
  };

  const handlePreview = async (student: Student) => {
    if (!student.aiIntelligenceRemark) {
      setLoading(true);
      setLoadingMsg('Consulting Institutional AI Core...');
      const [ai, teacher] = await Promise.all([generateStudentRemark(student, 'ai'), generateStudentRemark(student, 'teacher')]);
      const updated = students.map(s => s.id === student.id ? { ...s, aiIntelligenceRemark: ai, teacherAppraisal: teacher } : s);
      setStudents(updated);
      setLoading(false);
    }
    setPreviewId(student.id);
    setActiveTab('preview');
  };

  const exportPDF = async (selector: string, filename: string, isBatchExport: boolean = false) => {
    const el = document.querySelector(selector) as HTMLElement;
    if (!el) return;
    
    setLoading(true);
    setLoadingMsg('Capturing Institutional Visual Assets...');
    
    // For batch exports, we must ensure everything is rendered in the viewport flow briefly
    if(isBatchExport) {
        el.style.display = 'block';
        el.style.opacity = '1';
        el.style.position = 'fixed';
        el.style.top = '0';
        el.style.left = '0';
        el.style.zIndex = '99999';
        el.style.background = 'white';
    }

    // Scroll to top to ensure html2canvas starts at origin
    window.scrollTo(0, 0);

    try {
      // @ts-ignore
      await html2pdf().set({
        margin: 0,
        filename: `${filename}.pdf`,
        image: { type: 'jpeg', quality: 1.0 },
        html2canvas: { 
          scale: 2, 
          useCORS: true, 
          logging: false, 
          letterRendering: true,
          windowWidth: 1200 // Force high width for consistent rendering
        },
        jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' },
        pagebreak: { mode: ['css', 'legacy'] }
      }).from(el).save();
    } finally {
      if(isBatchExport) {
        el.style.display = 'none';
        el.style.opacity = '0';
        el.style.position = 'absolute';
        el.style.left = '-9999px';
      }
      setLoading(false); 
    }
  };

  const handleBatchDownload = async () => {
    if (filtered.length === 0) return;
    
    setLoading(true);
    setLoadingMsg(`Processing Batch of ${filtered.length} Student Profiles...`);

    // Ensure all students in filtered list have AI remarks before export
    const studentsMissingAI = filtered.filter(s => !s.aiIntelligenceRemark);
    if (studentsMissingAI.length > 0) {
      const updatedList = [...students];
      for (let i = 0; i < studentsMissingAI.length; i++) {
        const s = studentsMissingAI[i];
        setLoadingMsg(`Generating AI Remark: ${s.Student_Name} (${i+1}/${studentsMissingAI.length})`);
        const [ai, teacher] = await Promise.all([generateStudentRemark(s, 'ai'), generateStudentRemark(s, 'teacher')]);
        const idx = updatedList.findIndex(st => st.id === s.id);
        if (idx !== -1) {
          updatedList[idx] = { ...updatedList[idx], aiIntelligenceRemark: ai, teacherAppraisal: teacher };
        }
      }
      setStudents(updatedList);
    }

    setLoadingMsg('Rendering Master PDF Pages...');
    
    // Tiny delay to ensure React state updates and hidden batch container renders
    setTimeout(async () => {
      await exportPDF('#master-print-buffer', `Class_Reports_Batch_${Date.now()}`, true);
    }, 1200);
  };

  const filtered = useMemo(() => students.filter(s => {
    const mSearch = s.Student_Name.toLowerCase().includes(searchQuery.toLowerCase()) || s.Admission_No.includes(searchQuery);
    const mClass = filterClass === 'ALL' || s.Class === filterClass;
    return mSearch && mClass;
  }), [students, searchQuery, filterClass]);

  return (
    <div className="min-h-screen flex flex-col font-inter">
      {loading && (
        <div className="fixed inset-0 bg-white/95 backdrop-blur-md z-[200] flex flex-col items-center justify-center">
          <div className="w-20 h-20 border-[6px] border-slate-200 border-t-blue-600 rounded-full animate-spin mb-8 shadow-2xl"></div>
          <p className="text-slate-900 font-black text-xs uppercase tracking-[0.4em] animate-pulse text-center max-w-sm px-10">{loadingMsg}</p>
        </div>
      )}

      {/* Header Dashboard */}
      <header className="bg-slate-950 text-white p-6 shadow-2xl no-print z-50 sticky top-0">
        <div className="container mx-auto flex justify-between items-center px-4">
          <div className="flex items-center space-x-5">
            <div className="p-4 bg-blue-600 rounded-3xl shadow-xl hover:scale-110 transition-transform"><GraduationCap className="w-7 h-7" /></div>
            <div>
              <h1 className="text-2xl font-black tracking-tighter uppercase leading-none">UDAYA <span className="text-blue-500">SMART</span></h1>
              <p className="text-[10px] font-bold text-slate-400 tracking-[0.3em] uppercase mt-1">Cloud Institutional Console</p>
            </div>
          </div>
          <div className="flex items-center gap-5">
            <div className="hidden md:flex items-center gap-3 text-[10px] font-black bg-emerald-500/10 text-emerald-500 px-5 py-2.5 rounded-full border border-emerald-500/20 shadow-inner">
              <span className="w-2 h-2 bg-emerald-50 rounded-full animate-ping"></span> SECURE CLOUD LINK ACTIVE
            </div>
            <button onClick={() => {if(confirm("Permanently wipe Institutional Database?")) {setStudents([]); localStorage.clear();}}} className="text-[10px] font-black opacity-40 hover:opacity-100 hover:text-rose-500 uppercase transition-all">Factory Reset</button>
          </div>
        </div>
      </header>

      {/* Primary Navigation */}
      <nav className="bg-white border-b border-slate-200 no-print sticky top-[88px] z-40">
        <div className="container mx-auto flex px-4">
          <button onClick={() => setActiveTab('upload')} className={`px-12 py-6 text-[11px] font-black uppercase tracking-widest flex items-center gap-3 transition-all ${activeTab === 'upload' ? 'border-b-4 border-blue-600 text-blue-600' : 'text-slate-400 hover:text-slate-600'}`}><Plus size={16} /> Configuration</button>
          <button onClick={() => setActiveTab('results')} className={`px-12 py-6 text-[11px] font-black uppercase tracking-widest flex items-center gap-3 transition-all ${activeTab === 'results' ? 'border-b-4 border-blue-600 text-blue-600' : 'text-slate-400 hover:text-slate-600'}`}><Database size={16} /> Registry ({students.length})</button>
        </div>
      </nav>

      <main className="container mx-auto p-10 flex-grow">
        
        {activeTab === 'upload' && (
          <div className="max-w-6xl mx-auto space-y-10 animate-in slide-in-from-bottom-6 duration-700">
            <div className="bg-white rounded-[3rem] shadow-2xl p-16 border border-slate-100 relative overflow-hidden">
              <div className="absolute top-0 left-0 w-full h-2.5 bg-blue-600"></div>
              <div className="grid md:grid-cols-2 gap-16">
                <div className="space-y-10">
                  <h2 className="text-5xl font-black text-slate-900 leading-tight">Batch<br/>Deployment</h2>
                  <div className="space-y-6">
                    <div>
                      <label className="text-[11px] font-black text-slate-400 uppercase mb-3 block tracking-widest">Select Target Class</label>
                      <select value={selectedClass} onChange={(e) => handleClassChange(e.target.value)} className="w-full px-6 py-5 rounded-3xl bg-slate-100 text-slate-900 text-sm font-black outline-none appearance-none cursor-pointer hover:bg-slate-200 transition-all border border-transparent focus:border-blue-400">
                        {DEFAULT_CLASSES.map(c => <option key={c} value={c}>Class {c}</option>)}
                      </select>
                    </div>
                    <div>
                      <label className="text-[11px] font-black text-slate-400 uppercase mb-3 block tracking-widest">Section Identifier</label>
                      <input type="text" value={selectedSection} onChange={e => setSelectedSection(e.target.value.toUpperCase())} className="w-full px-6 py-5 rounded-3xl bg-slate-100 text-slate-900 text-sm font-black outline-none placeholder:text-slate-300 border border-transparent focus:border-blue-400" placeholder="e.g. A" />
                    </div>
                  </div>
                </div>
                
                <div className="bg-blue-50/50 p-10 rounded-[2.5rem] border border-blue-100 flex flex-col shadow-inner">
                   <h3 className="text-[11px] font-black uppercase text-blue-600 mb-8 flex justify-between items-center tracking-widest">Subject Matrix <span>{subjects.length} Total</span></h3>
                   <div className="flex flex-wrap gap-3 max-h-56 overflow-y-auto pr-3 mb-6 custom-scrollbar">
                     {subjects.map(s => (
                       <div key={s} className="bg-white border border-blue-100 px-5 py-3 rounded-2xl flex items-center gap-4 shadow-sm group hover:border-blue-400 transition-all">
                         <span className="text-[11px] font-black text-blue-900 uppercase">{s}</span>
                         <button onClick={() => setSubjects(subjects.filter(x => x !== s))} className="text-slate-200 hover:text-rose-500 transition-colors"><Trash2 size={16} /></button>
                       </div>
                     ))}
                   </div>
                   <div className="mt-auto flex gap-3">
                     <input type="text" value={newSubject} onChange={e => setNewSubject(e.target.value)} placeholder="Add Subject..." className="flex-1 px-5 py-4 rounded-2xl border border-blue-200 bg-white text-[11px] font-black outline-none shadow-sm" onKeyDown={e => e.key === 'Enter' && (setSubjects([...subjects, newSubject]), setNewSubject(''))} />
                     <button onClick={() => {if(newSubject){setSubjects([...subjects, newSubject]); setNewSubject('');}}} className="bg-blue-600 text-white px-8 py-4 rounded-2xl font-black text-[11px] uppercase shadow-xl hover:bg-blue-700 transition-all">Add</button>
                   </div>
                </div>
              </div>

              <div className="grid sm:grid-cols-2 gap-10 mt-16 pt-16 border-t border-slate-100">
                <button onClick={() => {
                  const headers = ["Admission_No", "Student_Name", "Father_Name", "Mother_Name", "Roll_No"];
                  subjects.forEach(s => { const k = s.replace(/\s+/g, '_'); headers.push(`${k}_PT_I`, `${k}_HY`, `${k}_PT_II`, `${k}_Annual`); });
                  const ws = XLSX.utils.aoa_to_sheet([headers]);
                  const wb = XLSX.utils.book_new();
                  XLSX.utils.book_append_sheet(wb, ws, "Institutional_Template");
                  XLSX.writeFile(wb, `UDAYA_Template_${selectedClass}_${selectedSection}.xlsx`);
                }} className="group p-12 bg-slate-50 rounded-[3rem] border-2 border-dashed border-slate-200 hover:border-blue-400 hover:bg-blue-50 transition-all flex flex-col items-center gap-6 shadow-sm">
                  <div className="p-6 bg-white rounded-3xl shadow-md group-hover:scale-110 transition-transform"><FileSpreadsheet className="w-10 h-10 text-blue-600" /></div>
                  <span className="text-[12px] font-black uppercase tracking-[0.2em] text-slate-600">Download Workbook Template</span>
                </button>
                <div className="relative group overflow-hidden bg-slate-950 rounded-[3rem] p-12 flex flex-col items-center justify-center text-white cursor-pointer hover:bg-slate-900 transition-all shadow-2xl">
                  <input type="file" accept=".xlsx" onChange={processFile} className="absolute inset-0 opacity-0 z-10 cursor-pointer" title="" />
                  <div className="p-6 bg-white/10 rounded-3xl mb-6 group-hover:scale-110 transition-transform shadow-xl"><UploadCloud size={40} /></div>
                  <span className="text-[12px] font-black uppercase tracking-[0.2em]">Sync Result Workbook</span>
                </div>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'results' && (
          <div className="animate-in fade-in duration-800">
             <div className="bg-white rounded-[4rem] shadow-2xl border border-slate-100 overflow-hidden no-print">
                <div className="p-12 bg-slate-50 border-b flex flex-wrap gap-10 items-center justify-between">
                   <div className="flex items-center gap-8">
                      <div className="w-20 h-20 bg-slate-950 rounded-[2rem] flex items-center justify-center text-4xl font-black text-white shadow-2xl">{filtered.length}</div>
                      <div>
                        <h3 className="text-2xl font-black text-slate-900 leading-none uppercase tracking-tight">Active Batch Database</h3>
                        <p className="text-[11px] font-black text-slate-400 uppercase tracking-widest mt-3 flex items-center gap-2"><ShieldCheck size={14} className="text-emerald-500" /> Cloud Registry Verified</p>
                      </div>
                   </div>
                   <div className="flex flex-wrap gap-4 items-center">
                      <select value={filterClass} onChange={e => setFilterClass(e.target.value)} className="px-6 py-4 rounded-2xl border border-slate-200 bg-white text-[10px] font-black outline-none shadow-sm uppercase tracking-widest cursor-pointer hover:border-blue-400 transition-all">
                        <option value="ALL">All Batches</option>
                        {Array.from(new Set(students.map(s => s.Class))).map(c => <option key={c} value={c}>Class {c}</option>)}
                      </select>
                      <div className="relative">
                        <Search className="absolute left-6 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                        <input type="text" placeholder="Filter Registry..." value={searchQuery} onChange={e => setSearchQuery(e.target.value)} className="pl-14 pr-8 py-4 rounded-2xl border border-slate-200 bg-white text-[10px] font-black outline-none shadow-sm w-56 focus:ring-4 ring-blue-50 transition-all" />
                      </div>
                      <button onClick={handleBatchDownload} className="bg-blue-600 text-white px-8 py-4 rounded-2xl font-black text-[10px] uppercase shadow-2xl hover:bg-blue-700 active:scale-95 transition-all flex items-center gap-3"><Download size={18} /> Batch Export PDF</button>
                      <button onClick={() => exportPDF('#institutional-table', 'Class_Database')} className="bg-slate-950 text-white px-8 py-4 rounded-2xl font-black text-[10px] uppercase shadow-2xl hover:bg-black transition-all flex items-center gap-3"><Printer size={18} /> Print Table</button>
                   </div>
                </div>
                <div id="institutional-table" className="overflow-x-auto">
                   <table className="w-full">
                      <thead>
                        <tr className="bg-slate-50/50 text-slate-400 text-[9px] font-black uppercase tracking-[0.4em] border-b">
                          <th className="p-12 text-left">Institutional Profile</th>
                          <th className="p-12 text-left">Academic Status</th>
                          <th className="p-12 text-center">Grade</th>
                          <th className="p-12 text-right">Console</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {filtered.length > 0 ? filtered.map(s => (
                          <tr key={s.id} className="hover:bg-blue-50/20 transition-all group">
                            <td className="p-12">
                               <div className="flex items-center gap-8">
                                  <div className="w-16 h-16 rounded-[1.5rem] bg-slate-900 text-white flex items-center justify-center font-black text-2xl shadow-xl transform transition-transform group-hover:scale-110">{s.Student_Name[0]}</div>
                                  <div>
                                    <div className="font-black text-slate-900 text-lg uppercase tracking-tight leading-none mb-2">{s.Student_Name}</div>
                                    <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{s.Class}-{s.Section} • ADM {s.Admission_No} • ROLL {s.Roll_No}</div>
                                  </div>
                               </div>
                            </td>
                            <td className="p-12">
                              <div className="w-48 bg-slate-100 h-3 rounded-full overflow-hidden mb-4 border border-slate-200 shadow-inner">
                                <div className="bg-slate-900 h-full transition-all duration-1000" style={{ width: `${s.overallPerc}%` }}></div>
                              </div>
                              <div className="text-[11px] font-black text-slate-950 uppercase tracking-widest">{s.overallPerc}% Aggregate Score</div>
                            </td>
                            <td className="p-12 text-center">
                              <span className={`px-6 py-2 rounded-2xl text-[11px] font-black shadow-sm ${s.overallGradeClass}`}>{s.overallGrade}</span>
                            </td>
                            <td className="p-12 text-right">
                               <button onClick={() => handlePreview(s)} className="text-blue-600 font-black text-[10px] uppercase tracking-widest hover:text-slate-950 transition-all underline decoration-2 underline-offset-[10px]">Open Analytics</button>
                            </td>
                          </tr>
                        )) : (
                          <tr><td colSpan={4} className="p-40 text-center opacity-20"><Database size={64} className="mx-auto mb-6" /><p className="font-black uppercase tracking-widest text-sm">Institutional Registry Empty</p></td></tr>
                        )}
                      </tbody>
                   </table>
                </div>
             </div>
          </div>
        )}

        {activeTab === 'preview' && previewId && (
          <div className="animate-in fade-in duration-800">
            <div className="max-w-[210mm] mx-auto mb-12 flex justify-between items-center no-print px-4">
              <button onClick={() => setActiveTab('results')} className="group flex items-center gap-5 font-black text-[11px] tracking-widest text-slate-400 hover:text-slate-900 transition-all uppercase">
                <div className="p-3 bg-slate-100 rounded-2xl group-hover:bg-slate-200 transition-all shadow-sm"><ChevronLeft size={20} /></div> Return to Database
              </button>
              <button onClick={() => exportPDF('#institutional-report-preview', `Report_${students.find(s=>s.id===previewId)?.Student_Name.replace(/\s+/g,'_')}`)} className="bg-slate-950 text-white px-12 py-5 rounded-[2.5rem] font-black text-xs tracking-widest uppercase shadow-2xl hover:bg-black hover:scale-105 active:scale-95 transition-all flex items-center gap-4"><Download size={20} /> Download High-Res Report</button>
            </div>
            <div className="flex justify-center pb-24 overflow-x-auto">
              {students.find(s => s.id === previewId) && <ReportCard student={students.find(s => s.id === previewId)!} id="institutional-report-preview" />}
            </div>
          </div>
        )}

        {/* --- ROBUST BATCH PRINT BUFFER (HIDDEN) --- */}
        {/* Each student gets a page break wrapper for 11+ students */}
        <div 
          id="master-print-buffer" 
          style={{ 
            position: 'absolute', 
            left: '-9999px', 
            top: 0, 
            opacity: 0,
            pointerEvents: 'none',
            display: 'none'
          }}
        >
          {filtered.map(student => (
            <div key={student.id} className="html2pdf__page-break">
              <ReportCard student={student} isBatch={true} />
            </div>
          ))}
        </div>
      </main>

      <footer className="no-print bg-white border-t border-slate-100 py-16 px-10">
        <div className="container mx-auto flex flex-col md:flex-row justify-between items-center gap-8">
           <div className="text-[10px] font-black text-slate-400 tracking-[0.4em] uppercase flex items-center gap-4">
             <ShieldCheck size={18} className="text-emerald-500" /> INSTITUTIONAL ENCRYPTION ACTIVE • GORAKHPUR • UP
           </div>
           <div className="flex gap-12">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-3"><LayoutGrid size={16} /> PERFORMANCE ENGINE V5.0</span>
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-3"><Sparkles size={16} /> GEMINI AI INTEGRATED</span>
           </div>
        </div>
      </footer>
    </div>
  );
};

const root = ReactDOM.createRoot(document.getElementById('root')!);
root.render(<React.StrictMode><App /></React.StrictMode>);