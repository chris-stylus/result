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
  ShieldCheck,
  Award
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

// --- CORE TYPES ---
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

// --- CONFIGURATION & CONSTANTS ---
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

// --- AI SERVICE LAYER ---
const aiClient = new GoogleGenAI({ apiKey: process.env.API_KEY || "" });

const fetchAIRemark = async (student: Student, type: 'teacher' | 'ai'): Promise<string> => {
  const model = 'gemini-3-flash-preview';
  const prompt = type === 'teacher' 
    ? `Generate one inspiring appraisal for student ${student.Student_Name} (Aggregate: ${student.overallPerc}%). Strictly under 15 words.`
    : `Data-driven positive insight for student ${student.Student_Name} (Score: ${student.overallPerc}%). Strictly under 15 words.`;

  try {
    const response = await aiClient.models.generateContent({
      model: model,
      contents: [{ parts: [{ text: prompt }] }],
    });
    return response.text?.trim() || "Maintains a consistently positive approach to learning.";
  } catch (error) {
    return "Consistently demonstrates commitment to academic excellence.";
  }
};

// --- REPORT CARD UI ---
const ReportCardView: React.FC<{ student: Student; id?: string; isPrint?: boolean }> = ({ student, id, isPrint }) => {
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
      className={`report-page bg-white mx-auto relative flex flex-col p-[15mm] ${isPrint ? 'page-break' : 'shadow-2xl mb-10'}`} 
      style={{ 
        width: '210mm', 
        height: '297mm', 
        boxSizing: 'border-box',
        pageBreakAfter: 'always',
        overflow: 'hidden'
      }}
    >
      {/* Header */}
      <div className="text-center border-b-4 border-slate-900 pb-4 mb-6">
        <h1 className="text-4xl font-black text-slate-900 uppercase tracking-tight">{SCHOOL_INFO.name}</h1>
        <p className="text-[11px] font-bold text-slate-600 uppercase tracking-[0.2em]">{SCHOOL_INFO.affiliation}</p>
        <p className="text-[9px] text-slate-500 font-medium uppercase mt-1">{SCHOOL_INFO.address}</p>
        <div className="mt-4 inline-block bg-slate-900 text-white px-10 py-2 rounded-full font-black text-[10px] tracking-widest uppercase">
          {SCHOOL_INFO.session}
        </div>
      </div>

      {/* Info */}
      <div className="grid grid-cols-2 gap-x-12 gap-y-3 bg-slate-50 p-6 rounded-3xl border border-slate-200 text-[11px] font-semibold mb-8">
        <div className="flex justify-between border-b border-slate-200 pb-1">NAME: <span className="font-black text-slate-900 uppercase">{student.Student_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">ADM NO: <span className="font-black text-slate-700">{student.Admission_No}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">FATHER: <span className="font-black text-slate-700 uppercase">{student.Father_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">MOTHER: <span className="font-black text-slate-700 uppercase">{student.Mother_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">CLASS: <span className="font-black text-slate-700 uppercase">{student.Class} - {student.Section}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">ROLL: <span className="font-black text-slate-700">{student.Roll_No}</span></div>
      </div>

      {/* Table */}
      <div className="mb-8 flex-grow">
        <h3 className="text-[10px] font-black text-slate-900 mb-3 border-l-4 border-slate-900 pl-3 uppercase">I. Scholastic Achievement</h3>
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
                <td className="border border-slate-300 p-2.5 font-bold bg-slate-50 uppercase">{row.name}</td>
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

      {/* Analytics */}
      <div className="grid grid-cols-2 gap-8 mb-8 h-[55mm]">
        <div className="space-y-4">
          <table className="w-full border border-slate-300 text-[10px] leading-tight">
            <tbody>
              <tr className="border-b"><td className="p-2.5 bg-slate-50 uppercase font-bold">Art & Craft</td><td className="p-2.5 text-center font-black">{student.Art_Craft_Grade || 'A'}</td></tr>
              <tr className="border-b"><td className="p-2.5 bg-slate-50 uppercase font-bold">Health & Edu</td><td className="p-2.5 text-center font-black">{student.Sports_Grade || 'A'}</td></tr>
              <tr className="border-b"><td className="p-2.5 bg-slate-50 uppercase font-bold">Discipline</td><td className="p-2.5 text-center font-black">{student.Discipline_Grade || 'A'}</td></tr>
            </tbody>
          </table>
          <div className="p-4 bg-indigo-50 border border-indigo-100 rounded-2xl relative overflow-hidden">
             <Sparkles size={24} className="absolute -top-1 -right-1 opacity-10 text-indigo-900" />
             <h4 className="text-[8px] font-black uppercase text-indigo-600 mb-1 flex items-center gap-1"><Award size={10} /> AI Analysis</h4>
             <p className="text-[10px] font-bold text-indigo-900 italic leading-snug">"{student.aiIntelligenceRemark || 'Calculated performance shows strong academic potential.'}"</p>
          </div>
        </div>
        <div className="bg-white border border-slate-100 rounded-[2rem] p-5 flex flex-col">
          <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest text-center mb-3">Performance Analytics</p>
          <div className="flex-1">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={chartData}>
                <XAxis dataKey="name" tick={{ fontSize: 7, fontWeight: 'bold' }} axisLine={false} tickLine={false} />
                <YAxis hide domain={[0, 100]} />
                <Bar dataKey="score" radius={[4, 4, 0, 0]} barSize={15}>
                  {chartData.map((e, i) => <Cell key={i} fill="#0f172a" />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      {/* Stats Footer */}
      <div className="grid grid-cols-3 gap-6 mb-8">
        <div className="bg-slate-900 text-white p-4 rounded-3xl text-center shadow-xl">
          <p className="text-[8px] uppercase mb-1 font-black opacity-60">AGGREGATE</p>
          <p className="text-3xl font-black">{student.overallPerc}%</p>
        </div>
        <div className="bg-white border-2 border-slate-100 p-4 rounded-3xl text-center">
          <p className="text-[8px] uppercase mb-1 text-slate-400 font-black">GRADE</p>
          <p className="text-3xl font-black text-slate-900">{student.overallGrade}</p>
        </div>
        <div className={`p-4 rounded-3xl border-2 text-center ${student.status === 'PASSED' ? 'bg-emerald-50 border-emerald-100' : 'bg-rose-50 border-rose-100'}`}>
          <p className="text-[8px] uppercase mb-1 opacity-60 font-black">PROMOTION</p>
          <p className={`text-xl font-black ${student.status === 'PASSED' ? 'text-emerald-700' : 'text-rose-700'}`}>{student.status}</p>
        </div>
      </div>

      <div className="mb-10 px-6 py-4 bg-slate-50 border border-slate-200 rounded-3xl text-[11px] font-semibold text-slate-700 italic">
        "{student.teacherAppraisal || 'Consistently demonstrates commitment to academic excellence and institutional discipline.'}"
      </div>

      <div className="mt-auto flex justify-between items-end pb-4 px-4">
        <div className="text-center w-40"><div className="w-full h-px bg-slate-900 mb-2"></div><p className="text-[10px] font-black uppercase tracking-widest">Class Teacher</p></div>
        <div className="text-center w-40"><div className="w-full h-px bg-slate-900 mb-2"></div><p className="text-[10px] font-black uppercase tracking-widest">Parent</p></div>
        <div className="text-center w-40"><div className="w-full h-px bg-slate-900 mb-2"></div><p className="text-[10px] font-black uppercase tracking-widest">Principal</p></div>
      </div>
    </div>
  );
};

// --- MAIN APPLICATION ---
const App: React.FC = () => {
  const [activeTab, setActiveTab] = useState<'upload' | 'results' | 'preview'>('upload');
  const [students, setStudents] = useState<Student[]>([]);
  const [selectedClass, setSelectedClass] = useState('I');
  const [selectedSection, setSelectedSection] = useState('A');
  const [subjects, setSubjects] = useState<string[]>(CLASS_BASE_SUBJECTS['I'] || []);
  const [newSubject, setNewSubject] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [filterClass, setFilterClass] = useState('ALL');
  const [loading, setLoading] = useState(false);
  const [loadingMsg, setLoadingMsg] = useState('');
  const [previewId, setPreviewId] = useState<string | null>(null);

  useEffect(() => {
    const saved = localStorage.getItem('udaya_v6_final');
    if (saved) setStudents(JSON.parse(saved));
  }, []);

  useEffect(() => {
    if (students.length > 0) localStorage.setItem('udaya_v6_final', JSON.stringify(students));
  }, [students]);

  const processFile = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setLoadingMsg('Initializing Institutional Logic...');
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target?.result, { type: 'binary' });
        const data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]) as any[];
        const newBatch: Student[] = data.map((row, idx) => {
          const res: SubjectResult[] = subjects.map(s => {
            const k = s.replace(/\s+/g, '_');
            const m = { pt1: Number(row[`${k}_PT_I`]||0), hy: Number(row[`${k}_HY`]||0), pt2: Number(row[`${k}_PT_II`]||0), an: Number(row[`${k}_Annual`]||0) };
            const total = m.pt1 + m.hy + m.pt2 + m.an;
            const perc = (total/200)*100;
            const gi = getGradeInfo(perc);
            return { name: s, ...m, total, perc: Number(perc.toFixed(1)), grade: gi.l, gradeClass: gi.c };
          });
          const grand = res.reduce((a, b) => a + b.total, 0);
          const overall = Number(((grand / (subjects.length * 200)) * 100).toFixed(1));
          return {
            id: `std-${Date.now()}-${idx}`,
            Student_Name: row['Student_Name'] || `Student ${idx + 1}`,
            Admission_No: String(row['Admission_No'] || idx),
            Roll_No: String(row['Roll_No'] || idx),
            Father_Name: row['Father_Name'] || '-', Mother_Name: row['Mother_Name'] || '-',
            Class: selectedClass, Section: selectedSection.toUpperCase(),
            results: res, overallPerc: overall, overallGrade: getGradeInfo(overall).l,
            overallGradeClass: getGradeInfo(overall).c, status: overall >= 33 ? 'PASSED' : 'PROMOTED WITH CARE',
            Art_Craft_Grade: row['Art_Craft_Grade'] || 'A', Sports_Grade: row['Sports_Grade'] || 'A', Discipline_Grade: row['Discipline_Grade'] || 'A'
          };
        });
        setStudents(prev => [...prev.filter(s => s.Class !== selectedClass || s.Section !== selectedSection.toUpperCase()), ...newBatch]);
        setLoadingMsg('Batch successfully synchronized.');
        setTimeout(() => { setActiveTab('results'); setLoading(false); }, 1000);
      } catch (err) { setLoading(false); alert("Sheet processing failed."); }
    };
    reader.readAsBinaryString(file);
  };

  const handleBatchDownload = async () => {
    const filteredBatch = students.filter(s => filterClass === 'ALL' || s.Class === filterClass);
    if (filteredBatch.length === 0) return;

    setLoading(true);
    setLoadingMsg(`AI Pre-Processing: ${filteredBatch.length} Students...`);

    // Ensure AI remarks are generated first
    const updatedList = [...students];
    for (let i = 0; i < filteredBatch.length; i++) {
      const s = filteredBatch[i];
      if (!s.aiIntelligenceRemark) {
        setLoadingMsg(`AI Analysis: ${s.Student_Name} (${i+1}/${filteredBatch.length})`);
        const [ai, tea] = await Promise.all([fetchAIRemark(s, 'ai'), fetchAIRemark(s, 'teacher')]);
        const idx = updatedList.findIndex(st => st.id === s.id);
        if (idx !== -1) updatedList[idx] = { ...updatedList[idx], aiIntelligenceRemark: ai, teacherAppraisal: tea };
      }
    }
    setStudents(updatedList);
    setLoadingMsg('Rendering Visual Buffer...');

    // FORCE VISIBLE RENDER FOR CAPTURE
    const buffer = document.getElementById('print-buffer');
    if (buffer) {
      buffer.style.display = 'block';
      buffer.style.opacity = '1';
      buffer.style.position = 'fixed';
      buffer.style.top = '0';
      buffer.style.left = '0';
      buffer.style.zIndex = '99999';
    }

    setTimeout(async () => {
      setLoadingMsg('Generating High-Res PDF Portfolio...');
      try {
        // @ts-ignore
        await html2pdf().set({
          margin: 0,
          filename: `Batch_Results_${Date.now()}.pdf`,
          image: { type: 'jpeg', quality: 0.98 },
          html2canvas: { scale: 2, useCORS: true, logging: false, windowWidth: 1200 },
          jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' },
          pagebreak: { mode: 'css' }
        }).from(buffer).save();
      } finally {
        if (buffer) buffer.style.display = 'none';
        setLoading(false);
      }
    }, 1500);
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
          <div className="w-16 h-16 border-4 border-slate-200 border-t-blue-600 rounded-full animate-spin mb-6"></div>
          <p className="text-slate-900 font-black text-[10px] uppercase tracking-[0.4em] animate-pulse px-6 text-center">{loadingMsg}</p>
        </div>
      )}

      {/* Header */}
      <header className="bg-slate-950 text-white p-6 shadow-2xl no-print z-50 sticky top-0 border-b border-white/5">
        <div className="container mx-auto flex justify-between items-center px-4">
          <div className="flex items-center gap-5">
            <div className="p-3 bg-blue-600 rounded-2xl shadow-lg"><GraduationCap size={28} /></div>
            <div>
              <h1 className="text-2xl font-black tracking-tighter uppercase leading-none">UDAYA <span className="text-blue-500">SMART</span></h1>
              <p className="text-[10px] font-bold text-slate-500 tracking-[0.2em] uppercase mt-1">Institutional Cloud Engine</p>
            </div>
          </div>
          <div className="flex items-center gap-4">
            <div className="hidden md:flex items-center gap-2 text-[10px] font-black bg-emerald-500/10 text-emerald-500 px-4 py-2 rounded-full border border-emerald-500/20">
              <span className="w-1.5 h-1.5 bg-emerald-500 rounded-full animate-pulse"></span> SECURE SYNC ON
            </div>
          </div>
        </div>
      </header>

      {/* Navigation */}
      <nav className="bg-white border-b border-slate-200 no-print sticky top-[88px] z-40">
        <div className="container mx-auto flex px-4">
          <button onClick={() => setActiveTab('upload')} className={`px-10 py-5 text-[11px] font-black uppercase tracking-widest flex items-center gap-2 transition-all ${activeTab === 'upload' ? 'border-b-4 border-blue-600 text-blue-600' : 'text-slate-400'}`}><Plus size={16} /> Configure</button>
          <button onClick={() => setActiveTab('results')} className={`px-10 py-5 text-[11px] font-black uppercase tracking-widest flex items-center gap-2 transition-all ${activeTab === 'results' ? 'border-b-4 border-blue-600 text-blue-600' : 'text-slate-400'}`}><Database size={16} /> Registry ({students.length})</button>
        </div>
      </nav>

      <main className="container mx-auto p-8 flex-grow">
        {activeTab === 'upload' && (
          <div className="max-w-5xl mx-auto space-y-10 animate-in slide-in-from-bottom-8 duration-700">
            <div className="bg-white rounded-[3rem] shadow-xl p-16 border border-slate-100 relative overflow-hidden">
              <div className="absolute top-0 left-0 w-full h-2 bg-blue-600"></div>
              <div className="grid md:grid-cols-2 gap-16">
                <div className="space-y-10">
                  <h2 className="text-5xl font-black text-slate-900 leading-none">Result<br/>Deployment</h2>
                  <div className="space-y-6">
                    <div>
                      <label className="text-[11px] font-black text-slate-400 uppercase mb-3 block tracking-widest">Target Class</label>
                      <select value={selectedClass} onChange={(e) => {setSelectedClass(e.target.value); setSubjects(CLASS_BASE_SUBJECTS[e.target.value] || ["English", "Hindi", "Maths"]);}} className="w-full px-6 py-5 rounded-3xl bg-slate-100 text-slate-900 text-sm font-black outline-none appearance-none hover:bg-slate-200 transition-all border border-transparent focus:border-blue-500">
                        {DEFAULT_CLASSES.map(c => <option key={c} value={c}>Class {c}</option>)}
                      </select>
                    </div>
                    <div>
                      <label className="text-[11px] font-black text-slate-400 uppercase mb-3 block tracking-widest">Section Identifier</label>
                      <input type="text" value={selectedSection} onChange={e => setSelectedSection(e.target.value.toUpperCase())} className="w-full px-6 py-5 rounded-3xl bg-slate-100 text-slate-900 text-sm font-black outline-none border border-transparent focus:border-blue-500 placeholder:text-slate-300" placeholder="e.g. A" />
                    </div>
                  </div>
                </div>
                <div className="bg-blue-50/50 p-10 rounded-[3rem] border border-blue-100 flex flex-col">
                   <h3 className="text-[11px] font-black uppercase text-blue-600 mb-8 flex justify-between tracking-widest">Subject Matrix <span>{subjects.length} Found</span></h3>
                   <div className="flex flex-wrap gap-3 max-h-56 overflow-y-auto pr-3 mb-6 custom-scrollbar">
                     {subjects.map(s => (
                       <div key={s} className="bg-white border border-blue-100 px-5 py-3 rounded-2xl flex items-center gap-4 shadow-sm group hover:border-blue-400 transition-all">
                         <span className="text-[11px] font-black text-blue-900 uppercase">{s}</span>
                         <button onClick={() => setSubjects(subjects.filter(x => x !== s))} className="text-slate-200 hover:text-rose-500"><Trash2 size={16} /></button>
                       </div>
                     ))}
                   </div>
                   <div className="mt-auto flex gap-3">
                     <input type="text" value={newSubject} onChange={e => setNewSubject(e.target.value)} placeholder="Subject..." className="flex-1 px-5 py-4 rounded-2xl border border-blue-200 bg-white text-[11px] font-black outline-none shadow-sm" onKeyDown={e => e.key === 'Enter' && (setSubjects([...subjects, newSubject]), setNewSubject(''))} />
                     <button onClick={() => {if(newSubject){setSubjects([...subjects, newSubject]); setNewSubject('');}}} className="bg-blue-600 text-white px-8 py-4 rounded-2xl font-black text-[11px] uppercase shadow-lg hover:bg-blue-700 transition-all">Add</button>
                   </div>
                </div>
              </div>
              <div className="grid sm:grid-cols-2 gap-8 mt-16 pt-16 border-t border-slate-100">
                <button onClick={() => {
                  const headers = ["Admission_No", "Student_Name", "Father_Name", "Mother_Name", "Roll_No"];
                  subjects.forEach(s => { const k = s.replace(/\s+/g, '_'); headers.push(`${k}_PT_I`, `${k}_HY`, `${k}_PT_II`, `${k}_Annual`); });
                  XLSX.writeFile(XLSX.utils.book_append_sheet(XLSX.utils.book_new(), XLSX.utils.aoa_to_sheet([headers]), "Sheet1"), `UDAYA_Template_${selectedClass}_${selectedSection}.xlsx`);
                }} className="group p-12 bg-slate-50 rounded-[3rem] border-2 border-dashed border-slate-200 hover:border-blue-400 hover:bg-blue-50 transition-all flex flex-col items-center gap-4">
                  <div className="p-5 bg-white rounded-3xl shadow-md group-hover:scale-110 transition-transform"><FileSpreadsheet className="w-10 h-10 text-blue-600" /></div>
                  <span className="text-[12px] font-black uppercase tracking-[0.2em] text-slate-600">Download Template</span>
                </button>
                <div className="relative group overflow-hidden bg-slate-950 rounded-[3rem] p-12 flex flex-col items-center justify-center text-white cursor-pointer hover:bg-slate-900 transition-all shadow-2xl">
                  <input type="file" accept=".xlsx" onChange={processFile} className="absolute inset-0 opacity-0 z-10 cursor-pointer" />
                  <div className="p-5 bg-white/10 rounded-3xl mb-6 group-hover:scale-110 transition-transform shadow-xl"><UploadCloud size={44} /></div>
                  <span className="text-[12px] font-black uppercase tracking-[0.2em]">Sync Batch Workbook</span>
                </div>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'results' && (
          <div className="animate-in fade-in duration-700">
             <div className="bg-white rounded-[4rem] shadow-2xl border border-slate-100 overflow-hidden no-print">
                <div className="p-12 bg-slate-50 border-b flex flex-wrap gap-8 items-center justify-between">
                   <div className="flex items-center gap-8">
                      <div className="w-20 h-20 bg-slate-950 rounded-[2rem] flex items-center justify-center text-4xl font-black text-white shadow-2xl">{filtered.length}</div>
                      <div>
                        <h3 className="text-2xl font-black text-slate-900 leading-none uppercase">Institutional Registry</h3>
                        <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mt-3 flex items-center gap-2"><ShieldCheck size={14} className="text-emerald-500" /> Active Registry Verified</p>
                      </div>
                   </div>
                   <div className="flex flex-wrap gap-4 items-center">
                      <select value={filterClass} onChange={e => setFilterClass(e.target.value)} className="px-6 py-4 rounded-2xl border border-slate-200 bg-white text-[9px] font-black uppercase tracking-widest cursor-pointer hover:border-blue-500 transition-all">
                        <option value="ALL">All Batches</option>
                        {Array.from(new Set(students.map(s => s.Class))).map(c => <option key={c} value={c}>Class {c}</option>)}
                      </select>
                      <div className="relative">
                        <Search className="absolute left-6 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                        <input type="text" placeholder="Filter Registry..." value={searchQuery} onChange={e => setSearchQuery(e.target.value)} className="pl-14 pr-8 py-4 rounded-2xl border border-slate-200 bg-white text-[9px] font-black outline-none shadow-sm w-48 focus:ring-4 ring-blue-50 transition-all" />
                      </div>
                      <button onClick={handleBatchDownload} className="bg-blue-600 text-white px-8 py-4 rounded-2xl font-black text-[10px] uppercase shadow-2xl hover:bg-blue-700 transition-all flex items-center gap-3"><Download size={18} /> Batch PDF Download</button>
                   </div>
                </div>
                <div className="overflow-x-auto">
                   <table className="w-full">
                      <thead>
                        <tr className="bg-slate-50 text-slate-400 text-[9px] font-black uppercase tracking-[0.4em] border-b">
                          <th className="p-12 text-left">Profile</th>
                          <th className="p-12 text-left">Academic Status</th>
                          <th className="p-12 text-center">Grade</th>
                          <th className="p-12 text-right">Action</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {filtered.length > 0 ? filtered.map(s => (
                          <tr key={s.id} className="hover:bg-blue-50/20 transition-all group">
                            <td className="p-12">
                               <div className="flex items-center gap-8">
                                  <div className="w-14 h-14 rounded-2xl bg-slate-900 text-white flex items-center justify-center font-black text-2xl shadow-xl">{s.Student_Name[0]}</div>
                                  <div>
                                    <div className="font-black text-slate-900 text-lg uppercase leading-none mb-1">{s.Student_Name}</div>
                                    <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{s.Class}-{s.Section} • ADM {s.Admission_No}</div>
                                  </div>
                               </div>
                            </td>
                            <td className="p-12">
                              <div className="w-48 bg-slate-100 h-3 rounded-full overflow-hidden mb-4 border border-slate-200">
                                <div className="bg-slate-900 h-full" style={{ width: `${s.overallPerc}%` }}></div>
                              </div>
                              <div className="text-[11px] font-black text-slate-950 uppercase tracking-widest">{s.overallPerc}% Aggregate</div>
                            </td>
                            <td className="p-12 text-center">
                              <span className={`px-6 py-2 rounded-2xl text-[11px] font-black shadow-sm ${s.overallGradeClass}`}>{s.overallGrade}</span>
                            </td>
                            <td className="p-12 text-right">
                               <button onClick={async () => {
                                 if(!s.aiIntelligenceRemark){
                                   setLoading(true); setLoadingMsg('Generating Profile Analytics...');
                                   const [ai, tea] = await Promise.all([fetchAIRemark(s, 'ai'), fetchAIRemark(s, 'teacher')]);
                                   setStudents(prev => prev.map(st => st.id === s.id ? {...st, aiIntelligenceRemark: ai, teacherAppraisal: tea} : st));
                                   setLoading(false);
                                 }
                                 setPreviewId(s.id); setActiveTab('preview');
                               }} className="text-blue-600 font-black text-[10px] uppercase tracking-widest hover:text-slate-950 transition-all underline decoration-2 underline-offset-8">Open Report</button>
                            </td>
                          </tr>
                        )) : (
                          <tr><td colSpan={4} className="p-40 text-center opacity-20"><Database size={64} className="mx-auto mb-6" /><p className="font-black uppercase tracking-widest text-sm">Registry Registry Empty</p></td></tr>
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
                <div className="p-3 bg-slate-100 rounded-2xl group-hover:bg-slate-200"><ChevronLeft size={20} /></div> Database
              </button>
              <button onClick={async () => {
                const el = document.getElementById('report-preview');
                if(!el) return;
                setLoading(true); setLoadingMsg('Generating High-Res PDF...');
                // @ts-ignore
                await html2pdf().set({ margin:0, filename:`Report_${students.find(s=>s.id===previewId)?.Student_Name}.pdf`, image:{type:'jpeg',quality:1.0}, html2canvas:{scale:2,useCORS:true}, jsPDF:{unit:'mm',format:'a4',orientation:'portrait'} }).from(el).save();
                setLoading(false);
              }} className="bg-slate-950 text-white px-12 py-5 rounded-[2.5rem] font-black text-xs uppercase shadow-2xl hover:scale-105 transition-all flex items-center gap-4"><Download size={20} /> Download PDF</button>
            </div>
            <div className="flex justify-center pb-24 overflow-x-auto">
              {students.find(s => s.id === previewId) && <ReportCardView student={students.find(s => s.id === previewId)!} id="report-preview" />}
            </div>
          </div>
        )}

        {/* PRINT BUFFER LAYER */}
        <div id="print-buffer" style={{ position: 'absolute', left: '-9999px', top: 0, opacity: 0, display: 'none', pointerEvents: 'none' }}>
           {filtered.map(s => <ReportCardView key={s.id} student={s} isPrint={true} />)}
        </div>
      </main>

      <footer className="no-print bg-white border-t border-slate-100 py-16 px-10">
        <div className="container mx-auto flex flex-col md:flex-row justify-between items-center gap-8">
           <div className="text-[10px] font-black text-slate-400 tracking-[0.4em] uppercase flex items-center gap-4">
             <ShieldCheck size={18} className="text-emerald-500" /> INSTITUTIONAL ENCRYPTION ACTIVE • UDAYA CLOUD
           </div>
           <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-12">
              <span>SYSTEM V6.1.2</span>
              <span>GEMINI AI PRO</span>
           </div>
        </div>
      </footer>
    </div>
  );
};

const root = ReactDOM.createRoot(document.getElementById('root')!);
root.render(<React.StrictMode><App /></React.StrictMode>);
