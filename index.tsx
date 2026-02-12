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
  Layers, 
  FileText, 
  ChevronLeft,
  GraduationCap,
  Database,
  Archive,
  Sparkles,
  Award,
  BookOpen,
  Printer,
  Download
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
  affiliation: "Affiliated to CBSE, New Delhi • School Code: 71321",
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
    console.error("Gemini API Error:", error);
    return type === 'teacher' ? "Maintains a positive and focused approach toward learning." : "Analytical data reflects steady performance trends.";
  }
};

// --- COMPONENTS ---

const ReportCard: React.FC<{ student: Student; id?: string }> = ({ student, id }) => {
  const chartData = useMemo(() => student.results.map(r => ({ name: r.name, score: r.perc })), [student.results]);
  const tableRows = useMemo(() => {
    const rows = [...student.results];
    while (rows.length < 8) {
      rows.push({ name: '', pt1: 0, hy: 0, pt2: 0, an: 0, total: 0, perc: 0, grade: '', gradeClass: '' });
    }
    return rows;
  }, [student.results]);

  return (
    <div id={id} className="bg-white mx-auto shadow-2xl relative overflow-hidden flex flex-col p-[12mm]" 
         style={{ width: '210mm', height: '297mm', minWidth: '210mm', minHeight: '297mm' }}>
      
      {/* Header */}
      <div className="text-center border-b-4 border-slate-900 pb-4 mb-4">
        <h1 className="text-4xl font-black text-slate-900 uppercase tracking-tight">{SCHOOL_INFO.name}</h1>
        <p className="text-[11px] font-bold text-slate-600 uppercase tracking-[0.2em]">{SCHOOL_INFO.affiliation}</p>
        <p className="text-[9px] text-slate-500 font-medium uppercase">{SCHOOL_INFO.address}</p>
        <div className="mt-3 inline-block bg-slate-900 text-white px-8 py-2 rounded-full font-black text-[10px] tracking-widest uppercase">
          {SCHOOL_INFO.session}
        </div>
      </div>

      {/* Student Profile */}
      <div className="grid grid-cols-2 gap-x-10 gap-y-2 bg-slate-50 p-6 rounded-2xl border border-slate-200 text-[11px] font-semibold mb-6">
        <div className="flex justify-between border-b border-slate-200 pb-1">STUDENT NAME: <span className="font-black text-slate-900 uppercase">{student.Student_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">ADMISSION NO: <span className="font-black text-slate-700">{student.Admission_No}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">FATHER'S NAME: <span className="font-black text-slate-700 uppercase">{student.Father_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">MOTHER'S NAME: <span className="font-black text-slate-700 uppercase">{student.Mother_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">CLASS & SECTION: <span className="font-black text-slate-700 uppercase">{student.Class} - {student.Section}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">ROLL NUMBER: <span className="font-black text-slate-700">{student.Roll_No}</span></div>
      </div>

      {/* Results Table */}
      <div className="mb-6">
        <h3 className="text-[10px] font-black text-slate-900 mb-2 border-l-4 border-slate-900 pl-3 uppercase">I. Scholastic Achievement</h3>
        <table className="w-full border-collapse border border-slate-400 text-[10px]">
          <thead>
            <tr className="bg-slate-900 text-white font-black uppercase text-[9px]">
              <th className="border border-slate-400 p-2 text-left">Subject</th>
              <th className="border border-slate-400 p-2">PT-I</th>
              <th className="border border-slate-400 p-2">HY</th>
              <th className="border border-slate-400 p-2">PT-II</th>
              <th className="border border-slate-400 p-2">Annual</th>
              <th className="border border-slate-400 p-2">Total</th>
              <th className="border border-slate-400 p-2">Grade</th>
            </tr>
          </thead>
          <tbody>
            {tableRows.map((row, idx) => (
              <tr key={idx} className="h-[9mm]">
                <td className="border border-slate-300 p-2 font-bold bg-slate-50 uppercase text-slate-700">{row.name}</td>
                <td className="border border-slate-300 p-2 text-center">{row.name ? row.pt1 : ''}</td>
                <td className="border border-slate-300 p-2 text-center">{row.name ? row.hy : ''}</td>
                <td className="border border-slate-300 p-2 text-center">{row.name ? row.pt2 : ''}</td>
                <td className="border border-slate-300 p-2 text-center">{row.name ? row.an : ''}</td>
                <td className="border border-slate-300 p-2 text-center font-black">{row.name ? row.total : ''}</td>
                <td className={`border border-slate-300 p-2 text-center font-black ${row.gradeClass}`}>{row.grade}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Mid Section: Co-Scholastic & Charts */}
      <div className="grid grid-cols-2 gap-8 mb-6 h-[50mm]">
        <div>
          <h3 className="text-[10px] font-black text-slate-900 mb-2 border-l-4 border-slate-900 pl-3 uppercase">II. Co-Scholastic Status</h3>
          <table className="w-full border border-slate-300 text-[10px] leading-tight mb-4">
            <tr className="border-b"><td className="p-2 bg-slate-50 uppercase font-bold">Art & Craft</td><td className="p-2 text-center font-black">{student.Art_Craft_Grade || 'A'}</td></tr>
            <tr className="border-b"><td className="p-2 bg-slate-50 uppercase font-bold">Health & Phys Edu</td><td className="p-2 text-center font-black">{student.Sports_Grade || 'A'}</td></tr>
            <tr className="border-b"><td className="p-2 bg-slate-50 uppercase font-bold">Discipline</td><td className="p-2 text-center font-black">{student.Discipline_Grade || 'A'}</td></tr>
          </table>
          
          <div className="p-4 bg-indigo-50 border border-indigo-100 rounded-xl relative overflow-hidden">
             <div className="absolute -top-1 -right-1 opacity-10"><Sparkles size={32} className="text-indigo-900" /></div>
             <h4 className="text-[8px] font-black uppercase text-indigo-600 mb-1 tracking-widest flex items-center gap-1">
               <GraduationCap size={10} /> AI Appraisal Insight
             </h4>
             <p className="text-[10px] font-bold text-indigo-900 italic leading-snug">
               "{student.aiIntelligenceRemark || 'Performance trends reflect a dedicated academic path.'}"
             </p>
          </div>
        </div>

        <div className="bg-white border border-slate-100 rounded-2xl p-4 flex flex-col">
          <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest text-center mb-2">Academic Performance Curve</p>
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

      {/* Aggregate */}
      <div className="grid grid-cols-3 gap-4 mb-6">
        <div className="bg-slate-900 text-white p-3 rounded-2xl text-center shadow-lg">
          <p className="text-[8px] uppercase mb-1 font-black opacity-60">AGGREGATE PERCENT</p>
          <p className="text-2xl font-black">{student.overallPerc}%</p>
        </div>
        <div className="bg-white border-2 border-slate-100 p-3 rounded-2xl text-center">
          <p className="text-[8px] uppercase mb-1 text-slate-400 font-black">OVERALL GRADE</p>
          <p className="text-2xl font-black text-slate-900">{student.overallGrade}</p>
        </div>
        <div className={`p-3 rounded-2xl border-2 text-center ${student.status === 'PASSED' ? 'bg-emerald-50 border-emerald-100' : 'bg-rose-50 border-rose-100'}`}>
          <p className="text-[8px] uppercase mb-1 opacity-60 font-black">PROMOTION STATUS</p>
          <p className={`text-xl font-black ${student.status === 'PASSED' ? 'text-emerald-700' : 'text-rose-700'}`}>{student.status}</p>
        </div>
      </div>

      {/* Teacher Appraisal */}
      <div className="mb-10">
        <h4 className="text-[9px] font-black uppercase text-slate-400 mb-1 tracking-widest">Class Teacher's Remark</h4>
        <div className="px-5 py-3 bg-slate-50 border border-slate-200 rounded-2xl text-[11px] font-semibold text-slate-700 italic leading-snug">
          "{student.teacherAppraisal || 'The student maintains a consistent focus on learning and actively participates in all curricular activities.'}"
        </div>
      </div>

      {/* Signatures */}
      <div className="mt-auto flex justify-between items-end pb-4">
        <div className="text-center w-40"><div className="w-full h-px bg-slate-900 mb-2"></div><p className="text-[10px] font-black uppercase tracking-widest">Class Teacher</p></div>
        <div className="text-center w-40"><div className="w-full h-px bg-slate-900 mb-2"></div><p className="text-[10px] font-black uppercase tracking-widest">Parent</p></div>
        <div className="text-center w-40"><div className="w-full h-px bg-slate-900 mb-2"></div><p className="text-[10px] font-black uppercase tracking-widest">Principal</p></div>
      </div>

      <div className="absolute bottom-4 left-0 w-full text-center">
        <p className="text-[8px] text-slate-300 font-bold tracking-[0.4em] uppercase">Powered by UDAYA Smart Cloud Result Console</p>
      </div>
    </div>
  );
};

// --- MAIN APP ---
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

  useEffect(() => {
    const saved = localStorage.getItem('udaya_students_v3');
    if (saved) setStudents(JSON.parse(saved));
  }, []);

  useEffect(() => {
    if (students.length > 0) localStorage.setItem('udaya_students_v3', JSON.stringify(students));
  }, [students]);

  const handleClassChange = (cls: string) => {
    setSelectedClass(cls);
    setSubjects(CLASS_BASE_SUBJECTS[cls] || ["English", "Hindi", "Maths"]);
  };

  const processFile = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setLoadingMsg('Parsing workbook structure...');
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target?.result, { type: 'binary' });
        const data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]) as any[];
        const newBatch: Student[] = data.map((row, idx) => {
          const res: SubjectResult[] = subjects.map(s => {
            const k = s.replace(/\s+/g, '_');
            const m = { pt1: Number(row[`${k}_PT_I`] || 0), hy: Number(row[`${k}_HY`] || 0), pt2: Number(row[`${k}_PT_II`] || 0), an: Number(row[`${k}_Annual`] || 0) };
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
            overallGradeClass: getGradeInfo(overall).c, status: overall >= 33 ? 'PASSED' : 'PROMOTED WITH CARE'
          };
        });
        setStudents(prev => [...prev.filter(s => s.Class !== selectedClass || s.Section !== selectedSection.toUpperCase()), ...newBatch]);
        setLoadingMsg('Success! Registry updated.');
        setTimeout(() => { setActiveTab('results'); setLoading(false); }, 1000);
      } catch (err) { setLoading(false); alert("Processing Error."); }
    };
    reader.readAsBinaryString(file);
  };

  const downloadTemplate = () => {
    const headers = ["Admission_No", "Student_Name", "Father_Name", "Mother_Name", "Roll_No"];
    subjects.forEach(s => { const k = s.replace(/\s+/g, '_'); headers.push(`${k}_PT_I`, `${k}_HY`, `${k}_PT_II`, `${k}_Annual`); });
    const ws = XLSX.utils.aoa_to_sheet([headers]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Template");
    XLSX.writeFile(wb, `Template_${selectedClass}_${selectedSection}.xlsx`);
  };

  const handlePreview = async (student: Student) => {
    if (!student.aiIntelligenceRemark) {
      setLoading(true);
      setLoadingMsg('Consulting Gemini AI Engine...');
      const [ai, teacher] = await Promise.all([generateStudentRemark(student, 'ai'), generateStudentRemark(student, 'teacher')]);
      const updated = students.map(s => s.id === student.id ? { ...s, aiIntelligenceRemark: ai, teacherAppraisal: teacher } : s);
      setStudents(updated);
      setLoading(false);
    }
    setPreviewId(student.id);
    setActiveTab('preview');
  };

  const exportPDF = async (selector: string, filename: string) => {
    const el = document.querySelector(selector);
    if (!el) return;
    setLoading(true);
    setLoadingMsg('Generating PDF document...');
    try {
      // @ts-ignore
      await html2pdf().set({
        margin: 0, filename: `${filename}.pdf`, image: { type: 'jpeg', quality: 0.98 },
        html2canvas: { scale: 2, useCORS: true }, jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' }
      }).from(el).save();
    } finally { setLoading(false); }
  };

  const filtered = useMemo(() => students.filter(s => {
    const mSearch = s.Student_Name.toLowerCase().includes(searchQuery.toLowerCase()) || s.Admission_No.includes(searchQuery);
    const mClass = filterClass === 'ALL' || s.Class === filterClass;
    return mSearch && mClass;
  }), [students, searchQuery, filterClass]);

  return (
    <div className="min-h-screen flex flex-col">
      {loading && (
        <div className="fixed inset-0 bg-white/95 backdrop-blur-md z-[100] flex flex-col items-center justify-center">
          <div className="w-16 h-16 border-4 border-slate-200 border-t-slate-900 rounded-full animate-spin mb-6"></div>
          <p className="text-slate-900 font-black text-xs uppercase tracking-[0.3em] animate-pulse">{loadingMsg}</p>
        </div>
      )}

      {/* Header */}
      <header className="bg-slate-950 text-white p-5 shadow-2xl no-print z-50 sticky top-0">
        <div className="container mx-auto flex justify-between items-center">
          <div className="flex items-center space-x-4">
            <div className="p-3 bg-blue-600 rounded-2xl shadow-lg"><GraduationCap className="w-6 h-6" /></div>
            <div>
              <h1 className="text-xl font-black tracking-tighter uppercase leading-none">UDAYA <span className="text-blue-500">SMART</span></h1>
              <p className="text-[10px] font-bold text-slate-400 tracking-[0.2em] uppercase mt-1">Cloud Academic Console</p>
            </div>
          </div>
          <div className="flex items-center gap-4">
            <div className="hidden md:flex items-center gap-2 text-[10px] font-black bg-emerald-500/10 text-emerald-500 px-4 py-2 rounded-full border border-emerald-500/20">
              <span className="w-2 h-2 bg-emerald-500 rounded-full animate-pulse"></span> SECURE SYNC ON
            </div>
            <button onClick={() => {if(confirm("Wipe all records?")) {setStudents([]); localStorage.clear();}}} className="text-[10px] font-black opacity-40 hover:opacity-100 uppercase transition-all">Clear All</button>
          </div>
        </div>
      </header>

      {/* Nav */}
      <nav className="bg-white border-b border-slate-200 no-print sticky top-[76px] z-40">
        <div className="container mx-auto flex">
          <button onClick={() => setActiveTab('upload')} className={`px-10 py-5 text-[10px] font-black uppercase tracking-widest flex items-center gap-2 ${activeTab === 'upload' ? 'border-b-4 border-blue-600 text-blue-600' : 'text-slate-400'}`}><Plus size={14} /> Configure</button>
          <button onClick={() => setActiveTab('results')} className={`px-10 py-5 text-[10px] font-black uppercase tracking-widest flex items-center gap-2 ${activeTab === 'results' ? 'border-b-4 border-blue-600 text-blue-600' : 'text-slate-400'}`}><Database size={14} /> Database ({students.length})</button>
        </div>
      </nav>

      <main className="container mx-auto p-8 flex-grow">
        {activeTab === 'upload' && (
          <div className="max-w-5xl mx-auto space-y-8 animate-in slide-in-from-bottom-4 duration-500">
            <div className="bg-white rounded-[2.5rem] shadow-xl p-12 border border-slate-100 relative overflow-hidden">
              <div className="absolute top-0 left-0 w-full h-2 bg-blue-600"></div>
              <div className="grid md:grid-cols-2 gap-12">
                <div className="space-y-8">
                  <h2 className="text-4xl font-black text-slate-900 leading-none">Session<br/>Deployment</h2>
                  <div className="space-y-4">
                    <div>
                      <label className="text-[10px] font-black text-slate-400 uppercase mb-2 block">Batch Class</label>
                      <select value={selectedClass} onChange={(e) => handleClassChange(e.target.value)} className="w-full px-5 py-4 rounded-2xl bg-slate-100 text-slate-900 text-sm font-black outline-none appearance-none cursor-pointer">
                        {DEFAULT_CLASSES.map(c => <option key={c} value={c}>Class {c}</option>)}
                      </select>
                    </div>
                    <div>
                      <label className="text-[10px] font-black text-slate-400 uppercase mb-2 block">Section Identifier</label>
                      <input type="text" value={selectedSection} onChange={e => setSelectedSection(e.target.value.toUpperCase())} className="w-full px-5 py-4 rounded-2xl bg-slate-100 text-slate-900 text-sm font-black outline-none placeholder:text-slate-300" placeholder="e.g. B" />
                    </div>
                  </div>
                </div>
                <div className="bg-blue-50/50 p-8 rounded-[2rem] border border-blue-100">
                   <h3 className="text-[10px] font-black uppercase text-blue-600 mb-6 flex justify-between items-center">Subject Map <span>{subjects.length} Found</span></h3>
                   <div className="flex flex-wrap gap-2 max-h-48 overflow-y-auto pr-2">
                     {subjects.map(s => (
                       <div key={s} className="bg-white border border-blue-100 px-4 py-2 rounded-xl flex items-center gap-3 shadow-sm group">
                         <span className="text-[10px] font-black text-blue-900 uppercase">{s}</span>
                         <button onClick={() => setSubjects(subjects.filter(x => x !== s))} className="text-slate-200 hover:text-rose-500"><Trash2 size={14} /></button>
                       </div>
                     ))}
                   </div>
                   <div className="mt-6 flex gap-2">
                     <input type="text" value={newSubject} onChange={e => setNewSubject(e.target.value)} placeholder="Subject Name..." className="flex-1 px-4 py-3 rounded-xl border border-blue-200 bg-white text-[10px] font-black outline-none" onKeyDown={e => e.key === 'Enter' && (setSubjects([...subjects, newSubject]), setNewSubject(''))} />
                     <button onClick={() => {if(newSubject){setSubjects([...subjects, newSubject]); setNewSubject('');}}} className="bg-blue-600 text-white px-6 py-3 rounded-xl font-black text-[10px] uppercase shadow-lg">Add</button>
                   </div>
                </div>
              </div>
              <div className="grid sm:grid-cols-2 gap-6 mt-12 pt-12 border-t border-slate-100">
                <button onClick={downloadTemplate} className="group p-10 bg-slate-50 rounded-[2.5rem] border-2 border-dashed border-slate-200 hover:border-blue-400 hover:bg-blue-50 transition-all flex flex-col items-center gap-4">
                  <div className="p-4 bg-white rounded-2xl shadow-sm group-hover:scale-110 transition-transform"><FileSpreadsheet className="w-8 h-8 text-blue-600" /></div>
                  <span className="text-[10px] font-black uppercase tracking-widest">Get Excel Template</span>
                </button>
                <div className="relative group overflow-hidden bg-slate-950 rounded-[2.5rem] p-10 flex flex-col items-center justify-center text-white cursor-pointer hover:bg-slate-900 transition-all shadow-2xl">
                  <input type="file" accept=".xlsx" onChange={processFile} className="absolute inset-0 opacity-0 z-10 cursor-pointer" />
                  <div className="p-4 bg-white/10 rounded-2xl mb-4 group-hover:scale-110 transition-transform"><UploadCloud size={32} /></div>
                  <span className="text-[10px] font-black uppercase tracking-widest">Sync Result Batch</span>
                </div>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'results' && (
          <div className="animate-in fade-in duration-500">
             <div className="bg-white rounded-[3rem] shadow-2xl border border-slate-100 overflow-hidden no-print">
                <div className="p-10 bg-slate-50 border-b flex flex-wrap gap-8 items-center justify-between">
                   <div className="flex items-center gap-6">
                      <div className="w-20 h-20 bg-slate-950 rounded-[2rem] flex items-center justify-center text-4xl font-black text-white shadow-xl">{filtered.length}</div>
                      <div>
                        <h3 className="text-xl font-black text-slate-900 leading-none">Registry Database</h3>
                        <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mt-2">Class Portfolio Analysis</p>
                      </div>
                   </div>
                   <div className="flex flex-wrap gap-4">
                      <select value={filterClass} onChange={e => setFilterClass(e.target.value)} className="px-6 py-4 rounded-2xl border border-slate-200 bg-white text-[10px] font-black outline-none shadow-sm uppercase tracking-widest">
                        <option value="ALL">All Batches</option>
                        {Array.from(new Set(students.map(s => s.Class))).map(c => <option key={c} value={c}>Class {c}</option>)}
                      </select>
                      <div className="relative">
                        <Search className="absolute left-6 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                        <input type="text" placeholder="Search by name or ADM..." value={searchQuery} onChange={e => setSearchQuery(e.target.value)} className="pl-14 pr-8 py-4 rounded-2xl border border-slate-200 bg-white text-[10px] font-black outline-none shadow-sm w-72 focus:ring-4 ring-blue-50 transition-all" />
                      </div>
                      <button onClick={() => exportPDF('#students-table', 'Class_Report_Export')} className="bg-slate-950 text-white px-8 py-4 rounded-2xl font-black text-[10px] uppercase shadow-2xl hover:scale-105 active:scale-95 transition-all flex items-center gap-3"><Printer size={16} /> Batch Print Table</button>
                   </div>
                </div>
                <div id="students-table" className="overflow-x-auto">
                   <table className="w-full">
                      <thead>
                        <tr className="bg-slate-50/50 text-slate-400 text-[9px] font-black uppercase tracking-[0.3em] border-b">
                          <th className="p-10 text-left">Identity Profile</th>
                          <th className="p-10 text-left">Academic Status</th>
                          <th className="p-10 text-center">Grade</th>
                          <th className="p-10 text-right">Console</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {filtered.length > 0 ? filtered.map(s => (
                          <tr key={s.id} className="hover:bg-blue-50/30 transition-colors group">
                            <td className="p-10">
                               <div className="flex items-center gap-6">
                                  <div className="w-14 h-14 rounded-2xl bg-slate-900 text-white flex items-center justify-center font-black text-xl shadow-lg">{s.Student_Name[0]}</div>
                                  <div>
                                    <div className="font-black text-slate-900 text-base uppercase tracking-tight">{s.Student_Name}</div>
                                    <div className="text-[10px] font-black text-slate-400 uppercase mt-1 tracking-widest">{s.Class}-{s.Section} • ADM {s.Admission_No} • ROLL {s.Roll_No}</div>
                                  </div>
                               </div>
                            </td>
                            <td className="p-10">
                              <div className="w-48 bg-slate-100 h-3 rounded-full overflow-hidden mb-3 border border-slate-200 shadow-inner">
                                <div className="bg-slate-900 h-full transition-all duration-1000" style={{ width: `${s.overallPerc}%` }}></div>
                              </div>
                              <div className="text-[10px] font-black text-slate-950 uppercase tracking-widest">{s.overallPerc}% Aggregate</div>
                            </td>
                            <td className="p-10 text-center">
                              <span className={`px-5 py-2 rounded-xl text-[10px] font-black shadow-sm ${s.overallGradeClass}`}>{s.overallGrade}</span>
                            </td>
                            <td className="p-10 text-right">
                               <button onClick={() => handlePreview(s)} className="text-blue-600 font-black text-[10px] uppercase tracking-widest hover:text-slate-950 transition-all underline decoration-2 underline-offset-8">Open Report Card</button>
                            </td>
                          </tr>
                        )) : (
                          <tr><td colSpan={4} className="p-32 text-center opacity-20"><Database size={64} className="mx-auto mb-4" /><p className="font-black uppercase tracking-widest text-sm">No Matching Records</p></td></tr>
                        )}
                      </tbody>
                   </table>
                </div>
             </div>
          </div>
        )}

        {activeTab === 'preview' && previewId && (
          <div className="animate-in fade-in duration-700">
            <div className="max-w-[210mm] mx-auto mb-10 flex justify-between items-center no-print px-4">
              <button onClick={() => setActiveTab('results')} className="group flex items-center gap-4 font-black text-[10px] tracking-widest text-slate-400 hover:text-slate-900 transition-all uppercase">
                <div className="p-3 bg-slate-100 rounded-2xl group-hover:bg-slate-200"><ChevronLeft size={16} /></div> Back to Registry
              </button>
              <button onClick={() => exportPDF('#report-preview', `Report_${students.find(s=>s.id===previewId)?.Student_Name.replace(/\s+/g,'_')}`)} className="bg-slate-950 text-white px-12 py-5 rounded-[2rem] font-black text-xs tracking-widest uppercase shadow-2xl hover:scale-105 active:scale-95 transition-all flex items-center gap-3"><Download size={18} /> High-Res PDF</button>
            </div>
            <div className="flex justify-center pb-20 overflow-x-auto">
              {students.find(s => s.id === previewId) && <ReportCard student={students.find(s => s.id === previewId)!} id="report-preview" />}
            </div>
          </div>
        )}
      </main>

      <footer className="no-print bg-white border-t border-slate-100 py-12">
        <div className="container mx-auto px-8 flex flex-col md:flex-row justify-between items-center gap-6">
           <div className="text-[10px] font-black text-slate-400 tracking-[0.3em] uppercase">© 2025 UDAYA SMART CLOUD • GORAKHPUR • UP</div>
           <div className="flex gap-8">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-2"><LayoutGrid size={14} /> Performance Engine V3.1</span>
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-2"><Award size={14} /> AI Powered Appraisals</span>
           </div>
        </div>
      </footer>
    </div>
  );
};

const root = ReactDOM.createRoot(document.getElementById('root')!);
root.render(<React.StrictMode><App /></React.StrictMode>);