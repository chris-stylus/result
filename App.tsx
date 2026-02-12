
import React, { useState, useEffect, useCallback, useMemo } from 'react';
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
  Download
} from 'lucide-react';
import { Student, SubjectResult } from './types';
import { DEFAULT_CLASSES, CLASS_BASE_SUBJECTS, getGradeInfo } from './constants';
import { generateStudentRemark } from './services/geminiService';
import ReportCard from './components/ReportCard';

type Tab = 'upload' | 'results' | 'preview';

const App: React.FC = () => {
  const [activeTab, setActiveTab] = useState<Tab>('upload');
  const [students, setStudents] = useState<Student[]>([]);
  const [classes, setClasses] = useState<string[]>(DEFAULT_CLASSES);
  const [selectedClass, setSelectedClass] = useState<string>('I');
  const [selectedSection, setSelectedSection] = useState<string>('A');
  const [subjects, setSubjects] = useState<string[]>(CLASS_BASE_SUBJECTS['I'] || []);
  const [newSubject, setNewSubject] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [filterClass, setFilterClass] = useState('ALL');
  const [loading, setLoading] = useState(false);
  const [loadingProgress, setLoadingProgress] = useState('');
  const [previewStudentId, setPreviewStudentId] = useState<string | null>(null);

  // Load classes from storage if any
  useEffect(() => {
    const saved = localStorage.getItem('udaya_students');
    if (saved) {
      try {
        setStudents(JSON.parse(saved));
      } catch (e) {
        console.error("Failed to parse storage", e);
      }
    }
  }, []);

  // Save to storage
  useEffect(() => {
    if (students.length > 0) {
      localStorage.setItem('udaya_students', JSON.stringify(students));
    }
  }, [students]);

  const handleClassChange = (cls: string) => {
    setSelectedClass(cls);
    setSubjects(CLASS_BASE_SUBJECTS[cls] || ["English", "Hindi", "Maths"]);
  };

  const addSubject = () => {
    if (newSubject.trim() && !subjects.includes(newSubject.trim())) {
      setSubjects([...subjects, newSubject.trim()]);
      setNewSubject('');
    }
  };

  const removeSubject = (s: string) => {
    if (subjects.length > 1) {
      setSubjects(subjects.filter(sub => sub !== s));
    }
  };

  const processFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setLoading(true);
    setLoadingProgress('Analyzing marks workbook...');

    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws) as any[];

        const newStudents: Student[] = data.map((row, idx) => {
          const studentResults: SubjectResult[] = subjects.map(s => {
            const cleanKey = s.replace(/\s+/g, '_');
            const m = {
              pt1: Number(row[`${cleanKey}_PT_I`] || 0),
              hy: Number(row[`${cleanKey}_Half_Yearly`] || 0),
              pt2: Number(row[`${cleanKey}_PT_II`] || 0),
              an: Number(row[`${cleanKey}_Annual`] || 0)
            };
            const total = m.pt1 + m.hy + m.pt2 + m.an;
            const perc = (total / 200) * 100;
            const grade = getGradeInfo(perc);
            return {
              name: s,
              ...m,
              total,
              perc: Number(perc.toFixed(1)),
              grade: grade.l,
              gradeClass: grade.c
            };
          });

          const grandTotal = studentResults.reduce((acc, curr) => acc + curr.total, 0);
          const maxMarks = subjects.length * 200;
          const overallPerc = Number(((grandTotal / maxMarks) * 100).toFixed(1));
          const overallGrade = getGradeInfo(overallPerc);

          return {
            id: `s-${Date.now()}-${idx}`,
            Student_Name: row['Student_Name'] || row['Name'] || `Student ${idx + 1}`,
            Admission_No: String(row['Admission_No'] || row['Adm_No'] || `ADM${idx}`),
            Roll_No: String(row['Roll_No'] || idx + 1),
            Father_Name: row['Father_Name'] || 'Guardian',
            Mother_Name: row['Mother_Name'] || 'Guardian',
            Class: selectedClass,
            Section: selectedSection.toUpperCase(),
            results: studentResults,
            overallPerc,
            overallGrade: overallGrade.l,
            overallGradeClass: overallGrade.c,
            status: overallPerc >= 33 ? 'PASSED' : 'PROMOTED WITH CARE',
            Art_Craft_Grade: row['Art_Craft_Grade'] || 'A',
            Sports_Grade: row['Sports_Grade'] || 'A',
            Discipline_Grade: row['Discipline_Grade'] || 'A'
          };
        });

        setStudents(prev => {
          const filtered = prev.filter(s => s.Class !== selectedClass || s.Section !== selectedSection.toUpperCase());
          return [...filtered, ...newStudents];
        });
        
        setLoadingProgress('Ready! Generating student views...');
        setTimeout(() => {
          setActiveTab('results');
          setLoading(false);
        }, 800);
      } catch (err) {
        console.error(err);
        setLoading(false);
        alert("Error processing file. Please check template format.");
      }
    };
    reader.readAsBinaryString(file);
  };

  const filteredStudents = useMemo(() => {
    return students.filter(s => {
      const matchSearch = s.Student_Name.toLowerCase().includes(searchQuery.toLowerCase()) || 
                          s.Admission_No.toLowerCase().includes(searchQuery.toLowerCase());
      const matchClass = filterClass === 'ALL' || s.Class === filterClass;
      return matchSearch && matchClass;
    });
  }, [students, searchQuery, filterClass]);

  const handlePreview = async (student: Student) => {
    if (!student.aiIntelligenceRemark || !student.teacherAppraisal) {
      setLoading(true);
      setLoadingProgress('Analyzing profile with Gemini AI...');
      
      const [aiRemark, teacherAppraisal] = await Promise.all([
        generateStudentRemark(student, 'ai'),
        generateStudentRemark(student, 'teacher')
      ]);

      const updatedStudents = students.map(s => 
        s.id === student.id ? { ...s, aiIntelligenceRemark: aiRemark, teacherAppraisal: teacherAppraisal } : s
      );
      setStudents(updatedStudents);
      setLoading(false);
    }
    
    setPreviewStudentId(student.id);
    setActiveTab('preview');
  };

  const exportPDF = async (selector: string, filename: string) => {
    const element = document.querySelector(selector);
    if (!element) return;
    
    setLoading(true);
    setLoadingProgress('Constructing PDF assets...');
    
    const opt = {
      margin: 0,
      filename: `${filename}.pdf`,
      image: { type: 'jpeg', quality: 0.98 },
      html2canvas: { scale: 2, useCORS: true, letterRendering: true },
      jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' },
      pagebreak: { mode: ['css', 'legacy'], after: '.report-card' }
    };

    try {
      // @ts-ignore
      await html2pdf().set(opt).from(element).save();
    } catch (e) {
      console.error(e);
    } finally {
      setLoading(false);
    }
  };

  const handleBatchExport = async () => {
    if (filteredStudents.length === 0) return;

    setLoading(true);
    setLoadingProgress(`Preparing Batch of ${filteredStudents.length} Reports...`);

    // Ensure all AI remarks are generated for the batch if not already present
    const studentsToProcess = filteredStudents.filter(s => !s.aiIntelligenceRemark);
    
    if (studentsToProcess.length > 0) {
      setLoadingProgress(`Generating AI Appraisals (${studentsToProcess.length} pending)...`);
      
      const updatedList = [...students];
      
      for (let i = 0; i < studentsToProcess.length; i++) {
        const student = studentsToProcess[i];
        setLoadingProgress(`Processing AI Remark for ${student.Student_Name}...`);
        
        const [aiRemark, teacherAppraisal] = await Promise.all([
          generateStudentRemark(student, 'ai'),
          generateStudentRemark(student, 'teacher')
        ]);

        const idx = updatedList.findIndex(s => s.id === student.id);
        if (idx !== -1) {
          updatedList[idx] = { ...updatedList[idx], aiIntelligenceRemark: aiRemark, teacherAppraisal: teacherAppraisal };
        }
      }
      setStudents(updatedList);
    }

    setLoadingProgress('Constructing Multi-Page PDF...');
    
    // Tiny delay to ensure React renders the hidden batch container
    setTimeout(async () => {
      await exportPDF('#batch-print-zone', `Class_Reports_${filterClass}_${Date.now()}`);
      setLoading(false);
    }, 500);
  };

  const downloadTemplate = () => {
    const headers = [
      "Admission_No", "Student_Name", "Father_Name", "Mother_Name", "Roll_No", "Class", "Section"
    ];
    subjects.forEach(s => {
      const k = s.replace(/\s+/g, '_');
      headers.push(`${k}_PT_I`, `${k}_Half_Yearly`, `${k}_PT_II`, `${k}_Annual`);
    });
    headers.push("Art_Craft_Grade", "Sports_Grade", "Discipline_Grade");

    const ws = XLSX.utils.aoa_to_sheet([headers]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "MarksTemplate");
    XLSX.writeFile(wb, `UDAYA_Template_${selectedClass}_${selectedSection}.xlsx`);
  };

  const clearData = () => {
    if(confirm("Permanently delete all records?")) {
      setStudents([]);
      localStorage.removeItem('udaya_students');
    }
  };

  return (
    <div className="min-h-screen flex flex-col">
      {/* Loading Overlay */}
      {loading && (
        <div className="fixed inset-0 bg-white/90 backdrop-blur-sm z-[100] flex flex-col items-center justify-center animate-in fade-in duration-300">
          <div className="w-12 h-12 border-4 border-slate-200 border-t-slate-900 rounded-full animate-spin mb-4"></div>
          <p className="text-slate-900 font-black text-xs uppercase tracking-widest text-center max-w-xs">{loadingProgress}</p>
        </div>
      )}

      {/* Header */}
      <header className="bg-slate-950 text-white p-5 shadow-2xl no-print z-50 sticky top-0">
        <div className="container mx-auto flex justify-between items-center">
          <div className="flex items-center space-x-4">
            <div className="p-2.5 bg-blue-600 rounded-xl shadow-lg">
              <GraduationCap className="w-6 h-6 text-white" />
            </div>
            <div>
              <h1 className="text-xl font-black tracking-tighter uppercase leading-none">UDAYA <span className="text-blue-500">SMART</span></h1>
              <p className="text-[10px] font-bold text-slate-400 tracking-[0.2em] uppercase mt-1">Professional Cloud Result Console</p>
            </div>
          </div>
          <div className="flex items-center gap-3">
             <div className="hidden md:flex items-center gap-2 text-[9px] font-black bg-emerald-500/10 text-emerald-500 px-3 py-1.5 rounded-full border border-emerald-500/20">
                <span className="w-1.5 h-1.5 bg-emerald-500 rounded-full animate-pulse"></span> SYSTEM ONLINE
             </div>
             <button onClick={clearData} className="text-[10px] font-black bg-white/10 hover:bg-rose-500/20 px-4 py-2 rounded-lg border border-white/5 uppercase transition-all">Reset All</button>
          </div>
        </div>
      </header>

      {/* Navigation */}
      <nav className="bg-white border-b border-slate-200 no-print sticky top-[76px] z-40">
        <div className="container mx-auto flex">
          <button 
            onClick={() => setActiveTab('upload')}
            className={`px-8 py-5 text-xs font-black uppercase tracking-widest transition-all flex items-center gap-2 ${activeTab === 'upload' ? 'border-b-4 border-blue-600 text-blue-600' : 'text-slate-400 hover:text-slate-600'}`}
          >
            <UploadCloud className="w-4 h-4" /> 1. Configure
          </button>
          <button 
            onClick={() => setActiveTab('results')}
            className={`px-8 py-5 text-xs font-black uppercase tracking-widest transition-all flex items-center gap-2 ${activeTab === 'results' ? 'border-b-4 border-blue-600 text-blue-600' : 'text-slate-400 hover:text-slate-600'}`}
          >
            <Layers className="w-4 h-4" /> 2. Database
          </button>
        </div>
      </nav>

      <main className="container mx-auto p-6 flex-grow">
        
        {/* VIEW: UPLOAD */}
        {activeTab === 'upload' && (
          <div className="max-w-6xl mx-auto grid lg:grid-cols-12 gap-8 animate-in slide-in-from-bottom-4 duration-500">
            <div className="lg:col-span-8 space-y-8">
              <div className="bg-white rounded-[2rem] shadow-xl p-10 border border-slate-100 overflow-hidden relative">
                <div className="absolute top-0 left-0 w-full h-1.5 bg-blue-600"></div>
                <h2 className="text-3xl font-black text-slate-900 mb-2">Academic Console</h2>
                <p className="text-slate-500 mb-8 font-medium">Configure target class and subjects to generate processing templates.</p>
                
                <div className="grid md:grid-cols-2 gap-8 mb-10">
                   <div className="p-6 bg-slate-950 rounded-3xl shadow-xl">
                      <h3 className="text-[10px] font-black uppercase tracking-widest text-slate-500 mb-6">Target Batch Identification</h3>
                      <div className="space-y-4">
                        <div>
                          <label className="text-[9px] font-black text-slate-500 uppercase mb-1.5 block">Target Class</label>
                          <select 
                            value={selectedClass} 
                            onChange={(e) => handleClassChange(e.target.value)}
                            className="w-full px-4 py-3 rounded-xl bg-slate-800 text-white text-xs font-black outline-none appearance-none"
                          >
                            {classes.map(c => <option key={c} value={c}>Class {c}</option>)}
                          </select>
                        </div>
                        <div>
                          <label className="text-[9px] font-black text-slate-500 uppercase mb-1.5 block">Section</label>
                          <input 
                            type="text" 
                            value={selectedSection}
                            onChange={(e) => setSelectedSection(e.target.value.toUpperCase())}
                            className="w-full px-4 py-3 rounded-xl bg-slate-800 text-white text-xs font-bold outline-none uppercase placeholder:text-slate-600"
                            placeholder="e.g. A"
                          />
                        </div>
                      </div>
                   </div>

                   <div className="p-6 bg-blue-50 border border-blue-100 rounded-3xl flex flex-col">
                      <h3 className="text-[10px] font-black uppercase tracking-widest text-blue-600 mb-6 flex justify-between items-center">
                        Subject Mapping <span>{subjects.length} Subjects</span>
                      </h3>
                      <div className="flex flex-wrap gap-2 mb-auto max-h-40 overflow-y-auto pr-2">
                        {subjects.map(s => (
                          <div key={s} className="bg-white border border-blue-200 px-3 py-1.5 rounded-lg flex items-center gap-2 group shadow-sm transition-all hover:border-blue-400">
                            <span className="text-[10px] font-black text-blue-900 uppercase">{s}</span>
                            <button onClick={() => removeSubject(s)} className="text-slate-300 hover:text-rose-500 transition-colors">
                              <Trash2 size={12} />
                            </button>
                          </div>
                        ))}
                      </div>
                      <div className="mt-6 pt-6 border-t border-blue-100 flex gap-2">
                        <input 
                          type="text" 
                          value={newSubject}
                          onChange={(e) => setNewSubject(e.target.value)}
                          onKeyDown={(e) => e.key === 'Enter' && addSubject()}
                          placeholder="New Subject..."
                          className="flex-1 px-4 py-2.5 rounded-xl border border-blue-200 bg-white text-xs font-bold outline-none shadow-sm"
                        />
                        <button onClick={addSubject} className="bg-blue-600 text-white px-5 py-2.5 rounded-xl font-black text-[10px] uppercase shadow-lg hover:bg-blue-700 transition-all">Add</button>
                      </div>
                   </div>
                </div>

                <div className="grid sm:grid-cols-2 gap-6">
                  <button onClick={downloadTemplate} className="group flex flex-col items-center justify-center gap-4 bg-slate-50 text-slate-700 p-10 rounded-[2.5rem] hover:bg-blue-50 transition-all font-bold border-2 border-dashed border-slate-200 hover:border-blue-400">
                    <div className="p-4 bg-white rounded-2xl shadow-sm group-hover:scale-110 transition-transform"><FileSpreadsheet className="w-8 h-8 text-blue-600" /></div>
                    <span className="text-xs uppercase tracking-widest">Download Template</span>
                  </button>
                  <div className="relative group cursor-pointer">
                    <input type="file" accept=".xlsx,.xls" onChange={processFile} className="absolute inset-0 w-full h-full opacity-0 z-10 cursor-pointer" />
                    <div className="bg-slate-950 text-white p-10 rounded-[2.5rem] border-4 border-slate-900 group-hover:bg-slate-900 transition-all shadow-2xl flex flex-col items-center justify-center h-full">
                       <div className="p-4 bg-white/10 rounded-2xl mb-4 group-hover:scale-110 transition-transform"><UploadCloud className="w-8 h-8 text-white" /></div>
                       <p className="text-xs font-black uppercase tracking-widest text-center">Sync Result Sheet</p>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            <div className="lg:col-span-4">
               <div className="bg-white rounded-[2rem] shadow-lg border border-slate-100 overflow-hidden sticky top-[230px]">
                  <div className="p-6 bg-slate-50 border-b flex items-center justify-between">
                    <h3 className="font-black text-slate-900 text-[10px] uppercase tracking-widest flex items-center gap-2">
                      <Archive className="w-4 h-4 text-blue-600" /> Local Repository
                    </h3>
                  </div>
                  <div className="p-10 text-center">
                    {students.length === 0 ? (
                      <>
                        <Database className="w-12 h-12 text-slate-200 mx-auto mb-4" />
                        <p className="text-xs font-bold text-slate-400 uppercase leading-loose">No active records stored in cloud memory.</p>
                      </>
                    ) : (
                      <div className="space-y-4">
                         <div className="p-6 bg-blue-50 rounded-2xl border border-blue-100">
                            <p className="text-2xl font-black text-blue-900">{students.length}</p>
                            <p className="text-[9px] font-black text-blue-400 uppercase tracking-widest mt-1">Students Processed</p>
                         </div>
                         <button onClick={() => setActiveTab('results')} className="w-full bg-slate-950 text-white py-4 rounded-2xl font-black text-[10px] uppercase tracking-widest shadow-xl hover:shadow-slate-200 transition-all">View Database</button>
                      </div>
                    )}
                  </div>
               </div>
            </div>
          </div>
        )}

        {/* VIEW: RESULTS */}
        {activeTab === 'results' && (
          <div className="animate-in fade-in duration-500">
             <div className="bg-white rounded-[2.5rem] shadow-2xl border border-slate-100 overflow-hidden no-print">
                <div className="p-8 bg-slate-50 border-b flex flex-wrap gap-6 items-center justify-between">
                   <div className="flex items-center gap-5">
                      <div className="bg-slate-950 text-white w-16 h-16 rounded-[1.5rem] flex items-center justify-center text-3xl font-black">{filteredStudents.length}</div>
                      <div>
                        <h3 className="text-sm font-black text-slate-900 uppercase tracking-widest">Active Batch Processing</h3>
                        <p className="text-[10px] font-bold text-slate-400 uppercase mt-1">Viewing all synchronized student records</p>
                      </div>
                   </div>
                   <div className="flex flex-wrap gap-3 items-center">
                      <select 
                        value={filterClass}
                        onChange={(e) => setFilterClass(e.target.value)}
                        className="px-4 py-3 rounded-xl border border-slate-200 bg-white text-[10px] font-black outline-none shadow-sm cursor-pointer hover:border-blue-400 transition-all uppercase tracking-widest"
                      >
                        <option value="ALL">ALL CLASSES</option>
                        {Array.from(new Set(students.map(s => s.Class))).sort().map(c => <option key={c} value={c}>CLASS {c}</option>)}
                      </select>
                      <div className="relative">
                        <Search className="absolute left-4 top-1/2 -translate-y-1/2 w-3.5 h-3.5 text-slate-400" />
                        <input 
                          type="text" 
                          placeholder="Search Registry..."
                          value={searchQuery}
                          onChange={(e) => setSearchQuery(e.target.value)}
                          className="pl-10 pr-4 py-3 rounded-xl border border-slate-200 bg-white text-[10px] font-bold outline-none shadow-sm w-56 focus:ring-2 ring-blue-50 transition-all"
                        />
                      </div>
                      <button 
                        onClick={handleBatchExport}
                        title="Download all report cards in a single PDF"
                        className="bg-blue-600 text-white px-5 py-3 rounded-xl font-black text-[10px] uppercase shadow-lg hover:bg-blue-700 active:scale-95 transition-all flex items-center gap-2"
                      >
                        <Download className="w-3.5 h-3.5" /> Download All Reports
                      </button>
                      <button onClick={() => exportPDF('#students-table', `Batch_Export_${Date.now()}`)} className="bg-slate-950 text-white px-5 py-3 rounded-xl font-black text-[10px] uppercase shadow-xl hover:bg-black active:scale-95 transition-all flex items-center gap-2">
                        <FileText className="w-3.5 h-3.5" /> Export Table
                      </button>
                   </div>
                </div>
                
                <div className="overflow-x-auto" id="students-table">
                   <table className="w-full">
                      <thead>
                        <tr className="bg-slate-50/50 text-slate-400 text-[9px] font-black uppercase tracking-[0.2em] border-b">
                          <th className="p-8 text-left">Identity Profile</th>
                          <th className="p-8 text-left">Performance Curve</th>
                          <th className="p-8 text-center">Final Grade</th>
                          <th className="p-8 text-center">Promotion Status</th>
                          <th className="p-8 text-right">Action</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {filteredStudents.length > 0 ? filteredStudents.map(student => (
                          <tr key={student.id} className="hover:bg-blue-50/30 transition-colors">
                            <td className="p-8">
                               <div className="flex items-center gap-5">
                                  <div className="w-12 h-12 rounded-2xl bg-slate-900 text-white flex items-center justify-center font-black text-sm">{student.Student_Name[0]}</div>
                                  <div>
                                    <div className="font-black text-slate-900 text-sm uppercase tracking-tight">{student.Student_Name}</div>
                                    <div className="text-[9px] font-black text-slate-400 uppercase mt-1 tracking-widest">
                                      {student.Class}-{student.Section} • ADM {student.Admission_No} • ROLL {student.Roll_No}
                                    </div>
                                  </div>
                               </div>
                            </td>
                            <td className="p-8">
                              <div className="w-40 bg-slate-100 h-2.5 rounded-full overflow-hidden mb-2 border border-slate-200">
                                <div className="bg-slate-900 h-full transition-all duration-1000" style={{ width: `${student.overallPerc}%` }}></div>
                              </div>
                              <div className="text-[9px] font-black text-slate-950 uppercase tracking-tighter">{student.overallPerc}% AGGREGATE</div>
                            </td>
                            <td className="p-8 text-center">
                              <span className={`px-4 py-1.5 rounded-xl text-[10px] font-black ${student.overallGradeClass}`}>
                                {student.overallGrade}
                              </span>
                            </td>
                            <td className="p-8 text-center">
                              <span className={`text-[9px] font-black px-4 py-1.5 rounded-full uppercase tracking-widest border ${student.status === 'PASSED' ? 'bg-emerald-50 text-emerald-700 border-emerald-100' : 'bg-rose-50 text-rose-700 border-rose-100'}`}>
                                {student.status}
                              </span>
                            </td>
                            <td className="p-8 text-right">
                               <button 
                                 onClick={() => handlePreview(student)}
                                 className="text-blue-600 font-black text-[10px] uppercase tracking-widest hover:text-slate-950 transition-colors underline decoration-2 underline-offset-4"
                               >
                                 Open Report Card
                               </button>
                            </td>
                          </tr>
                        )) : (
                          <tr>
                            <td colSpan={5} className="p-20 text-center">
                               <Database className="w-16 h-16 text-slate-100 mx-auto mb-4" />
                               <p className="text-xs font-black text-slate-300 uppercase tracking-widest">No matching records found in registry</p>
                            </td>
                          </tr>
                        )}
                      </tbody>
                   </table>
                </div>
             </div>
          </div>
        )}

        {/* VIEW: PREVIEW */}
        {activeTab === 'preview' && previewStudentId && (
          <div className="animate-in fade-in duration-700">
            <div className="max-w-[210mm] mx-auto mb-10 flex justify-between items-center no-print px-4">
              <button 
                onClick={() => setActiveTab('results')}
                className="group flex items-center gap-3 font-black text-[10px] tracking-widest text-slate-400 hover:text-slate-900 transition-all uppercase"
              >
                <div className="p-2 bg-slate-100 rounded-xl group-hover:bg-slate-200 transition-all">
                  <ChevronLeft size={16} />
                </div> 
                Back to Registry
              </button>
              <button 
                onClick={() => exportPDF('#report-preview', `Report_${students.find(s => s.id === previewStudentId)?.Student_Name.replace(/\s+/g, '_')}`)}
                className="bg-slate-950 text-white px-10 py-5 rounded-3xl font-black text-[11px] tracking-widest uppercase shadow-2xl hover:bg-black transition-all flex items-center gap-3 hover:scale-105 active:scale-95"
              >
                <FileText className="w-4 h-4" /> Download High-Res PDF
              </button>
            </div>
            
            <div className="flex justify-center pb-20 overflow-x-auto">
              {students.find(s => s.id === previewStudentId) && (
                <ReportCard student={students.find(s => s.id === previewStudentId)!} id="report-preview" />
              )}
            </div>
          </div>
        )}

        {/* Hidden Batch Print Zone (Rendered Only During Generation) */}
        <div id="batch-print-zone" className="absolute left-[-9999px] top-0 pointer-events-none">
          {filteredStudents.map(student => (
            <ReportCard key={student.id} student={student} />
          ))}
        </div>

      </main>

      {/* Footer */}
      <footer className="no-print bg-white border-t border-slate-100 py-10">
        <div className="container mx-auto px-6 flex flex-col md:flex-row justify-between items-center gap-4">
           <div className="text-[10px] font-black text-slate-400 tracking-widest uppercase">
             © 2025 UDAYA SMART CLOUD SYSTEM • ALL DATA STORED LOCALLY
           </div>
           <div className="flex gap-6">
              <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-2">
                <LayoutGrid size={12} /> V3.1 PERFORMANCE ENGINE
              </span>
           </div>
        </div>
      </footer>
    </div>
  );
};

export default App;
