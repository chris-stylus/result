
import React, { useMemo } from 'react';
import { Student } from '../types';
import { SCHOOL_INFO } from '../constants';
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, Cell } from 'recharts';
import { Sparkles, GraduationCap } from 'lucide-react';

interface ReportCardProps {
  student: Student;
  id?: string;
  className?: string;
}

const ReportCard: React.FC<ReportCardProps> = ({ student, id, className = "" }) => {
  const chartData = useMemo(() => {
    return student.results.map(r => ({
      name: r.name,
      score: r.perc
    }));
  }, [student.results]);

  // Fill up to 8 rows for consistent layout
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
      className={`report-card bg-white mx-auto shadow-2xl relative overflow-hidden flex flex-col p-[12mm] ${className}`} 
      style={{ width: '210mm', height: '297mm', minWidth: '210mm', minHeight: '297mm', breakAfter: 'page' }}
    >
      
      {/* Header */}
      <div className="text-center border-b-4 border-slate-900 pb-4 mb-4">
        <h1 className="text-4xl font-black text-slate-900 uppercase tracking-tight">{SCHOOL_INFO.name}</h1>
        <p className="text-[11px] font-bold text-slate-600 uppercase tracking-[0.2em]">{SCHOOL_INFO.affiliation}</p>
        <p className="text-[9px] text-slate-500 font-medium uppercase">{SCHOOL_INFO.address}</p>
        <div className="mt-3 inline-block bg-slate-900 text-white px-8 py-2 rounded-full font-black text-[10px] tracking-widest uppercase">
          {SCHOOL_INFO.session}
        </div>
      </div>

      {/* Student Info */}
      <div className="grid grid-cols-2 gap-x-10 gap-y-2 bg-slate-50 p-6 rounded-2xl border border-slate-200 text-[11px] font-semibold mb-6">
        <div className="flex justify-between border-b border-slate-200 pb-1">STUDENT NAME: <span className="font-black text-slate-900 uppercase">{student.Student_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">ADMISSION NO: <span className="font-black text-slate-700">{student.Admission_No}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">FATHER'S NAME: <span className="font-black text-slate-700 uppercase">{student.Father_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">MOTHER'S NAME: <span className="font-black text-slate-700 uppercase">{student.Mother_Name}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">CLASS & SECTION: <span className="font-black text-slate-700 uppercase">{student.Class} - {student.Section}</span></div>
        <div className="flex justify-between border-b border-slate-200 pb-1">ROLL NUMBER: <span className="font-black text-slate-700">{student.Roll_No}</span></div>
      </div>

      {/* Marks Table */}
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

      {/* Middle Section: Metrics & Charts */}
      <div className="grid grid-cols-2 gap-8 mb-6 h-[50mm]">
        <div>
          <h3 className="text-[10px] font-black text-slate-900 mb-2 border-l-4 border-slate-900 pl-3 uppercase">II. Co-Scholastic Status</h3>
          <table className="w-full border border-slate-300 text-[10px] leading-tight mb-4">
            <tbody>
              <tr className="border-b"><td className="p-2 bg-slate-50 uppercase font-bold">Art & Craft</td><td className="p-2 text-center font-black">{student.Art_Craft_Grade || 'A'}</td></tr>
              <tr className="border-b"><td className="p-2 bg-slate-50 uppercase font-bold">Health & Phys Edu</td><td className="p-2 text-center font-black">{student.Sports_Grade || 'A'}</td></tr>
              <tr className="border-b"><td className="p-2 bg-slate-50 uppercase font-bold">Discipline</td><td className="p-2 text-center font-black">{student.Discipline_Grade || 'A'}</td></tr>
            </tbody>
          </table>
          
          <div className="p-4 bg-indigo-50 border border-indigo-100 rounded-xl relative overflow-hidden">
             <div className="absolute -top-1 -right-1 opacity-10">
               <Sparkles size={32} className="text-indigo-900" />
             </div>
             <h4 className="text-[8px] font-black uppercase text-indigo-600 mb-1 tracking-widest flex items-center gap-1">
               <GraduationCap size={10} /> AI Insight Remark
             </h4>
             <p className="text-[10px] font-bold text-indigo-900 italic leading-snug">
               "{student.aiIntelligenceRemark || 'Calculated performance shows strong academic potential.'}"
             </p>
          </div>
        </div>

        <div className="bg-white border border-slate-100 rounded-2xl p-4 flex flex-col">
          <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest text-center mb-2">Subject Performance Analytics</p>
          <div className="flex-1 w-full">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={chartData}>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                <XAxis dataKey="name" tick={{ fontSize: 8, fontWeight: 'bold' }} axisLine={false} tickLine={false} />
                <YAxis hide domain={[0, 100]} />
                <Tooltip cursor={{ fill: '#f8fafc' }} contentStyle={{ fontSize: 10 }} />
                <Bar dataKey="score" radius={[4, 4, 0, 0]} barSize={20}>
                  {chartData.map((entry, index) => (
                    <Cell key={`cell-${index}`} fill="#0f172a" />
                  ))}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      {/* Aggregate Stats */}
      <div className="grid grid-cols-3 gap-4 mb-6">
        <div className="bg-slate-900 text-white p-3 rounded-2xl text-center shadow-lg">
          <p className="text-[8px] uppercase mb-1 font-black opacity-60">AGGREGATE PERCENTAGE</p>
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

      {/* Teacher Remarks */}
      <div className="mb-10">
        <h4 className="text-[9px] font-black uppercase text-slate-400 mb-1 tracking-widest">Class Teacher's Appraisal</h4>
        <div className="px-5 py-3 bg-slate-50 border border-slate-200 rounded-2xl text-[11px] font-semibold text-slate-700 italic leading-snug">
          "{student.teacherAppraisal || 'The student shows consistent effort and a dedicated approach towards classroom participation and academics.'}"
        </div>
      </div>

      {/* Signatures */}
      <div className="mt-auto flex justify-between items-end pb-4">
        <div className="text-center w-40">
          <div className="w-full h-px bg-slate-900 mb-2"></div>
          <p className="text-[10px] font-black uppercase tracking-widest">Class Teacher</p>
        </div>
        <div className="text-center w-40">
          <div className="w-full h-px bg-slate-900 mb-2"></div>
          <p className="text-[10px] font-black uppercase tracking-widest">Parent/Guardian</p>
        </div>
        <div className="text-center w-40">
          <div className="w-full h-px bg-slate-900 mb-2"></div>
          <p className="text-[10px] font-black uppercase tracking-widest">Principal</p>
        </div>
      </div>

      {/* Footer Branding */}
      <div className="absolute bottom-4 left-0 w-full text-center">
        <p className="text-[8px] text-slate-300 font-bold tracking-[0.4em] uppercase">Powered by UDAYA Smart Cloud Result Console</p>
      </div>
    </div>
  );
};

export default ReportCard;
