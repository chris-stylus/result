
export interface SubjectResult {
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

export interface Student {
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

export interface ClassConfig {
  name: string;
  sections: string[];
}
