
export const SCHOOL_INFO = {
  name: "UDAYA PUBLIC SCHOOL",
  address: "Mahadev Jharkhandi, Kunraghat, Gorakhpur, UP",
  affiliation: "Affiliated to CBSE, New Delhi",
  session: "ACADEMIC SESSION 2025–2026"
};

export const DEFAULT_CLASSES = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"];

export const CLASS_BASE_SUBJECTS: Record<string, string[]> = {
  "I": ["English", "Hindi", "Maths", "EVS"],
  "IX": ["English", "Hindi", "Maths", "Science", "SST", "IT"],
  "X": ["English", "Hindi", "Maths", "Science", "SST", "IT"],
  "XI": ["English", "Physics", "Chemistry", "Maths", "Biology"],
  "XII": ["English", "Physics", "Chemistry", "Maths", "Biology"]
};

export const getGradeInfo = (perc: number) => {
  if (perc >= 91) return { l: 'A1', c: 'bg-emerald-100 text-emerald-800' };
  if (perc >= 81) return { l: 'A2', c: 'bg-emerald-50 text-emerald-700' };
  if (perc >= 71) return { l: 'B1', c: 'bg-blue-100 text-blue-800' };
  if (perc >= 61) return { l: 'B2', c: 'bg-blue-50 text-blue-700' };
  if (perc >= 51) return { l: 'C1', c: 'bg-yellow-100 text-yellow-800' };
  if (perc >= 41) return { l: 'C2', c: 'bg-yellow-50 text-yellow-700' };
  return { l: 'D', c: 'bg-red-100 text-red-800' };
};
