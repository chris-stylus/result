
import { GoogleGenAI } from "@google/genai";
import { Student } from "../types";

const ai = new GoogleGenAI({ apiKey: process.env.API_KEY || "" });

export const generateStudentRemark = async (student: Student, type: 'teacher' | 'ai'): Promise<string> => {
  const modelName = 'gemini-3-flash-preview';
  
  const prompt = type === 'teacher' 
    ? `Generate one strictly positive, professional, and inspiring academic appraisal for student ${student.Student_Name} (Overall Grade: ${student.overallGrade}, Aggregate: ${student.overallPerc}%). Keep it under 15 words.`
    : `Provide a short, analytical data-driven positive insight for student ${student.Student_Name} who scored ${student.overallPerc}%. Focus on potential or specific consistency. Keep it under 15 words.`;

  try {
    const response = await ai.models.generateContent({
      model: modelName,
      contents: [{ parts: [{ text: prompt }] }],
    });

    return response.text?.trim() || "Consistently demonstrates commitment to academic excellence.";
  } catch (error) {
    console.error("Gemini API Error:", error);
    return type === 'teacher' ? "Maintains a positive and focused approach toward learning." : "Analytical data reflects steady performance trends.";
  }
};
