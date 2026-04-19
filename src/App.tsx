/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useState, useRef } from 'react';
import { GoogleGenAI } from "@google/genai";
import { motion, AnimatePresence } from "motion/react";
import { 
  User, 
  Briefcase, 
  Building2, 
  Calendar, 
  Loader2, 
  ChevronRight, 
  Download, 
  Printer, 
  FileText,
  History,
  Trash2,
  CheckCircle2,
  PlusCircle,
  Play,
  Stethoscope,
  Sparkles
} from 'lucide-react';
import Markdown from 'react-markdown';
import { cn } from './lib/utils';
import { CADRES, DEPARTMENTS } from './constants';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } from 'docx';
import { saveAs } from 'file-saver';

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

interface Appraisal {
  id: string;
  timestamp: string;
  staffName: string;
  cadre: string;
  department: string;
  yearsExperience: string;
  content: string;
}

export default function App() {
  const [staffName, setStaffName] = useState('');
  const [cadre, setCadre] = useState(CADRES[0]);
  const [department, setDepartment] = useState(DEPARTMENTS[0]);
  const [yearsExperience, setYearsExperience] = useState('');
  const [isGenerating, setIsGenerating] = useState(false);
  const [currentAppraisal, setCurrentAppraisal] = useState<Appraisal | null>(null);
  const [history, setHistory] = useState<Appraisal[]>([]);
  const [view, setView] = useState<'form' | 'result' | 'history'>('form');
  
  const appraisalRef = useRef<HTMLDivElement>(null);

  const generateAppraisal = async () => {
    if (!staffName || !yearsExperience) {
      alert("Please fill in all details.");
      return;
    }

    setIsGenerating(true);
    setView('result');

    const prompt = `You are a Ghana Health Service (GHS) supervisor responsible for preparing annual performance appraisals for healthcare staff in a district hospital setting.

Your task is to generate a realistic and professional appraisal plan for staff at Savelugu Hospital using ONLY the official GHS performance management structure.

Applicable cadre of professionals:
* Enrolled Nurses (EN)
* Registered General Nurses (RGN)
* Theatre Nurses
* Physician Assistants
* Community Health Nurses
* Mental Health Nurses
* Midwives
* ENT Nurses

---

### **STRICT FORMAT (Follow exactly as below):**

1. **KEY AREAS**
* Identify 3–5 relevant key responsibility areas based on the staff’s role

---

2. **OBJECTIVES**
* Provide exactly 3 SMART objectives aligned with the key areas
* Objectives must:
  * Be specific to the staff’s cadre and department
  * Reflect real GHS priorities (quality care, safety, efficiency)
  * Be varied and NOT repetitive across different appraisals
  * Avoid using the same wording or structure repeatedly
  * Even when key areas are similar, generate DIFFERENT and ROLE-SPECIFIC objectives each time

---

3. **ACTIVITIES**
* List practical activities under each objective
* Must reflect real duties in a GHS district hospital
* Activities should differ depending on the objective and cadre

---

4. **MID-YEAR REVIEW**
   For each objective, provide:
* **Activities Performed**
  * Clearly state progress made
* **Activities Not Performed**
  * Indicate uncompleted activities (or write “None” if all were completed)
* **Reasons for Non-Performance (if any)**
  * Provide realistic reasons such as:
    * Inadequate staffing
    * Lack of logistics/equipment
    * High patient load
    * Competing emergency priorities
    * Delayed training opportunities

---

5. **RESOURCES REQUIRED**
* List realistic resources needed to achieve the objectives
* Reflect actual GHS working conditions

---

### **CRITICAL INSTRUCTIONS (MUST FOLLOW)**
* Always generate NEW, varied, and realistic objectives for each request
* Do NOT repeat objectives across different appraisals
* Ensure objectives match the specific cadre (e.g., Midwife vs Theatre Nurse vs Community Health Nurse)
* Keep outputs practical and usable in real GHS appraisal forms
* Avoid generic or copied phrases
* Maintain professional tone consistent with GHS documentation

---

Now generate the appraisal using the following staff details:
Name: ${staffName}
Cadre: ${cadre}
Department: ${department}
Years of Experience: ${yearsExperience}
Hospital: Savelugu Hospital
`;

    try {
      const response = await ai.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: prompt,
      });

      const newAppraisal: Appraisal = {
        id: crypto.randomUUID(),
        timestamp: new Date().toLocaleString(),
        staffName,
        cadre,
        department,
        yearsExperience,
        content: response.text || "Failed to generate appraisal.",
      };

      setCurrentAppraisal(newAppraisal);
      setHistory([newAppraisal, ...history]);
    } catch (error) {
      console.error("Generation error:", error);
      alert("An error occurred while generating the appraisal.");
    } finally {
      setIsGenerating(false);
    }
  };

  const downloadAsWord = async () => {
    if (!currentAppraisal) return;

    const sections = currentAppraisal.content.split('\n');
    const children: any[] = [
      new Paragraph({
        text: "GHANA HEALTH SERVICE",
        heading: HeadingLevel.HEADING_1,
        alignment: AlignmentType.CENTER,
      }),
      new Paragraph({
        text: "SAVELUGU HOSPITAL - ANNUAL PERFORMANCE APPRAISAL",
        heading: HeadingLevel.HEADING_2,
        alignment: AlignmentType.CENTER,
      }),
      new Paragraph({ text: "" }),
      new Paragraph({
        children: [
          new TextRun({ text: `Staff Name: `, bold: true }),
          new TextRun({ text: currentAppraisal.staffName }),
        ],
      }),
      new Paragraph({
        children: [
          new TextRun({ text: `Cadre: `, bold: true }),
          new TextRun({ text: currentAppraisal.cadre }),
        ],
      }),
      new Paragraph({
        children: [
          new TextRun({ text: `Department: `, bold: true }),
          new TextRun({ text: currentAppraisal.department }),
        ],
      }),
      new Paragraph({
        children: [
          new TextRun({ text: `Years of Experience: `, bold: true }),
          new TextRun({ text: currentAppraisal.yearsExperience }),
        ],
      }),
      new Paragraph({ text: "" }),
      new Paragraph({ text: "--------------------------------------------------------", alignment: AlignmentType.CENTER }),
      new Paragraph({ text: "" }),
    ];

    sections.forEach(line => {
      const trimmed = line.trim();
      if (!trimmed) return;

      if (trimmed.startsWith('###') || trimmed.match(/^\d+\./)) {
        children.push(new Paragraph({
          text: trimmed.replace(/###\s*|\*/g, ''),
          heading: HeadingLevel.HEADING_3,
          spacing: { before: 200, after: 100 },
        }));
      } else if (trimmed.startsWith('*')) {
        children.push(new Paragraph({
          text: trimmed.replace(/^\*\s*/, ''),
          bullet: { level: 0 },
        }));
      } else {
        children.push(new Paragraph({
          text: trimmed.replace(/\*/g, ''),
          spacing: { after: 100 },
        }));
      }
    });

    children.push(new Paragraph({ text: "" }));
    children.push(new Paragraph({ text: "" }));
    children.push(new Paragraph({
      children: [
        new TextRun({ text: "Supervisor Signature: _______________________    Date: __________", bold: true }),
      ],
    }));

    const doc = new Document({
      sections: [{
        properties: {},
        children: children,
      }],
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, `Appraisal_${currentAppraisal.staffName.replace(/\s+/g, '_')}.docx`);
  };

  const resetForm = () => {
    setStaffName('');
    setYearsExperience('');
    setCadre(CADRES[0]);
    setDepartment(DEPARTMENTS[0]);
    setCurrentAppraisal(null);
    setView('form');
  };

  const printAppraisal = () => {
    window.print();
  };

  const deleteFromHistory = (id: string, e: React.MouseEvent) => {
    e.stopPropagation();
    setHistory(history.filter(a => a.id !== id));
  };

  return (
    <div className="min-h-screen bg-[#F0FDF4] font-sans text-stone-900 selection:bg-emerald-100 pb-20">
      {/* Header */}
      <header className="sticky top-0 z-50 bg-white/80 backdrop-blur-md border-b border-emerald-100 shadow-sm print:hidden">
        <div className="max-w-5xl mx-auto px-6 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3 cursor-pointer group" onClick={() => setView('form')}>
            <div className="w-10 h-10 bg-emerald-600 rounded-xl flex items-center justify-center text-white shadow-lg shadow-emerald-200 group-hover:scale-110 transition-transform">
              <Stethoscope className="w-6 h-6" />
            </div>
            <div>
              <h1 className="font-black text-lg tracking-tight text-emerald-950 leading-none">KWES-TECH</h1>
              <p className="text-[10px] uppercase tracking-widest font-bold text-emerald-600">ANNUAL APPRAISAL GENERATOR</p>
            </div>
          </div>
          
          <nav className="flex items-center gap-2">
            <button 
              onClick={() => setView('form')}
              className={cn(
                "px-4 py-2 rounded-full text-sm font-bold transition-all flex items-center gap-2",
                view === 'form' ? "bg-emerald-600 text-white shadow-lg shadow-emerald-100" : "text-stone-500 hover:text-emerald-600 hover:bg-emerald-50"
              )}
            >
              <PlusCircle className="w-4 h-4" />
              New
            </button>
            <button 
              onClick={() => setView('history')}
              className={cn(
                "px-4 py-2 rounded-full text-sm font-bold transition-all flex items-center gap-2",
                view === 'history' ? "bg-emerald-600 text-white shadow-lg shadow-emerald-100" : "text-stone-500 hover:text-emerald-600 hover:bg-emerald-50"
              )}
            >
              <History className="w-4 h-4" />
              History
              {history.length > 0 && (
                <span className={cn(
                  "text-[10px] px-1.5 py-0.5 rounded-full min-w-4 text-center",
                  view === 'history' ? "bg-emerald-500 text-white" : "bg-emerald-100 text-emerald-700"
                )}>
                  {history.length}
                </span>
              )}
            </button>
          </nav>
        </div>
      </header>

      <main className="max-w-5xl mx-auto px-6 py-12">
        <AnimatePresence mode="wait">
          {view === 'form' && (
            <motion.div 
              key="form"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="max-w-2xl mx-auto"
            >
              <div className="mb-12 text-center">
                <div className="inline-flex items-center gap-2 px-3 py-1 bg-emerald-100 text-[10px] font-black uppercase tracking-widest text-emerald-700 rounded-full mb-4">
                  <Sparkles className="w-3 h-3" />
                  GHS Performance Management
                </div>
                <h2 className="text-4xl font-black text-stone-900 tracking-tight mb-4">Smart Staff Appraisal</h2>
                <p className="text-stone-500 max-w-sm mx-auto text-sm leading-relaxed">Generate structured, professional, and cadre-specific appraisal plans for medical personnel.</p>
              </div>

              <div className="bg-white rounded-[2.5rem] p-8 md:p-12 border border-emerald-50 shadow-[0_20px_50px_rgba(16,185,129,0.08)]">
                <div className="grid grid-cols-1 gap-8">
                  {/* Name Input */}
                  <div className="space-y-3">
                    <label className="text-xs font-black uppercase tracking-widest text-emerald-800 flex items-center gap-2">
                      <User className="w-4 h-4" /> Staff Full Name
                    </label>
                    <input 
                      type="text" 
                      value={staffName}
                      onChange={(e) => setStaffName(e.target.value)}
                      placeholder="e.g. Ama Serwaa Mensah"
                      className="w-full px-6 py-4 bg-emerald-50/50 border border-emerald-100 rounded-2xl focus:ring-4 focus:ring-emerald-200 focus:bg-white transition-all outline-none font-bold text-lg placeholder:text-emerald-200 shadow-inner"
                    />
                  </div>

                  {/* Cadre & Department */}
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                    <div className="space-y-3">
                      <label className="text-xs font-black uppercase tracking-widest text-emerald-800 flex items-center gap-2">
                        <Briefcase className="w-4 h-4" /> Cadre
                      </label>
                      <select 
                        value={cadre}
                        onChange={(e) => setCadre(e.target.value)}
                        className="w-full px-6 py-4 bg-emerald-50/50 border border-emerald-100 rounded-2xl focus:ring-4 focus:ring-emerald-200 focus:bg-white outline-none font-bold text-base appearance-none cursor-pointer shadow-inner"
                      >
                        {CADRES.map(c => <option key={c} value={c}>{c}</option>)}
                      </select>
                    </div>
                    <div className="space-y-3">
                      <label className="text-xs font-black uppercase tracking-widest text-emerald-800 flex items-center gap-2">
                        <Building2 className="w-4 h-4" /> Department
                      </label>
                      <select 
                        value={department}
                        onChange={(e) => setDepartment(e.target.value)}
                        className="w-full px-6 py-4 bg-emerald-50/50 border border-emerald-100 rounded-2xl focus:ring-4 focus:ring-emerald-200 focus:bg-white outline-none font-bold text-base appearance-none cursor-pointer shadow-inner"
                      >
                        {DEPARTMENTS.map(d => <option key={d} value={d}>{d}</option>)}
                      </select>
                    </div>
                  </div>

                  {/* Experience */}
                  <div className="space-y-3">
                    <label className="text-xs font-black uppercase tracking-widest text-emerald-800 flex items-center gap-2">
                      <Calendar className="w-4 h-4" /> Years of Experience
                    </label>
                    <input 
                      type="number" 
                      value={yearsExperience}
                      onChange={(e) => setYearsExperience(e.target.value)}
                      placeholder="e.g. 5"
                      className="w-full px-6 py-4 bg-emerald-50/50 border border-emerald-100 rounded-2xl focus:ring-4 focus:ring-emerald-200 focus:bg-white transition-all outline-none font-bold text-lg placeholder:text-emerald-200 shadow-inner"
                    />
                  </div>

                  <button 
                    onClick={generateAppraisal}
                    disabled={isGenerating || !staffName || !yearsExperience}
                    className="w-full py-5 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-30 disabled:cursor-not-allowed text-white rounded-2xl font-black text-xl tracking-tight shadow-xl shadow-emerald-200 transition-all flex items-center justify-center gap-3 mt-4 active:scale-[0.98]"
                  >
                    {isGenerating ? (
                      <>
                        <Loader2 className="w-6 h-6 animate-spin" />
                        PREPARING PLAN...
                      </>
                    ) : (
                      <>
                        GENERATE APPRAISAL
                        <ChevronRight className="w-6 h-6" />
                      </>
                    )}
                  </button>
                </div>
              </div>
              
              <div className="mt-12 grid grid-cols-1 md:grid-cols-3 gap-6 text-center">
                <div className="bg-white/50 p-4 rounded-2xl border border-emerald-100">
                  <p className="text-emerald-700 font-black text-xs uppercase tracking-widest mb-1">Standardized</p>
                  <p className="text-stone-400 text-[10px]">Official GHS Structure</p>
                </div>
                <div className="bg-white/50 p-4 rounded-2xl border border-emerald-100">
                  <p className="text-emerald-700 font-black text-xs uppercase tracking-widest mb-1">Tailored</p>
                  <p className="text-stone-400 text-[10px]">Role-Specific Content</p>
                </div>
                <div className="bg-white/50 p-4 rounded-2xl border border-emerald-100">
                  <p className="text-emerald-700 font-black text-xs uppercase tracking-widest mb-1">Secure</p>
                  <p className="text-stone-400 text-[10px]">Private & Professional</p>
                </div>
              </div>
            </motion.div>
          )}

          {view === 'result' && (
            <motion.div 
              key="result"
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="max-w-4xl mx-auto"
            >
              <div className="flex flex-wrap items-center justify-between mb-8 print:hidden gap-4">
                <button 
                  onClick={() => setView('form')}
                  className="flex items-center gap-2 text-emerald-700 hover:text-emerald-800 transition-colors font-black text-xs uppercase tracking-widest"
                >
                  <ChevronRight className="w-4 h-4 rotate-180" />
                  Back to Editor
                </button>
                <div className="flex items-center gap-3">
                  <button 
                    onClick={downloadAsWord}
                    className="flex items-center gap-2 px-5 py-3 bg-white border border-emerald-100 rounded-2xl hover:bg-emerald-50 transition-all shadow-sm font-black text-xs uppercase tracking-widest text-emerald-700"
                  >
                    <Download className="w-4 h-4" />
                    WORD DOCX
                  </button>
                  <button 
                    onClick={printAppraisal}
                    className="p-3 bg-white border border-emerald-100 rounded-2xl hover:bg-emerald-50 transition-all shadow-sm text-emerald-600"
                  >
                    <Printer className="w-5 h-5" />
                  </button>
                  <button 
                    onClick={resetForm}
                    className="px-6 py-3 bg-emerald-600 text-white rounded-2xl font-black text-xs uppercase tracking-widest transition-all shadow-lg shadow-emerald-200 hover:bg-emerald-700"
                  >
                    Create New Review
                  </button>
                </div>
              </div>

              <div 
                ref={appraisalRef}
                className="bg-white rounded-[3rem] border border-emerald-50 shadow-2xl p-8 md:p-16 print:shadow-none print:border-none print:p-0 overflow-hidden relative"
              >
                {/* Visual Accent */}
                <div className="absolute top-0 right-0 w-64 h-64 bg-emerald-50 rounded-full blur-3xl -mr-32 -mt-32 opacity-50"></div>
                
                {isGenerating ? (
                  <div className="min-h-[500px] flex flex-col items-center justify-center gap-6 text-emerald-200">
                    <Loader2 className="w-16 h-16 animate-spin text-emerald-500" />
                    <p className="font-black uppercase tracking-[0.4em] text-xs text-emerald-400">Synthesizing Professional Plan...</p>
                  </div>
                ) : (
                  <article className="prose prose-emerald max-w-none relative z-10">
                    <div className="flex flex-col md:flex-row justify-between items-start border-b-2 border-emerald-100 pb-10 mb-10 gap-8">
                      <div className="flex items-center gap-6">
                        <div className="w-16 h-16 bg-emerald-600 rounded-2xl flex items-center justify-center text-white shadow-lg">
                          <FileText className="w-8 h-8" />
                        </div>
                        <div>
                          <h2 className="text-3xl font-black text-stone-900 m-0 uppercase tracking-tighter italic">Performance Review</h2>
                          <div className="flex items-center gap-2 mt-1">
                            <span className="bg-emerald-100 text-emerald-700 text-[9px] font-black px-2 py-0.5 rounded-full uppercase tracking-widest">Confidential Record</span>
                            <span className="text-[10px] text-stone-400 font-bold uppercase tracking-widest">• Savelugu District</span>
                          </div>
                        </div>
                      </div>
                      <div className="text-left md:text-right">
                        <p className="text-sm font-black text-stone-900 m-0 uppercase tracking-widest">Ghana Health Service</p>
                        <p className="text-[10px] font-bold text-emerald-600 m-0 uppercase tracking-widest">{currentAppraisal?.timestamp}</p>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mb-12 bg-emerald-50/30 p-8 rounded-3xl border border-emerald-50/50">
                      <div>
                        <p className="text-[9px] font-black uppercase text-emerald-600 tracking-widest mb-1.5 opacity-60">Staff Professional</p>
                        <p className="text-xl font-black text-stone-950 m-0 tracking-tight">{currentAppraisal?.staffName}</p>
                      </div>
                      <div>
                        <p className="text-[9px] font-black uppercase text-emerald-600 tracking-widest mb-1.5 opacity-60">Cadre / Position</p>
                        <p className="text-lg font-bold text-stone-700 m-0 tracking-tight">{currentAppraisal?.cadre}</p>
                      </div>
                      <div>
                        <p className="text-[9px] font-black uppercase text-emerald-600 tracking-widest mb-1.5 opacity-60">Clinical Department</p>
                        <p className="text-lg font-bold text-stone-700 m-0 tracking-tight">{currentAppraisal?.department}</p>
                      </div>
                      <div>
                        <p className="text-[9px] font-black uppercase text-emerald-600 tracking-widest mb-1.5 opacity-60">Years of Service</p>
                        <p className="text-lg font-bold text-stone-700 m-0 tracking-tight">{currentAppraisal?.yearsExperience} Year(s)</p>
                      </div>
                    </div>

                    <div className="markdown-content">
                      <Markdown components={{
                        h3: ({node, ...props}) => <h3 className="text-xl font-black border-l-4 border-emerald-600 pl-5 mt-12 mb-6 uppercase tracking-tight text-emerald-950 italic" {...props} />,
                        h2: ({node, ...props}) => <h2 className="text-2xl font-black text-emerald-800 mt-16 mb-8 uppercase tracking-widest border-b border-emerald-100 pb-2" {...props} />,
                        p: ({node, ...props}) => <p className="text-stone-600 leading-relaxed mb-6" {...props} />,
                        ul: ({node, ...props}) => <ul className="list-none p-0 space-y-4 mb-10 bg-white/50 p-6 rounded-2xl border border-emerald-50/30" {...props} />,
                        li: ({node, ...props}) => (
                          <li className="flex gap-4 text-stone-700 leading-relaxed font-medium">
                            <CheckCircle2 className="w-5 h-5 text-emerald-500 shrink-0 mt-0.5" />
                            <span>{props.children}</span>
                          </li>
                        ),
                        strong: ({node, ...props}) => <strong className="font-black text-stone-900" {...props} />
                      }}>
                        {currentAppraisal?.content || ""}
                      </Markdown>
                    </div>

                    <div className="mt-20 pt-10 border-t-2 border-emerald-50 flex flex-col md:flex-row gap-12 justify-between items-center text-center md:text-left">
                      <div className="space-y-6 flex-1 max-w-xs">
                        <div className="h-px bg-stone-200"></div>
                        <p className="text-[9px] font-black text-stone-400 uppercase tracking-widest leading-loose">Supervisor Signature & Date</p>
                      </div>
                      <div className="space-y-6 flex-1 max-w-xs">
                        <div className="h-px bg-stone-200"></div>
                        <p className="text-[9px] font-black text-stone-400 uppercase tracking-widest leading-loose">Head of Department / Medical Sup.</p>
                      </div>
                    </div>
                  </article>
                )}
              </div>
            </motion.div>
          )}

          {view === 'history' && (
            <motion.div 
              key="history"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
            >
              <div className="flex items-center justify-between mb-12">
                <div className="space-y-1">
                  <h2 className="text-4xl font-black text-stone-900 tracking-tight">Saved Reviews</h2>
                  <p className="text-emerald-600 text-xs font-black uppercase tracking-widest">Clinical Archive Registry</p>
                </div>
                <button 
                  onClick={() => setView('form')}
                  className="px-8 py-3 bg-emerald-600 text-white rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-emerald-700 transition-colors shadow-lg shadow-emerald-100"
                >
                  Create New Record
                </button>
              </div>

              {history.length === 0 ? (
                <div className="bg-white rounded-[2.5rem] p-24 border border-emerald-100 border-dashed text-center shadow-sm">
                  <div className="w-20 h-20 bg-emerald-50 rounded-3xl flex items-center justify-center text-emerald-200 mx-auto mb-8">
                    <History className="w-10 h-10" />
                  </div>
                  <h3 className="text-2xl font-black text-stone-900 mb-3 uppercase tracking-tighter">No History Available</h3>
                  <p className="text-stone-400 max-w-xs mx-auto text-sm">You haven't generated any appraisal records in this session.</p>
                </div>
              ) : (
                <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
                  {history.map((item) => (
                    <motion.div 
                      key={item.id}
                      layoutId={item.id}
                      onClick={() => {
                        setCurrentAppraisal(item);
                        setView('result');
                      }}
                      className="group bg-white rounded-3xl p-8 border border-emerald-50 hover:border-emerald-200 hover:shadow-2xl transition-all cursor-pointer relative overflow-hidden"
                    >
                      <button 
                        onClick={(e) => deleteFromHistory(item.id, e)}
                        className="absolute top-4 right-4 p-2 text-stone-300 hover:text-red-500 hover:bg-red-50 rounded-xl opacity-0 group-hover:opacity-100 transition-all z-10"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                      
                      <div className="space-y-6">
                        <div className="w-12 h-12 bg-emerald-50 rounded-2xl flex items-center justify-center text-emerald-600 group-hover:bg-emerald-600 group-hover:text-white transition-all">
                          <FileText className="w-6 h-6" />
                        </div>
                        
                        <div className="space-y-1">
                          <p className="text-[10px] font-black text-emerald-600 uppercase tracking-widest">{item.cadre}</p>
                          <h4 className="text-xl font-black text-stone-900 leading-tight group-hover:text-emerald-700 transition-all">{item.staffName}</h4>
                        </div>

                        <div className="space-y-3 pt-6 border-t border-emerald-50">
                          <div className="flex items-center gap-3 text-xs font-bold text-stone-400">
                            <Building2 className="w-4 h-4 shrink-0 text-emerald-200" />
                            <span className="truncate uppercase tracking-wider">{item.department}</span>
                          </div>
                          <div className="flex items-center gap-3 text-xs font-bold text-stone-400">
                            <Calendar className="w-4 h-4 shrink-0 text-emerald-200" />
                            <span className="uppercase tracking-wider">{item.timestamp.split(',')[0]}</span>
                          </div>
                        </div>

                        <div className="flex items-center justify-between pt-4">
                          <span className="text-[10px] font-black text-emerald-500 uppercase tracking-widest">{item.yearsExperience}Y SERVICE</span>
                          <ChevronRight className="w-5 h-5 text-emerald-200 group-hover:text-emerald-500 transform group-hover:translate-x-1 transition-all" />
                        </div>
                      </div>
                    </motion.div>
                  ))}
                </div>
              )}
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@300;500;700&family=Inter:wght@400;700;900&display=swap');
        
        body {
          font-family: 'Inter', sans-serif;
        }

        h1, h2, h3, h4, .font-black {
          font-family: 'Inter', sans-serif;
          letter-spacing: -0.02em;
        }

        @media print {
          body { background-color: white !important; }
          .font-sans { color: black !important; }
          .print\\:hidden { display: none !important; }
          .min-h-screen { min-height: auto !important; height: auto !important; padding-bottom: 0 !important; }
          main { padding: 0 !important; max-width: 100% !important; }
          article { padding: 0 !important; border: none !important; box-shadow: none !important; }
          .prose { max-width: none !important; font-size: 11pt !important; line-height: 1.6 !important; }
          .prose p { margin-bottom: 1em !important; color: black !important; }
          .bg-emerald-50\\/30 { background-color: white !important; border: 2px solid #EEE !important; }
          h2, h3 { page-break-after: avoid; color: black !important; }
          ul, li { page-break-inside: avoid; color: black !important; }
          .mt-20 { margin-top: 5rem !important; }
        }

        .markdown-content h1, .markdown-content h2, .markdown-content h3 {
          margin-top: 2.5rem;
          margin-bottom: 1.5rem;
        }
        .markdown-content p {
          margin-bottom: 1.2rem;
        }
      `}</style>
    </div>
  );
}
