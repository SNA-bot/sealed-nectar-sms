import React, { useState, useEffect, useRef } from "react";
import { createClient } from "@supabase/supabase-js";
import { Users, Wallet, ClipboardList, LogOut, Plus, Search, Trash2, ChevronRight, X, Check, AlertCircle, Lock, KeyRound, Printer, ArrowLeft, GraduationCap, Clock, HelpCircle, Upload, Download, Table, CreditCard } from "lucide-react";
import { PieChart, Pie, Cell, BarChart, Bar, XAxis, YAxis, Tooltip, Legend, ResponsiveContainer, CartesianGrid } from "recharts";
import * as XLSX from "xlsx";
import { getItem, setItem, appendItem, patchItem, upsertItem, upsertResultRow, deleteAttemptRow, deleteFeeRow, uploadPhoto } from "./lib/storage";

// ---------- Storage helpers ----------
const load = async (key, fallback) => {
  try {
    const value = await getItem(key);
    return value !== null && value !== undefined ? value : fallback;
  } catch {
    return fallback;
  }
};
const save = async (key, value) => {
  try {
    await setItem(key, value);
  } catch (e) {
    console.error("Storage error:", e);
  }
};

const uid = () => Math.random().toString(36).slice(2, 10);
const CLASSES = ["Creche", "KG1", "KG2", "N1", "N2", "Basic1", "Basic2", "Basic3", "Basic4", "Basic5", "JSS1", "JSS2", "JSS3", "SS1", "SS2", "SS3"];
const CLASS_GROUP = {
  Creche: "creche",
  KG1: "kg", KG2: "kg",
  N1: "nursery", N2: "nursery",
  Basic1: "basic", Basic2: "basic", Basic3: "basic", Basic4: "basic", Basic5: "basic",
  JSS1: "jss", JSS2: "jss", JSS3: "jss",
  SS1: "ss", SS2: "ss", SS3: "ss",
};
const CRECHE_SUBJECTS = ["Numeracy/Maths", "CLL", "Song & Rhymes", "Gen. Subject", "Arabic"];
const KG_SUBJECTS = ["CLL", "N/Maths", "SED", "PSED", "CHL", "CCA", "Arabic", "Song/Rhyme", "KUW", "PHD"];
const NURSERY_SUBJECTS = ["CLL", "N/Maths", "SED", "SHD", "CHL", "Pre-Science", "Arabic", "Discovery", "CCA", "H/W", "Story", "Song & Rhyme"];
const BASIC_SUBJECTS = ["English Studies", "Mathematics", "BST", "NVE", "PVS", "Literature", "IRS", "Arabic", "Yoruba", "Agric Science", "Home Economics", "Civic Education", "Social Studies", "CCA", "ICT", "PHE", "Quantitative Aptitude", "Verbal Aptitude"];
// Extra subjects for one specific class only (added on top of its group list)
const CLASS_EXTRA_SUBJECTS = {
  N1: ["PHD"],
  N2: ["PSED", "KUW", "ICT", "Arabic", "Hand Writing"],
  Basic1: ["H/W", "Arabic"],
};
// Subjects removed from one specific class only (taken off its group list)
const CLASS_EXCLUDED_SUBJECTS = {
  N2: ["Pre-Science", "Discovery"],
};
const JSS_SUBJECTS = ["English Studies", "Mathematics", "BST", "CCA", "PHE", "ICT", "Social Studies", "Civic Education", "IRS", "Arabiyah", "Yoruba", "Business Studies", "Home Economics", "Agric Science"];
const SS_CORE = ["Mathematics", "English Language", "Civic Education", "Arabiyah"];
const TRADE_SUBJECTS = ["Electrical Installation", "Cosmetology", "Barbing & Hairdressing", "Data Processing", "Insurance", "Animal Husbandry", "Crop Husbandry", "Refrigeration"];
const DEPARTMENTS = ["STEM", "Business", "Humanities"];
const DEPARTMENT_SUBJECTS = {
  STEM: { prerequisite: ["Physics", "Chemistry", "Biology"], elective: ["Economics", "Further Mathematics", "Technical Drawing", "Agric Science", "ICT"] },
  Business: { prerequisite: ["Financial Accounting", "Commerce", "Economics"], elective: ["Biology", "Further Mathematics", "Yoruba", "Government", "Marketing"] },
  Humanities: { prerequisite: ["Literature-in-English", "IRS", "Yoruba", "Government"], elective: ["Economics", "Further Mathematics", "Geography"] },
};
function subjectsForClass(className, department) {
  const group = CLASS_GROUP[className];
  const excluded = CLASS_EXCLUDED_SUBJECTS[className] || [];
  if (group === "creche") return CRECHE_SUBJECTS;
  if (group === "kg") return KG_SUBJECTS;
  if (group === "nursery") return [...new Set([...NURSERY_SUBJECTS, ...(CLASS_EXTRA_SUBJECTS[className] || [])])].filter((s) => !excluded.includes(s));
  if (group === "basic") return [...new Set([...BASIC_SUBJECTS, ...(CLASS_EXTRA_SUBJECTS[className] || [])])].filter((s) => !excluded.includes(s));
  if (group === "jss") return JSS_SUBJECTS;
  if (group === "ss") {
    const dept = DEPARTMENT_SUBJECTS[department];
    return dept ? [...SS_CORE, ...dept.prerequisite, ...dept.elective] : SS_CORE;
  }
  return [];
}
function subjectsForStudent(student) {
  const group = CLASS_GROUP[student.className];
  if (group !== "ss") return subjectsForClass(student.className, student.department);
  const dept = DEPARTMENT_SUBJECTS[student.department];
  if (!dept) return SS_CORE;
  const electives = (student.electives && student.electives.length) ? student.electives : dept.elective;
  const subjects = [...SS_CORE, ...dept.prerequisite, ...electives];
  if (student.tradeSubject) subjects.push(student.tradeSubject);
  return subjects;
}
const ALL_SUBJECTS = [...new Set([
  ...CRECHE_SUBJECTS, ...KG_SUBJECTS, ...NURSERY_SUBJECTS, ...BASIC_SUBJECTS, ...Object.values(CLASS_EXTRA_SUBJECTS).flat(), ...JSS_SUBJECTS, ...SS_CORE,
  ...Object.values(DEPARTMENT_SUBJECTS).flatMap((d) => [...d.prerequisite, ...d.elective]),
  ...TRADE_SUBJECTS,
])];
const TERMS = ["1st Term", "2nd Term", "3rd Term"];
const NEXT_CLASS = {
  Creche: "KG1", KG1: "KG2", KG2: "N1", N1: "N2", N2: "Basic1",
  Basic1: "Basic2", Basic2: "Basic3", Basic3: "Basic4", Basic4: "Basic5", Basic5: "JSS1",
  JSS1: "JSS2", JSS2: "JSS3", JSS3: "SS1",
  SS1: "SS2", SS2: "SS3", SS3: "Graduated",
};

// Scoring model: classes that sit CBT (JSS & SS) split as C.A 40 + CBT 20 + Paper-based 40 = 100.
// Basic/Primary and below never sit CBT, so they split as C.A 40 + Paper-based 60 = 100.
// Creche is graded with teacher comments only (no scores, grades, totals or positions).
function isCommentClass(className) {
  return CLASS_GROUP[className] === "creche";
}
function isCommentResult(r) {
  return !!r && typeof r.comment === "string";
}
function isCbtClass(className) {
  const group = CLASS_GROUP[className];
  return group === "jss" || group === "ss";
}
function theoryMaxFor(className) {
  return isCbtClass(className) ? 40 : 60;
}

function gradeFor(score) {
  const n = Number(score);
  if (n >= 70) return { grade: "A", remark: "Excellent" };
  if (n >= 60) return { grade: "B", remark: "Very Good" };
  if (n >= 50) return { grade: "C", remark: "Good" };
  if (n >= 45) return { grade: "D", remark: "Pass" };
  if (n >= 40) return { grade: "E", remark: "Fair" };
  return { grade: "F", remark: "Fail" };
}

// Subject/term names are compared ignoring capital letters and extra spaces.
const normKey = (x) => String(x || "").trim().toLowerCase().replace(/\s+/g, " ");
function getCbtScore(studentId, subject, term, exams, examAttempts) {
  const examIds = exams.filter((e) => normKey(e.subject) === normKey(subject) && normKey(e.term) === normKey(term)).map((e) => e.id);
  if (examIds.length === 0) return null;
  const attempts = examAttempts.filter((a) => a.studentId === studentId && examIds.includes(a.examId));
  if (attempts.length === 0) return null;
  return Math.min(attempts.reduce((sum, a) => sum + Number(a.score || 0), 0), 20);
}
function resultTotal(result, cbt) {
  const ca = Number(result?.ca || 0);
  const theory = Number(result?.theory || 0);
  return ca + (cbt || 0) + theory;
}

// Finds a student's result row. If none exists yet but a CBT score does,
// returns a blank row so the CBT score still counts.
function findResultRow(results, studentId, subject, term, exams, examAttempts) {
  const r = results.find((rr) => rr.studentId === studentId && rr.subject === subject && rr.term === term);
  if (r) return r;
  return getCbtScore(studentId, subject, term, exams, examAttempts) !== null
    ? { id: `cbt-${studentId}-${subject}-${term}`, studentId, subject, term, ca: "", theory: "" }
    : null;
}

function annualAverage(studentId, subjects, results, exams, examAttempts) {
  const perSubject = subjects.map((subj) => {
    const perTerm = TERMS.map((t) => {
      const r = findResultRow(results, studentId, subj, t, exams, examAttempts);
      if (!r) return null;
      const cbt = getCbtScore(studentId, subj, t, exams, examAttempts);
      return resultTotal(r, cbt);
    }).filter((v) => v !== null);
    return perTerm.length ? perTerm.reduce((a, b) => a + b, 0) / perTerm.length : null;
  }).filter((v) => v !== null);
  return perSubject.length ? perSubject.reduce((a, b) => a + b, 0) / perSubject.length : null;
}

function ledgerFor(studentId, feeLedger) {
  return feeLedger.filter((e) => e.studentId === studentId).sort((a, b) => (a.date || "").localeCompare(b.date || ""));
}
function ledgerTotals(entries) {
  const charged = entries.filter((e) => e.type === "charge").reduce((s, e) => s + Number(e.amount || 0), 0);
  const paid = entries.filter((e) => e.type === "payment").reduce((s, e) => s + Number(e.amount || 0), 0);
  return { charged, paid, balance: charged - paid };
}

// ---- Payment receipts ----
function receiptNoFor(entry) {
  const d = String(entry.date || "").replace(/-/g, "");
  return `RCT-${d || "00000000"}-${String(entry.id || "").slice(-4).toUpperCase()}`;
}
function naira(n) {
  return `₦${Number(n || 0).toLocaleString()}`;
}
function amountInWords(amount) {
  const n = Math.floor(Number(amount) || 0);
  if (n === 0) return "Zero Naira only";
  const ones = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"];
  const tens = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"];
  const below1000 = (x) => {
    let out = "";
    if (x >= 100) { out += `${ones[Math.floor(x / 100)]} Hundred`; x %= 100; if (x) out += " and "; }
    if (x >= 20) { out += tens[Math.floor(x / 10)]; if (x % 10) out += `-${ones[x % 10]}`; }
    else if (x > 0) out += ones[x];
    return out;
  };
  const units = [[1e9, "Billion"], [1e6, "Million"], [1e3, "Thousand"]];
  let rest = n;
  const parts = [];
  units.forEach(([size, name]) => {
    if (rest >= size) { parts.push(`${below1000(Math.floor(rest / size))} ${name}`); rest %= size; }
  });
  if (rest > 0) parts.push(below1000(rest));
  const kobo = Math.round((Number(amount) - n) * 100);
  return `${parts.join(", ").replace(/, ([^,]*)$/, rest > 0 && rest < 100 && parts.length > 1 ? " and $1" : ", $1")} Naira${kobo > 0 ? ` and ${kobo} Kobo` : ""} only`;
}

const latestStudents = async (fallback) => {
  try {
    const v = await getItem("students");
    return Array.isArray(v) ? v : fallback;
  } catch {
    return fallback;
  }
};

async function hashCode(text) {
  const enc = new TextEncoder().encode(text);
  const buf = await window.crypto.subtle.digest("SHA-256", enc);
  return Array.from(new Uint8Array(buf)).map((b) => b.toString(16).padStart(2, "0")).join("");
}

function compressImageToBlob(file, maxSize = 300, quality = 0.75) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const img = new Image();
      img.onload = () => {
        let w = img.width, h = img.height;
        if (w > h) { if (w > maxSize) { h = Math.round((h * maxSize) / w); w = maxSize; } }
        else if (h > maxSize) { w = Math.round((w * maxSize) / h); h = maxSize; }
        const canvas = document.createElement("canvas");
        canvas.width = w; canvas.height = h;
        canvas.getContext("2d").drawImage(img, 0, 0, w, h);
        canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error("Compression failed"))), "image/jpeg", quality);
      };
      img.onerror = reject;
      img.src = e.target.result;
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

function PhotoUpload({ value, onChange, label, maxSize = 300, shape = "circle" }) {
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const handleFile = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusy(true);
    setError("");
    try {
      const blob = await compressImageToBlob(file, maxSize, 0.75);
      const url = await uploadPhoto(blob);
      if (url) onChange(url);
      else setError("Upload failed — try again.");
    } catch {
      setError("Couldn't process that image — try again.");
    }
    setBusy(false);
  };
  return (
    <div className="flex items-center gap-3 flex-wrap">
      {value ? (
        <img src={value} alt={label} className={`w-14 h-14 object-cover border border-[#EFE9DA] ${shape === "circle" ? "rounded-full" : "rounded-md bg-white"}`} />
      ) : (
        <div className={`w-14 h-14 flex items-center justify-center bg-[#F5F1E6] text-[#6E8F80] text-[9px] text-center border border-dashed border-[#EFE9DA] ${shape === "circle" ? "rounded-full" : "rounded-md"}`}>{label}</div>
      )}
      <label className="text-xs text-[#0B4F3C] hover:underline cursor-pointer">
        {busy ? "Uploading…" : value ? "Change" : "Upload"}
        <input type="file" accept="image/*" onChange={handleFile} className="hidden" disabled={busy} />
      </label>
      {value && <button type="button" onClick={() => onChange("")} className="text-xs text-[#B0532B] hover:underline">Remove</button>}
      {error && <p className="w-full text-[10px] text-[#B0532B]">{error}</p>}
    </div>
  );
}

function Rosette({ size = 20, className = "" }) {
  return (
    <svg width={size} height={size} viewBox="0 0 24 24" className={className} fill="currentColor">
      <path d="M12 0 L14.5 8 L22 5.5 L16.5 12 L22 18.5 L14.5 16 L12 24 L9.5 16 L2 18.5 L7.5 12 L2 5.5 L9.5 8 Z" />
    </svg>
  );
}
function StarField() {
  return (
    <svg className="absolute inset-0 w-full h-full opacity-[0.05] pointer-events-none" preserveAspectRatio="xMidYMid slice">
      <pattern id="stars" width="60" height="60" patternUnits="userSpaceOnUse">
        <path d="M30 12 L33.5 24 L46 20 L37 30 L46 40 L33.5 36 L30 48 L26.5 36 L14 40 L23 30 L14 20 L26.5 24 Z" fill="#C9A227" />
      </pattern>
      <rect width="100%" height="100%" fill="url(#stars)" />
    </svg>
  );
}
const inputCls = "border border-[#EFE9DA] rounded-md px-3 py-2 text-sm focus:outline-none focus:border-[#C9A227] bg-white";

// Lets deep components save one result row safely (set inside App).
const resultSaver = { fn: null };
// Lets the teacher results table delete one unwanted CBT score (set inside App).
const attemptDeleter = { fn: null };
// Lets the teacher portal add / lock / unlock theory exams safely (set inside App).
const theoryTools = { patch: null, add: null };

// ---------- Root ----------
// School name shown across the app. Set in Admin > Settings.
// VITE_SCHOOL_NAME (set only on the demo in Vercel) replaces the SNA default.
const ENV_SCHOOL = import.meta.env.VITE_SCHOOL_NAME;
const SCHOOL = { name: ENV_SCHOOL || "Sealed Nectar Academy", bismillah: !ENV_SCHOOL };

export default function App() {
  const [loading, setLoading] = useState(true);
  const [role, setRole] = useState(null);
  const [session, setSession] = useState(null);
  const [students, setStudents] = useState([]);
  const [teachers, setTeachers] = useState([]);
  const [attendance, setAttendance] = useState([]);
  const [results, setResults] = useState([]);
  const [fees, setFees] = useState([]);
  const [exams, setExams] = useState([]);
  const [examAttempts, setExamAttempts] = useState([]);
  const [theoryExams, setTheoryExams] = useState([]);
  const [questionBank, setQuestionBank] = useState([]);
  const [schoolSettings, setSchoolSettings] = useState({ directorName: "", directorTitle: "Director of Studies", directorSignature: "", statement: "", phone: "", address: "Ota, Ogun State, Nigeria" });
  SCHOOL.name = schoolSettings?.schoolName?.trim() || ENV_SCHOOL || "Sealed Nectar Academy";
  SCHOOL.bismillah = schoolSettings?.showBismillah ?? !ENV_SCHOOL;
  const [feeStructures, setFeeStructures] = useState([]);
  const [notes, setNotes] = useState([]);
  const [liveClasses, setLiveClasses] = useState([]);
  const [feeLedger, setFeeLedger] = useState([]);
  const [newsPosts, setNewsPosts] = useState([]);
  const [galleryPhotos, setGalleryPhotos] = useState([]);
  const [staffMembers, setStaffMembers] = useState([]);
  const [adminAuth, setAdminAuth] = useState(undefined);
  const [reportCard, setReportCard] = useState(null);
  const [broadsheet, setBroadsheet] = useState(null);
  const [idCardView, setIdCardView] = useState(null);
  const [billView, setBillView] = useState(null);
  const [bulkView, setBulkView] = useState(null);
  const [receiptView, setReceiptView] = useState(null);
  const [busRoutes, setBusRoutes] = useState([]);
  const [busListView, setBusListView] = useState(null);
  const [alumni, setAlumni] = useState([]);
  const [hostels, setHostels] = useState([]);
  const [hostelListView, setHostelListView] = useState(null);

  useEffect(() => {
    (async () => {
      const [s, t, a, r, f, aa, ex, ea, te, qb, ss, fs, nt, lc, fl, np, gp, sm, br, al, ho] = await Promise.all([
        load("students", []), load("teachers", []), load("attendance", []),
        load("results", []), load("fees", []), load("adminAuth", null),
        load("exams", []), load("examAttempts", []), load("theoryExams", []), load("questionBank", []),
        load("schoolSettings", { directorName: "", directorTitle: "Director of Studies", directorSignature: "", statement: "", phone: "", address: "Ota, Ogun State, Nigeria" }),
        load("feeStructures", []), load("notes", []), load("liveClasses", []), load("feeLedger", []),
        load("newsPosts", []), load("galleryPhotos", []), load("staffMembers", []), load("busRoutes", []), load("alumni", []), load("hostels", []),
      ]);
      setStudents(s); setTeachers(t); setAttendance(a); setResults(r); setFees(f); setAdminAuth(aa);
      setExams(ex); setExamAttempts(ea); setTheoryExams(te); setQuestionBank(qb);
      setSchoolSettings(ss); setFeeStructures(fs); setNotes(nt); setLiveClasses(lc);
      setNewsPosts(np); setGalleryPhotos(gp); setStaffMembers(sm); setBusRoutes(Array.isArray(br) ? br : []); setAlumni(Array.isArray(al) ? al : []); setHostels(Array.isArray(ho) ? ho : []);
      if (fl.length === 0 && f.length > 0) {
        const migrated = [];
        f.forEach((rec) => {
          if (Number(rec.due) > 0) migrated.push({ id: uid(), studentId: rec.studentId, type: "charge", amount: rec.due, term: rec.term, description: `${rec.term} fees`, date: new Date().toISOString().slice(0, 10) });
          if (Number(rec.paid) > 0) migrated.push({ id: uid(), studentId: rec.studentId, type: "payment", amount: rec.paid, term: rec.term, description: "Migrated payment record", date: new Date().toISOString().slice(0, 10) });
        });
        setFeeLedger(migrated);
        save("feeLedger", migrated);
      } else {
        setFeeLedger(fl);
      }
      setLoading(false);
    })();
  }, []);

  const persist = {
    students: (v) => { setStudents(v); save("students", v); },
    teachers: (v) => { setTeachers(v); save("teachers", v); },
    attendance: (v) => { setAttendance(v); save("attendance", v); },
    results: (v) => { setResults(v); save("results", v); },
    fees: (v) => { setFees(v); save("fees", v); },
    adminAuth: (v) => { setAdminAuth(v); save("adminAuth", v); },
    exams: (v) => { setExams(v); save("exams", v); },
    examAttempts: (v) => { setExamAttempts(v); save("examAttempts", v); },
    // Opens/closes (or edits one field of) a single exam without rewriting the whole exams list.
    patchExam: async (id, patch) => {
      const ok = await patchItem("exams", id, patch);
      if (ok) {
        setExams((prev) => prev.map((e) => (e.id === id ? { ...e, ...patch } : e)));
        return true;
      }
      // Fallback (database function missing): update the whole list the old way.
      setExams((prev) => {
        const next = prev.map((e) => (e.id === id ? { ...e, ...patch } : e));
        save("exams", next);
        return next;
      });
      return false;
    },
    // Students' devices re-read the exam list so newly opened exams appear without logging in again.
    reloadExams: async () => {
      const v = await getItem("exams");
      if (Array.isArray(v)) setExams(v);
    },
    // Theory exams: add one, lock/unlock one, and let student devices re-read the list.
    addTheoryExam: async (exam) => {
      const ok = await appendItem("theoryExams", exam);
      if (ok) setTheoryExams((prev) => (prev.some((t) => t.id === exam.id) ? prev : [...prev, exam]));
      else window.alert("Could not save the theory exam. Check your internet and try again.");
      return ok;
    },
    patchTheoryExam: async (id, patch) => {
      const ok = await patchItem("theoryExams", id, patch);
      if (ok) setTheoryExams((prev) => prev.map((t) => (t.id === id ? { ...t, ...patch } : t)));
      else window.alert("Could not update the theory exam. Check your internet and try again.");
      return ok;
    },
    reloadTheoryExams: async () => {
      const v = await getItem("theoryExams");
      if (Array.isArray(v)) setTheoryExams(v);
    },
    // Deletes ONE unwanted CBT attempt (the student can then take the exam again if it is open).
    deleteExamAttempt: async (id) => {
      const ok = await deleteAttemptRow(id);
      if (ok) setExamAttempts((prev) => prev.filter((a) => a.id !== id));
      else window.alert("Could not delete the score. Check your internet and try again.");
      return ok;
    },
    // Saves ONE result row (CA / theory) in a single database step, so two teachers or two quick
    // saves never overwrite each other's results.
    saveResult: async (studentId, subject, term, patch) => {
      const newId = uid();
      const ok = await upsertResultRow(studentId, subject, term, patch, newId);
      setResults((prev) => {
        const ex = prev.find((r) => r.studentId === studentId && r.subject === subject && r.term === term);
        const next = ex
          ? prev.map((r) => (r.id === ex.id ? { ...r, ...patch } : r))
          : [...prev, { id: newId, studentId, subject, term, ca: "", theory: "", ...patch }];
        if (!ok) save("results", next); // fallback if the database function is missing
        return next;
      });
      return ok;
    },
    // Adds ONE attempt inside the database (never overwrites other students' scores).
    addExamAttempt: async (attempt) => {
      const ok = await appendItem("examAttempts", attempt);
      if (ok) setExamAttempts((prev) => (prev.some((a) => a.id === attempt.id) ? prev : [...prev, attempt]));
      return ok;
    },
    theoryExams: (v) => { setTheoryExams(v); save("theoryExams", v); },
    questionBank: (v) => { setQuestionBank(v); save("questionBank", v); },
    schoolSettings: (v) => { setSchoolSettings(v); save("schoolSettings", v); },
    feeStructures: (v) => { setFeeStructures(v); save("feeStructures", v); },
    notes: (v) => { setNotes(v); save("notes", v); },
    liveClasses: (v) => { setLiveClasses(v); save("liveClasses", v); },
    feeLedger: (v) => { setFeeLedger(v); save("feeLedger", v); },
    newsPosts: (v) => { setNewsPosts(v); save("newsPosts", v); },
    galleryPhotos: (v) => { setGalleryPhotos(v); save("galleryPhotos", v); },
    staffMembers: (v) => { setStaffMembers(v); save("staffMembers", v); },
    busRoutes: (v) => { setBusRoutes(v); save("busRoutes", v); },
    alumni: (v) => { setAlumni(v); save("alumni", v); },
    hostels: (v) => { setHostels(v); save("hostels", v); },
  };

  resultSaver.fn = persist.saveResult;
  attemptDeleter.fn = persist.deleteExamAttempt;
  theoryTools.patch = persist.patchTheoryExam;
  theoryTools.add = persist.addTheoryExam;

  // Staff, admin and parent screens re-read CBT scores regularly so saved scores always show.
  useEffect(() => {
    if (!role || role === "student") return undefined;
    const refresh = async (withResults) => {
      const v = await getItem("examAttempts");
      if (Array.isArray(v)) setExamAttempts(v);
      if (role === "admin" || withResults) {
        const r = await getItem("results");
        if (Array.isArray(r)) setResults(r);
      }
      if (role === "admin") {
        const st = await getItem("students");
        if (Array.isArray(st)) setStudents(st);
      }
    };
    refresh(true);
    const id = setInterval(() => refresh(false), 30000);
    const onVis = () => { if (!document.hidden) refresh(true); };
    document.addEventListener("visibilitychange", onVis);
    return () => { clearInterval(id); document.removeEventListener("visibilitychange", onVis); };
  }, [role]);

  // Notices when a new version of the app has been published.
  const [updateReady, setUpdateReady] = useState(false);
  useEffect(() => {
    const cur = document.querySelector('script[type="module"][src*="/assets/"]');
    const curSrc = cur ? cur.getAttribute("src") : null;
    if (!curSrc) return undefined;
    const check = async () => {
      try {
        const r = await fetch("/index.html?v=" + Date.now(), { cache: "no-store" });
        const html = await r.text();
        const m = html.match(/src="(\/assets\/[^"]+\.js)"/);
        if (m && m[1] !== curSrc) setUpdateReady(true);
      } catch (e) { /* offline: try again later */ }
    };
    check();
    const id = setInterval(check, 60000);
    const onVis = () => { if (!document.hidden) check(); };
    document.addEventListener("visibilitychange", onVis);
    return () => { clearInterval(id); document.removeEventListener("visibilitychange", onVis); };
  }, []);
  // Students reload by themselves, but never in the middle of an exam.
  useEffect(() => {
    if (!updateReady || role !== "student") return undefined;
    const id = setInterval(() => { if (!window.__examActive) window.location.reload(); }, 3000);
    return () => clearInterval(id);
  }, [updateReady, role]);
  // Everyone else gets a bar they can tap, so nobody loses a half-filled form.
  useEffect(() => {
    if (!updateReady || role === "student") return undefined;
    const bar = document.createElement("div");
    bar.setAttribute("style", "position:fixed;left:12px;right:12px;bottom:12px;z-index:9999;background:#0B4F3C;color:#fff;padding:12px 16px;border-radius:10px;font:14px sans-serif;display:flex;justify-content:space-between;align-items:center;gap:12px;box-shadow:0 4px 16px rgba(0,0,0,.3)");
    bar.innerHTML = '<span>A new version of the SMS is ready.</span><button style="background:#C9A227;color:#0B4F3C;border:0;border-radius:8px;padding:8px 14px;font-weight:600">Update now</button>';
    bar.querySelector("button").onclick = () => window.location.reload();
    document.body.appendChild(bar);
    return () => { bar.remove(); };
  }, [updateReady, role]);

  const logout = () => { setRole(null); setSession(null); };

  if (loading) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#0B4F3C]">
        <div className="text-[#C9A227] flex flex-col items-center gap-3">
          <Rosette size={32} className="animate-spin" />
          <span className="font-serif tracking-wide">Loading…</span>
        </div>
      </div>
    );
  }

  if (reportCard) {
    return (
      <ReportCardPrint
        student={students.find((s) => s.id === reportCard.studentId)}
        term={reportCard.term}
        results={results}
        attendance={attendance}
        feeLedger={feeLedger}
        exams={exams}
        examAttempts={examAttempts}
        schoolSettings={schoolSettings}
        onBack={() => setReportCard(null)}
      />
    );
  }

  if (broadsheet) {
    return (
      <BroadsheetPrint
        {...broadsheet}
        students={students}
        results={results}
        exams={exams}
        examAttempts={examAttempts}
        onBack={() => setBroadsheet(null)}
      />
    );
  }

  if (idCardView) {
    return (
      <IdCardPrint
        type={idCardView.type}
        items={idCardView.type === "student" ? students.filter((s) => idCardView.ids.includes(s.id)) : teachers.filter((t) => idCardView.ids.includes(t.id))}
        schoolSettings={schoolSettings}
        onBack={() => setIdCardView(null)}
      />
    );
  }

  if (hostelListView) {
    return (
      <HostelListPrint
        hostel={hostels.find((h) => h.id === hostelListView.hostelId)}
        students={students}
        onBack={() => setHostelListView(null)}
      />
    );
  }

  if (busListView) {
    return (
      <BusListPrint
        route={busRoutes.find((r) => r.id === busListView.routeId)}
        students={students}
        onBack={() => setBusListView(null)}
      />
    );
  }

  if (receiptView) {
    return (
      <ReceiptPrint
        student={students.find((s) => s.id === receiptView.studentId)}
        entryId={receiptView.entryId}
        feeLedger={feeLedger}
        schoolSettings={schoolSettings}
        onBack={() => setReceiptView(null)}
      />
    );
  }

  if (bulkView) {
    const pick = (id) => students.find((s) => s.id === id);
    return (
      <div className="bulk-pages bg-[#E9E4D6]">
        <style>{".bulk-pages .bulk-item .no-print { display: none !important; } .bulk-item > div { min-height: 0 !important; } @media print { .bulk-bar { display: none !important; } .bulk-item { break-after: page; } .bulk-item:last-child { break-after: auto; } }"}</style>
        <div className="bulk-bar sticky top-0 bg-white p-3 flex justify-between">
          <button className="text-sm underline" onClick={() => setBulkView(null)}>Back</button>
          <button className="px-4 py-2 text-sm rounded-md bg-[#0B4F3C] text-white" onClick={() => { const old = document.title; document.title = bulkView.name; window.print(); document.title = old; }}>Save all as one PDF</button>
        </div>
        {bulkView.ids.map((id) => (
          <React.Fragment key={id}>
            {bulkView.kind !== "bill" && <div className="bulk-item"><ReportCardPrint student={pick(id)} term={bulkView.term} results={results} attendance={attendance} feeLedger={feeLedger} exams={exams} examAttempts={examAttempts} schoolSettings={schoolSettings} /></div>}
            {bulkView.kind !== "report" && <div className="bulk-item"><BillPrint student={pick(id)} term={bulkView.term} feeLedger={feeLedger} feeStructures={feeStructures} busRoutes={busRoutes} hostels={hostels} schoolSettings={schoolSettings} /></div>}
          </React.Fragment>
        ))}
      </div>
    );
  }

  if (billView) {
    return (
      <BillPrint
        student={students.find((s) => s.id === billView.studentId)}
        term={billView.term}
        feeLedger={feeLedger}
        feeStructures={feeStructures}
        busRoutes={busRoutes}
        hostels={hostels}
        schoolSettings={schoolSettings}
        onBack={() => setBillView(null)}
      />
    );
  }

  if (!role) return <RoleSelect onSelect={setRole} />;

  return (
    <div className="min-h-screen bg-[#FBF8F1] text-[#1D2B26]">
      <TopBar role={role} onExit={logout} />
      {role === "admin" && (
        session?.type === "admin" ? (
          <AdminView
            schoolRole={session.schoolRole}
            students={students} setStudents={persist.students}
            teachers={teachers} setTeachers={persist.teachers}
            feeLedger={feeLedger} setFeeLedger={persist.feeLedger}
            newsPosts={newsPosts} setNewsPosts={persist.newsPosts}
            galleryPhotos={galleryPhotos} setGalleryPhotos={persist.galleryPhotos}
            staffMembers={staffMembers} setStaffMembers={persist.staffMembers}
            busRoutes={busRoutes} setBusRoutes={persist.busRoutes}
            alumni={alumni} setAlumni={persist.alumni}
            hostels={hostels} setHostels={persist.hostels}
            onOpenHostelList={(hostelId) => setHostelListView({ hostelId })}
            onOpenBusList={(routeId) => setBusListView({ routeId })}
            feeStructures={feeStructures} setFeeStructures={persist.feeStructures}
            results={results} attendance={attendance}
            exams={exams} examAttempts={examAttempts}
            adminAuth={adminAuth} setAdminAuth={persist.adminAuth}
            schoolSettings={schoolSettings} setSchoolSettings={persist.schoolSettings}
            onOpenReportCard={(studentId, term) => setReportCard({ studentId, term })}
            onOpenBulk={setBulkView}
            onOpenBroadsheet={(className, department, term) => setBroadsheet({ className, department, term })}
            onOpenIdCards={(type, ids) => setIdCardView({ type, ids })}
            onOpenBill={(studentId, term) => setBillView({ studentId, term })}
            onOpenReceipt={(studentId, entryId) => setReceiptView({ studentId, entryId })}
          />
        ) : (
          <AdminGate adminAuth={adminAuth} setAdminAuth={persist.adminAuth} onSuccess={(schoolRole) => setSession({ type: "admin", schoolRole })} />
        )
      )}
      {role === "teacher" && (
        session?.type === "teacher" ? (
          <TeacherView
            teacher={teachers.find((t) => t.id === session.teacherId)}
            students={students}
            attendance={attendance} setAttendance={persist.attendance}
            results={results} setResults={persist.results}
            exams={exams} setExams={persist.exams} patchExam={persist.patchExam}
            examAttempts={examAttempts}
            theoryExams={theoryExams} setTheoryExams={persist.theoryExams}
            questionBank={questionBank} setQuestionBank={persist.questionBank}
            notes={notes} setNotes={persist.notes}
            liveClasses={liveClasses} setLiveClasses={persist.liveClasses}
          />
        ) : (
          <TeacherGate teachers={teachers} onSuccess={(teacherId) => setSession({ type: "teacher", teacherId })} />
        )
      )}
      {role === "student" && (
        session?.type === "student" ? (
          <StudentView
            student={students.find((s) => s.id === session.studentId)}
            exams={exams} examAttempts={examAttempts} addExamAttempt={persist.addExamAttempt} reloadExams={persist.reloadExams}
            theoryExams={theoryExams} reloadTheoryExams={persist.reloadTheoryExams}
            notes={notes} liveClasses={liveClasses}
          />
        ) : (
          <StudentGate students={students} onSuccess={(studentId) => setSession({ type: "student", studentId })} />
        )
      )}
      {role === "parent" && (
        session?.type === "parent" ? (
          <ParentView
            student={students.find((s) => s.id === session.studentId)}
            attendance={attendance} results={results} feeLedger={feeLedger}
            exams={exams} examAttempts={examAttempts}
            notes={notes} liveClasses={liveClasses} busRoutes={busRoutes} hostels={hostels}
            onOpenReportCard={(studentId, term) => setReportCard({ studentId, term })}
            onOpenBill={(studentId, term) => setBillView({ studentId, term })}
            onOpenReceipt={(studentId, entryId) => setReceiptView({ studentId, entryId })}
          />
        ) : (
          <ParentGate students={students} onSuccess={(studentId) => setSession({ type: "parent", studentId })} />
        )
      )}
    </div>
  );
}

// ---------- Role select (landing) ----------
function RoleSelect({ onSelect }) {
  const roles = [
    { key: "admin", label: "Admin & Accounts", desc: "Manage students, staff and fee records", icon: Wallet },
    { key: "teacher", label: "Teacher Portal", desc: "Take attendance, enter results and set exams", icon: ClipboardList },
    { key: "student", label: "Student Portal", desc: "Write CBT exams and view scores", icon: GraduationCap },
    { key: "parent", label: "Parent Portal", desc: "View your child's progress", icon: Users },
  ];
  return (
    <div className="min-h-screen relative bg-[#0B4F3C] flex items-center justify-center p-6 overflow-hidden">
      <StarField />
      <div className="relative z-10 w-full max-w-md">
        <div className="text-center mb-10">
          <div className="flex justify-center gap-1 mb-4 text-[#C9A227]">
            <Rosette size={14} /><Rosette size={20} /><Rosette size={14} />
          </div>
          {SCHOOL.bismillah && <p className="text-[#C9A227]/80 text-xs tracking-[0.25em] uppercase mb-2">Bismillah</p>}
          <h1 className="font-serif text-3xl text-[#FBF8F1] leading-tight">{SCHOOL.name}</h1>
          <p className="text-[#8FB5A5] text-sm mt-2">School Management System · Ota, Ogun State</p>
        </div>
        <div className="space-y-3">
          {roles.map((r) => (
            <button key={r.key} onClick={() => onSelect(r.key)}
              className="w-full flex items-center gap-4 bg-[#0F5D46] hover:bg-[#136B50] border border-[#C9A227]/25 hover:border-[#C9A227]/60 rounded-lg px-5 py-4 text-left transition-colors group">
              <div className="w-10 h-10 rounded-full bg-[#C9A227]/15 flex items-center justify-center flex-shrink-0">
                <r.icon size={18} className="text-[#C9A227]" />
              </div>
              <div className="flex-1">
                <div className="text-[#FBF8F1] font-medium">{r.label}</div>
                <div className="text-[#8FB5A5] text-xs mt-0.5">{r.desc}</div>
              </div>
              <ChevronRight size={16} className="text-[#8FB5A5] group-hover:text-[#C9A227] transition-colors" />
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}

function TopBar({ role, onExit }) {
  const titles = { admin: "Admin & Accounts", teacher: "Teacher Portal", parent: "Parent Portal", student: "Student Portal" };
  return (
    <div className="bg-[#0B4F3C] text-[#FBF8F1] px-5 py-4 flex items-center justify-between sticky top-0 z-20 shadow-md">
      <div className="flex items-center gap-2.5">
        <Rosette size={18} className="text-[#C9A227]" />
        <div>
          <div className="font-serif text-base leading-none">{SCHOOL.name}</div>
          <div className="text-[#8FB5A5] text-[11px] mt-1">{titles[role]}</div>
        </div>
      </div>
      <button onClick={onExit} className="flex items-center gap-1.5 text-[#8FB5A5] hover:text-[#C9A227] text-sm transition-colors">
        <LogOut size={14} /> {role === "parent" ? "Switch" : "Log out"}
      </button>
    </div>
  );
}

function Section({ title, action, children }) {
  return (
    <div className="mb-6">
      <div className="flex items-center justify-between mb-3">
        <h2 className="font-serif text-lg text-[#0B4F3C] flex items-center gap-2">
          <span className="w-1 h-5 bg-[#C9A227] rounded-full inline-block" />{title}
        </h2>
        {action}
      </div>
      {children}
    </div>
  );
}
function EmptyState({ text }) {
  return <div className="text-center py-10 text-[#6E8F80] text-sm border border-dashed border-[#C9A227]/30 rounded-lg">{text}</div>;
}

// ================= AUTH GATES =================
function AuthCard({ children }) {
  return (
    <div className="max-w-sm mx-auto px-4 py-12">
      <div className="bg-white border border-[#EFE9DA] rounded-xl p-6">{children}</div>
    </div>
  );
}

const adminDb = createClient(import.meta.env.VITE_SUPABASE_URL, import.meta.env.VITE_SUPABASE_ANON_KEY, { auth: { persistSession: false, storageKey: "admin-auth" } });

function ChangePassword() {
  const [open, setOpen] = useState(false);
  const [f, setF] = useState({ email: "", current: "", next: "", again: "" });
  const [msg, setMsg] = useState("");
  const [busy, setBusy] = useState(false);
  const save = async () => {
    if (f.next.length < 8) return setMsg("New password must be at least 8 characters.");
    if (f.next !== f.again) return setMsg("The new passwords do not match.");
    setBusy(true); setMsg("");
    let { error } = await adminDb.auth.signInWithPassword({ email: f.email.trim().toLowerCase(), password: f.current });
    if (!error) {
      ({ error } = await adminDb.auth.updateUser({ password: f.next }));
      await adminDb.auth.signOut({ scope: "local" });
    }
    setBusy(false);
    if (error) return setMsg(error.message);
    setF({ email: "", current: "", next: "", again: "" });
    setMsg("Password changed. Log in with the new password.");
  };
  if (!open) return <button type="button" onClick={() => setOpen(true)} className="block mx-auto mt-3 text-xs underline text-[#0B4F3C]">Change password</button>;
  return (
    <div className="space-y-2 mt-4 border-t border-[#EFE9DA] pt-3">
      <p className="text-sm font-medium text-[#0B4F3C]">Change password</p>
      {[["email", "Email", "email", "username"], ["current", "Current password", "password", "current-password"], ["next", "New password", "password", "new-password"], ["again", "New password again", "password", "new-password"]].map(([key, label, type, auto]) => (
        <input key={key} type={type} autoComplete={auto} placeholder={label} value={f[key]} onChange={(e) => setF({ ...f, [key]: e.target.value })} className={`w-full ${inputCls}`} />
      ))}
      {msg && <p className="text-xs text-[#B0532B]">{msg}</p>}
      <button type="button" disabled={busy || !f.email || !f.current || !f.next} onClick={save} className="w-full bg-[#0B4F3C] text-white text-sm rounded-md py-2.5 disabled:opacity-50">{busy ? "Saving..." : "Save new password"}</button>
    </div>
  );
}

function AdminGate({ onSuccess }) {
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const login = async () => {
    setBusy(true); setError("");
    const { error: authError } = await adminDb.auth.signInWithPassword({ email: email.trim().toLowerCase(), password });
    if (authError) { setBusy(false); setError(authError.message); return; }
    const { data: role, error: roleError } = await adminDb.rpc("my_school_role");
    await adminDb.auth.signOut({ scope: "local" });
    setBusy(false);
    if (roleError) { setError("Could not check your role: " + roleError.message); return; }
    if (role !== "admin" && role !== "bursar") { setError("This account does not have admin access."); return; }
    onSuccess(role);
  };
  return (
    <div className="max-w-sm mx-auto px-4 py-10 space-y-3">
      <h2 className="font-serif text-xl text-[#0B4F3C]">Admin login</h2>
      <input type="email" autoComplete="username" placeholder="Email" value={email} onChange={(e) => setEmail(e.target.value)} className={`${inputCls} w-full`} />
      <input type="password" autoComplete="current-password" placeholder="Password" value={password} onChange={(e) => setPassword(e.target.value)} onKeyDown={(e) => e.key === "Enter" && login()} className={`${inputCls} w-full`} />
      {error && <p className="text-sm text-red-700">{error}</p>}
      <button onClick={login} disabled={busy || !email || !password} className="w-full py-2.5 rounded-md bg-[#0B4F3C] text-white text-sm disabled:opacity-50">{busy ? "Checking..." : "Log in"}</button>
      <ChangePassword />
    </div>
  );
}

function TeacherGate({ teachers, onSuccess }) {
  const [teacherId, setTeacherId] = useState("");
  const [pin, setPin] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [emailError, setEmailError] = useState("");

  const emailLogin = async () => {
    setBusy(true); setEmailError("");
    const { error: authError } = await adminDb.auth.signInWithPassword({ email: email.trim().toLowerCase(), password });
    if (authError) { setBusy(false); return setEmailError(authError.message); }
    const { data: name, error: nameError } = await adminDb.rpc("my_teacher_name");
    await adminDb.auth.signOut({ scope: "local" });
    setBusy(false);
    if (nameError) return setEmailError("Could not check your account: " + nameError.message);
    const clean = (v) => String(v || "").trim().replace(/\s+/g, " ").toLowerCase();
    const matches = name ? teachers.filter((t) => clean(t.name) === clean(name)) : [];
    if (matches.length !== 1) return setEmailError("This email is not linked to a teacher. Ask the admin.");
    onSuccess(matches[0].id);
  };

  const login = async () => {
    const teacher = teachers.find((t) => t.id === teacherId);
    if (!teacher) return setError("Select your name first.");
    setBusy(true);
    const hash = await hashCode(pin);
    setBusy(false);
    if (hash === teacher.pinHash) onSuccess(teacher.id);
    else setError("Incorrect PIN.");
  };

  if (teachers.length === 0) {
    return <AuthCard><p className="text-sm text-[#6E8F80]">No teacher accounts have been set up yet. Ask the admin to add you under Staff.</p></AuthCard>;
  }

  return (
    <AuthCard>
      <div className="flex items-center gap-2 mb-4 text-[#0B4F3C]"><KeyRound size={16} /><span className="font-serif text-lg">Teacher login</span></div>
      <div className="space-y-2">
        <select value={teacherId} onChange={(e) => { setTeacherId(e.target.value); setError(""); }} className={`w-full ${inputCls}`}>
          <option value="">Select your name</option>
          {teachers.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
        </select>
        <input type="password" inputMode="numeric" placeholder="4–6 digit PIN" value={pin} onChange={(e) => setPin(e.target.value)} onKeyDown={(e) => e.key === "Enter" && login()} className={`w-full ${inputCls}`} />
        {error && <p className="text-xs text-[#B0532B]">{error}</p>}
        <button disabled={busy} onClick={login} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2.5 hover:bg-[#136B50] transition-colors disabled:opacity-60">
          {busy ? "Checking…" : "Log in"}
        </button>
        <p className="text-xs text-center text-[#6E8F80] pt-3">Or log in with email</p>
        <input type="email" autoComplete="username" placeholder="Email" value={email} onChange={(e) => setEmail(e.target.value)} className={`w-full ${inputCls}`} />
        <input type="password" autoComplete="current-password" placeholder="Password" value={password} onChange={(e) => setPassword(e.target.value)} onKeyDown={(e) => e.key === "Enter" && emailLogin()} className={`w-full ${inputCls}`} />
        {emailError && <p className="text-xs text-[#B0532B]">{emailError}</p>}
        <button disabled={busy || !email || !password} onClick={emailLogin} className="w-full border border-[#0B4F3C] text-[#0B4F3C] text-sm font-medium rounded-md py-2.5 disabled:opacity-60">Log in with email</button>
        <ChangePassword />
      </div>
    </AuthCard>
  );
}

function StudentGate({ students, onSuccess }) {
  const [admissionNo, setAdmissionNo] = useState("");
  const [pin, setPin] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);

  const login = async () => {
    setBusy(true);
    const list = await latestStudents(students);
    const student = list.find((s) => s.admissionNo.toLowerCase() === admissionNo.trim().toLowerCase());
    if (!student) { setBusy(false); return setError("Admission number not found."); }
    if (!student.pinHash) { setBusy(false); return setError("No login PIN set for you yet. Ask admin to set one."); }
    const hash = await hashCode(pin);
    setBusy(false);
    if (hash !== student.pinHash) return setError("Incorrect PIN.");
    if (!students.some((s) => s.id === student.id)) return setError("School records were updated. Please refresh this page and log in again.");
    onSuccess(student.id);
  };

  return (
    <AuthCard>
      <div className="flex items-center gap-2 mb-4 text-[#0B4F3C]"><GraduationCap size={16} /><span className="font-serif text-lg">Student login</span></div>
      <div className="space-y-2">
        <input placeholder="Admission number" value={admissionNo} onChange={(e) => { setAdmissionNo(e.target.value); setError(""); }} className={`w-full ${inputCls}`} autoFocus />
        <input type="password" inputMode="numeric" placeholder="4–6 digit PIN" value={pin} onChange={(e) => setPin(e.target.value)} onKeyDown={(e) => e.key === "Enter" && login()} className={`w-full ${inputCls}`} />
        {error && <p className="text-xs text-[#B0532B]">{error}</p>}
        <button disabled={busy} onClick={login} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2.5 hover:bg-[#136B50] transition-colors disabled:opacity-60">
          {busy ? "Checking…" : "Log in"}
        </button>
      </div>
    </AuthCard>
  );
}
function ParentGate({ students, onSuccess }) {
  const [admissionNo, setAdmissionNo] = useState("");
  const [pin, setPin] = useState("");
  const [error, setError] = useState("");
  const [info, setInfo] = useState("");
  const [busy, setBusy] = useState(false);
  const [fails, setFails] = useState(0);
  const [lockedUntil, setLockedUntil] = useState(0);
  const [mode, setMode] = useState("login");
  const [phone, setPhone] = useState("");
  const [newPin, setNewPin] = useState("");
  const [newPin2, setNewPin2] = useState("");

  const login = async () => {
    if (Date.now() < lockedUntil) {
      return setError("Too many wrong attempts. Please wait a minute and try again.");
    }
    setBusy(true);
    const list = await latestStudents(students);
    const student = list.find((s) => s.admissionNo.toLowerCase() === admissionNo.trim().toLowerCase());
    const hash = await hashCode(pin);
    setBusy(false);
    if (student && student.pinHash && hash === student.pinHash && students.some((s) => s.id === student.id)) {
      setFails(0);
      return onSuccess(student.id);
    }
    const next = fails + 1;
    setFails(next);
    if (next >= 5) {
      setLockedUntil(Date.now() + 60000);
      setFails(0);
      setError("Too many wrong attempts. Please wait a minute and try again.");
    } else {
      setError("Incorrect admission number or PIN. If you do not have a PIN, please contact the school office.");
    }
  };

  // Forgot PIN: parent proves who they are with the admission number and the phone number the school has on record.
  const normPhone = (p) => {
    let d = String(p || "").replace(/\D/g, "");
    if (d.startsWith("234")) d = "0" + d.slice(3);
    return d;
  };
  const recover = async () => {
    setError(""); setInfo("");
    if (Date.now() < lockedUntil) return setError("Too many wrong attempts. Please wait a minute and try again.");
    if (!/^\d{4,6}$/.test(newPin)) return setError("New PIN must be 4 to 6 digits (numbers only).");
    if (newPin !== newPin2) return setError("The two new PINs don't match.");
    setBusy(true);
    try {
      const list = await latestStudents(students);
      const st = list.find((s) => s.admissionNo.toLowerCase() === admissionNo.trim().toLowerCase());
      const ok = st && normPhone(st.parentPhone).length >= 10 && normPhone(st.parentPhone) === normPhone(phone);
      if (!ok) {
        const next = fails + 1;
        setFails(next);
        if (next >= 5) { setLockedUntil(Date.now() + 60000); setFails(0); }
        throw new Error("We could not verify these details. Check the admission number and the parent phone number the school has on record, or contact the school office.");
      }
      const pinHash = await hashCode(newPin);
      const at = new Date().toISOString();
      const saved = await patchItem("students", st.id, { pinHash, pinResetBy: "parent", pinResetAt: at });
      if (!saved) throw new Error("Could not save the new PIN. Check your internet and try again.");
      await upsertItem("pinVault", st.id, { id: st.id, pin: newPin, by: "parent", at });
      setPin(""); setPhone(""); setNewPin(""); setNewPin2("");
      setMode("login");
      setInfo("Your PIN has been changed. Log in with your new PIN.");
    } catch (e) {
      setError(e.message || "Something went wrong. Please try again.");
    }
    setBusy(false);
  };

  return (
    <AuthCard>
      <div className="flex items-center gap-2 mb-4 text-[#0B4F3C]"><GraduationCap size={16} /><span className="font-serif text-lg">{mode === "login" ? "Parent login" : "Reset your PIN"}</span></div>
      <div className="space-y-2">
        <input placeholder="Child's admission number" value={admissionNo} onChange={(e) => { setAdmissionNo(e.target.value); setError(""); }} className={`w-full ${inputCls}`} autoFocus />
        {mode === "login" ? (
          <>
            <input type="password" inputMode="numeric" placeholder="PIN" value={pin} onChange={(e) => setPin(e.target.value)} onKeyDown={(e) => e.key === "Enter" && login()} className={`w-full ${inputCls}`} />
            {info && <p className="text-xs text-[#0B4F3C]">{info}</p>}
            {error && <p className="text-xs text-[#B0532B]">{error}</p>}
            <button disabled={busy} onClick={login} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2.5 hover:bg-[#136B50] transition-colors disabled:opacity-60">
              {busy ? "Checking…" : "Log in"}
            </button>
            <button type="button" onClick={() => { setMode("forgot"); setError(""); setInfo(""); }} className="w-full text-xs text-[#0B4F3C] hover:underline pt-1">Forgot your PIN?</button>
          </>
        ) : (
          <>
            <input type="tel" inputMode="tel" placeholder="Parent phone number the school has on record" value={phone} onChange={(e) => { setPhone(e.target.value); setError(""); }} className={`w-full ${inputCls}`} />
            <input type="password" inputMode="numeric" placeholder="New PIN (4 to 6 digits)" value={newPin} onChange={(e) => setNewPin(e.target.value)} className={`w-full ${inputCls}`} />
            <input type="password" inputMode="numeric" placeholder="Repeat new PIN" value={newPin2} onChange={(e) => setNewPin2(e.target.value)} onKeyDown={(e) => e.key === "Enter" && recover()} className={`w-full ${inputCls}`} />
            {error && <p className="text-xs text-[#B0532B]">{error}</p>}
            <button disabled={busy} onClick={recover} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2.5 hover:bg-[#136B50] transition-colors disabled:opacity-60">
              {busy ? "Saving…" : "Save new PIN"}
            </button>
            <button type="button" onClick={() => { setMode("login"); setError(""); }} className="w-full text-xs text-[#6E8F80] hover:underline pt-1">Back to login</button>
          </>
        )}
      </div>
    </AuthCard>
  );
}

// ================= ADMIN =================
// ---- School inventory ----
const BLANK_ITEM = { name: "", category: "", quantity: "", location: "", condition: "Good", dateBought: "", unitCost: "", lowAt: "" };
function InventoryPanel() {
  const [items, setItems] = useState(null);
  const [form, setForm] = useState(BLANK_ITEM);
  const [editId, setEditId] = useState(null);
  const [query, setQuery] = useState("");
  const [msg, setMsg] = useState("");
  const [busy, setBusy] = useState(false);
  const read = async () => (await getItem("inventory")) || [];
  useEffect(() => { read().then(setItems).catch(() => setMsg("Couldn't load the inventory. Check your network and reopen this tab.")); }, []);
  // Re-reads before every change so another device's entries are not overwritten.
  const commit = async (change) => {
    setBusy(true); setMsg("");
    try { const next = change(await read()); await setItem("inventory", next); setItems(next); return true; }
    catch { setMsg("Not saved. Check your network and try again."); return false; }
    finally { setBusy(false); }
  };
  const submit = async () => {
    if (!form.name.trim() || form.quantity === "" || Number(form.quantity) < 0) return setMsg("Enter the item name and a quantity of 0 or more.");
    const id = editId || uid();
    const ok = await commit((list) => editId ? list.map((i) => i.id === id ? { ...i, ...form } : i) : [...list, { ...form, id, history: [] }]);
    if (ok) { setForm(BLANK_ITEM); setEditId(null); }
  };
  const move = (item, sign) => {
    const n = Number(window.prompt(sign > 0 ? `How many "${item.name}" came in?` : `How many "${item.name}" went out?`));
    if (!Number.isInteger(n) || n <= 0) return;
    const note = window.prompt("Note (who it went to, or where it came from)") || "";
    commit((list) => list.map((i) => {
      if (i.id !== item.id) return i;
      if (Number(i.quantity) + sign * n < 0) { window.alert(`Only ${i.quantity} in stock.`); return i; }
      return { ...i, quantity: Number(i.quantity) + sign * n, history: [{ date: new Date().toISOString().slice(0, 10), change: sign * n, note }, ...(i.history || [])] };
    }));
  };
  if (items === null) return <EmptyState text={msg || "Loading inventory…"} />;
  const shown = items.filter((i) => `${i.name} ${i.category} ${i.location}`.toLowerCase().includes(query.toLowerCase()));
  const value = items.reduce((t, i) => t + Number(i.quantity || 0) * Number(i.unitCost || 0), 0);
  const field = (key, placeholder, type = "text") => <input type={type} min="0" placeholder={placeholder} value={form[key]} onChange={(e) => setForm({ ...form, [key]: e.target.value })} className={inputCls} />;
  return (
    <Section title="School inventory">
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 grid sm:grid-cols-2 gap-2">
        {field("name", "Item name")}{field("category", "Category (furniture, books, ICT…)")}
        {field("quantity", "Quantity", "number")}{field("location", "Location")}
        <select value={form.condition} onChange={(e) => setForm({ ...form, condition: e.target.value })} className={inputCls}>{["Good", "Fair", "Needs repair", "Damaged"].map((c) => <option key={c}>{c}</option>)}</select>
        {field("unitCost", "Cost of one (₦)", "number")}
        <label className="text-xs text-[#6E8F80]">Date bought {field("dateBought", "", "date")}</label>
        {field("lowAt", "Warn when stock falls to", "number")}
        <button disabled={busy} onClick={submit} className="bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2">{editId ? "Save changes" : "Add item"}</button>
        {editId && <button onClick={() => { setEditId(null); setForm(BLANK_ITEM); }} className="text-sm text-[#B0532B]">Cancel</button>}
      </div>
      {msg && <p className="text-xs text-[#B0532B] mb-2">{msg}</p>}
      <p className="text-xs text-[#6E8F80] mb-2">{items.length} items · total value {naira(value)}</p>
      <input placeholder="Search item, category or location" value={query} onChange={(e) => setQuery(e.target.value)} className={`w-full mb-3 ${inputCls}`} />
      {shown.length === 0 ? <EmptyState text="No items to show." /> : shown.map((i) => (
        <div key={i.id} className="bg-white border border-[#EFE9DA] rounded-lg p-3 mb-2 text-sm">
          <p className="font-medium">{i.name}: {i.quantity}{i.lowAt !== "" && Number(i.quantity) <= Number(i.lowAt) && <span className="ml-2 text-xs text-[#B0532B]">Low stock</span>}</p>
          <p className="text-xs text-[#6E8F80]">{[i.category, i.location, i.condition].filter(Boolean).join(" · ")}</p>
          {(i.history || []).slice(0, 3).map((h, n) => <p key={n} className="text-xs text-[#6E8F80]">{h.date}: {h.change > 0 ? "+" : ""}{h.change} {h.note}</p>)}
          <div className="flex gap-4 mt-1 text-xs text-[#0B4F3C] font-medium">
            <button disabled={busy} onClick={() => move(i, 1)}>Stock in</button>
            <button disabled={busy} onClick={() => move(i, -1)}>Stock out</button>
            <button onClick={() => { setEditId(i.id); setForm({ ...BLANK_ITEM, ...i }); window.scrollTo(0, 0); }}>Edit</button>
            <button disabled={busy} onClick={() => window.confirm(`Delete "${i.name}"?`) && commit((list) => list.filter((x) => x.id !== i.id))} className="text-[#B0532B]">Delete</button>
          </div>
        </div>
      ))}
    </Section>
  );
}

// ---- Staff records (non-private details only; salary will live in a locked table) ----
const STAFF_FIELDS = ["Role", "Qualification", "Classes / subjects", "Date employed", "Status"];
function StaffRecordsPanel() {
  const [data, setData] = useState(null);
  const [form, setForm] = useState({});
  const [editId, setEditId] = useState(null);
  const [openId, setOpenId] = useState(null);
  const [query, setQuery] = useState("");
  const [msg, setMsg] = useState("");
  const [busy, setBusy] = useState(false);
  const read = async () => (await getItem("staffRecords")) || { fields: [], list: [] };
  useEffect(() => { read().then(setData).catch(() => setMsg("Couldn't load staff records. Check your network and reopen this tab.")); }, []);
  const commit = async (change) => {
    setBusy(true); setMsg("");
    try { const next = change(await read()); await setItem("staffRecords", next); setData(next); return true; }
    catch { setMsg("Not saved. Check your network and try again."); return false; }
    finally { setBusy(false); }
  };
  if (data === null) return <EmptyState text={msg || "Loading staff records…"} />;
  const fields = [...STAFF_FIELDS, ...data.fields];
  const submit = async () => {
    if (!(form.Name || "").trim()) return setMsg("Enter the staff member's name.");
    const id = editId || uid();
    const ok = await commit((d) => ({ ...d, list: editId ? d.list.map((x) => x.id === id ? { ...x, ...form } : x) : [...d.list, { ...form, id }] }));
    if (ok) { setForm({}); setEditId(null); }
  };
  const addField = () => {
    const f = (window.prompt("Name of the new field (e.g. Next of kin relationship, TRCN status)") || "").trim();
    if (!f || [...fields, "Name", "id"].some((x) => x.toLowerCase() === f.toLowerCase())) return;
    commit((d) => ({ ...d, fields: [...d.fields, f] }));
  };
  const shown = data.list.filter((x) => Object.values(x).join(" ").toLowerCase().includes(query.toLowerCase()));
  return (
    <Section title="Staff records">
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 grid sm:grid-cols-2 gap-2">
        {["Name", ...fields].map((f) => (
          <label key={f} className="text-xs text-[#6E8F80]">{f}
            <input type={f === "Date employed" ? "date" : "text"} value={form[f] || ""} onChange={(e) => setForm({ ...form, [f]: e.target.value })} className={`w-full ${inputCls}`} />
          </label>
        ))}
        <button disabled={busy} onClick={submit} className="bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2">{editId ? "Save changes" : "Add staff"}</button>
        <button disabled={busy} onClick={addField} className="text-sm text-[#0B4F3C] border border-[#EFE9DA] rounded-md py-2">+ Add a new field</button>
        {editId && <button onClick={() => { setEditId(null); setForm({}); }} className="text-sm text-[#B0532B]">Cancel</button>}
        {data.fields.map((f) => <button key={f} disabled={busy} onClick={() => window.confirm(`Remove the "${f}" field? Its entries will be hidden.`) && commit((d) => ({ ...d, fields: d.fields.filter((x) => x !== f) }))} className="text-xs text-[#B0532B] text-left">Remove field: {f}</button>)}
      </div>
      {msg && <p className="text-xs text-[#B0532B] mb-2">{msg}</p>}
      <input placeholder="Search staff" value={query} onChange={(e) => setQuery(e.target.value)} className={`w-full mb-3 ${inputCls}`} />
      {shown.length === 0 ? <EmptyState text="No staff records yet." /> : shown.map((x) => (
        <div key={x.id} className="bg-white border border-[#EFE9DA] rounded-lg p-3 mb-2 text-sm">
          <button onClick={() => setOpenId(openId === x.id ? null : x.id)} className="w-full text-left font-medium">{openId === x.id ? "▾" : "▸"} {x.Name} <span className="text-xs text-[#6E8F80]">{x.Role}</span></button>
          {openId === x.id && (
            <div className="mt-2 space-y-1">
              {fields.map((f) => <p key={f} className="text-xs"><span className="text-[#6E8F80]">{f}:</span> {x[f] || "—"}</p>)}
              <div className="flex gap-4 text-xs font-medium pt-1">
                <button onClick={() => { setEditId(x.id); setForm(x); window.scrollTo(0, 0); }} className="text-[#0B4F3C]">Edit</button>
                <button disabled={busy} onClick={() => window.confirm(`Delete ${x.Name}'s record?`) && commit((d) => ({ ...d, list: d.list.filter((y) => y.id !== x.id) }))} className="text-[#B0532B]">Delete</button>
              </div>
            </div>
          )}
        </div>
      ))}
    </Section>
  );
}

// ---- Salary (locked: Supabase login + row level security) ----
// Separate client so this login never affects the rest of the app. Nothing is kept on the device.
const salaryDb = createClient(import.meta.env.VITE_SUPABASE_URL, import.meta.env.VITE_SUPABASE_ANON_KEY, { auth: { persistSession: false, storageKey: "salary-auth" } });
const sumLines = (lines) => (lines || []).reduce((t, l) => t + Number(l.amount || 0), 0);
const netPay = (r) => Number(r.basic || 0) + sumLines(r.allowances) - sumLines(r.deductions);
const BLANK_PAY = { staff_name: "", basic: "", allowances: [], deductions: [], paid_on: "" };
function SalaryPanel() {
  const [signedIn, setSignedIn] = useState(false);
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [month, setMonth] = useState(new Date().toISOString().slice(0, 7));
  const [rows, setRows] = useState([]);
  const [names, setNames] = useState([]);
  const [form, setForm] = useState(BLANK_PAY);
  const [slip, setSlip] = useState(null);
  const [msg, setMsg] = useState("");
  const [busy, setBusy] = useState(false);
  useEffect(() => () => { salaryDb.auth.signOut(); }, []);
  const refresh = async (m) => {
    const { data, error } = await salaryDb.from("salary_payments").select("*").eq("month", `${m}-01`).order("staff_name");
    if (error) setMsg("Couldn't load salaries: " + error.message); else setRows(data);
  };
  const login = async () => {
    setBusy(true); setMsg("");
    const { error } = await salaryDb.auth.signInWithPassword({ email: email.trim().toLowerCase(), password });
    if (error) setMsg(error.message);
    else {
      setSignedIn(true); setPassword("");
      await refresh(month);
      try { setNames(((await getItem("staffRecords"))?.list || []).map((x) => x.Name)); } catch { /* names can still be typed */ }
    }
    setBusy(false);
  };
  // Picking a staff member copies their most recent pay details.
  const pickName = async (name) => {
    setForm((f) => ({ ...f, staff_name: name }));
    if (!names.includes(name)) return;
    const { data } = await salaryDb.from("salary_payments").select("*").eq("staff_name", name).order("month", { ascending: false }).limit(1);
    if (data?.[0]) setForm({ staff_name: name, basic: data[0].basic, allowances: data[0].allowances, deductions: data[0].deductions, paid_on: "" });
  };
  const submit = async () => {
    if (!form.staff_name.trim() || form.basic === "") return setMsg("Enter the staff name and basic salary.");
    setBusy(true); setMsg("");
    const { error } = await salaryDb.from("salary_payments").upsert({ staff_name: form.staff_name.trim(), month: `${month}-01`, basic: Number(form.basic), allowances: form.allowances, deductions: form.deductions, paid_on: form.paid_on || null }, { onConflict: "staff_name,month" });
    if (error) setMsg("Not saved: " + error.message); else { setForm(BLANK_PAY); await refresh(month); }
    setBusy(false);
  };
  const remove = async (r) => {
    if (!window.confirm(`Delete ${r.staff_name}'s salary for this month?`)) return;
    const { error } = await salaryDb.from("salary_payments").delete().eq("id", r.id);
    if (error) setMsg("Not deleted: " + error.message); else refresh(month);
  };
  const setLine = (key, i, patch) => setForm({ ...form, [key]: form[key].map((l, n) => n === i ? { ...l, ...patch } : l) });
  const lines = (key, label) => (
    <div className="space-y-1">
      {form[key].map((l, i) => (
        <div key={i} className="flex gap-1">
          <input placeholder={`${label} name`} value={l.name} onChange={(e) => setLine(key, i, { name: e.target.value })} className={`flex-1 min-w-0 ${inputCls}`} />
          <input type="number" min="0" placeholder="₦" value={l.amount} onChange={(e) => setLine(key, i, { amount: e.target.value })} className={`w-28 ${inputCls}`} />
          <button onClick={() => setForm({ ...form, [key]: form[key].filter((_, n) => n !== i) })} className="text-[#B0532B] px-2">✕</button>
        </div>
      ))}
      <button onClick={() => setForm({ ...form, [key]: [...form[key], { name: "", amount: "" }] })} className="text-xs text-[#0B4F3C] font-medium">+ Add {label.toLowerCase()}</button>
    </div>
  );
  if (!signedIn) return (
    <Section title="Salary login">
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 max-w-sm space-y-2">
        <input type="email" placeholder="Email" value={email} onChange={(e) => setEmail(e.target.value)} className={`w-full ${inputCls}`} />
        <input type="password" placeholder="Password" value={password} onChange={(e) => setPassword(e.target.value)} className={`w-full ${inputCls}`} />
        <button disabled={busy} onClick={login} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2">Sign in</button>
        {msg && <p className="text-xs text-[#B0532B]">{msg}</p>}
      </div>
    </Section>
  );
  if (slip) return (
    <div>
      <style>{"@media print { body * { visibility: hidden; } .payslip, .payslip * { visibility: visible; } .payslip { position: absolute; top: 0; left: 0; width: 100%; } }"}</style>
      <div className="payslip bg-white p-6 text-sm space-y-1">
        <h2 className="font-serif text-xl text-[#0B4F3C]">{SCHOOL.name}</h2>
        <p>Payslip for {slip.month.slice(0, 7)}</p>
        <p className="font-medium">{slip.staff_name}</p>
        <p>Basic: {naira(slip.basic)}</p>
        {slip.allowances.map((l, i) => <p key={`a${i}`}>{l.name}: +{naira(l.amount)}</p>)}
        {slip.deductions.map((l, i) => <p key={`d${i}`}>{l.name}: −{naira(l.amount)}</p>)}
        <p className="font-semibold border-t pt-1">Net pay: {naira(netPay(slip))}</p>
        <p>{slip.paid_on ? `Paid on ${slip.paid_on}` : "Not yet paid"}</p>
      </div>
      <div className="flex gap-4 mt-3 text-sm font-medium"><button onClick={() => window.print()}>Print / Save PDF</button><button onClick={() => setSlip(null)}>Back</button></div>
    </div>
  );
  return (
    <Section title="Salary">
      <input type="month" value={month} onChange={(e) => { if (!e.target.value) return; setMonth(e.target.value); setRows([]); refresh(e.target.value); }} className={`mb-3 ${inputCls}`} />
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-2">
        <input list="salary-names" placeholder="Staff name" value={form.staff_name} onChange={(e) => pickName(e.target.value)} className={`w-full ${inputCls}`} />
        <datalist id="salary-names">{names.map((n) => <option key={n} value={n} />)}</datalist>
        <input type="number" min="0" placeholder="Basic salary (₦)" value={form.basic} onChange={(e) => setForm({ ...form, basic: e.target.value })} className={`w-full ${inputCls}`} />
        {lines("allowances", "Allowance")}
        {lines("deductions", "Deduction")}
        <label className="block text-xs text-[#6E8F80]">Date paid (leave empty if not paid) <input type="date" value={form.paid_on || ""} onChange={(e) => setForm({ ...form, paid_on: e.target.value })} className={inputCls} /></label>
        <p className="text-sm font-medium">Net pay: {naira(netPay(form))}</p>
        <button disabled={busy} onClick={submit} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2">Save for this month</button>
      </div>
      {msg && <p className="text-xs text-[#B0532B] mb-2">{msg}</p>}
      <p className="text-xs text-[#6E8F80] mb-2">Total net pay: {naira(rows.reduce((t, r) => t + netPay(r), 0))}</p>
      {rows.map((r) => (
        <div key={r.id} className="bg-white border border-[#EFE9DA] rounded-lg p-3 mb-2 text-sm">
          <p className="font-medium">{r.staff_name}: {naira(netPay(r))} <span className="text-xs text-[#6E8F80]">{r.paid_on ? "Paid" : "Unpaid"}</span></p>
          <div className="flex gap-4 mt-1 text-xs font-medium text-[#0B4F3C]">
            <button onClick={() => { setForm({ ...r, paid_on: r.paid_on || "" }); window.scrollTo(0, 0); }}>Edit</button>
            <button onClick={() => setSlip(r)}>Payslip</button>
            <button onClick={() => remove(r)} className="text-[#B0532B]">Delete</button>
          </div>
        </div>
      ))}
      <button onClick={async () => { await salaryDb.auth.signOut(); setRows([]); setSignedIn(false); }} className="text-sm text-[#B0532B]">Sign out</button>
    </Section>
  );
}

const SECTIONS = {
  "Early Years": { Creche: ["Creche"], KG: ["KG1", "KG2"], Nursery: ["N1", "N2"] },
  Primary: { Primary: ["Basic1", "Basic2", "Basic3", "Basic4", "Basic5"] },
  Secondary: { JSS: ["JSS1", "JSS2", "JSS3"], SS: ["SS1", "SS2", "SS3"] },
};
let hubMemory = { tab: "overview", section: "Early Years", cls: "", term: TERMS[0] };

function waNumber(phone) {
  let d = String(phone || "").split(/[,;\/]/)[0].replace(/\D/g, "");
  if (d.startsWith("00")) d = d.slice(2);
  if (d.startsWith("0")) d = "234" + d.slice(1);
  else if (d.length === 10) d = "234" + d;
  return d.length >= 11 && d.length <= 15 ? d : "";
}

function ClassesPanel({ students, onOpenReportCard, onOpenBill, onOpenBulk }) {
  const [view, setView] = useState(hubMemory);
  const [sent, setSent] = useState(() => { try { return JSON.parse(localStorage.getItem("waSent")) || {}; } catch { return {}; } });
  const update = (patch) => { hubMemory = { ...hubMemory, ...patch }; setView(hubMemory); };
  const list = students.filter((s) => s.className === view.cls).sort((a, b) => a.name.localeCompare(b.name));
  const markSent = (key, value) => {
    const next = { ...sent, [key]: value };
    setSent(next);
    try { localStorage.setItem("waSent", JSON.stringify(next)); } catch { /* storage unavailable */ }
  };
  const message = (s) => `Assalamu alaikum. ${s.name}'s ${view.term} report card and school bill are ready. Please open ${window.location.origin}, choose Parent, and log in with admission number ${s.admissionNo} and your PIN.`;
  const chip = (on) => `px-3 py-2 text-sm rounded-md border ${on ? "bg-[#0B4F3C] text-white border-[#0B4F3C]" : "bg-white border-[#EFE9DA]"}`;
  const btn = "px-3 py-1.5 text-sm rounded-md border border-[#EFE9DA] bg-white";
  return (
    <Section title="Classes">
      <div className="flex flex-wrap gap-2 mb-3">
        {Object.keys(SECTIONS).map((name) => <button key={name} className={chip(view.section === name)} onClick={() => update({ section: name, cls: "" })}>{name}</button>)}
      </div>
      {Object.entries(SECTIONS[view.section]).map(([group, classes]) => (
        <div key={group} className="flex flex-wrap items-center gap-2 mb-2">
          <span className="text-sm font-medium w-16">{group}</span>
          {classes.map((c) => <button key={c} className={chip(view.cls === c)} onClick={() => update({ cls: c })}>{c} ({students.filter((s) => s.className === c).length})</button>)}
        </div>
      ))}
      <select value={view.term} onChange={(e) => update({ term: e.target.value })} className={`${inputCls} my-3`}>
        {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
      </select>
      {!view.cls ? <EmptyState text="Choose a class to see its pupils." /> : !list.length ? <EmptyState text={`No pupils in ${view.cls} yet.`} /> : (
        <>
          <div className="flex flex-wrap gap-2 mb-3">
            {[["report", "All report cards"], ["bill", "All bills"], ["both", "Report cards and bills"]].map(([kind, label]) => (
              <button key={kind} className="px-3 py-2 text-sm rounded-md bg-[#C9A227] text-[#0B4F3C] font-medium" onClick={() => onOpenBulk({ ids: list.map((s) => s.id), term: view.term, kind, name: `${view.cls} ${view.term}` })}>{label}</button>
            ))}
          </div>
          {list.map((s) => {
            const key = `${s.id}|${view.term}`;
            const num = waNumber(s.parentPhone);
            return (
              <div key={s.id} className="bg-white border border-[#EFE9DA] rounded-lg p-3 mb-2">
                <div className="font-medium text-sm">{s.name}</div>
                <div className="text-xs text-[#6E8F80] mb-2">{s.admissionNo || "No admission number"}, {s.parentPhone || "no parent phone"}</div>
                <div className="flex flex-wrap gap-2 items-center">
                  <button className={btn} onClick={() => onOpenReportCard(s.id, view.term)}>Report card</button>
                  <button className={btn} onClick={() => onOpenBill(s.id, view.term)}>Bill</button>
                  {num && s.admissionNo ? (
                    <a className="px-3 py-1.5 text-sm rounded-md bg-[#0B4F3C] text-white" target="_blank" rel="noreferrer" href={`https://wa.me/${num}?text=${encodeURIComponent(message(s))}`} onClick={() => markSent(key, true)}>{sent[key] ? "Send again" : "Send on WhatsApp"}</a>
                  ) : <span className="text-xs text-red-700">Add phone and admission number in Students</span>}
                  {sent[key] && <button className="text-xs underline" onClick={() => markSent(key, false)}>Opened in WhatsApp (undo)</button>}
                </div>
              </div>
            );
          })}
        </>
      )}
    </Section>
  );
}

function AdminView({ schoolRole, students, setStudents, teachers, setTeachers, feeLedger, setFeeLedger, feeStructures, setFeeStructures, results, attendance, exams, examAttempts, adminAuth, setAdminAuth, schoolSettings, setSchoolSettings, newsPosts, setNewsPosts, galleryPhotos, setGalleryPhotos, staffMembers, setStaffMembers, busRoutes, setBusRoutes, onOpenBusList, alumni, setAlumni, hostels, setHostels, onOpenHostelList, onOpenReportCard, onOpenBroadsheet, onOpenIdCards, onOpenBill, onOpenReceipt, onOpenBulk }) {
  const bursarTabs = ["classes", "students", "reportcards", "broadsheet", "fees", "salary"];
  const [tab, setTabState] = useState(schoolRole === "bursar" && !bursarTabs.includes(hubMemory.tab) ? "classes" : hubMemory.tab);
  const setTab = (key) => { hubMemory = { ...hubMemory, tab: key }; setTabState(key); };
  const tabs = [
    { key: "overview", label: "Overview" }, { key: "classes", label: "Classes" }, { key: "students", label: "Students" }, { key: "bulkimport", label: "Bulk Import" },
    { key: "teachers", label: "Staff" }, { key: "staffrecords", label: "Staff Records" }, { key: "fees", label: "Accounts" }, { key: "bus", label: "School Bus" }, { key: "hostel", label: "Hostel" }, { key: "alumni", label: "Alumni" },
    { key: "reportcards", label: "Report Cards" }, { key: "broadsheet", label: "Broadsheet" },
    { key: "promotion", label: "Promotion" }, { key: "idcards", label: "ID Cards" },
    { key: "salary", label: "Salary" }, { key: "inventory", label: "Inventory" }, { key: "feestructure", label: "Fee Structure" }, { key: "website", label: "Website" }, { key: "settings", label: "Settings" },
  ];
  return (
    <div className="max-w-5xl mx-auto px-4 py-5">
      <div className="flex gap-1 mb-6 bg-[#EFE9DA] p-1 rounded-lg w-fit overflow-x-auto max-w-full">
        {tabs.filter((t) => schoolRole === "admin" || bursarTabs.includes(t.key)).map((t) => (
          <button key={t.key} onClick={() => setTab(t.key)}
            className={`px-4 py-2 text-sm rounded-md whitespace-nowrap transition-colors ${tab === t.key ? "bg-[#0B4F3C] text-[#FBF8F1]" : "text-[#6E8F80] hover:text-[#0B4F3C]"}`}>
            {t.label}
          </button>
        ))}
      </div>
      {tab === "overview" && <AdminOverview students={students} teachers={teachers} feeLedger={feeLedger} results={results} attendance={attendance} exams={exams} examAttempts={examAttempts} />}
      {tab === "classes" && <ClassesPanel students={students} onOpenReportCard={onOpenReportCard} onOpenBill={onOpenBill} onOpenBulk={onOpenBulk} />}
      {tab === "students" && <StudentsPanel students={students} setStudents={setStudents} />}
      {tab === "staffrecords" && <StaffRecordsPanel />}
      {tab === "salary" && <SalaryPanel />}
      {tab === "inventory" && <InventoryPanel />}
      {tab === "bulkimport" && <BulkImportPanel students={students} setStudents={setStudents} />}
      {tab === "teachers" && <TeachersPanel teachers={teachers} setTeachers={setTeachers} />}
      {tab === "fees" && <FeesPanel students={students} feeLedger={feeLedger} setFeeLedger={setFeeLedger} feeStructures={feeStructures} onOpenReceipt={onOpenReceipt} />}
      {tab === "bus" && <BusPanel students={students} setStudents={setStudents} busRoutes={busRoutes} setBusRoutes={setBusRoutes} feeLedger={feeLedger} setFeeLedger={setFeeLedger} onOpenBusList={onOpenBusList} />}
      {tab === "hostel" && <HostelPanel students={students} setStudents={setStudents} hostels={hostels} setHostels={setHostels} feeLedger={feeLedger} setFeeLedger={setFeeLedger} onOpenHostelList={onOpenHostelList} />}
      {tab === "alumni" && <AlumniPanel alumni={alumni} setAlumni={setAlumni} students={students} />}
      {tab === "reportcards" && <ReportCardsPanel students={students} onOpenReportCard={onOpenReportCard} onOpenBill={onOpenBill} />}
      {tab === "broadsheet" && <BroadsheetFormPanel onOpenBroadsheet={onOpenBroadsheet} />}
      {tab === "promotion" && <PromotionPanel students={students} setStudents={setStudents} alumni={alumni} setAlumni={setAlumni} results={results} exams={exams} examAttempts={examAttempts} />}
      {tab === "idcards" && <IdCardsPanel students={students} teachers={teachers} onOpenIdCards={onOpenIdCards} />}
      {tab === "feestructure" && <FeeStructurePanel feeStructures={feeStructures} setFeeStructures={setFeeStructures} />}
      {tab === "website" && <WebsiteContentPanel newsPosts={newsPosts} setNewsPosts={setNewsPosts} galleryPhotos={galleryPhotos} setGalleryPhotos={setGalleryPhotos} staffMembers={staffMembers} setStaffMembers={setStaffMembers} />}
      {tab === "settings" && <SettingsPanel adminAuth={adminAuth} setAdminAuth={setAdminAuth} schoolSettings={schoolSettings} setSchoolSettings={setSchoolSettings} />}
    </div>
  );
}

function StatCard({ label, value, sub }) {
  return (
    <div className="bg-white border border-[#EFE9DA] rounded-lg p-4">
      <div className="text-2xl font-serif text-[#0B4F3C]">{value}</div>
      <div className="text-xs text-[#6E8F80] mt-1">{label}</div>
      {sub && <div className="text-[11px] text-[#C9A227] mt-1">{sub}</div>}
    </div>
  );
}

function AdminOverview({ students, teachers, feeLedger, results, attendance, exams, examAttempts }) {
  const [perfTerm, setPerfTerm] = useState(TERMS[0]);
  const ledgerAll = ledgerTotals(feeLedger);
  const totalPaid = ledgerAll.paid;
  const outstanding = Math.max(ledgerAll.balance, 0);

  const enrollmentData = CLASSES.map((c) => ({ name: c, students: students.filter((s) => s.className === c).length })).filter((d) => d.students > 0);

  const feeData = (totalPaid > 0 || outstanding > 0) ? [
    { name: "Collected", value: totalPaid },
    { name: "Outstanding", value: outstanding },
  ] : [];
  const FEE_COLORS = ["#0B4F3C", "#B0532B"];

  const attendanceData = CLASSES.map((c) => {
    const classStudentIds = students.filter((s) => s.className === c).map((s) => s.id);
    const records = attendance.filter((a) => classStudentIds.includes(a.studentId));
    const present = records.filter((a) => a.status === "Present").length;
    return { name: c, rate: records.length ? Math.round((present / records.length) * 100) : 0, hasData: records.length > 0 };
  }).filter((d) => d.hasData);

  const scoreResults = results.filter((r) => !isCommentResult(r));
  const subjectsWithData = [...new Set(scoreResults.filter((r) => r.term === perfTerm).map((r) => r.subject))];
  const performanceData = subjectsWithData.map((subj) => {
    const rows = scoreResults.filter((r) => r.term === perfTerm && r.subject === subj);
    const totals = rows.map((r) => resultTotal(r, getCbtScore(r.studentId, subj, perfTerm, exams, examAttempts)));
    return { name: subj, average: Math.round((totals.reduce((a, b) => a + b, 0) / totals.length) * 10) / 10 };
  });

  return (
    <div>
      <Section title="At a glance">
        <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
          <StatCard label="Students" value={students.length} />
          <StatCard label="Teachers" value={teachers.length} />
          <StatCard label="Fees collected" value={`₦${totalPaid.toLocaleString()}`} />
          <StatCard label="Outstanding" value={`₦${outstanding.toLocaleString()}`} sub={outstanding > 0 ? "Follow up needed" : "All clear"} />
        </div>
      </Section>

      <div className="grid md:grid-cols-2 gap-4">
        <Section title="Enrollment by class">
          {enrollmentData.length === 0 ? <EmptyState text="No students added yet." /> : (
            <div className="bg-white border border-[#EFE9DA] rounded-lg p-4" style={{ height: 240 }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={enrollmentData}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#EFE9DA" />
                  <XAxis dataKey="name" tick={{ fontSize: 11, fill: "#6E8F80" }} />
                  <YAxis allowDecimals={false} tick={{ fontSize: 11, fill: "#6E8F80" }} />
                  <Tooltip contentStyle={{ fontSize: 12, borderRadius: 8, borderColor: "#EFE9DA" }} />
                  <Bar dataKey="students" fill="#C9A227" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </Section>

        <Section title="Fee collection">
          {feeData.length === 0 ? <EmptyState text="No fee records yet." /> : (
            <div className="bg-white border border-[#EFE9DA] rounded-lg p-4" style={{ height: 240 }}>
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie data={feeData} dataKey="value" nameKey="name" innerRadius={55} outerRadius={80} paddingAngle={2}>
                    {feeData.map((entry, i) => <Cell key={entry.name} fill={FEE_COLORS[i]} />)}
                  </Pie>
                  <Tooltip formatter={(v) => `₦${Number(v).toLocaleString()}`} contentStyle={{ fontSize: 12, borderRadius: 8, borderColor: "#EFE9DA" }} />
                  <Legend wrapperStyle={{ fontSize: 12 }} />
                </PieChart>
              </ResponsiveContainer>
            </div>
          )}
        </Section>

        <Section title="Attendance rate by class">
          {attendanceData.length === 0 ? <EmptyState text="No attendance recorded yet." /> : (
            <div className="bg-white border border-[#EFE9DA] rounded-lg p-4" style={{ height: 240 }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={attendanceData}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#EFE9DA" />
                  <XAxis dataKey="name" tick={{ fontSize: 11, fill: "#6E8F80" }} />
                  <YAxis unit="%" domain={[0, 100]} tick={{ fontSize: 11, fill: "#6E8F80" }} />
                  <Tooltip formatter={(v) => `${v}%`} contentStyle={{ fontSize: 12, borderRadius: 8, borderColor: "#EFE9DA" }} />
                  <Bar dataKey="rate" fill="#0B4F3C" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </Section>

        <Section title="Subject performance" action={
          <select value={perfTerm} onChange={(e) => setPerfTerm(e.target.value)} className="text-xs border border-[#EFE9DA] rounded-md px-2 py-1 bg-white focus:outline-none focus:border-[#C9A227]">
            {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
          </select>
        }>
          {performanceData.length === 0 ? <EmptyState text={`No results entered for ${perfTerm} yet.`} /> : (
            <div className="bg-white border border-[#EFE9DA] rounded-lg p-4" style={{ height: 240 }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={performanceData} layout="vertical" margin={{ left: 10 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#EFE9DA" />
                  <XAxis type="number" domain={[0, 100]} tick={{ fontSize: 11, fill: "#6E8F80" }} />
                  <YAxis type="category" dataKey="name" width={90} tick={{ fontSize: 10, fill: "#6E8F80" }} />
                  <Tooltip formatter={(v) => `${v}/100`} contentStyle={{ fontSize: 12, borderRadius: 8, borderColor: "#EFE9DA" }} />
                  <Bar dataKey="average" fill="#C9A227" radius={[0, 4, 4, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </Section>
      </div>
    </div>
  );
}

function StudentsPanel({ students, setStudents }) {
  const emptyForm = { name: "", admissionNo: "", className: CLASSES[0], department: "", tradeSubject: "", electives: [], parentName: "", parentPhone: "", photo: "" };
  const [form, setForm] = useState(emptyForm);
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [query, setQuery] = useState("");
  const [resetId, setResetId] = useState(null);
  const [newPin, setNewPin] = useState("");
  const [pinError, setPinError] = useState("");
  const [pinBusy, setPinBusy] = useState(false);
  const [pinDoneId, setPinDoneId] = useState(null);
  const [vault, setVault] = useState({});
  useEffect(() => {
    let alive = true;
    const loadVault = async () => {
      const v = await getItem("pinVault");
      if (alive && Array.isArray(v)) setVault(Object.fromEntries(v.map((x) => [x.id, x])));
    };
    loadVault();
    const id = setInterval(loadVault, 30000);
    return () => { alive = false; clearInterval(id); };
  }, [pinDoneId]);
  const isSS = CLASS_GROUP[form.className] === "ss";
  const electivePool = isSS && DEPARTMENT_SUBJECTS[form.department] ? DEPARTMENT_SUBJECTS[form.department].elective : [];

  const startAdd = () => { setForm(emptyForm); setEditingId(null); setShowForm(true); };
  const startEdit = (s) => {
    setForm({
      name: s.name, admissionNo: s.admissionNo, className: s.className,
      department: s.department || "", tradeSubject: s.tradeSubject || "",
      electives: s.electives || [], parentName: s.parentName || "", parentPhone: s.parentPhone || "", photo: s.photo || "",
    });
    setEditingId(s.id);
    setShowForm(true);
  };
  const toggleElective = (subj) => setForm((f) => ({ ...f, electives: f.electives.includes(subj) ? f.electives.filter((e) => e !== subj) : [...f.electives, subj] }));

  const saveStudent = () => {
    if (!form.name.trim() || !form.admissionNo.trim()) return;
    if (editingId) {
      setStudents(students.map((s) => s.id === editingId ? { ...s, ...form } : s));
    } else {
      setStudents([...students, { id: uid(), ...form }]);
    }
    setForm(emptyForm);
    setEditingId(null);
    setShowForm(false);
  };
  const removeStudent = (id) => setStudents(students.filter((s) => s.id !== id));
  const resetPin = async (id) => {
    if (pinBusy) return;
    if (!/^\d{4,6}$/.test(newPin)) {
      setPinError("PIN must be 4 to 6 digits (numbers only).");
      return;
    }
    setPinError("");
    setPinBusy(true);
    try {
      const pinHash = await hashCode(newPin);
      const at = new Date().toISOString();
      const okPatch = await patchItem("students", id, { pinHash, pinResetBy: "admin", pinResetAt: at });
      if (!okPatch) throw new Error("PIN not saved");
      const check = await getItem("students");
      const saved = Array.isArray(check) && check.find((s) => s.id === id)?.pinHash === pinHash;
      if (!saved) throw new Error("PIN not saved");
      await upsertItem("pinVault", id, { id, pin: newPin, by: "admin", at });
      setPinDoneId(id);
      setResetId(null); setNewPin("");
    } catch (e) {
      console.error("PIN reset failed:", e);
      setPinError("Could not save the new PIN. Check your internet and try again.");
    }
    setPinBusy(false);
  };
  const filtered = students.filter((s) => s.name.toLowerCase().includes(query.toLowerCase()) || s.admissionNo.toLowerCase().includes(query.toLowerCase()));

  return (
    <Section title="Students" action={
      <button onClick={() => showForm && !editingId ? setShowForm(false) : startAdd()} className="flex items-center gap-1.5 bg-[#0B4F3C] text-[#FBF8F1] text-sm px-3 py-1.5 rounded-md hover:bg-[#136B50] transition-colors">
        <Plus size={14} /> Add student
      </button>
    }>
      {showForm && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
          {editingId && <p className="text-xs text-[#C9A227] font-medium">Editing {form.name || "student"}</p>}
          <PhotoUpload value={form.photo} onChange={(v) => setForm({ ...form, photo: v })} label="Photo" />
          <div className="grid sm:grid-cols-2 gap-3">
            <input placeholder="Full name" value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} className={inputCls} />
            <input placeholder="Admission number" value={form.admissionNo} onChange={(e) => setForm({ ...form, admissionNo: e.target.value })} className={inputCls} />
            <select value={form.className} onChange={(e) => setForm({ ...form, className: e.target.value, department: "", tradeSubject: "", electives: [] })} className={inputCls}>
              {CLASSES.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
            {isSS && (
              <select value={form.department} onChange={(e) => setForm({ ...form, department: e.target.value, electives: [] })} className={inputCls}>
                <option value="">Select department</option>
                {DEPARTMENTS.map((d) => <option key={d} value={d}>{d}</option>)}
              </select>
            )}
            {isSS && (
              <select value={form.tradeSubject} onChange={(e) => setForm({ ...form, tradeSubject: e.target.value })} className={inputCls}>
                <option value="">Select trade subject</option>
                {TRADE_SUBJECTS.map((t) => <option key={t} value={t}>{t}</option>)}
              </select>
            )}
            <input placeholder="Parent/guardian name" value={form.parentName} onChange={(e) => setForm({ ...form, parentName: e.target.value })} className={inputCls} />
            <input placeholder="Parent phone" value={form.parentPhone} onChange={(e) => setForm({ ...form, parentPhone: e.target.value })} className={inputCls} />
          </div>
          {isSS && form.department && (
            <div>
              <p className="text-xs text-[#6E8F80] mb-1.5">Elective subjects for this student (choose from {form.department}'s pool)</p>
              <div className="flex flex-wrap gap-1.5">
                {electivePool.map((subj) => (
                  <button type="button" key={subj} onClick={() => toggleElective(subj)}
                    className={`text-xs px-2.5 py-1 rounded-full border transition-colors ${form.electives.includes(subj) ? "bg-[#C9A227] text-[#0B4F3C] border-[#C9A227]" : "border-[#EFE9DA] text-[#6E8F80]"}`}>{subj}</button>
                ))}
              </div>
              <p className="text-[10px] text-[#6E8F80] mt-1">Leave none selected to take all electives in the pool by default.</p>
            </div>
          )}
          <button onClick={saveStudent} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all">{editingId ? "Save changes" : "Save student"}</button>
        </div>
      )}
      <div className="relative mb-3">
        <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-[#6E8F80]" />
        <input placeholder="Search by name or admission no." value={query} onChange={(e) => setQuery(e.target.value)} className={`w-full pl-9 ${inputCls}`} />
      </div>
      {filtered.length === 0 ? <EmptyState text="No students yet. Add your first student above." /> : (
        <>
          <p className="text-[10px] text-[#6E8F80] mb-1.5 sm:hidden">Swipe left/right on the table below to see all columns, including Login PIN.</p>
          <div className="bg-white border border-[#EFE9DA] rounded-lg overflow-x-auto">
            <table className="w-full text-sm">
              <thead>
                <tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                  <th className="text-left px-4 py-2.5">Name</th><th className="text-left px-4 py-2.5">Adm. No.</th>
                  <th className="text-left px-4 py-2.5">Class</th><th className="text-left px-4 py-2.5">Parent</th>
                  <th className="text-left px-4 py-2.5">Login PIN</th><th className="px-4 py-2.5"></th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((s) => (
                  <tr key={s.id} className="border-t border-[#EFE9DA]">
                    <td className="px-4 py-2.5 whitespace-nowrap">{s.name}</td>
                    <td className="px-4 py-2.5 text-[#6E8F80] whitespace-nowrap">{s.admissionNo}</td>
                    <td className="px-4 py-2.5 whitespace-nowrap">{s.className}{s.department ? ` · ${s.department}` : ""}</td>
                    <td className="px-4 py-2.5 text-[#6E8F80] whitespace-nowrap">{s.parentName || "—"}</td>
                    <td className="px-4 py-2.5">
                      {resetId === s.id ? (
                        <div>
                          <div className="flex gap-1 items-center">
                            <input
                              placeholder="New PIN"
                              inputMode="numeric"
                              value={newPin}
                              onChange={(e) => { setNewPin(e.target.value); setPinError(""); }}
                              onKeyDown={(e) => e.key === "Enter" && resetPin(s.id)}
                              autoFocus
                              className="w-20 border border-[#EFE9DA] rounded-md px-2 py-1 text-xs focus:outline-none focus:border-[#C9A227]"
                            />
                            <button disabled={pinBusy} onClick={() => resetPin(s.id)} className="text-xs bg-[#0B4F3C] text-white px-2 py-1 rounded-md whitespace-nowrap disabled:opacity-60">{pinBusy ? "Saving…" : "Save"}</button>
                            <button onClick={() => { setResetId(null); setNewPin(""); setPinError(""); }} className="text-xs text-[#6E8F80] px-1">Cancel</button>
                          </div>
                          {pinError && <p className="text-[10px] text-[#B0532B] mt-1 w-32">{pinError}</p>}
                        </div>
                      ) : (
                        <button onClick={() => { setResetId(s.id); setNewPin(""); setPinError(""); setPinDoneId(null); }} className="text-xs text-[#6E8F80] hover:text-[#0B4F3C] flex items-center gap-1 whitespace-nowrap">
                          <KeyRound size={11} /> {s.pinHash ? "Reset PIN" : "Set PIN"}
                        </button>
                      )}
                      {pinDoneId === s.id && resetId !== s.id && <p className="text-[10px] text-[#0B4F3C] mt-1">New PIN saved ✓</p>}
                      {resetId !== s.id && (vault[s.id]
                        ? <p className="text-[10px] text-[#6E8F80] mt-1">PIN: <b className="text-[#1D2B26] tracking-wider">{vault[s.id].pin}</b> · {vault[s.id].by === "parent" ? "changed by parent" : "set by admin"} {vault[s.id].at ? new Date(vault[s.id].at).toLocaleDateString() : ""}</p>
                        : (s.pinHash ? <p className="text-[10px] text-[#6E8F80] mt-1">PIN not recorded (set earlier)</p> : null))}
                    </td>
                    <td className="px-4 py-2.5 text-right">
                      <div className="flex items-center justify-end gap-2">
                        <button onClick={() => startEdit(s)} className="text-xs text-[#0B4F3C] hover:underline whitespace-nowrap">Edit</button>
                        <button onClick={() => removeStudent(s.id)} className="text-[#B0532B] hover:text-[#8a3f21]"><Trash2 size={14} /></button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
    </Section>
  );
      }
function normalizeHeader(s) {
  return String(s || "").toLowerCase().replace(/[^a-z0-9]/g, "");
}
const HEADER_ALIASES = {
  name: ["name", "fullname", "studentname"],
  admissionNo: ["admissionno", "admissionnumber", "admno", "admission", "admnumber"],
  className: ["class", "classname"],
  department: ["department", "dept"],
  tradeSubject: ["tradesubject", "trade"],
  parentName: ["parentname", "guardianname", "parent"],
  parentPhone: ["parentphone", "guardianphone", "phone", "phonenumber"],
};
function mapImportRow(row) {
  const entries = Object.entries(row).map(([k, v]) => [normalizeHeader(k), v]);
  const get = (field) => {
    for (const [k, v] of entries) {
      if (HEADER_ALIASES[field].includes(k)) return String(v ?? "").trim();
    }
    return "";
  };
  return {
    name: get("name"), admissionNo: get("admissionNo"), className: get("className"),
    department: get("department"), tradeSubject: get("tradeSubject"),
    parentName: get("parentName"), parentPhone: get("parentPhone"),
  };
}
function validateImportRow(row, existingAdmissionNos) {
  const errors = [];
  if (!row.name) errors.push("Missing name");
  if (!row.admissionNo) errors.push("Missing admission no.");
  else if (existingAdmissionNos.has(row.admissionNo.toLowerCase())) errors.push("Duplicate admission no.");
  const matchedClass = CLASSES.find((c) => c.toLowerCase() === row.className.toLowerCase());
  if (!matchedClass) errors.push(`Unrecognised class "${row.className}"`);
  return { ...row, className: matchedClass || row.className, errors };
}

function BulkImportPanel({ students, setStudents }) {
  const [rows, setRows] = useState([]);
  const [fileName, setFileName] = useState("");
  const [resultMsg, setResultMsg] = useState("");

  const downloadTemplate = () => {
    const csv = "Name,Admission Number,Class,Department (SS only),Trade Subject (SS only),Parent Name,Parent Phone\n" +
      "Amina Bello,SN/2026/001,JSS1,,,Mrs Bello,08012345678\n" +
      "Tunde Alabi,SN/2026/002,SS2,STEM,Data Processing,Mr Alabi,08087654321\n";
    const blob = new Blob([csv], { type: "text/csv" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = "student_import_template.csv"; a.click();
    URL.revokeObjectURL(url);
  };

  const handleFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setFileName(file.name);
    setResultMsg("");
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        const existing = new Set(students.map((s) => s.admissionNo.toLowerCase()));
        const seen = new Set();
        const parsed = json.map((r) => {
          const mapped = mapImportRow(r);
          const validated = validateImportRow(mapped, existing);
          if (mapped.admissionNo && seen.has(mapped.admissionNo.toLowerCase()) && !validated.errors.includes("Duplicate admission no.")) {
            validated.errors.push("Duplicate within file");
          }
          seen.add(mapped.admissionNo.toLowerCase());
          return validated;
        });
        setRows(parsed);
      } catch {
        setResultMsg("Could not read that file. Make sure it's a valid .csv or .xlsx file.");
        setRows([]);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const validRows = rows.filter((r) => r.errors.length === 0);

  const doImport = () => {
    const newStudents = validRows.map((r) => ({
      id: uid(), name: r.name, admissionNo: r.admissionNo, className: r.className,
      department: r.department || "", tradeSubject: r.tradeSubject || "",
      parentName: r.parentName, parentPhone: r.parentPhone,
    }));
    setStudents([...students, ...newStudents]);
    setResultMsg(`Imported ${newStudents.length} student${newStudents.length === 1 ? "" : "s"}.${rows.length - newStudents.length > 0 ? ` ${rows.length - newStudents.length} row(s) skipped due to errors.` : ""}`);
    setRows([]);
    setFileName("");
  };

  return (
    <Section title="Bulk Import Students">
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
        <p className="text-sm text-[#1D2B26] mb-1 font-medium">1. Download the template</p>
        <p className="text-xs text-[#6E8F80] mb-3">Fill it in Excel, Google Sheets, or any spreadsheet app, then upload it below. Column order doesn't matter as long as the headers are similar to the template.</p>
        <button onClick={downloadTemplate} className="flex items-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-1.5 rounded-full hover:bg-[#0B4F3C]/5 transition-colors mb-4">
          <Download size={12} /> Download CSV template
        </button>

        <p className="text-sm text-[#1D2B26] mb-1 font-medium">2. Upload your completed file</p>
        <label className="flex items-center gap-2 border border-dashed border-[#C9A227]/50 rounded-lg px-4 py-3 text-sm text-[#6E8F80] cursor-pointer hover:border-[#C9A227] transition-colors">
          <Upload size={14} />
          {fileName || "Choose a .csv or .xlsx file"}
          <input type="file" accept=".csv,.xlsx,.xls" onChange={handleFile} className="hidden" />
        </label>
        {resultMsg && <p className="text-xs text-[#0B4F3C] mt-3 bg-[#0B4F3C]/5 rounded-md px-3 py-2">{resultMsg}</p>}
      </div>

      {rows.length > 0 && (
        <>
          <div className="flex items-center justify-between mb-2">
            <p className="text-xs text-[#6E8F80]">{validRows.length} of {rows.length} row(s) ready to import</p>
            <button disabled={validRows.length === 0} onClick={doImport} className="flex items-center gap-1.5 bg-[#C9A227] text-[#0B4F3C] font-medium text-sm px-3 py-1.5 rounded-md hover:brightness-95 transition-all disabled:opacity-50">
              <Table size={14} /> Import {validRows.length} student{validRows.length === 1 ? "" : "s"}
            </button>
          </div>
          <div className="bg-white border border-[#EFE9DA] rounded-lg overflow-x-auto">
            <table className="w-full text-sm">
              <thead>
                <tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                  <th className="text-left px-3 py-2">Name</th><th className="text-left px-3 py-2">Adm. No.</th>
                  <th className="text-left px-3 py-2">Class</th><th className="text-left px-3 py-2">Dept.</th>
                  <th className="text-left px-3 py-2">Parent</th><th className="text-left px-3 py-2">Status</th>
                </tr>
              </thead>
              <tbody>
                {rows.map((r, i) => (
                  <tr key={i} className={`border-t border-[#EFE9DA] ${r.errors.length > 0 ? "bg-[#B0532B]/5" : ""}`}>
                    <td className="px-3 py-2 whitespace-nowrap">{r.name || "—"}</td>
                    <td className="px-3 py-2 text-[#6E8F80] whitespace-nowrap">{r.admissionNo || "—"}</td>
                    <td className="px-3 py-2 whitespace-nowrap">{r.className || "—"}</td>
                    <td className="px-3 py-2 whitespace-nowrap">{r.department || "—"}</td>
                    <td className="px-3 py-2 text-[#6E8F80] whitespace-nowrap">{r.parentName || "—"}</td>
                    <td className="px-3 py-2">
                      {r.errors.length === 0
                        ? <span className="text-xs bg-[#0B4F3C]/10 text-[#0B4F3C] px-2 py-0.5 rounded-full flex items-center gap-1 w-fit"><Check size={11} /> Ready</span>
                        : <span className="text-xs bg-[#B0532B]/10 text-[#B0532B] px-2 py-0.5 rounded-full flex items-center gap-1 w-fit" title={r.errors.join(", ")}><AlertCircle size={11} /> {r.errors[0]}</span>}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
    </Section>
  );
}

const emptyTeacherForm = { name: "", phone: "", pin: "", classes: [], subjects: [], photo: "" };

function TeachersPanel({ teachers, setTeachers }) {
  const [form, setForm] = useState(emptyTeacherForm);
  const [showForm, setShowForm] = useState(false);
  const [resetId, setResetId] = useState(null);
  const [newPin, setNewPin] = useState("");
  const [editId, setEditId] = useState(null);
  const [editClasses, setEditClasses] = useState([]);
  const [editSubjects, setEditSubjects] = useState([]);

  const toggle = (arr, val) => arr.includes(val) ? arr.filter((v) => v !== val) : [...arr, val];

  const addTeacher = async () => {
    if (!form.name.trim() || !/^\d{4,6}$/.test(form.pin) || form.classes.length === 0 || form.subjects.length === 0) return;
    const pinHash = await hashCode(form.pin);
    setTeachers([...teachers, { id: uid(), name: form.name, phone: form.phone, classes: form.classes, subjects: form.subjects, photo: form.photo, pinHash }]);
    setForm(emptyTeacherForm);
    setShowForm(false);
  };
  const startEditAccess = (t) => {
    setEditId(t.id);
    setEditClasses(t.classes || []);
    setEditSubjects(t.subjects || []);
  };
  const saveEditAccess = () => {
    if (editClasses.length === 0 || editSubjects.length === 0) return;
    setTeachers(teachers.map((t) => t.id === editId ? { ...t, classes: editClasses, subjects: editSubjects } : t));
    setEditId(null);
  };
  const removeTeacher = (id) => setTeachers(teachers.filter((t) => t.id !== id));
  const resetPin = async (id) => {
    if (!/^\d{4,6}$/.test(newPin)) return;
    const pinHash = await hashCode(newPin);
    setTeachers(teachers.map((t) => t.id === id ? { ...t, pinHash } : t));
    setResetId(null); setNewPin("");
  };

  return (
    <Section title="Staff" action={
      <button onClick={() => setShowForm(!showForm)} className="flex items-center gap-1.5 bg-[#0B4F3C] text-[#FBF8F1] text-sm px-3 py-1.5 rounded-md hover:bg-[#136B50] transition-colors">
        <Plus size={14} /> Add teacher
      </button>
    }>
      {showForm && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
          <PhotoUpload value={form.photo} onChange={(v) => setForm({ ...form, photo: v })} label="Photo" />
          <div className="grid sm:grid-cols-2 gap-3">
            <input placeholder="Full name" value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} className={inputCls} />
            <input placeholder="Phone" value={form.phone} onChange={(e) => setForm({ ...form, phone: e.target.value })} className={inputCls} />
            <input placeholder="4–6 digit login PIN" inputMode="numeric" value={form.pin} onChange={(e) => setForm({ ...form, pin: e.target.value })} className={inputCls} />
          </div>
          <div>
            <p className="text-xs text-[#6E8F80] mb-1.5">Classes this teacher can access</p>
            <div className="flex flex-wrap gap-1.5">
              {CLASSES.map((c) => (
                <button type="button" key={c} onClick={() => setForm({ ...form, classes: toggle(form.classes, c) })}
                  className={`text-xs px-2.5 py-1 rounded-full border transition-colors ${form.classes.includes(c) ? "bg-[#0B4F3C] text-white border-[#0B4F3C]" : "border-[#EFE9DA] text-[#6E8F80]"}`}>{c}</button>
              ))}
            </div>
          </div>
          <div>
            <p className="text-xs text-[#6E8F80] mb-1.5">Subjects this teacher can enter results for</p>
            <div className="flex flex-wrap gap-1.5">
              {ALL_SUBJECTS.map((s) => (
                <button type="button" key={s} onClick={() => setForm({ ...form, subjects: toggle(form.subjects, s) })}
                  className={`text-xs px-2.5 py-1 rounded-full border transition-colors ${form.subjects.includes(s) ? "bg-[#C9A227] text-[#0B4F3C] border-[#C9A227]" : "border-[#EFE9DA] text-[#6E8F80]"}`}>{s}</button>
              ))}
            </div>
          </div>
          <button onClick={addTeacher} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all">Save teacher</button>
        </div>
      )}
      {teachers.length === 0 ? <EmptyState text="No staff added yet." /> : (
        <div className="grid sm:grid-cols-2 gap-3">
          {teachers.map((t) => (
            <div key={t.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4">
              <div className="flex items-start justify-between">
                <div>
                  <div className="font-medium text-[#1D2B26]">{t.name}</div>
                  {t.phone && <div className="text-xs text-[#6E8F80]">{t.phone}</div>}
                </div>
                <button onClick={() => removeTeacher(t.id)} className="text-[#B0532B] hover:text-[#8a3f21]"><Trash2 size={14} /></button>
              </div>
              <div className="flex flex-wrap gap-1 mt-2">
                {t.classes.map((c) => <span key={c} className="text-[10px] bg-[#0B4F3C]/10 text-[#0B4F3C] px-1.5 py-0.5 rounded">{c}</span>)}
              </div>
              <div className="flex flex-wrap gap-1 mt-1">
                {t.subjects.map((s) => <span key={s} className="text-[10px] bg-[#C9A227]/15 text-[#8a7115] px-1.5 py-0.5 rounded">{s}</span>)}
              </div>
              {editId === t.id ? (
                <div className="mt-3 space-y-3 border-t border-[#EFE9DA] pt-3">
                  <div>
                    <p className="text-xs text-[#6E8F80] mb-1.5">Classes this teacher can access</p>
                    <div className="flex flex-wrap gap-1.5">
                      {CLASSES.map((c) => (
                        <button type="button" key={c} onClick={() => setEditClasses(toggle(editClasses, c))}
                          className={`text-xs px-2.5 py-1 rounded-full border transition-colors ${editClasses.includes(c) ? "bg-[#0B4F3C] text-white border-[#0B4F3C]" : "border-[#EFE9DA] text-[#6E8F80]"}`}>{c}</button>
                      ))}
                    </div>
                  </div>
                  <div>
                    <p className="text-xs text-[#6E8F80] mb-1.5">Subjects this teacher can enter results for</p>
                    <div className="flex flex-wrap gap-1.5">
                      {ALL_SUBJECTS.map((s) => (
                        <button type="button" key={s} onClick={() => setEditSubjects(toggle(editSubjects, s))}
                          className={`text-xs px-2.5 py-1 rounded-full border transition-colors ${editSubjects.includes(s) ? "bg-[#C9A227] text-[#0B4F3C] border-[#C9A227]" : "border-[#EFE9DA] text-[#6E8F80]"}`}>{s}</button>
                      ))}
                    </div>
                  </div>
                  <div className="flex gap-2">
                    <button onClick={saveEditAccess} className="text-xs bg-[#0B4F3C] text-white px-3 py-1.5 rounded-md">Save changes</button>
                    <button onClick={() => setEditId(null)} className="text-xs text-[#6E8F80] px-3 py-1.5 rounded-md border border-[#EFE9DA]">Cancel</button>
                  </div>
                </div>
              ) : (
                <button onClick={() => startEditAccess(t)} className="text-xs text-[#6E8F80] hover:text-[#0B4F3C] mt-3 flex items-center gap-1"><ClipboardList size={11} /> Edit classes &amp; subjects</button>
              )}
              {resetId === t.id ? (
                <div className="flex gap-1.5 mt-3">
                  <input placeholder="New PIN" inputMode="numeric" value={newPin} onChange={(e) => setNewPin(e.target.value)} className={`flex-1 ${inputCls} py-1.5`} />
                  <button onClick={() => resetPin(t.id)} className="text-xs bg-[#0B4F3C] text-white px-3 rounded-md">Save</button>
                </div>
              ) : (
                <button onClick={() => setResetId(t.id)} className="text-xs text-[#6E8F80] hover:text-[#0B4F3C] mt-3 flex items-center gap-1"><KeyRound size={11} /> Reset PIN</button>
              )}
            </div>
          ))}
        </div>
      )}
    </Section>
  );
}

function FeeStructurePanel({ feeStructures, setFeeStructures }) {
  const [className, setClassName] = useState(CLASSES[0]);
  const [term, setTerm] = useState(TERMS[0]);
  const existing = feeStructures.find((f) => f.className === className && f.term === term);
  const [items, setItems] = useState(existing?.items || [{ id: uid(), name: "", amount: "" }]);

  useEffect(() => {
    const found = feeStructures.find((f) => f.className === className && f.term === term);
    setItems(found?.items?.length ? found.items : [{ id: uid(), name: "", amount: "" }]);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [className, term]);

  const updateItem = (id, patch) => setItems(items.map((it) => it.id === id ? { ...it, ...patch } : it));
  const addItem = () => setItems([...items, { id: uid(), name: "", amount: "" }]);
  const removeItem = (id) => setItems(items.filter((it) => it.id !== id));
  const total = items.reduce((sum, it) => sum + (Number(it.amount) || 0), 0);

  const save = () => {
    const cleanItems = items.filter((it) => it.name.trim() && it.amount !== "");
    if (cleanItems.length === 0) return;
    if (existing) {
      setFeeStructures(feeStructures.map((f) => f.id === existing.id ? { ...f, items: cleanItems } : f));
    } else {
      setFeeStructures([...feeStructures, { id: uid(), className, term, items: cleanItems }]);
    }
  };
  const deleteStructure = () => {
    if (existing) setFeeStructures(feeStructures.filter((f) => f.id !== existing.id));
    setItems([{ id: uid(), name: "", amount: "" }]);
  };

  return (
    <Section title="Fee Structure">
      <p className="text-xs text-[#6E8F80] mb-3">Set the itemized bill for each class and term (e.g. Tuition, Exam charges, Arabiyah). This feeds directly into each student's printable school bill.</p>
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4">
        <div className="grid sm:grid-cols-2 gap-3 mb-4">
          <select value={className} onChange={(e) => setClassName(e.target.value)} className={inputCls}>
            {CLASSES.map((c) => <option key={c} value={c}>{c}</option>)}
          </select>
          <select value={term} onChange={(e) => setTerm(e.target.value)} className={inputCls}>
            {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
          </select>
        </div>
        <div className="space-y-2 mb-3">
          {items.map((it) => (
            <div key={it.id} className="flex items-center gap-2">
              <input placeholder="Item name (e.g. Tuition)" value={it.name} onChange={(e) => updateItem(it.id, { name: e.target.value })} className={`flex-1 ${inputCls}`} />
              <input type="number" min="0" placeholder="Amount (₦)" value={it.amount} onChange={(e) => updateItem(it.id, { amount: e.target.value })} className={`w-32 ${inputCls}`} />
              {items.length > 1 && <button onClick={() => removeItem(it.id)} className="text-[#B0532B]"><Trash2 size={14} /></button>}
            </div>
          ))}
        </div>
        <div className="flex items-center justify-between mb-3">
          <button onClick={addItem} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline"><Plus size={13} /> Add item</button>
          <p className="text-sm font-medium text-[#0B4F3C]">Total: ₦{total.toLocaleString()}</p>
        </div>
        <div className="flex gap-2">
          <button onClick={save} className="flex-1 bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all">{existing ? "Update" : "Save"} {className} — {term} bill</button>
          {existing && <button onClick={deleteStructure} className="text-xs text-[#B0532B] px-3 hover:underline">Delete</button>}
        </div>
      </div>

      {feeStructures.length > 0 && (
        <div className="mt-4 space-y-2">
          <p className="text-xs text-[#6E8F80] uppercase tracking-wide">All fee structures</p>
          {feeStructures.map((f) => (
            <div key={f.id} className="bg-white border border-[#EFE9DA] rounded-lg px-4 py-2.5 flex items-center justify-between text-sm">
              <span>{f.className} · {f.term}</span>
              <span className="text-[#6E8F80]">₦{f.items.reduce((s, it) => s + (Number(it.amount) || 0), 0).toLocaleString()} · {f.items.length} item{f.items.length === 1 ? "" : "s"}</span>
            </div>
          ))}
        </div>
      )}
    </Section>
  );
}

function WebsiteContentPanel({ newsPosts, setNewsPosts, galleryPhotos, setGalleryPhotos, staffMembers, setStaffMembers }) {
  const [tab, setTab] = useState("news");
  const emptyPostForm = { title: "", content: "", imageUrl: "", date: new Date().toISOString().slice(0, 10) };
  const [postForm, setPostForm] = useState(emptyPostForm);
  const [editingPostId, setEditingPostId] = useState(null);
  const [showPostForm, setShowPostForm] = useState(false);
  const [photoCaption, setPhotoCaption] = useState("");
  const [photoUrl, setPhotoUrl] = useState("");
  const emptyStaffForm = { photo: "", name: "", role: "" };
  const [staffForm, setStaffForm] = useState(emptyStaffForm);
  const [editingStaffId, setEditingStaffId] = useState(null);

  const sortedPosts = [...newsPosts].sort((a, b) => (b.date || "").localeCompare(a.date || ""));

  const startAddPost = () => { setPostForm(emptyPostForm); setEditingPostId(null); setShowPostForm(true); };
  const startEditPost = (p) => { setPostForm({ title: p.title, content: p.content, imageUrl: p.imageUrl, date: p.date }); setEditingPostId(p.id); setShowPostForm(true); };
  const savePost = () => {
    if (!postForm.title.trim() || !postForm.content.trim()) return;
    if (editingPostId) {
      setNewsPosts(newsPosts.map((p) => p.id === editingPostId ? { ...p, ...postForm } : p));
    } else {
      setNewsPosts([...newsPosts, { id: uid(), ...postForm, createdAt: new Date().toISOString() }]);
    }
    setShowPostForm(false);
    setEditingPostId(null);
  };
  const deletePost = (id) => setNewsPosts(newsPosts.filter((p) => p.id !== id));

  const addPhoto = () => {
    if (!photoUrl) return;
    setGalleryPhotos([...galleryPhotos, { id: uid(), url: photoUrl, caption: photoCaption, createdAt: new Date().toISOString() }]);
    setPhotoUrl(""); setPhotoCaption("");
  };
  const deletePhoto = (id) => setGalleryPhotos(galleryPhotos.filter((p) => p.id !== id));

  const saveStaff = () => {
    if (!staffForm.name.trim() || !staffForm.role.trim()) return;
    const entry = { photo: staffForm.photo, name: staffForm.name.trim(), role: staffForm.role.trim() };
    if (editingStaffId) {
      setStaffMembers((staffMembers || []).map((m) => m.id === editingStaffId ? { ...m, ...entry } : m));
    } else {
      setStaffMembers([...(staffMembers || []), { id: uid(), ...entry, createdAt: new Date().toISOString() }]);
    }
    setStaffForm(emptyStaffForm);
    setEditingStaffId(null);
  };
  const startEditStaff = (m) => { setStaffForm({ photo: m.photo || "", name: m.name, role: m.role }); setEditingStaffId(m.id); };
  const cancelEditStaff = () => { setStaffForm(emptyStaffForm); setEditingStaffId(null); };
  const deleteStaff = (id) => {
    setStaffMembers((staffMembers || []).filter((m) => m.id !== id));
    if (editingStaffId === id) cancelEditStaff();
  };

  return (
    <Section title="Website Content">
      <p className="text-xs text-[#6E8F80] mb-3">Anything posted here shows up automatically on the public school website — no separate login needed.</p>
      <div className="flex gap-1 mb-4 bg-[#EFE9DA] p-1 rounded-lg w-fit">
        {[{ key: "news", label: "News" }, { key: "gallery", label: "Gallery" }, { key: "staff", label: "Staff" }].map((t) => (
          <button key={t.key} onClick={() => setTab(t.key)} className={`px-4 py-2 text-sm rounded-md transition-colors ${tab === t.key ? "bg-[#0B4F3C] text-[#FBF8F1]" : "text-[#6E8F80]"}`}>{t.label}</button>
        ))}
      </div>

      {tab === "news" && (
        <div>
          <div className="flex justify-end mb-3">
            <button onClick={() => showPostForm ? setShowPostForm(false) : startAddPost()} className="flex items-center gap-1.5 bg-[#0B4F3C] text-[#FBF8F1] text-sm px-3 py-1.5 rounded-md hover:bg-[#136B50] transition-colors">
              <Plus size={14} /> New post
            </button>
          </div>
          {showPostForm && (
            <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
              <input placeholder="Post title" value={postForm.title} onChange={(e) => setPostForm({ ...postForm, title: e.target.value })} className={`w-full ${inputCls}`} />
              <input type="date" value={postForm.date} onChange={(e) => setPostForm({ ...postForm, date: e.target.value })} className={inputCls} />
              <textarea placeholder="Post content" value={postForm.content} onChange={(e) => setPostForm({ ...postForm, content: e.target.value })} rows={5} className={`w-full ${inputCls}`} />
              <div>
                <p className="text-xs text-[#6E8F80] mb-1">Cover photo (optional)</p>
                <PhotoUpload value={postForm.imageUrl} onChange={(v) => setPostForm({ ...postForm, imageUrl: v })} label="Photo" shape="square" maxSize={800} />
              </div>
              <button onClick={savePost} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2.5 hover:brightness-95 transition-all">{editingPostId ? "Save changes" : "Publish post"}</button>
            </div>
          )}
          {sortedPosts.length === 0 ? <EmptyState text="No news posts yet." /> : (
            <div className="space-y-2">
              {sortedPosts.map((p) => (
                <div key={p.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4 flex gap-3">
                  {p.imageUrl && <img src={p.imageUrl} alt="" className="w-16 h-16 rounded-md object-cover flex-shrink-0" />}
                  <div className="flex-1 min-w-0">
                    <p className="font-medium text-sm truncate">{p.title}</p>
                    <p className="text-xs text-[#6E8F80] mt-0.5">{p.date}</p>
                    <p className="text-xs text-[#6E8F80] mt-1 line-clamp-2">{p.content}</p>
                    <div className="flex items-center gap-3 mt-2">
                      <button onClick={() => startEditPost(p)} className="text-xs text-[#0B4F3C] hover:underline">Edit</button>
                      <button onClick={() => deletePost(p.id)} className="text-xs text-[#B0532B] hover:underline">Delete</button>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {tab === "gallery" && (
        <div>
          <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
            <p className="text-sm font-medium">Add a photo</p>
            <PhotoUpload value={photoUrl} onChange={setPhotoUrl} label="Photo" shape="square" maxSize={800} />
            <input placeholder="Caption (optional)" value={photoCaption} onChange={(e) => setPhotoCaption(e.target.value)} className={`w-full ${inputCls}`} />
            <button disabled={!photoUrl} onClick={addPhoto} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all disabled:opacity-50">Add to gallery</button>
          </div>
          {galleryPhotos.length === 0 ? <EmptyState text="No photos in the gallery yet." /> : (
            <div className="grid grid-cols-2 sm:grid-cols-3 gap-3">
              {[...galleryPhotos].reverse().map((p) => (
                <div key={p.id} className="relative">
                  <img src={p.url} alt={p.caption} className="w-full aspect-square object-cover rounded-lg border border-[#EFE9DA]" />
                  {p.caption && <p className="text-[10px] text-[#6E8F80] mt-1 truncate">{p.caption}</p>}
                  <button onClick={() => deletePhoto(p.id)} className="absolute top-1 right-1 bg-white/90 rounded-full p-1 text-[#B0532B]"><Trash2 size={12} /></button>
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {tab === "staff" && (
        <div>
          <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
            <p className="text-sm font-medium">{editingStaffId ? "Edit staff member" : "Add a staff member"}</p>
            <PhotoUpload value={staffForm.photo} onChange={(v) => setStaffForm({ ...staffForm, photo: v })} label="Photo" shape="square" maxSize={500} />
            <input placeholder="Full name" value={staffForm.name} onChange={(e) => setStaffForm({ ...staffForm, name: e.target.value })} className={`w-full ${inputCls}`} />
            <input placeholder="Role (e.g. Class Teacher, Head of Admin)" value={staffForm.role} onChange={(e) => setStaffForm({ ...staffForm, role: e.target.value })} className={`w-full ${inputCls}`} />
            <div className="flex gap-2">
              <button disabled={!staffForm.name.trim() || !staffForm.role.trim()} onClick={saveStaff} className="flex-1 bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all disabled:opacity-50">{editingStaffId ? "Save changes" : "Add to staff page"}</button>
              {editingStaffId && <button onClick={cancelEditStaff} className="px-4 text-sm border border-[#EFE9DA] text-[#6E8F80] rounded-md">Cancel</button>}
            </div>
          </div>
          {(staffMembers || []).length === 0 ? <EmptyState text="No staff added yet." /> : (
            <div className="grid grid-cols-2 sm:grid-cols-3 gap-3">
              {staffMembers.map((m) => (
                <div key={m.id} className="bg-white border border-[#EFE9DA] rounded-lg p-3 text-center">
                  {m.photo
                    ? <img src={m.photo} alt={m.name} className="w-full aspect-square object-cover rounded-md border border-[#EFE9DA]" />
                    : <div className="w-full aspect-square rounded-md bg-[#F5F1E6] text-[#6E8F80] text-[10px] flex items-center justify-center border border-dashed border-[#EFE9DA]">No photo</div>}
                  <p className="text-sm font-medium mt-2 truncate">{m.name}</p>
                  <p className="text-xs text-[#6E8F80] truncate">{m.role}</p>
                  <div className="flex items-center justify-center gap-3 mt-2">
                    <button onClick={() => startEditStaff(m)} className="text-xs text-[#0B4F3C] hover:underline">Edit</button>
                    <button onClick={() => deleteStaff(m.id)} className="text-xs text-[#B0532B] hover:underline">Delete</button>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      )}
    </Section>
  );
      }
// ================= ALUMNI =================
const ALUMNI_ALIASES = {
  name: ["name", "fullname", "studentname", "alumniname"],
  gradYear: ["graduationyear", "gradyear", "yearofgraduation", "year", "setofyear", "set", "classof"],
  admissionNo: ["admissionno", "admissionnumber", "admno", "admission"],
  department: ["department", "dept"],
  phone: ["phone", "phonenumber", "mobile", "contact"],
  email: ["email", "emailaddress"],
  address: ["address", "location"],
  nowDoing: ["nowdoing", "occupation", "currentactivity", "university", "institution", "work", "whatheshedoesnow"],
  parentPhone: ["parentphone", "guardianphone"],
};
function mapAlumniRow(row) {
  const entries = Object.entries(row).map(([k, v]) => [normalizeHeader(k), v]);
  const get = (field) => {
    for (const [k, v] of entries) if (ALUMNI_ALIASES[field].includes(k)) return String(v ?? "").trim();
    return "";
  };
  const out = {};
  Object.keys(ALUMNI_ALIASES).forEach((f) => { out[f] = get(f); });
  const errors = [];
  if (!out.name) errors.push("Missing name");
  const y = Number(out.gradYear);
  if (!(y >= 1980 && y <= 2100)) errors.push("Graduation year must be like 2022");
  return { ...out, errors };
}

function AlumniPanel({ alumni, setAlumni, students }) {
  const list = alumni || [];
  const thisYear = new Date().getFullYear();
  const emptyForm = { name: "", gradYear: String(thisYear - 1), admissionNo: "", department: "", phone: "", email: "", address: "", nowDoing: "", notes: "" };
  const [view, setView] = useState("list");
  const [form, setForm] = useState(emptyForm);
  const [editingId, setEditingId] = useState(null);
  const [query, setQuery] = useState("");
  const [yearFilter, setYearFilter] = useState("");
  const [msg, setMsg] = useState("");
  const [namesYear, setNamesYear] = useState(String(thisYear - 1));
  const [namesText, setNamesText] = useState("");
  const [rows, setRows] = useState([]);
  const [fileName, setFileName] = useState("");
  const [bringYear, setBringYear] = useState(String(thisYear));

  const years = [...new Set(list.map((a) => String(a.gradYear)))].sort((a, b) => b.localeCompare(a));
  const filtered = list
    .filter((a) => (yearFilter ? String(a.gradYear) === yearFilter : true))
    .filter((a) => {
      const q = query.toLowerCase();
      return !q || a.name.toLowerCase().includes(q) || (a.admissionNo || "").toLowerCase().includes(q) || (a.nowDoing || "").toLowerCase().includes(q);
    })
    .sort((a, b) => String(b.gradYear).localeCompare(String(a.gradYear)) || a.name.localeCompare(b.name));

  const waiting = (students || []).filter((s) => s.className === "Graduated" && !list.some((a) => a.fromStudentId === s.id));

  const saveOne = () => {
    if (!form.name.trim()) { setMsg("Enter the name."); return; }
    const y = Number(form.gradYear);
    if (!(y >= 1980 && y <= 2100)) { setMsg("Enter a valid graduation year, e.g. 2022."); return; }
    const entry = { ...form, name: form.name.trim(), gradYear: String(y) };
    if (editingId) setAlumni(list.map((a) => (a.id === editingId ? { ...a, ...entry } : a)));
    else setAlumni([...list, { id: uid(), ...entry }]);
    setForm(emptyForm); setEditingId(null); setView("list");
    setMsg(editingId ? "Alumni record updated." : "Alumni added.");
  };
  const startEdit = (a) => {
    setForm({ name: a.name || "", gradYear: String(a.gradYear || ""), admissionNo: a.admissionNo || "", department: a.department || "", phone: a.phone || "", email: a.email || "", address: a.address || "", nowDoing: a.nowDoing || "", notes: a.notes || "" });
    setEditingId(a.id); setView("add"); setMsg("");
  };
  const remove = (a) => { if (window.confirm(`Remove ${a.name} from the alumni list?`)) setAlumni(list.filter((x) => x.id !== a.id)); };

  const addNames = () => {
    const y = Number(namesYear);
    if (!(y >= 1980 && y <= 2100)) { setMsg("Enter a valid graduation year."); return; }
    const names = namesText.split("\n").map((n) => n.trim()).filter(Boolean);
    const have = new Set(list.map((a) => `${a.name.toLowerCase()}|${a.gradYear}`));
    const fresh = names.filter((n) => !have.has(`${n.toLowerCase()}|${y}`)).map((n) => ({ id: uid(), name: n, gradYear: String(y), admissionNo: "", department: "", phone: "", email: "", address: "", nowDoing: "", notes: "" }));
    if (fresh.length === 0) { setMsg("No new names to add."); return; }
    setAlumni([...list, ...fresh]);
    setNamesText(""); setView("list");
    setMsg(`Added ${fresh.length} alumni to the Class of ${y}.${names.length - fresh.length > 0 ? ` ${names.length - fresh.length} already there, skipped.` : ""}`);
  };

  const downloadTemplate = () => {
    const csv = "Name,Graduation Year,Admission Number,Department,Phone,Email,Address,Now Doing\n" +
      "Amina Bello,2022,SN/2016/014,STEM,08012345678,amina@example.com,Ota,Studying Medicine at UNILAG\n" +
      "Tunde Alabi,2023,,Business,08087654321,,Lagos,Works at a bank\n";
    const blob = new Blob([csv], { type: "text/csv" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = "alumni_import_template.csv"; a.click();
    URL.revokeObjectURL(url);
  };
  const handleFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setFileName(file.name); setMsg("");
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "array" });
        const json = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
        setRows(json.filter((r) => Object.values(r).some((v) => String(v).trim() !== "")).map(mapAlumniRow));
      } catch {
        setMsg("Could not read that file. Use a valid .csv or .xlsx file."); setRows([]);
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  };
  const validRows = rows.filter((r) => r.errors.length === 0);
  const doImport = () => {
    const have = new Set(list.map((a) => `${a.name.toLowerCase()}|${a.gradYear}`));
    const fresh = validRows.filter((r) => !have.has(`${r.name.toLowerCase()}|${Number(r.gradYear)}`)).map((r) => ({
      id: uid(), name: r.name, gradYear: String(Number(r.gradYear)), admissionNo: r.admissionNo, department: r.department,
      phone: r.phone, email: r.email, address: r.address, nowDoing: r.nowDoing, notes: "", parentPhone: r.parentPhone,
    }));
    setAlumni([...list, ...fresh]);
    setMsg(`Imported ${fresh.length} alumni.${rows.length - fresh.length > 0 ? ` ${rows.length - fresh.length} skipped (errors or already listed).` : ""}`);
    setRows([]); setFileName(""); setView("list");
  };

  const bringIn = () => {
    const y = Number(bringYear);
    if (!(y >= 1980 && y <= 2100)) { setMsg("Enter a valid graduation year."); return; }
    const fresh = waiting.map((s) => ({ id: uid(), fromStudentId: s.id, name: s.name, admissionNo: s.admissionNo || "", gradYear: String(y), department: s.department || "", phone: "", email: "", address: "", nowDoing: "", notes: "", parentName: s.parentName || "", parentPhone: s.parentPhone || "" }));
    setAlumni([...list, ...fresh]);
    setMsg(`Added ${fresh.length} graduated student${fresh.length === 1 ? "" : "s"} to the Class of ${y}.`);
  };

  const exportExcel = () => {
    const data = filtered.map((a) => ({ Name: a.name, "Graduation Year": a.gradYear, "Admission Number": a.admissionNo || "", Department: a.department || "", Phone: a.phone || "", Email: a.email || "", Address: a.address || "", "Now Doing": a.nowDoing || "", "Parent Phone": a.parentPhone || "", Notes: a.notes || "" }));
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Alumni");
    XLSX.writeFile(wb, `SNA_alumni${yearFilter ? `_${yearFilter}` : ""}.xlsx`);
  };

  const tabBtn = (key, label) => (
    <button key={key} onClick={() => { setView(key); setMsg(""); if (key !== "add") { setEditingId(null); setForm(emptyForm); } }}
      className={`px-3 py-1.5 text-xs rounded-full whitespace-nowrap border ${view === key ? "bg-[#0B4F3C] text-white border-[#0B4F3C]" : "border-[#0B4F3C]/30 text-[#0B4F3C]"}`}>{label}</button>
  );

  return (
    <Section title="Alumni">
      <div className="grid grid-cols-3 gap-3 mb-4">
        <StatCard label="Total alumni" value={list.length} />
        <StatCard label="Graduating sets" value={years.length} />
        <StatCard label="Latest set" value={years[0] || "—"} />
      </div>
      {msg && <p className="text-xs text-[#0B4F3C] bg-[#0B4F3C]/5 border border-[#0B4F3C]/20 rounded-md px-3 py-2 mb-3">{msg}</p>}

      <div className="flex gap-2 overflow-x-auto mb-4 pb-1">
        {tabBtn("list", "Alumni list")}{tabBtn("add", editingId ? "Edit alumni" : "Add one")}{tabBtn("names", "Add many (names)")}{tabBtn("file", "Import file")}
      </div>

      {waiting.length > 0 && view === "list" && (
        <div className="bg-[#FFF6E0] border border-[#C9A227] rounded-lg p-3 mb-4 text-xs">
          <p className="font-medium text-[#8a6d00] mb-2">{waiting.length} student{waiting.length === 1 ? " is" : "s are"} already marked Graduated but not in the alumni list.</p>
          <div className="flex items-center gap-2">
            <label className="text-[#6E8F80]">Graduation year</label>
            <input type="number" value={bringYear} onChange={(e) => setBringYear(e.target.value)} className={`w-24 ${inputCls}`} />
            <button onClick={bringIn} className="bg-[#0B4F3C] text-white font-medium px-3 py-1.5 rounded-full">Add them</button>
          </div>
        </div>
      )}

      {view === "add" && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
          <div className="grid sm:grid-cols-2 gap-2 mb-2">
            <input placeholder="Full name" value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} className={inputCls} />
            <input type="number" placeholder="Graduation year (e.g. 2022)" value={form.gradYear} onChange={(e) => setForm({ ...form, gradYear: e.target.value })} className={inputCls} />
            <input placeholder="Admission number (if known)" value={form.admissionNo} onChange={(e) => setForm({ ...form, admissionNo: e.target.value })} className={inputCls} />
            <select value={form.department} onChange={(e) => setForm({ ...form, department: e.target.value })} className={inputCls}>
              <option value="">Department (optional)</option>
              {DEPARTMENTS.map((d) => <option key={d} value={d}>{d}</option>)}
            </select>
            <input type="tel" placeholder="Phone" value={form.phone} onChange={(e) => setForm({ ...form, phone: e.target.value })} className={inputCls} />
            <input type="email" placeholder="Email" value={form.email} onChange={(e) => setForm({ ...form, email: e.target.value })} className={inputCls} />
            <input placeholder="Address / city" value={form.address} onChange={(e) => setForm({ ...form, address: e.target.value })} className={inputCls} />
            <input placeholder="Now doing (university, job...)" value={form.nowDoing} onChange={(e) => setForm({ ...form, nowDoing: e.target.value })} className={inputCls} />
          </div>
          <textarea rows={2} placeholder="Notes (optional)" value={form.notes} onChange={(e) => setForm({ ...form, notes: e.target.value })} className={`w-full ${inputCls} mb-2`} />
          <button onClick={saveOne} className="w-full bg-[#0B4F3C] text-white font-medium text-sm rounded-md py-2 hover:bg-[#136B50] transition-colors">{editingId ? "Update alumni" : "Save alumni"}</button>
        </div>
      )}

      {view === "names" && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
          <p className="text-xs text-[#6E8F80] mb-2">For past sets where you only have names. Type or paste one name per line. You can add phone numbers and other details later.</p>
          <div className="flex items-center gap-2 mb-2">
            <label className="text-xs text-[#6E8F80] whitespace-nowrap">Graduation year</label>
            <input type="number" value={namesYear} onChange={(e) => setNamesYear(e.target.value)} className={`w-28 ${inputCls}`} />
          </div>
          <textarea rows={8} placeholder={"Amina Bello\nTunde Alabi\nFatima Yusuf"} value={namesText} onChange={(e) => setNamesText(e.target.value)} className={`w-full ${inputCls} mb-2`} />
          <button onClick={addNames} className="w-full bg-[#0B4F3C] text-white font-medium text-sm rounded-md py-2 hover:bg-[#136B50] transition-colors">Add these alumni</button>
        </div>
      )}

      {view === "file" && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
          <p className="text-sm font-medium mb-1">1. Download the template</p>
          <p className="text-xs text-[#6E8F80] mb-3">Fill in Excel or Google Sheets, with one row per alumnus. Only Name and Graduation Year are compulsory.</p>
          <button onClick={downloadTemplate} className="flex items-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-1.5 rounded-full mb-4"><Download size={12} /> Download CSV template</button>
          <p className="text-sm font-medium mb-1">2. Upload the completed file</p>
          <label className="flex items-center gap-2 border border-dashed border-[#C9A227]/50 rounded-lg px-4 py-3 text-sm text-[#6E8F80] cursor-pointer hover:border-[#C9A227] transition-colors mb-3">
            <Upload size={14} />{fileName || "Choose a .csv or .xlsx file"}
            <input type="file" accept=".csv,.xlsx,.xls" onChange={handleFile} className="hidden" />
          </label>
          {rows.length > 0 && (
            <>
              <p className="text-xs text-[#6E8F80] mb-2">{validRows.length} of {rows.length} row{rows.length === 1 ? "" : "s"} ready to import.</p>
              {rows.some((r) => r.errors.length > 0) && (
                <ul className="text-xs text-[#B0532B] mb-2 space-y-0.5">
                  {rows.map((r, i) => r.errors.length > 0 ? <li key={i}>Row {i + 2}{r.name ? ` (${r.name})` : ""}: {r.errors.join(", ")}</li> : null)}
                </ul>
              )}
              <button disabled={validRows.length === 0} onClick={doImport} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all disabled:opacity-50">Import {validRows.length} alumni</button>
            </>
          )}
        </div>
      )}

      {view === "list" && (
        <>
          <div className="grid grid-cols-2 gap-2 mb-3">
            <div className="relative col-span-2 sm:col-span-1">
              <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-[#6E8F80]" />
              <input placeholder="Search name, admission no. or what they do" value={query} onChange={(e) => setQuery(e.target.value)} className={`w-full pl-9 ${inputCls}`} />
            </div>
            <select value={yearFilter} onChange={(e) => setYearFilter(e.target.value)} className={inputCls}>
              <option value="">All years</option>
              {years.map((y) => <option key={y} value={y}>Class of {y}</option>)}
            </select>
            <button onClick={exportExcel} disabled={filtered.length === 0} className="flex items-center justify-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-2 rounded-md disabled:opacity-50"><Download size={12} /> Export to Excel</button>
          </div>
          {filtered.length === 0 ? <EmptyState text="No alumni found." /> : (
            <div className="space-y-2">
              {filtered.map((a) => (
                <div key={a.id} className="bg-white border border-[#EFE9DA] rounded-lg p-3 flex items-start justify-between gap-3">
                  <div className="text-sm min-w-0">
                    <div className="font-medium">{a.name}</div>
                    <div className="text-xs text-[#6E8F80] mt-0.5">Class of {a.gradYear}{a.department ? ` · ${a.department}` : ""}{a.admissionNo ? ` · ${a.admissionNo}` : ""}</div>
                    {a.nowDoing && <div className="text-xs mt-1">{a.nowDoing}</div>}
                    {(a.phone || a.email) && <div className="text-xs text-[#6E8F80] mt-1">{[a.phone, a.email].filter(Boolean).join(" · ")}</div>}
                    {a.address && <div className="text-xs text-[#6E8F80]">{a.address}</div>}
                  </div>
                  <div className="flex items-center gap-3 text-xs whitespace-nowrap">
                    <button onClick={() => startEdit(a)} className="text-[#0B4F3C] hover:underline">Edit</button>
                    <button onClick={() => remove(a)} className="text-[#B0532B]"><Trash2 size={13} /></button>
                  </div>
                </div>
              ))}
            </div>
          )}
        </>
      )}
    </Section>
  );
}

// ================= HOSTEL =================
function HostelPanel({ students, setStudents, hostels, setHostels, feeLedger, setFeeLedger, onOpenHostelList }) {
  const list = hostels || [];
  const emptyForm = { name: "", section: "Boys", wardenName: "", wardenPhone: "", capacity: "", fee: "" };
  const [form, setForm] = useState(emptyForm);
  const [editingId, setEditingId] = useState(null);
  const [query, setQuery] = useState("");
  const [studentId, setStudentId] = useState("");
  const [assign, setAssign] = useState({ hostelId: "", room: "", fee: "" });
  const [term, setTerm] = useState(TERMS[0]);
  const [msg, setMsg] = useState("");

  const boarders = students.filter((s) => s.hostelId && list.some((h) => h.id === s.hostelId));
  const feeDesc = `Hostel fee — ${term}`;
  const chargeable = boarders.filter((s) => Number(s.hostelFee) > 0 && !feeLedger.some((e) => e.studentId === s.id && e.type === "charge" && e.term === term && e.description === feeDesc));
  const chargeableTotal = chargeable.reduce((sum, s) => sum + Number(s.hostelFee), 0);

  const saveHostel = () => {
    if (!form.name.trim()) { setMsg("Enter the hostel name."); return; }
    const entry = { name: form.name.trim(), section: form.section, wardenName: form.wardenName.trim(), wardenPhone: form.wardenPhone.trim(), capacity: form.capacity === "" ? "" : Number(form.capacity), fee: form.fee === "" ? "" : Number(form.fee) };
    if (editingId) setHostels(list.map((h) => (h.id === editingId ? { ...h, ...entry } : h)));
    else setHostels([...list, { id: uid(), ...entry }]);
    setForm(emptyForm); setEditingId(null); setMsg("Hostel saved.");
  };
  const editHostel = (h) => {
    setForm({ name: h.name, section: h.section || "Boys", wardenName: h.wardenName || "", wardenPhone: h.wardenPhone || "", capacity: h.capacity === "" || h.capacity == null ? "" : String(h.capacity), fee: h.fee === "" || h.fee == null ? "" : String(h.fee) });
    setEditingId(h.id); setMsg("");
  };
  const deleteHostel = (h) => {
    const n = students.filter((s) => s.hostelId === h.id).length;
    if (n > 0) { setMsg(`${h.name} still has ${n} boarder${n === 1 ? "" : "s"}. Move or remove them first.`); return; }
    if (window.confirm(`Delete "${h.name}"?`)) setHostels(list.filter((x) => x.id !== h.id));
  };

  const pickStudent = (id) => {
    setStudentId(id); setMsg("");
    const st = students.find((s) => s.id === id);
    if (st && st.hostelId) setAssign({ hostelId: st.hostelId, room: st.hostelRoom || "", fee: st.hostelFee ? String(st.hostelFee) : "" });
    else setAssign({ hostelId: "", room: "", fee: "" });
  };
  const chooseHostel = (hostelId) => {
    const h = list.find((x) => x.id === hostelId);
    setAssign({ ...assign, hostelId, fee: assign.fee === "" && h && h.fee !== "" && h.fee != null ? String(h.fee) : assign.fee });
  };
  const saveAssignment = () => {
    if (!studentId) { setMsg("Select a student."); return; }
    const h = list.find((x) => x.id === assign.hostelId);
    if (!h) { setMsg("Select a hostel."); return; }
    if (assign.fee === "" || !(Number(assign.fee) >= 0)) { setMsg("Enter this student's hostel fee per term (0 if free)."); return; }
    const occupied = students.filter((s) => s.hostelId === h.id && s.id !== studentId).length;
    if (h.capacity && occupied >= Number(h.capacity) && !window.confirm(`${h.name} is already full (${occupied}/${h.capacity}). Add this student anyway?`)) return;
    setStudents(students.map((s) => (s.id === studentId ? { ...s, hostelId: h.id, hostelRoom: assign.room.trim(), hostelFee: Number(assign.fee) } : s)));
    setMsg("Saved."); setStudentId(""); setAssign({ hostelId: "", room: "", fee: "" });
  };
  const removeBoarder = (s) => {
    if (!window.confirm(`Take ${s.name} out of the hostel?`)) return;
    setStudents(students.map((x) => (x.id === s.id ? { ...x, hostelId: "", hostelRoom: "", hostelFee: 0 } : x)));
  };
  const chargeFees = () => {
    if (chargeable.length === 0) return;
    if (!window.confirm(`Add a hostel fee charge to the ledger of ${chargeable.length} student${chargeable.length === 1 ? "" : "s"} for ${term}? Total ${naira(chargeableTotal)}.`)) return;
    const date = new Date().toISOString().slice(0, 10);
    setFeeLedger([...feeLedger, ...chargeable.map((s) => ({ id: uid(), studentId: s.id, type: "charge", amount: Number(s.hostelFee), term, description: feeDesc, date }))]);
    setMsg(`Hostel fees charged for ${chargeable.length} student${chargeable.length === 1 ? "" : "s"}.`);
  };

  const filtered = students.filter((s) => s.name.toLowerCase().includes(query.toLowerCase()) || (s.admissionNo || "").toLowerCase().includes(query.toLowerCase()));

  return (
    <Section title="Hostel">
      {msg && <p className="text-xs text-[#0B4F3C] bg-[#0B4F3C]/5 border border-[#0B4F3C]/20 rounded-md px-3 py-2 mb-3">{msg}</p>}

      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
        <p className="text-sm font-medium mb-2">{editingId ? "Edit hostel" : "Add a hostel"}</p>
        <div className="grid sm:grid-cols-2 gap-2 mb-2">
          <input placeholder="Hostel name (e.g. Al-Amin Hall)" value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} className={inputCls} />
          <select value={form.section} onChange={(e) => setForm({ ...form, section: e.target.value })} className={inputCls}>
            <option value="Boys">Boys</option><option value="Girls">Girls</option><option value="Mixed">Mixed</option>
          </select>
          <input placeholder="Hostel master / matron" value={form.wardenName} onChange={(e) => setForm({ ...form, wardenName: e.target.value })} className={inputCls} />
          <input type="tel" placeholder="Their phone" value={form.wardenPhone} onChange={(e) => setForm({ ...form, wardenPhone: e.target.value })} className={inputCls} />
          <input type="number" min="0" placeholder="Capacity (beds)" value={form.capacity} onChange={(e) => setForm({ ...form, capacity: e.target.value })} className={inputCls} />
          <input type="number" min="0" placeholder="Usual fee per term (₦)" value={form.fee} onChange={(e) => setForm({ ...form, fee: e.target.value })} className={inputCls} />
        </div>
        <div className="flex gap-2">
          <button onClick={saveHostel} className="flex-1 bg-[#0B4F3C] text-white font-medium text-sm rounded-md py-2 hover:bg-[#136B50] transition-colors">{editingId ? "Update hostel" : "Save hostel"}</button>
          {editingId && <button onClick={() => { setEditingId(null); setForm(emptyForm); }} className="px-4 text-sm text-[#6E8F80] border border-[#EFE9DA] rounded-md">Cancel</button>}
        </div>
      </div>

      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
        <p className="text-sm font-medium mb-2">Put a student in a hostel</p>
        {list.length === 0 ? <p className="text-xs text-[#6E8F80]">Add a hostel first.</p> : (
          <>
            <div className="relative mb-2">
              <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-[#6E8F80]" />
              <input placeholder="Search student by name or admission no." value={query} onChange={(e) => setQuery(e.target.value)} className={`w-full pl-9 ${inputCls}`} />
            </div>
            <select value={studentId} onChange={(e) => pickStudent(e.target.value)} className={`w-full ${inputCls} mb-2`}>
              <option value="">Select student</option>
              {filtered.map((s) => <option key={s.id} value={s.id}>{s.name} — {s.className}</option>)}
            </select>
            <div className="grid sm:grid-cols-3 gap-2 mb-2">
              <select value={assign.hostelId} onChange={(e) => chooseHostel(e.target.value)} className={inputCls}>
                <option value="">Hostel</option>
                {list.map((h) => <option key={h.id} value={h.id}>{h.name} ({h.section})</option>)}
              </select>
              <input placeholder="Room / bed (e.g. Room 4, Bed 2)" value={assign.room} onChange={(e) => setAssign({ ...assign, room: e.target.value })} className={inputCls} />
              <input type="number" min="0" placeholder="Fee per term (₦)" value={assign.fee} onChange={(e) => setAssign({ ...assign, fee: e.target.value })} className={inputCls} />
            </div>
            <button onClick={saveAssignment} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all">Save hostel assignment</button>
          </>
        )}
      </div>

      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
        <p className="text-sm font-medium mb-2">Charge hostel fees to the ledger</p>
        <select value={term} onChange={(e) => setTerm(e.target.value)} className={`w-full ${inputCls} mb-2`}>
          {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
        </select>
        <p className="text-xs text-[#6E8F80] mb-2">{chargeable.length === 0 ? `Nobody is waiting to be charged for ${term}.` : `${chargeable.length} boarder${chargeable.length === 1 ? "" : "s"} not yet charged for ${term} · Total ${naira(chargeableTotal)}. Nobody is charged twice.`}</p>
        <button disabled={chargeable.length === 0} onClick={chargeFees} className="w-full bg-[#0B4F3C] text-white font-medium text-sm rounded-md py-2 hover:bg-[#136B50] transition-colors disabled:opacity-50">Charge {term} hostel fees</button>
      </div>

      {list.length === 0 ? <EmptyState text="No hostels yet." /> : (
        <div className="space-y-3">
          {list.map((h) => {
            const inside = boarders.filter((s) => s.hostelId === h.id).sort((a, b) => (a.hostelRoom || "").localeCompare(b.hostelRoom || "") || a.name.localeCompare(b.name));
            return (
              <div key={h.id} className="bg-white border border-[#EFE9DA] rounded-lg overflow-hidden">
                <div className="px-4 py-3 bg-[#F5F1E6] flex items-start justify-between gap-3">
                  <div>
                    <div className="font-medium text-sm">{h.name} <span className="text-xs text-[#6E8F80] font-normal">({h.section})</span></div>
                    <div className="text-xs text-[#6E8F80] mt-0.5">{h.wardenName || "No warden set"}{h.wardenPhone ? ` · ${h.wardenPhone}` : ""} · {inside.length}{h.capacity ? ` / ${h.capacity}` : ""} boarder{inside.length === 1 ? "" : "s"}</div>
                  </div>
                  <div className="flex items-center gap-3 text-xs whitespace-nowrap">
                    <button onClick={() => onOpenHostelList(h.id)} className="flex items-center gap-1 text-[#0B4F3C] hover:underline"><Printer size={12} /> List</button>
                    <button onClick={() => editHostel(h)} className="text-[#0B4F3C] hover:underline">Edit</button>
                    <button onClick={() => deleteHostel(h)} className="text-[#B0532B]"><Trash2 size={13} /></button>
                  </div>
                </div>
                {inside.length === 0 ? <p className="px-4 py-3 text-xs text-[#6E8F80]">No boarders yet.</p> : (
                  <table className="w-full text-xs">
                    <tbody>
                      {inside.map((s) => (
                        <tr key={s.id} className="border-t border-[#EFE9DA]">
                          <td className="px-4 py-2">{s.name}<div className="text-[#6E8F80]">{s.className}{s.hostelRoom ? ` · ${s.hostelRoom}` : ""}</div></td>
                          <td className="px-2 py-2 text-right whitespace-nowrap">{naira(s.hostelFee)}</td>
                          <td className="px-3 py-2 text-right whitespace-nowrap">
                            <button onClick={() => pickStudent(s.id)} className="text-[#0B4F3C] hover:underline mr-3">Edit</button>
                            <button onClick={() => removeBoarder(s)} className="text-[#B0532B] hover:underline">Remove</button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            );
          })}
        </div>
      )}
    </Section>
  );
}

function HostelListPrint({ hostel, students, onBack }) {
  if (!hostel) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#FBF8F1]">
        <div className="text-center">
          <p className="text-[#6E8F80] mb-3">Hostel not found.</p>
          <button onClick={onBack} className="text-sm text-[#0B4F3C] underline">Go back</button>
        </div>
      </div>
    );
  }
  const list = students.filter((s) => s.hostelId === hostel.id).sort((a, b) => (a.hostelRoom || "").localeCompare(b.hostelRoom || "") || a.name.localeCompare(b.name));
  const today = new Date().toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" });
  return (
    <div className="min-h-screen bg-[#E9E4D6] py-6 px-3">
      <style>{"@media print { .no-print { display: none !important; } .hostel-page { box-shadow: none !important; margin: 0 !important; } body { background: white !important; } }"}</style>
      <div className="no-print max-w-3xl mx-auto flex items-center justify-between mb-4">
        <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline"><ArrowLeft size={14} /> Back</button>
        <button onClick={() => window.print()} className="flex items-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium px-4 py-2 rounded-md hover:bg-[#136B50] transition-colors"><Printer size={14} /> Print / Save as PDF</button>
      </div>
      <div className="hostel-page max-w-3xl mx-auto bg-white shadow-lg rounded-lg p-6 sm:p-8">
        <div className="text-center border-b-2 border-[#0B4F3C] pb-4 mb-5">
          {SCHOOL.bismillah && <p className="text-[#C9A227] text-xs tracking-[0.25em] uppercase mb-1">Bismillah</p>}
          <h1 className="font-serif text-2xl text-[#0B4F3C]">{SCHOOL.name}</h1>
          <p className="text-[#1D2B26] text-sm font-medium mt-3 tracking-wide uppercase">Hostel Register — {hostel.name}</p>
        </div>
        <div className="grid grid-cols-2 gap-x-6 gap-y-1.5 text-sm mb-5">
          <div><span className="text-[#6E8F80]">Section: </span><span className="font-medium">{hostel.section || "—"}</span></div>
          <div><span className="text-[#6E8F80]">Boarders: </span><span className="font-medium">{list.length}{hostel.capacity ? ` / ${hostel.capacity}` : ""}</span></div>
          <div><span className="text-[#6E8F80]">Master/Matron: </span><span className="font-medium">{hostel.wardenName || "—"}</span></div>
          <div><span className="text-[#6E8F80]">Phone: </span><span className="font-medium">{hostel.wardenPhone || "—"}</span></div>
          <div><span className="text-[#6E8F80]">Date: </span><span className="font-medium">{today}</span></div>
        </div>
        {list.length === 0 ? <p className="text-sm text-[#6E8F80] italic">No boarders in this hostel.</p> : (
          <table className="w-full text-sm border-collapse">
            <thead>
              <tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">#</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Student</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Class</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Room / bed</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Parent</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Phone</th>
              </tr>
            </thead>
            <tbody>
              {list.map((s, i) => (
                <tr key={s.id}>
                  <td className="px-2 py-2 border border-[#EFE9DA]">{i + 1}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA] font-medium">{s.name}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA]">{s.className}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA]">{s.hostelRoom || "—"}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA]">{s.parentName || "—"}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA] whitespace-nowrap">{s.parentPhone || "—"}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}

function BusPanel({ students, setStudents, busRoutes, setBusRoutes, feeLedger, setFeeLedger, onOpenBusList }) {
  const routes = busRoutes || [];
  const emptyRoute = { name: "", driverName: "", driverPhone: "", pickups: "" };
  const [routeForm, setRouteForm] = useState(emptyRoute);
  const [editingRouteId, setEditingRouteId] = useState(null);
  const [query, setQuery] = useState("");
  const [studentId, setStudentId] = useState("");
  const [assign, setAssign] = useState({ routeId: "", pickup: "", fee: "" });
  const [term, setTerm] = useState(TERMS[0]);
  const [msg, setMsg] = useState("");

  const riders = students.filter((s) => s.busRouteId && routes.some((r) => r.id === s.busRouteId));
  const selectedRoute = routes.find((r) => r.id === assign.routeId);
  const feeDesc = `Bus fee — ${term}`;
  const chargeable = riders.filter((s) => Number(s.busFee) > 0 && !feeLedger.some((e) => e.studentId === s.id && e.type === "charge" && e.term === term && e.description === feeDesc));
  const chargeableTotal = chargeable.reduce((sum, s) => sum + Number(s.busFee), 0);

  const saveRoute = () => {
    if (!routeForm.name.trim()) { setMsg("Enter the route name."); return; }
    const entry = {
      name: routeForm.name.trim(),
      driverName: routeForm.driverName.trim(),
      driverPhone: routeForm.driverPhone.trim(),
      pickupPoints: routeForm.pickups.split(/[,\n]/).map((x) => x.trim()).filter(Boolean),
    };
    if (editingRouteId) setBusRoutes(routes.map((r) => (r.id === editingRouteId ? { ...r, ...entry } : r)));
    else setBusRoutes([...routes, { id: uid(), ...entry }]);
    setRouteForm(emptyRoute); setEditingRouteId(null); setMsg("Route saved.");
  };
  const editRoute = (r) => {
    setRouteForm({ name: r.name, driverName: r.driverName || "", driverPhone: r.driverPhone || "", pickups: (r.pickupPoints || []).join(", ") });
    setEditingRouteId(r.id); setMsg("");
  };
  const deleteRoute = (r) => {
    const n = students.filter((s) => s.busRouteId === r.id).length;
    if (n > 0) { setMsg(`${r.name} still has ${n} student${n === 1 ? "" : "s"}. Move or remove them first.`); return; }
    if (window.confirm(`Delete the route "${r.name}"?`)) setBusRoutes(routes.filter((x) => x.id !== r.id));
  };

  const pickStudent = (id) => {
    setStudentId(id); setMsg("");
    const st = students.find((s) => s.id === id);
    if (st && st.busRouteId) setAssign({ routeId: st.busRouteId, pickup: st.busPickup || "", fee: st.busFee ? String(st.busFee) : "" });
    else setAssign({ routeId: "", pickup: "", fee: "" });
  };
  const saveAssignment = () => {
    if (!studentId) { setMsg("Select a student."); return; }
    if (!assign.routeId) { setMsg("Select a route."); return; }
    if (!(Number(assign.fee) >= 0) || assign.fee === "") { setMsg("Enter this child's bus fee per term (0 if free)."); return; }
    setStudents(students.map((s) => (s.id === studentId ? { ...s, busRouteId: assign.routeId, busPickup: assign.pickup.trim(), busFee: Number(assign.fee) } : s)));
    setMsg("Saved."); setStudentId(""); setAssign({ routeId: "", pickup: "", fee: "" });
  };
  const removeFromBus = (s) => {
    if (!window.confirm(`Take ${s.name} off the school bus?`)) return;
    setStudents(students.map((x) => (x.id === s.id ? { ...x, busRouteId: "", busPickup: "", busFee: 0 } : x)));
  };
  const chargeFees = () => {
    if (chargeable.length === 0) return;
    if (!window.confirm(`Add a bus fee charge to the ledger of ${chargeable.length} student${chargeable.length === 1 ? "" : "s"} for ${term}? Total ${naira(chargeableTotal)}.`)) return;
    const date = new Date().toISOString().slice(0, 10);
    setFeeLedger([...feeLedger, ...chargeable.map((s) => ({ id: uid(), studentId: s.id, type: "charge", amount: Number(s.busFee), term, description: feeDesc, date }))]);
    setMsg(`Bus fees charged for ${chargeable.length} student${chargeable.length === 1 ? "" : "s"}.`);
  };

  const filtered = students.filter((s) => s.name.toLowerCase().includes(query.toLowerCase()) || (s.admissionNo || "").toLowerCase().includes(query.toLowerCase()));

  return (
    <Section title="School Bus">
      {msg && <p className="text-xs text-[#0B4F3C] bg-[#0B4F3C]/5 border border-[#0B4F3C]/20 rounded-md px-3 py-2 mb-3">{msg}</p>}

      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
        <p className="text-sm font-medium mb-2">{editingRouteId ? "Edit route" : "Add a bus route"}</p>
        <div className="grid sm:grid-cols-2 gap-2 mb-2">
          <input placeholder="Route name (e.g. Ota – Sango)" value={routeForm.name} onChange={(e) => setRouteForm({ ...routeForm, name: e.target.value })} className={inputCls} />
          <input placeholder="Driver's name" value={routeForm.driverName} onChange={(e) => setRouteForm({ ...routeForm, driverName: e.target.value })} className={inputCls} />
          <input type="tel" placeholder="Driver's phone" value={routeForm.driverPhone} onChange={(e) => setRouteForm({ ...routeForm, driverPhone: e.target.value })} className={inputCls} />
          <input placeholder="Pickup points, separated by commas" value={routeForm.pickups} onChange={(e) => setRouteForm({ ...routeForm, pickups: e.target.value })} className={inputCls} />
        </div>
        <div className="flex gap-2">
          <button onClick={saveRoute} className="flex-1 bg-[#0B4F3C] text-white font-medium text-sm rounded-md py-2 hover:bg-[#136B50] transition-colors">{editingRouteId ? "Update route" : "Save route"}</button>
          {editingRouteId && <button onClick={() => { setEditingRouteId(null); setRouteForm(emptyRoute); }} className="px-4 text-sm text-[#6E8F80] border border-[#EFE9DA] rounded-md">Cancel</button>}
        </div>
      </div>

      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
        <p className="text-sm font-medium mb-2">Put a student on the bus</p>
        {routes.length === 0 ? <p className="text-xs text-[#6E8F80]">Add a route first.</p> : (
          <>
            <div className="relative mb-2">
              <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-[#6E8F80]" />
              <input placeholder="Search student by name or admission no." value={query} onChange={(e) => setQuery(e.target.value)} className={`w-full pl-9 ${inputCls}`} />
            </div>
            <select value={studentId} onChange={(e) => pickStudent(e.target.value)} className={`w-full ${inputCls} mb-2`}>
              <option value="">Select student</option>
              {filtered.map((s) => <option key={s.id} value={s.id}>{s.name} — {s.className}</option>)}
            </select>
            <div className="grid sm:grid-cols-3 gap-2 mb-2">
              <select value={assign.routeId} onChange={(e) => setAssign({ ...assign, routeId: e.target.value })} className={inputCls}>
                <option value="">Route</option>
                {routes.map((r) => <option key={r.id} value={r.id}>{r.name}</option>)}
              </select>
              <input list="bus-pickups" placeholder="Pickup point" value={assign.pickup} onChange={(e) => setAssign({ ...assign, pickup: e.target.value })} className={inputCls} />
              <datalist id="bus-pickups">{(selectedRoute?.pickupPoints || []).map((p) => <option key={p} value={p} />)}</datalist>
              <input type="number" min="0" placeholder="Bus fee per term (₦)" value={assign.fee} onChange={(e) => setAssign({ ...assign, fee: e.target.value })} className={inputCls} />
            </div>
            <button onClick={saveAssignment} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all">Save bus assignment</button>
          </>
        )}
      </div>

      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4">
        <p className="text-sm font-medium mb-2">Charge bus fees to the ledger</p>
        <select value={term} onChange={(e) => setTerm(e.target.value)} className={`w-full ${inputCls} mb-2`}>
          {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
        </select>
        <p className="text-xs text-[#6E8F80] mb-2">{chargeable.length === 0 ? `Nobody is waiting to be charged for ${term}.` : `${chargeable.length} student${chargeable.length === 1 ? "" : "s"} not yet charged for ${term} · Total ${naira(chargeableTotal)}. Each child is charged their own amount, and nobody is charged twice.`}</p>
        <button disabled={chargeable.length === 0} onClick={chargeFees} className="w-full bg-[#0B4F3C] text-white font-medium text-sm rounded-md py-2 hover:bg-[#136B50] transition-colors disabled:opacity-50">Charge {term} bus fees</button>
      </div>

      {routes.length === 0 ? <EmptyState text="No bus routes yet." /> : (
        <div className="space-y-3">
          {routes.map((r) => {
            const list = riders.filter((s) => s.busRouteId === r.id).sort((a, b) => (a.busPickup || "").localeCompare(b.busPickup || "") || a.name.localeCompare(b.name));
            return (
              <div key={r.id} className="bg-white border border-[#EFE9DA] rounded-lg overflow-hidden">
                <div className="px-4 py-3 bg-[#F5F1E6] flex items-start justify-between gap-3">
                  <div>
                    <div className="font-medium text-sm">{r.name}</div>
                    <div className="text-xs text-[#6E8F80] mt-0.5">{r.driverName || "No driver set"}{r.driverPhone ? ` · ${r.driverPhone}` : ""} · {list.length} student{list.length === 1 ? "" : "s"}</div>
                  </div>
                  <div className="flex items-center gap-3 text-xs whitespace-nowrap">
                    <button onClick={() => onOpenBusList(r.id)} className="flex items-center gap-1 text-[#0B4F3C] hover:underline"><Printer size={12} /> Bus list</button>
                    <button onClick={() => editRoute(r)} className="text-[#0B4F3C] hover:underline">Edit</button>
                    <button onClick={() => deleteRoute(r)} className="text-[#B0532B]"><Trash2 size={13} /></button>
                  </div>
                </div>
                {list.length === 0 ? <p className="px-4 py-3 text-xs text-[#6E8F80]">No students on this route yet.</p> : (
                  <table className="w-full text-xs">
                    <tbody>
                      {list.map((s) => (
                        <tr key={s.id} className="border-t border-[#EFE9DA]">
                          <td className="px-4 py-2">{s.name}<div className="text-[#6E8F80]">{s.className}{s.busPickup ? ` · ${s.busPickup}` : ""}</div></td>
                          <td className="px-2 py-2 text-right whitespace-nowrap">{naira(s.busFee)}</td>
                          <td className="px-3 py-2 text-right whitespace-nowrap">
                            <button onClick={() => pickStudent(s.id)} className="text-[#0B4F3C] hover:underline mr-3">Edit</button>
                            <button onClick={() => removeFromBus(s)} className="text-[#B0532B] hover:underline">Remove</button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            );
          })}
        </div>
      )}
    </Section>
  );
}

function BusListPrint({ route, students, onBack }) {
  if (!route) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#FBF8F1]">
        <div className="text-center">
          <p className="text-[#6E8F80] mb-3">Route not found.</p>
          <button onClick={onBack} className="text-sm text-[#0B4F3C] underline">Go back</button>
        </div>
      </div>
    );
  }
  const list = students.filter((s) => s.busRouteId === route.id).sort((a, b) => (a.busPickup || "").localeCompare(b.busPickup || "") || a.name.localeCompare(b.name));
  const today = new Date().toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" });
  return (
    <div className="min-h-screen bg-[#E9E4D6] py-6 px-3">
      <style>{"@media print { .no-print { display: none !important; } .bus-page { box-shadow: none !important; margin: 0 !important; } body { background: white !important; } }"}</style>
      <div className="no-print max-w-3xl mx-auto flex items-center justify-between mb-4">
        <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline"><ArrowLeft size={14} /> Back</button>
        <button onClick={() => window.print()} className="flex items-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium px-4 py-2 rounded-md hover:bg-[#136B50] transition-colors"><Printer size={14} /> Print / Save as PDF</button>
      </div>
      <div className="bus-page max-w-3xl mx-auto bg-white shadow-lg rounded-lg p-6 sm:p-8">
        <div className="text-center border-b-2 border-[#0B4F3C] pb-4 mb-5">
          {SCHOOL.bismillah && <p className="text-[#C9A227] text-xs tracking-[0.25em] uppercase mb-1">Bismillah</p>}
          <h1 className="font-serif text-2xl text-[#0B4F3C]">{SCHOOL.name}</h1>
          <p className="text-[#1D2B26] text-sm font-medium mt-3 tracking-wide uppercase">School Bus List — {route.name}</p>
        </div>
        <div className="grid grid-cols-2 gap-x-6 gap-y-1.5 text-sm mb-5">
          <div><span className="text-[#6E8F80]">Driver: </span><span className="font-medium">{route.driverName || "—"}</span></div>
          <div><span className="text-[#6E8F80]">Driver's phone: </span><span className="font-medium">{route.driverPhone || "—"}</span></div>
          <div><span className="text-[#6E8F80]">Students: </span><span className="font-medium">{list.length}</span></div>
          <div><span className="text-[#6E8F80]">Date: </span><span className="font-medium">{today}</span></div>
        </div>
        {list.length === 0 ? <p className="text-sm text-[#6E8F80] italic">No students on this route.</p> : (
          <table className="w-full text-sm border-collapse">
            <thead>
              <tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">#</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Student</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Class</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Pickup point</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Parent</th>
                <th className="text-left px-2 py-2 border border-[#EFE9DA]">Phone</th>
              </tr>
            </thead>
            <tbody>
              {list.map((s, i) => (
                <tr key={s.id}>
                  <td className="px-2 py-2 border border-[#EFE9DA]">{i + 1}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA] font-medium">{s.name}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA]">{s.className}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA]">{s.busPickup || "—"}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA]">{s.parentName || "—"}</td>
                  <td className="px-2 py-2 border border-[#EFE9DA] whitespace-nowrap">{s.parentPhone || "—"}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}

function FeesPanel({ students, feeLedger, setFeeLedger, feeStructures, onOpenReceipt }) {
  const [studentId, setStudentId] = useState("");
  const [issueTerm, setIssueTerm] = useState(TERMS[0]);
  const [payAmount, setPayAmount] = useState("");
  const [payDate, setPayDate] = useState(new Date().toISOString().slice(0, 10));
  const [payNote, setPayNote] = useState("");
  const [query, setQuery] = useState("");
  const [lastPaymentId, setLastPaymentId] = useState(null);

  const selectedStudent = students.find((s) => s.id === studentId);
  const entries = studentId ? ledgerFor(studentId, feeLedger) : [];
  const totals = ledgerTotals(entries);

  const structure = selectedStudent ? feeStructures.find((f) => f.className === selectedStudent.className && f.term === issueTerm) : null;
  const structureTotal = structure ? structure.items.reduce((s, it) => s + (Number(it.amount) || 0), 0) : null;
  const alreadyIssued = entries.some((e) => e.type === "charge" && e.term === issueTerm && e.description === `${issueTerm} fees`);

  const issueBill = () => {
    if (!structure || alreadyIssued) return;
    setFeeLedger([...feeLedger, { id: uid(), studentId, type: "charge", amount: structureTotal, term: issueTerm, description: `${issueTerm} fees`, date: new Date().toISOString().slice(0, 10) }]);
  };
  const recordPayment = () => {
    if (!studentId || !payAmount || Number(payAmount) <= 0) return;
    const newId = uid();
    setFeeLedger([...feeLedger, { id: newId, studentId, type: "payment", amount: payAmount, term: issueTerm, description: payNote || "Payment received", date: payDate }]);
    setLastPaymentId(newId);
    setPayAmount(""); setPayNote("");
  };
  const removeEntry = async (id) => { if (await deleteFeeRow(id)) setFeeLedger(feeLedger.filter((e) => e.id !== id)); };

  const filteredStudents = students.filter((s) => s.name.toLowerCase().includes(query.toLowerCase()) || s.admissionNo.toLowerCase().includes(query.toLowerCase()));

  return (
    <Section title="Accounts — Fee Ledger">
      <p className="text-xs text-[#6E8F80] mb-3">A single running balance per student — payments made in any term automatically reduce what they owe overall, so installments spilling across terms track correctly.</p>
      <div className="relative mb-3">
        <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-[#6E8F80]" />
        <input placeholder="Search student by name or admission no." value={query} onChange={(e) => setQuery(e.target.value)} className={`w-full pl-9 ${inputCls}`} />
      </div>
      <select value={studentId} onChange={(e) => { setStudentId(e.target.value); setLastPaymentId(null); }} className={`w-full ${inputCls} mb-4`}>
        <option value="">Select student</option>
        {filteredStudents.map((s) => <option key={s.id} value={s.id}>{s.name} — {s.className}</option>)}
      </select>

      {selectedStudent && (
        <>
          <div className="grid grid-cols-3 gap-3 mb-4">
            <StatCard label="Total Charged" value={`₦${totals.charged.toLocaleString()}`} />
            <StatCard label="Total Paid" value={`₦${totals.paid.toLocaleString()}`} />
            <StatCard label="Balance" value={`₦${Math.max(totals.balance, 0).toLocaleString()}`} sub={totals.balance <= 0 ? "Fully paid" : "Outstanding"} />
          </div>

          <div className="grid sm:grid-cols-2 gap-4 mb-4">
            <div className="bg-white border border-[#EFE9DA] rounded-lg p-4">
              <p className="text-sm font-medium mb-2">Issue a term bill</p>
              <select value={issueTerm} onChange={(e) => setIssueTerm(e.target.value)} className={`w-full ${inputCls} mb-2`}>
                {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
              </select>
              {structure ? (
                <>
                  <p className="text-xs text-[#6E8F80] mb-1">{structure.items.length} item{structure.items.length === 1 ? "" : "s"} · Total ₦{structureTotal.toLocaleString()}</p>
                  <button disabled={alreadyIssued} onClick={issueBill} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all disabled:opacity-50">
                    {alreadyIssued ? "Already issued" : "Issue bill to ledger"}
                  </button>
                </>
              ) : (
                <p className="text-xs text-[#6E8F80]">No fee structure set for {selectedStudent.className} — {issueTerm} yet. Set one under Fee Structure first.</p>
              )}
            </div>
            <div className="bg-white border border-[#EFE9DA] rounded-lg p-4">
              <p className="text-sm font-medium mb-2">Record a payment</p>
              <div className="grid grid-cols-2 gap-2 mb-2">
                <input type="number" min="0" placeholder="Amount (₦)" value={payAmount} onChange={(e) => setPayAmount(e.target.value)} className={inputCls} />
                <input type="date" value={payDate} onChange={(e) => setPayDate(e.target.value)} className={inputCls} />
              </div>
              <input placeholder="Note (e.g. Bank transfer, cash)" value={payNote} onChange={(e) => setPayNote(e.target.value)} className={`w-full ${inputCls} mb-2`} />
              <button onClick={recordPayment} className="w-full bg-[#0B4F3C] text-white font-medium text-sm rounded-md py-2 hover:bg-[#136B50] transition-colors">Record payment</button>
            </div>
          </div>

          {lastPaymentId && entries.some((e) => e.id === lastPaymentId) && onOpenReceipt && (
            <div className="bg-[#0B4F3C]/5 border border-[#0B4F3C]/30 rounded-lg p-3 mb-4 flex items-center justify-between gap-3">
              <span className="text-sm text-[#0B4F3C]">Payment recorded.</span>
              <button onClick={() => onOpenReceipt(studentId, lastPaymentId)} className="flex items-center gap-1.5 bg-[#0B4F3C] text-white text-xs font-medium px-3 py-1.5 rounded-full">
                <Printer size={12} /> Print receipt
              </button>
            </div>
          )}
          {entries.length === 0 ? <EmptyState text="No ledger entries yet for this student." /> : (
            <div className="bg-white border border-[#EFE9DA] rounded-lg overflow-hidden">
              <table className="w-full text-sm">
                <thead><tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                  <th className="text-left px-3 py-2">Date</th><th className="text-left px-3 py-2">Description</th>
                  <th className="text-right px-3 py-2">Charge</th><th className="text-right px-3 py-2">Payment</th><th className="px-3 py-2"></th>
                </tr></thead>
                <tbody>
                  {entries.map((e) => (
                    <tr key={e.id} className="border-t border-[#EFE9DA]">
                      <td className="px-3 py-2 text-[#6E8F80] whitespace-nowrap">{e.date}</td>
                      <td className="px-3 py-2">{e.description}</td>
                      <td className="px-3 py-2 text-right">{e.type === "charge" ? `₦${Number(e.amount).toLocaleString()}` : ""}</td>
                      <td className="px-3 py-2 text-right text-[#0B4F3C]">{e.type === "payment" ? `₦${Number(e.amount).toLocaleString()}` : ""}</td>
                      <td className="px-3 py-2 text-right whitespace-nowrap">
                        {e.type === "payment" && onOpenReceipt && <button onClick={() => onOpenReceipt(studentId, e.id)} title="Print receipt" className="text-[#0B4F3C] hover:text-[#136B50] mr-3"><Printer size={13} /></button>}
                        <button onClick={() => removeEntry(e.id)} className="text-[#B0532B] hover:text-[#8a3f21]"><Trash2 size={13} /></button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </>
      )}
    </Section>
  );
}

function ReportCardsPanel({ students, onOpenReportCard, onOpenBill }) {
  const [studentId, setStudentId] = useState("");
  const [term, setTerm] = useState(TERMS[0]);
  return (
    <Section title="Report Cards & Bills">
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 max-w-sm space-y-3">
        <select value={studentId} onChange={(e) => setStudentId(e.target.value)} className={`w-full ${inputCls}`}>
          <option value="">Select student</option>
          {students.map((s) => <option key={s.id} value={s.id}>{s.name} — {s.className}</option>)}
        </select>
        <select value={term} onChange={(e) => setTerm(e.target.value)} className={`w-full ${inputCls}`}>
          {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
        </select>
        <button
          disabled={!studentId}
          onClick={() => onOpenReportCard(studentId, term)}
          className="w-full flex items-center justify-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2.5 hover:bg-[#136B50] transition-colors disabled:opacity-50">
          <Printer size={14} /> Generate report card
        </button>
        <button
          disabled={!studentId}
          onClick={() => onOpenBill(studentId, term)}
          className="w-full flex items-center justify-center gap-2 bg-[#C9A227] text-[#0B4F3C] font-medium rounded-md py-2.5 hover:brightness-95 transition-all disabled:opacity-50">
          <Printer size={14} /> Generate school bill
        </button>
      </div>
    </Section>
  );
}

function BroadsheetFormPanel({ onOpenBroadsheet }) {
  const [className, setClassName] = useState(CLASSES[0]);
  const [department, setDepartment] = useState("");
  const [term, setTerm] = useState(TERMS[0]);
  const isSS = CLASS_GROUP[className] === "ss";

  return (
    <Section title="Broadsheet">
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 max-w-sm space-y-3">
        <select value={className} onChange={(e) => { setClassName(e.target.value); setDepartment(""); }} className={`w-full ${inputCls}`}>
          {CLASSES.map((c) => <option key={c} value={c}>{c}</option>)}
        </select>
        {isSS && (
          <select value={department} onChange={(e) => setDepartment(e.target.value)} className={`w-full ${inputCls}`}>
            <option value="">Select department</option>
            {DEPARTMENTS.map((d) => <option key={d} value={d}>{d}</option>)}
          </select>
        )}
        <select value={term} onChange={(e) => setTerm(e.target.value)} className={`w-full ${inputCls}`}>
          {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
        </select>
        <button
          disabled={isSS && !department}
          onClick={() => onOpenBroadsheet(className, department, term)}
          className="w-full flex items-center justify-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2.5 hover:bg-[#136B50] transition-colors disabled:opacity-50">
          <Printer size={14} /> Generate broadsheet
        </button>
        {isSS && <p className="text-[11px] text-[#6E8F80]">SS classes are split by department since subjects differ per department.</p>}
      </div>
    </Section>
  );
}

function PromotionPanel({ students, setStudents, alumni, setAlumni, results, exams, examAttempts }) {
  const [className, setClassName] = useState(CLASSES[0]);
  const [department, setDepartment] = useState("");
  const [passMark, setPassMark] = useState(40);
  const [selected, setSelected] = useState({});
  const [rowDept, setRowDept] = useState({});
  const [resultMsg, setResultMsg] = useState("");
  const [gradYear, setGradYear] = useState(String(new Date().getFullYear()));

  const isSS = CLASS_GROUP[className] === "ss";
  const nextClass = NEXT_CLASS[className];
  const needsDeptChoice = nextClass === "SS1";

  const classStudents = students.filter((s) => s.className === className && (isSS && department ? s.department === department : true));
  const rows = classStudents.map((s) => {
    const subjects = subjectsForStudent(s);
    const avg = (subjects.length && !isCommentClass(s.className)) ? annualAverage(s.id, subjects, results, exams, examAttempts) : null;
    const passed = avg !== null ? avg >= Number(passMark) : null;
    return { student: s, average: avg, passed };
  });

  useEffect(() => {
    const defaults = {};
    rows.forEach((r) => { defaults[r.student.id] = r.passed !== false; });
    setSelected(defaults);
    setRowDept({});
    setResultMsg("");
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [className, department]);

  const toggle = (id) => setSelected((s) => ({ ...s, [id]: !s[id] }));

  const doPromote = () => {
    if (!nextClass) return;
    let count = 0, skippedNoDept = 0;
    const classStudentIds = new Set(classStudents.map((s) => s.id));
    const updated = students.map((s) => {
      if (!classStudentIds.has(s.id) || !selected[s.id]) return s;
      if (needsDeptChoice && !rowDept[s.id]) { skippedNoDept++; return s; }
      count++;
      const patch = { className: nextClass };
      if (needsDeptChoice) patch.department = rowDept[s.id];
      return { ...s, ...patch };
    });
    setStudents(updated);
    let alumniAdded = 0;
    if (nextClass === "Graduated" && setAlumni) {
      const have = new Set((alumni || []).map((a) => a.fromStudentId).filter(Boolean));
      const fresh = classStudents.filter((s) => selected[s.id] && !have.has(s.id)).map((s) => ({
        id: uid(), fromStudentId: s.id, name: s.name, admissionNo: s.admissionNo || "", gradYear: String(gradYear),
        department: s.department || "", phone: "", email: "", address: "", nowDoing: "", notes: "",
        parentName: s.parentName || "", parentPhone: s.parentPhone || "",
      }));
      if (fresh.length) setAlumni([...(alumni || []), ...fresh]);
      alumniAdded = fresh.length;
    }
    setResultMsg(`Promoted ${count} student${count === 1 ? "" : "s"} to ${nextClass}.${skippedNoDept > 0 ? ` ${skippedNoDept} skipped — department not selected.` : ""}${alumniAdded > 0 ? ` ${alumniAdded} added to the Alumni list (Class of ${gradYear}).` : ""}`);
  };

  return (
    <Section title="End of Year Promotion">
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 grid sm:grid-cols-3 gap-3">
        <select value={className} onChange={(e) => { setClassName(e.target.value); setDepartment(""); }} className={inputCls}>
          {CLASSES.map((c) => <option key={c} value={c}>{c}</option>)}
        </select>
        {isSS && (
          <select value={department} onChange={(e) => setDepartment(e.target.value)} className={inputCls}>
            <option value="">All departments</option>
            {DEPARTMENTS.map((d) => <option key={d} value={d}>{d}</option>)}
          </select>
        )}
        {nextClass === "Graduated" && (
          <div className="flex items-center gap-2">
            <label className="text-xs text-[#6E8F80] whitespace-nowrap">Graduation year</label>
            <input type="number" min="1990" max="2100" value={gradYear} onChange={(e) => setGradYear(e.target.value)} className={`w-24 ${inputCls}`} />
          </div>
        )}
        <div className="flex items-center gap-2">
          <label className="text-xs text-[#6E8F80] whitespace-nowrap">Pass mark</label>
          <input type="number" min="0" max="100" value={passMark} onChange={(e) => setPassMark(e.target.value)} className={`w-20 ${inputCls}`} />
        </div>
      </div>

      <p className="text-xs text-[#6E8F80] mb-3">
        {nextClass === "Graduated"
          ? "Students in this class will be marked as Graduated rather than moved to a new class."
          : needsDeptChoice
          ? "Promoting to SS1 requires choosing a department for each student."
          : `Promoting from ${className} to ${nextClass}.`}
        {" "}Annual average is calculated across all three terms — you can override any checkbox manually.
      </p>

      {classStudents.length === 0 ? <EmptyState text="No students found for this class." /> : (
        <>
          <div className="bg-white border border-[#EFE9DA] rounded-lg overflow-hidden mb-4">
            <table className="w-full text-sm">
              <thead>
                <tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                  <th className="px-3 py-2 text-left">Promote</th>
                  <th className="px-3 py-2 text-left">Student</th>
                  <th className="px-3 py-2 text-left">Annual Avg</th>
                  <th className="px-3 py-2 text-left">Status</th>
                  {needsDeptChoice && <th className="px-3 py-2 text-left">New Department</th>}
                </tr>
              </thead>
              <tbody>
                {rows.map(({ student, average, passed }) => (
                  <tr key={student.id} className="border-t border-[#EFE9DA]">
                    <td className="px-3 py-2"><input type="checkbox" checked={!!selected[student.id]} onChange={() => toggle(student.id)} className="accent-[#0B4F3C]" /></td>
                    <td className="px-3 py-2">{student.name}</td>
                    <td className="px-3 py-2">{average === null ? "No data" : `${Math.round(average * 10) / 10}/100`}</td>
                    <td className="px-3 py-2">
                      {passed === null
                        ? <span className="text-xs text-[#6E8F80] bg-[#6E8F80]/10 px-2 py-0.5 rounded-full">No data</span>
                        : passed
                        ? <span className="text-xs text-[#0B4F3C] bg-[#0B4F3C]/10 px-2 py-0.5 rounded-full">Pass</span>
                        : <span className="text-xs text-[#B0532B] bg-[#B0532B]/10 px-2 py-0.5 rounded-full">Fail</span>}
                    </td>
                    {needsDeptChoice && (
                      <td className="px-3 py-2">
                        <select value={rowDept[student.id] || ""} onChange={(e) => setRowDept((rd) => ({ ...rd, [student.id]: e.target.value }))} className="text-xs border border-[#EFE9DA] rounded-md px-2 py-1 bg-white focus:outline-none focus:border-[#C9A227]">
                          <option value="">Select</option>
                          {DEPARTMENTS.map((d) => <option key={d} value={d}>{d}</option>)}
                        </select>
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <button onClick={doPromote} className="flex items-center gap-2 bg-[#C9A227] text-[#0B4F3C] font-medium text-sm px-4 py-2.5 rounded-md hover:brightness-95 transition-all">
            <ChevronRight size={14} /> Promote selected students
          </button>
          {resultMsg && <p className="text-xs text-[#0B4F3C] mt-3 bg-[#0B4F3C]/5 rounded-md px-3 py-2">{resultMsg}</p>}
        </>
      )}
    </Section>
  );
}

function IdCardsPanel({ students, teachers, onOpenIdCards }) {
  const [type, setType] = useState("student");
  const [className, setClassName] = useState("");
  const [selected, setSelected] = useState({});

  const pool = type === "student"
    ? students.filter((s) => !className || s.className === className)
    : teachers;

  const toggle = (id) => setSelected((s) => ({ ...s, [id]: !s[id] }));
  const selectAll = () => { const all = {}; pool.forEach((p) => { all[p.id] = true; }); setSelected(all); };
  const selectNone = () => setSelected({});
  const selectedIds = Object.keys(selected).filter((id) => selected[id]);

  return (
    <Section title="ID Cards">
      <div className="flex gap-1 mb-4 bg-[#EFE9DA] p-1 rounded-lg w-fit">
        {[{ key: "student", label: "Students" }, { key: "teacher", label: "Teachers" }].map((t) => (
          <button key={t.key} onClick={() => { setType(t.key); setSelected({}); }} className={`px-4 py-2 text-sm rounded-md transition-colors ${type === t.key ? "bg-[#0B4F3C] text-[#FBF8F1]" : "text-[#6E8F80]"}`}>{t.label}</button>
        ))}
      </div>

      {type === "student" && (
        <select value={className} onChange={(e) => { setClassName(e.target.value); setSelected({}); }} className={`${inputCls} mb-3`}>
          <option value="">All classes</option>
          {CLASSES.map((c) => <option key={c} value={c}>{c}</option>)}
        </select>
      )}

      {pool.length === 0 ? <EmptyState text={`No ${type === "student" ? "students" : "teachers"} found.`} /> : (
        <>
          <div className="flex items-center justify-between mb-2">
            <p className="text-xs text-[#6E8F80]">{selectedIds.length} of {pool.length} selected</p>
            <div className="flex gap-3">
              <button onClick={selectAll} className="text-xs text-[#0B4F3C] hover:underline">Select all</button>
              <button onClick={selectNone} className="text-xs text-[#6E8F80] hover:underline">Clear</button>
            </div>
          </div>
          <div className="bg-white border border-[#EFE9DA] rounded-lg divide-y divide-[#EFE9DA] max-h-80 overflow-y-auto mb-4">
            {pool.map((p) => (
              <label key={p.id} className="flex items-center gap-2 px-4 py-2.5 text-sm cursor-pointer">
                <input type="checkbox" checked={!!selected[p.id]} onChange={() => toggle(p.id)} className="accent-[#0B4F3C]" />
                <span className="flex-1">{p.name}</span>
                <span className="text-xs text-[#6E8F80]">{type === "student" ? `${p.className}${p.department ? ` · ${p.department}` : ""}` : (p.subjects || []).slice(0, 2).join(", ")}</span>
              </label>
            ))}
          </div>
          <button disabled={selectedIds.length === 0} onClick={() => onOpenIdCards(type, selectedIds)} className="flex items-center gap-2 bg-[#C9A227] text-[#0B4F3C] font-medium text-sm px-4 py-2.5 rounded-md hover:brightness-95 transition-all disabled:opacity-50">
            <CreditCard size={14} /> Generate {selectedIds.length} ID card{selectedIds.length === 1 ? "" : "s"}
          </button>
        </>
      )}
    </Section>
  );
}

// ---------- Backup / export of all school records ----------
const BACKUP_KEYS = ["staffRecords", "inventory", "students", "teachers", "attendance", "results", "exams", "examAttempts", "theoryExams", "questionBank", "feeStructures", "feeLedger", "fees", "notes", "liveClasses", "newsPosts", "galleryPhotos", "staffMembers", "busRoutes", "alumni", "hostels", "schoolSettings"];
const BACKUP_HIDE_IN_EXCEL = ["pinHash", "pin", "passwordHash", "hash"];

function BackupPanel() {
  const [busy, setBusy] = useState("");
  const [msg, setMsg] = useState("");

  // Reads every record fresh from the database (not from the screen) so the backup is the real saved copy.
  const readAll = async () => {
    const data = {};
    for (const key of BACKUP_KEYS) {
      try { data[key] = await getItem(key); } catch { data[key] = null; }
    }
    return data;
  };
  // Replace big embedded images (data: URLs) so files stay small; normal photo links are kept.
  const stripImages = (v) => {
    if (typeof v === "string") return v.startsWith("data:") ? "[embedded image omitted]" : v;
    if (Array.isArray(v)) return v.map(stripImages);
    if (v && typeof v === "object") { const o = {}; for (const k of Object.keys(v)) o[k] = stripImages(v[k]); return o; }
    return v;
  };
  const stamp = () => new Date().toISOString().slice(0, 10);

  const downloadJson = async () => {
    setBusy("json"); setMsg("");
    try {
      const data = stripImages(await readAll());
      const blob = new Blob([JSON.stringify({ exportedAt: new Date().toISOString(), data }, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = `SNA_full_backup_${stamp()}.json`;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      setMsg("Full backup downloaded. Keep it somewhere safe (Google Drive, email to yourself).");
    } catch (e) { setMsg("Backup failed: " + (e?.message || "try again")); }
    setBusy("");
  };

  const downloadExcel = async () => {
    setBusy("xlsx"); setMsg("");
    try {
      const data = stripImages(await readAll());
      const studentById = {};
      (data.students || []).forEach((st) => { studentById[st.id] = st; });
      const flat = (row) => {
        const out = {};
        for (const k of Object.keys(row || {})) {
          if (BACKUP_HIDE_IN_EXCEL.includes(k)) continue;
          const v = row[k];
          if (v && typeof v === "object") out[k] = JSON.stringify(v).slice(0, 30000);
          else out[k] = v;
        }
        return out;
      };
      const wb = XLSX.utils.book_new();
      for (const key of BACKUP_KEYS) {
        const v = data[key];
        if (v === null || v === undefined) continue;
        let rows = Array.isArray(v) ? v : [v];
        if (rows.length === 0) continue;
        rows = rows.map((r) => {
          const base = (r && typeof r === "object") ? flat(r) : { value: r };
          if (r && r.studentId && studentById[r.studentId]) {
            const st = studentById[r.studentId];
            return { studentName: st.name, className: st.className, ...base };
          }
          return base;
        });
        const ws = XLSX.utils.json_to_sheet(rows);
        XLSX.utils.book_append_sheet(wb, ws, key.slice(0, 31));
      }
      XLSX.writeFile(wb, `SNA_all_records_${stamp()}.xlsx`);
      setMsg("Excel file downloaded: one sheet for each kind of record (PINs are left out).");
    } catch (e) { setMsg("Export failed: " + (e?.message || "try again")); }
    setBusy("");
  };

  return (
    <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 max-w-sm space-y-2 mt-4">
      <p className="text-sm font-medium text-[#1D2B26] mb-1">Back up all records</p>
      <p className="text-xs text-[#6E8F80]">Downloads a copy of students, staff, results, CBT scores, attendance, fees and the rest, read straight from the database. Do this at the end of every term and keep the files safe.</p>
      <button onClick={downloadExcel} disabled={!!busy} className="w-full flex items-center justify-center gap-1.5 bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2 hover:bg-[#136B50] transition-colors disabled:opacity-60">
        <Download size={14} /> {busy === "xlsx" ? "Preparing…" : "Download Excel (readable)"}
      </button>
      <button onClick={downloadJson} disabled={!!busy} className="w-full flex items-center justify-center gap-1.5 border border-[#0B4F3C] text-[#0B4F3C] text-sm font-medium rounded-md py-2 hover:bg-[#0B4F3C]/5 transition-colors disabled:opacity-60">
        <Download size={14} /> {busy === "json" ? "Preparing…" : "Download full backup (JSON)"}
      </button>
      {msg && <p className={`text-xs ${msg.includes("failed") ? "text-[#B0532B]" : "text-[#0B4F3C]"}`}>{msg}</p>}
    </div>
  );
}

function SettingsPanel({ adminAuth, setAdminAuth, schoolSettings, setSchoolSettings }) {
  const [current, setCurrent] = useState("");
  const [next, setNext] = useState("");
  const [confirm, setConfirm] = useState("");
  const [msg, setMsg] = useState("");
  const [ss, setSs] = useState(schoolSettings);
  const [ssMsg, setSsMsg] = useState("");
  const [sigClass, setSigClass] = useState(CLASSES[0]);
  const ctOf = (c) => (ss.classTeachers || {})[c] || { name: "", signature: "" };
  const setCt = (c, patch) => setSs({ ...ss, classTeachers: { ...(ss.classTeachers || {}), [c]: { ...ctOf(c), ...patch } } });

  const change = async () => {
    setMsg("");
    const currentHash = await hashCode(current);
    if (currentHash !== adminAuth.hash) return setMsg("Current password is incorrect.");
    if (next.length < 4) return setMsg("New password should be at least 4 characters.");
    if (next !== confirm) return setMsg("New passwords don't match.");
    const hash = await hashCode(next);
    setAdminAuth({ hash });
    setCurrent(""); setNext(""); setConfirm("");
    setMsg("Password updated.");
  };

  const saveSchoolSettings = () => {
    setSchoolSettings(ss);
    setSsMsg("Saved.");
    setTimeout(() => setSsMsg(""), 2000);
  };

  return (
    <Section title="Settings">
      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 max-w-sm space-y-2 mb-4">
        <p className="text-sm font-medium text-[#1D2B26]">School name</p>
        <input placeholder="Type the school's name" value={ss.schoolName ?? SCHOOL.name} onChange={(e) => setSs({ ...ss, schoolName: e.target.value })} className={`w-full ${inputCls}`} />
        <label className="flex items-center gap-2 text-sm"><input type="checkbox" checked={ss.showBismillah ?? SCHOOL.bismillah} onChange={(e) => setSs({ ...ss, showBismillah: e.target.checked })} /> Show Bismillah</label>
        <button onClick={saveSchoolSettings} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2">Save school name</button>
        {ssMsg && <p className="text-xs text-[#0B4F3C]">{ssMsg}</p>}
      </div>

      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 max-w-sm space-y-3 mb-4">
        <p className="text-sm font-medium text-[#1D2B26] mb-1">ID Card &amp; School Details</p>
        <p className="text-xs text-[#6E8F80]">Used on the back of ID cards and other official documents.</p>
        <input placeholder="Director of Studies — full name" value={ss.directorName} onChange={(e) => setSs({ ...ss, directorName: e.target.value })} className={`w-full ${inputCls}`} />
        <input placeholder="Title (e.g. Director of Studies)" value={ss.directorTitle} onChange={(e) => setSs({ ...ss, directorTitle: e.target.value })} className={`w-full ${inputCls}`} />
        <div>
          <p className="text-xs text-[#6E8F80] mb-1">Director's signature</p>
          <PhotoUpload value={ss.directorSignature} onChange={(v) => setSs({ ...ss, directorSignature: v })} label="Signature" shape="square" maxSize={220} />
        </div>
        <input placeholder="School phone" value={ss.phone} onChange={(e) => setSs({ ...ss, phone: e.target.value })} className={`w-full ${inputCls}`} />
        <input placeholder="School address" value={ss.address} onChange={(e) => setSs({ ...ss, address: e.target.value })} className={`w-full ${inputCls}`} />
        <textarea placeholder="Short statement about the school (shown on the ID card back)" value={ss.statement} onChange={(e) => setSs({ ...ss, statement: e.target.value })} rows={3} className={`w-full ${inputCls}`} />
        {ssMsg && <p className="text-xs text-[#0B4F3C]">{ssMsg}</p>}
        <button onClick={saveSchoolSettings} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all">Save school details</button>
      </div>

      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 max-w-sm space-y-3 mb-4">
        <p className="text-sm font-medium text-[#1D2B26] mb-1">Signatures on report sheets &amp; fee statements</p>
        <p className="text-xs text-[#6E8F80]">Upload a clear photo of each signature on plain white paper. It prints automatically above the signature line. The Parent/Guardian line stays blank for parents to sign by hand.</p>
        <input placeholder="Principal — full name" value={ss.principalName || ""} onChange={(e) => setSs({ ...ss, principalName: e.target.value })} className={`w-full ${inputCls}`} />
        <div>
          <p className="text-xs text-[#6E8F80] mb-1">Principal's signature</p>
          <PhotoUpload value={ss.principalSignature || ""} onChange={(v) => setSs({ ...ss, principalSignature: v })} label="Signature" shape="square" maxSize={220} />
        </div>
        <input placeholder="Bursar — full name" value={ss.bursarName || ""} onChange={(e) => setSs({ ...ss, bursarName: e.target.value })} className={`w-full ${inputCls}`} />
        <div>
          <p className="text-xs text-[#6E8F80] mb-1">Bursar's signature</p>
          <PhotoUpload value={ss.bursarSignature || ""} onChange={(v) => setSs({ ...ss, bursarSignature: v })} label="Signature" shape="square" maxSize={220} />
        </div>
        <div>
          <p className="text-xs text-[#6E8F80] mb-1">Class teacher's signature: choose the class, then fill in the name and signature</p>
          <select value={sigClass} onChange={(e) => setSigClass(e.target.value)} className={`w-full ${inputCls}`}>
            {CLASSES.map((c) => <option key={c} value={c}>{c}</option>)}
          </select>
        </div>
        <input placeholder={`Class teacher of ${sigClass} — full name`} value={ctOf(sigClass).name} onChange={(e) => setCt(sigClass, { name: e.target.value })} className={`w-full ${inputCls}`} />
        <PhotoUpload key={sigClass} value={ctOf(sigClass).signature} onChange={(v) => setCt(sigClass, { signature: v })} label="Signature" shape="square" maxSize={220} />
        {ssMsg && <p className="text-xs text-[#0B4F3C]">{ssMsg}</p>}
        <button onClick={saveSchoolSettings} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2 hover:brightness-95 transition-all">Save signatures</button>
      </div>

      <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 max-w-sm space-y-2">
        <p className="text-sm font-medium text-[#1D2B26] mb-1">Change admin password</p>
        <input type="password" placeholder="Current password" value={current} onChange={(e) => setCurrent(e.target.value)} className={`w-full ${inputCls}`} />
        <input type="password" placeholder="New password" value={next} onChange={(e) => setNext(e.target.value)} className={`w-full ${inputCls}`} />
        <input type="password" placeholder="Confirm new password" value={confirm} onChange={(e) => setConfirm(e.target.value)} className={`w-full ${inputCls}`} />
        {msg && <p className={`text-xs ${msg.includes("updated") ? "text-[#0B4F3C]" : "text-[#B0532B]"}`}>{msg}</p>}
        <button onClick={change} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2 hover:bg-[#136B50] transition-colors">Update password</button>
      </div>

      <BackupPanel />
    </Section>
  );
                                 }
// ================= TEACHER =================
function TeacherView({ teacher, students, attendance, setAttendance, results, setResults, exams, setExams, patchExam, examAttempts, theoryExams, setTheoryExams, questionBank, setQuestionBank, notes, setNotes, liveClasses, setLiveClasses }) {
  const [tab, setTab] = useState("attendance");
  const [className, setClassName] = useState(teacher?.classes?.[0] || "");
  const classStudents = students.filter((s) => s.className === className);
const hasSecondary = (teacher?.classes || []).some(isCbtClass);
  if (!teacher) return <div className="max-w-md mx-auto px-4 py-10"><EmptyState text="Your account could not be found. Contact admin." /></div>;
  if (!teacher.classes || teacher.classes.length === 0) return <div className="max-w-md mx-auto px-4 py-10"><EmptyState text="No classes have been assigned to you yet. Ask admin to update your access." /></div>;

  return (
    <div className="max-w-4xl mx-auto px-4 py-5">
      <div className="text-sm text-[#6E8F80] mb-4">Welcome, <span className="text-[#0B4F3C] font-medium">{teacher.name}</span></div>
      <div className="flex gap-1 mb-4 bg-[#EFE9DA] p-1 rounded-lg w-fit overflow-x-auto max-w-full">
        {[{ key: "attendance", label: "Attendance" }, { key: "results", label: "Results" }, { key: "cbt", label: "CBT Exams" }, { key: "theory", label: "Theory Marking" }, { key: "notes", label: "E-Notes" }, { key: "live", label: "Live Classes" }] .filter((t) => hasSecondary || (t.key !== "cbt" && t.key !== "theory")).map((t) => (
          <button key={t.key} onClick={() => setTab(t.key)} className={`px-4 py-2 text-sm rounded-md whitespace-nowrap transition-colors ${tab === t.key ? "bg-[#0B4F3C] text-[#FBF8F1]" : "text-[#6E8F80]"}`}>{t.label}</button>
        ))}
      </div>
      {tab === "cbt" ? (
        <CbtExamsTab teacher={teacher} students={students} exams={exams} setExams={setExams} patchExam={patchExam} examAttempts={examAttempts} questionBank={questionBank} setQuestionBank={setQuestionBank} />
      ) : tab === "theory" ? (
        <TheoryMarkingTab teacher={teacher} students={students} results={results} setResults={setResults} theoryExams={theoryExams} setTheoryExams={setTheoryExams} questionBank={questionBank} setQuestionBank={setQuestionBank} />
      ) : tab === "notes" ? (
        <TeacherNotesTab teacher={teacher} notes={notes} setNotes={setNotes} />
      ) : tab === "live" ? (
        <TeacherLiveClassesTab teacher={teacher} liveClasses={liveClasses} setLiveClasses={setLiveClasses} />
      ) : (
        <>
          <div className="mb-4">
            <label className="text-xs text-[#6E8F80] block mb-1">Class</label>
            <select value={className} onChange={(e) => setClassName(e.target.value)} className={inputCls}>
              {teacher.classes.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
          </div>
          {classStudents.length === 0 ? <EmptyState text={`No students recorded in ${className} yet. Ask admin to add them.`} />
            : tab === "attendance" ? <AttendanceTab students={classStudents} attendance={attendance} setAttendance={setAttendance} />
            : <ResultsTab students={classStudents} results={results} setResults={setResults} subjects={teacher.subjects} exams={exams} examAttempts={examAttempts} patchExam={patchExam} />}
        </>
      )}
    </div>
  );
}

function AttendanceTab({ students, attendance, setAttendance }) {
  const [date, setDate] = useState(new Date().toISOString().slice(0, 10));
  const getStatus = (studentId) => attendance.find((a) => a.studentId === studentId && a.date === date)?.status;
  const setStatus = (studentId, status) => {
    const existing = attendance.find((a) => a.studentId === studentId && a.date === date);
    if (existing) setAttendance(attendance.map((a) => a.id === existing.id ? { ...a, status } : a));
    else setAttendance([...attendance, { id: uid(), studentId, date, status }]);
  };
  return (
    <Section title="Mark attendance">
      <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className={`${inputCls} mb-4`} />
      <div className="bg-white border border-[#EFE9DA] rounded-lg divide-y divide-[#EFE9DA]">
        {students.map((s) => {
          const status = getStatus(s.id);
          return (
            <div key={s.id} className="flex items-center justify-between px-4 py-3">
              <span className="text-sm">{s.name}</span>
              <div className="flex gap-1.5">
                {["Present", "Absent", "Late"].map((opt) => (
                  <button key={opt} onClick={() => setStatus(s.id, opt)}
                    className={`text-xs px-2.5 py-1 rounded-full border transition-colors ${status === opt
                      ? opt === "Present" ? "bg-[#0B4F3C] text-white border-[#0B4F3C]" : opt === "Absent" ? "bg-[#B0532B] text-white border-[#B0532B]" : "bg-[#C9A227] text-[#0B4F3C] border-[#C9A227]"
                      : "border-[#EFE9DA] text-[#6E8F80]"}`}>{opt}</button>
                ))}
              </div>
            </div>
          );
        })}
      </div>
    </Section>
  );
}

function CommentRow({ name, value, onSave }) {
  const [text, setText] = useState(value);
  const [saved, setSaved] = useState(false);
  const commit = () => {
    if (text.trim() === (value || "").trim()) return;
    onSave(text.trim());
    setSaved(true);
    setTimeout(() => setSaved(false), 2000);
  };
  return (
    <div className="px-4 py-3">
      <div className="flex items-center justify-between mb-1.5">
        <span className="text-sm font-medium">{name}</span>
        {saved && <span className="text-[10px] text-[#0B4F3C]">Saved</span>}
      </div>
      <textarea rows={2} value={text} onChange={(e) => setText(e.target.value)} onBlur={commit} placeholder="e.g. She is able to count from 1-10 and write number 1."
        className="w-full border border-[#EFE9DA] rounded-md px-2.5 py-2 text-sm focus:outline-none focus:border-[#C9A227]" />
    </div>
  );
}

function ResultsTab({ students, results, setResults, subjects, exams, examAttempts, patchExam }) {
  const [subject, setSubject] = useState(subjects?.[0] || ALL_SUBJECTS[0]);
  const [term, setTerm] = useState(TERMS[0]);
  const [cbtOpen, setCbtOpen] = useState(null);
  // The CBT attempts that make up one student's CBT score for the chosen subject and term.
  const attemptsOf = (studentId) => {
    const ids = exams.filter((e) => normKey(e.subject) === normKey(subject) && normKey(e.term) === normKey(term)).map((e) => e.id);
    return examAttempts.filter((a) => a.studentId === studentId && ids.includes(a.examId));
  };
  const getResult = (studentId) => results.find((r) => r.studentId === studentId && r.subject === subject && r.term === term);
  const updateResult = (studentId, patch) => {
    const cls = students.find((s) => s.id === studentId)?.className;
    for (const [key, max, label] of [["ca", 40, "C.A"], ["theory", theoryMaxFor(cls), "Paper/Theory"]]) {
      const v = patch[key];
      if (v !== undefined && v !== "" && (Number(v) < 0 || Number(v) > max)) { window.alert(`${label} score must be between 0 and ${max}.`); return; }
    }
    if (resultSaver.fn) { resultSaver.fn(studentId, subject, term, patch); return; }
    const existing = getResult(studentId);
    if (existing) setResults(results.map((r) => r.id === existing.id ? { ...r, ...patch } : r));
    else setResults([...results, { id: uid(), studentId, subject, term, ca: "", theory: "", ...patch }]);
  };
  if (!subjects || subjects.length === 0) return <EmptyState text="No subjects assigned to you yet. Ask admin to update your access." />;
  const eligibleStudents = students.filter((s) => subjectsForStudent(s).includes(subject));
  if (eligibleStudents.length > 0 && isCommentClass(eligibleStudents[0].className)) {
    return (
      <Section title="Enter comments">
        <div className="grid sm:grid-cols-2 gap-3 mb-2">
          <select value={subject} onChange={(e) => setSubject(e.target.value)} className={inputCls}>{subjects.map((s) => <option key={s} value={s}>{s}</option>)}</select>
          <select value={term} onChange={(e) => setTerm(e.target.value)} className={inputCls}>{TERMS.map((t) => <option key={t} value={t}>{t}</option>)}</select>
        </div>
        <p className="text-xs text-[#6E8F80] mb-3">This class is graded with comments, not scores. Write a short comment for each child. It saves automatically when you tap outside the box.</p>
        <div className="bg-white border border-[#EFE9DA] rounded-lg divide-y divide-[#EFE9DA]">
          {eligibleStudents.map((s) => (
            <CommentRow key={`${s.id}|${subject}|${term}`} name={s.name} value={getResult(s.id)?.comment || ""} onSave={(text) => updateResult(s.id, { comment: text })} />
          ))}
        </div>
      </Section>
    );
  }
  const classIsCbt = eligibleStudents.length > 0 ? isCbtClass(eligibleStudents[0].className) : true;
  // CBT exams whose scores exist but are saved under a different subject/term, so they cannot reach this table.
  const wordKey = (x) => String(x || "").toLowerCase().replace(/[^a-z0-9]/g, "");
  const thisClass = students[0]?.className;
  const sameSubjTerm = (e) => normKey(e.subject) === normKey(subject) && normKey(e.term) === normKey(term);
  const mismatched = classIsCbt ? exams.filter((e) => e.className === thisClass && !sameSubjTerm(e) && examAttempts.some((a) => a.examId === e.id)) : [];
  const titleMatches = mismatched.filter((e) => wordKey(subject) && wordKey(e.title).includes(wordKey(subject)));
  const anyLinked = exams.some((e) => e.className === thisClass && sameSubjTerm(e));
  const unlinkedExams = titleMatches.length > 0 ? titleMatches : (anyLinked ? [] : mismatched);
  const theoryMax = eligibleStudents.length > 0 ? theoryMaxFor(eligibleStudents[0].className) : 40;
  return (
    <Section title="Enter results">
      <div className="grid sm:grid-cols-2 gap-3 mb-2">
        <select value={subject} onChange={(e) => setSubject(e.target.value)} className={inputCls}>{subjects.map((s) => <option key={s} value={s}>{s}</option>)}</select>
        <select value={term} onChange={(e) => setTerm(e.target.value)} className={inputCls}>{TERMS.map((t) => <option key={t} value={t}>{t}</option>)}</select>
      </div>
      <p className="text-xs text-[#6E8F80] mb-3">
        {classIsCbt
          ? `C.A (40) is entered manually · CBT (20) auto-fills from a matching exam if one exists · Paper-based (${theoryMax}) is entered manually.`
          : `This class does not sit CBT. C.A (40) is entered manually · Paper-based exam (${theoryMax}) is entered manually.`}
        {" "}Only students who take this subject (including electives) are listed.
      </p>
      {unlinkedExams.length > 0 && patchExam && (
        <div className="bg-[#FFF6E0] border border-[#C9A227] rounded-lg p-3 mb-3 text-xs space-y-2">
          <p className="font-medium text-[#8a6d00]">Some CBT scores are not reaching this table</p>
          {unlinkedExams.map((e) => (
            <div key={e.id} className="flex items-center justify-between gap-3">
              <span className="text-[#1D2B26]">"{e.title}" is saved as <b>{e.subject} · {e.term}</b>, not {subject} · {term}.</span>
              <button onClick={() => { if (window.confirm(`Link "${e.title}" to ${subject} · ${term}? Its CBT scores will then appear in this table.`)) patchExam(e.id, { subject, term }); }}
                className="bg-[#0B4F3C] text-white font-medium px-3 py-1.5 rounded-full whitespace-nowrap">Link to {subject}</button>
            </div>
          ))}
        </div>
      )}
      {eligibleStudents.length === 0 ? <EmptyState text="No students in this class take this subject." /> : (
      <div className="bg-white border border-[#EFE9DA] rounded-lg divide-y divide-[#EFE9DA]">
        <div className="hidden sm:flex items-center px-4 py-2 text-[10px] uppercase tracking-wide text-[#6E8F80] bg-[#F5F1E6]">
          <span className="flex-1">Student</span>
          <span className="w-16 text-center">C.A /40</span>
          {classIsCbt && <span className="w-16 text-center">CBT /20</span>}
          <span className="w-16 text-center">Paper /{theoryMax}</span>
          <span className="w-20 text-center">Total</span>
        </div>
        {eligibleStudents.map((s) => {
          const r = getResult(s.id);
          const cbt = classIsCbt ? getCbtScore(s.id, subject, term, exams, examAttempts) : 0;
          const total = resultTotal(r, cbt);
          return (
            <div key={s.id}>
            <div className="flex items-center gap-2 px-4 py-3">
              <span className="text-sm flex-1">{s.name}</span>
              <input type="number" min="0" max="40" placeholder="—" value={r?.ca ?? ""} onChange={(e) => updateResult(s.id, { ca: e.target.value })} className="w-16 border border-[#EFE9DA] rounded-md px-1.5 py-1.5 text-sm text-center focus:outline-none focus:border-[#C9A227]" />
              {classIsCbt && (
                <span className="w-16 text-center text-sm">
                  <span className={cbt === null ? "text-[#6E8F80] italic" : "font-medium"}>{cbt === null ? "no exam" : cbt}</span>
                  {cbt !== null && <button onClick={() => setCbtOpen(cbtOpen === s.id ? null : s.id)} className="block mx-auto text-[10px] text-[#B0532B] hover:underline">manage</button>}
                </span>
              )}
              <input type="number" min="0" max={theoryMax} placeholder="—" value={r?.theory ?? ""} onChange={(e) => updateResult(s.id, { theory: e.target.value })} className="w-16 border border-[#EFE9DA] rounded-md px-1.5 py-1.5 text-sm text-center focus:outline-none focus:border-[#C9A227]" />
              <span className="w-20 text-center text-sm font-medium text-[#0B4F3C]">{total}/100</span>
            </div>
            {cbtOpen === s.id && (
              <div className="px-4 pb-3 -mt-1">
                <div className="bg-[#F5F1E6] border border-[#EFE9DA] rounded-md p-2 text-xs space-y-1.5">
                  {attemptsOf(s.id).map((a) => {
                    const ex = exams.find((e) => e.id === a.examId);
                    return (
                      <div key={a.id} className="flex items-center justify-between gap-2">
                        <span>{ex ? ex.title : "Exam"}: <b>{a.score}</b>{a.violations ? ` · ${a.violations} warning${a.violations === 1 ? "" : "s"}` : ""}</span>
                        <button onClick={() => { if (window.confirm(`Delete ${s.name}'s CBT score of ${a.score} for "${ex ? ex.title : "this exam"}"? This cannot be undone, and the student can take the exam again if it is open.`)) { if (attemptDeleter.fn) attemptDeleter.fn(a.id); } }} className="text-[#B0532B] font-medium hover:underline">Delete</button>
                      </div>
                    );
                  })}
                  {attemptsOf(s.id).length === 0 && <span className="text-[#6E8F80]">No CBT score left for this subject.</span>}
                </div>
              </div>
            )}
            </div>
          );
        })}
      </div>
      )}
    </Section>
  );
}
// ---- Bulk MCQ upload helpers (CSV / Excel) ----
const MCQ_HEADERS = ["Question", "Option A", "Option B", "Option C", "Option D", "Correct Answer"];
const MCQ_SAMPLE_ROWS = [
  ["What is 5 + 3?", "6", "7", "8", "9", "C"],
  ["Which of these is a primary colour?", "Green", "Red", "Purple", "Orange", "B"],
];
const downloadMcqTemplate = (type) => {
  if (type === "xlsx") {
    const ws = XLSX.utils.aoa_to_sheet([MCQ_HEADERS, ...MCQ_SAMPLE_ROWS]);
    ws["!cols"] = [{ wch: 50 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 16 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Questions");
    XLSX.writeFile(wb, "cbt_questions_template.xlsx");
    return;
  }
  const esc = (v) => /[",\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v;
  const csv = [MCQ_HEADERS, ...MCQ_SAMPLE_ROWS].map((r) => r.map(esc).join(",")).join("\n") + "\n";
  const blob = new Blob([csv], { type: "text/csv" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = "cbt_questions_template.csv"; a.click();
  URL.revokeObjectURL(url);
};
const normHeader = (k) => String(k).toLowerCase().replace(/[^a-z0-9]/g, "");
const pickCell = (row, names) => {
  const key = Object.keys(row).find((k) => names.includes(normHeader(k)));
  return key === undefined ? "" : String(row[key]).trim();
};
const parseMcqRow = (row) => {
  const text = pickCell(row, ["question", "questiontext", "q", "text"]);
  const options = [
    pickCell(row, ["optiona", "a", "option1", "opta", "1"]),
    pickCell(row, ["optionb", "b", "option2", "optb", "2"]),
    pickCell(row, ["optionc", "c", "option3", "optc", "3"]),
    pickCell(row, ["optiond", "d", "option4", "optd", "4"]),
  ];
  const rawAns = pickCell(row, ["correctanswer", "answer", "correct", "correctoption", "key", "ans"]);
  const errors = [];
  if (!text) errors.push("Missing question");
  if (options.some((o) => !o)) errors.push("Needs all 4 options");
  let correctIndex = -1;
  const a = rawAns.toUpperCase();
  if (["A", "B", "C", "D"].includes(a)) correctIndex = "ABCD".indexOf(a);
  else if (["1", "2", "3", "4"].includes(a)) correctIndex = Number(a) - 1;
  else if (rawAns) correctIndex = options.findIndex((o) => o && o.toLowerCase() === rawAns.toLowerCase());
  if (correctIndex < 0) errors.push("Correct answer must be A, B, C or D");
  return { text, options, correctIndex, errors };
};

// ---- Theory question helpers (bulk upload + question bank) ----
const THEORY_HEADERS = ["Question", "Marks"];
const THEORY_SAMPLE_ROWS = [
  ["Explain two causes of soil erosion.", "5"],
  ["Define photosynthesis and state its word equation.", "5"],
];
const downloadTheoryTemplate = (type) => {
  if (type === "xlsx") {
    const ws = XLSX.utils.aoa_to_sheet([THEORY_HEADERS, ...THEORY_SAMPLE_ROWS]);
    ws["!cols"] = [{ wch: 70 }, { wch: 10 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Questions");
    XLSX.writeFile(wb, "theory_questions_template.xlsx");
    return;
  }
  const esc = (v) => /[",\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v;
  const csv = [THEORY_HEADERS, ...THEORY_SAMPLE_ROWS].map((r) => r.map(esc).join(",")).join("\n") + "\n";
  const blob = new Blob([csv], { type: "text/csv" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = "theory_questions_template.csv"; a.click();
  URL.revokeObjectURL(url);
};
const parseTheoryRow = (row) => {
  const text = pickCell(row, ["question", "questiontext", "q", "text"]);
  const marksRaw = pickCell(row, ["marks", "mark", "score", "points"]);
  const errors = [];
  if (!text) errors.push("Missing question");
  let marks = "";
  if (marksRaw) {
    const n = Number(marksRaw);
    if (Number.isFinite(n) && n > 0) marks = String(n);
    else errors.push("Marks must be a number");
  }
  return { text, marks, errors };
};
const splitTheoryQuestions = (blob) => {
  const raw = String(blob || "");
  const starts = /^\s*(?:Q(?:uestion)?\s*)?\d+\s*[.):\-]\s+/i;
  const lines = raw.split(/\r?\n/);
  const out = [];
  if (lines.some((l) => starts.test(l))) {
    let cur = null;
    lines.forEach((l) => {
      if (starts.test(l)) { if (cur) out.push(cur); cur = l.replace(starts, "").trim(); }
      else if (cur !== null && l.trim()) cur += "\n" + l.trim();
    });
    if (cur) out.push(cur);
  } else {
    raw.split(/\n\s*\n/).forEach((p) => { if (p.trim()) out.push(p.trim()); });
  }
  return out.map((t) => t.trim()).filter(Boolean);
};

const emptyQuestion = () => ({ id: uid(), text: "", options: ["", "", "", ""], correctIndex: 0 });
const emptyExamForm = (teacher) => ({
  title: "", subject: teacher?.subjects?.[0] || "", className: teacher?.classes?.[0] || "",
  term: TERMS[0], timeLimitMinutes: 20, totalMarks: 20, questions: [emptyQuestion()],
});

function CbtExamsTab({ teacher, students, exams, setExams, patchExam, examAttempts, questionBank, setQuestionBank }) {
  const [creating, setCreating] = useState(false);
  const [form, setForm] = useState(emptyExamForm(teacher));
  const [viewingId, setViewingId] = useState(null);
  const [showBank, setShowBank] = useState(false);
  const [bankPicks, setBankPicks] = useState([]);
  const [savedToBank, setSavedToBank] = useState([]);
  const [showBulk, setShowBulk] = useState(false);
  const [bulkRows, setBulkRows] = useState([]);
  const [bulkFileName, setBulkFileName] = useState("");
  const [bulkMsg, setBulkMsg] = useState("");
  const [bankMsg, setBankMsg] = useState("");

  const myExams = exams.filter((e) => e.teacherId === teacher.id);
  const myBankQuestions = questionBank.filter((q) => q.teacherId === teacher.id && q.subject === form.subject && (q.type || "cbt") === "cbt");

  const updateQuestion = (qid, patch) => setForm({ ...form, questions: form.questions.map((q) => q.id === qid ? { ...q, ...patch } : q) });
  const updateOption = (qid, idx, value) => setForm({ ...form, questions: form.questions.map((q) => q.id === qid ? { ...q, options: q.options.map((o, i) => i === idx ? value : o) } : q) });
  const addQuestion = () => setForm({ ...form, questions: [...form.questions, emptyQuestion()] });
  const removeQuestion = (qid) => setForm({ ...form, questions: form.questions.filter((q) => q.id !== qid) });

  const addCbtToBank = (items) => {
    const seen = new Set(myBankQuestions.map((b) => b.text.trim().toLowerCase()));
    const fresh = [];
    items.forEach((it) => {
      const key = it.text.trim().toLowerCase();
      if (!key || seen.has(key)) return;
      seen.add(key);
      fresh.push({ id: uid(), teacherId: teacher.id, subject: form.subject, type: "cbt", text: it.text.trim(), options: [...it.options], correctIndex: it.correctIndex });
    });
    if (fresh.length) setQuestionBank([...questionBank, ...fresh]);
    return { added: fresh.length, skipped: items.length - fresh.length };
  };
  const saveQuestionToBank = (q) => {
    if (!q.text.trim() || !q.options.every((o) => o.trim())) return;
    addCbtToBank([q]);
    setSavedToBank((s) => [...s, q.id]);
  };
  const unsavedComplete = form.questions.filter((q) => q.text.trim() && q.options.every((o) => o.trim()) && !savedToBank.includes(q.id));
  const saveAllToBank = () => {
    const r = addCbtToBank(unsavedComplete);
    setSavedToBank((s) => [...s, ...unsavedComplete.map((q) => q.id)]);
    setBankMsg(`Saved ${r.added} question${r.added === 1 ? "" : "s"} to your ${form.subject} question bank${r.skipped ? ` (${r.skipped} already there)` : ""}.`);
  };
  const toggleBankPick = (id) => setBankPicks((p) => p.includes(id) ? p.filter((x) => x !== id) : [...p, id]);
  const insertFromBank = () => {
    const toInsert = myBankQuestions.filter((q) => bankPicks.includes(q.id)).map((q) => ({ id: uid(), text: q.text, options: [...q.options], correctIndex: q.correctIndex }));
    setForm((f) => ({ ...f, questions: [...f.questions.filter((q) => q.text.trim() || q.options.some((o) => o.trim())), ...toInsert] }));
    setBankPicks([]);
    setShowBank(false);
  };
  const deleteBankQuestion = (id) => setQuestionBank(questionBank.filter((q) => q.id !== id));

  const handleBulkFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBulkFileName(file.name);
    setBulkMsg("");
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        const parsed = json
          .filter((r) => Object.values(r).some((v) => String(v).trim() !== ""))
          .map(parseMcqRow);
        if (parsed.length === 0) setBulkMsg("No questions found in that file. Please use the template.");
        setBulkRows(parsed);
      } catch {
        setBulkMsg("Could not read that file. Make sure it is a valid .csv or .xlsx file.");
        setBulkRows([]);
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  };
  const validBulk = bulkRows.filter((r) => r.errors.length === 0);
  const saveBulkToBank = () => {
    const r = addCbtToBank(validBulk);
    const bad = bulkRows.length - validBulk.length;
    setBulkMsg(`Saved ${r.added} question${r.added === 1 ? "" : "s"} to your ${form.subject} question bank${r.skipped ? ` (${r.skipped} already there)` : ""}.${bad > 0 ? ` ${bad} row(s) skipped due to errors.` : ""}`);
    setBulkRows([]);
    setBulkFileName("");
  };
  const addBulkQuestions = () => {
    const toInsert = validBulk.map((r) => ({ id: uid(), text: r.text, options: r.options, correctIndex: r.correctIndex }));
    setForm((f) => ({ ...f, questions: [...f.questions.filter((q) => q.text.trim() || q.options.some((o) => o.trim())), ...toInsert] }));
    setBulkMsg(`Added ${toInsert.length} question${toInsert.length === 1 ? "" : "s"} to this exam.${bulkRows.length - toInsert.length > 0 ? ` ${bulkRows.length - toInsert.length} row(s) skipped due to errors.` : ""}`);
    setBulkRows([]);
    setBulkFileName("");
  };

  const canSave = form.title.trim() && form.questions.length > 0 && form.questions.every((q) => q.text.trim() && q.options.every((o) => o.trim()));

  const saveExam = () => {
    if (!canSave) return;
    setExams([...exams, { id: uid(), teacherId: teacher.id, ...form }]);
    setForm(emptyExamForm(teacher));
    setSavedToBank([]);
    setBankMsg("");
    setCreating(false);
  };
  const deleteExam = (id) => setExams(exams.filter((e) => e.id !== id));

  if (viewingId) {
    const exam = exams.find((e) => e.id === viewingId);
    const attempts = examAttempts.filter((a) => a.examId === viewingId);
    return (
      <Section title={`Results — ${exam.title}`} action={<button onClick={() => setViewingId(null)} className="text-xs text-[#6E8F80] hover:text-[#0B4F3C]">Back to exams</button>}>
        {attempts.length === 0 ? <EmptyState text="No students have attempted this exam yet." /> : (
          <div className="bg-white border border-[#EFE9DA] rounded-lg overflow-hidden">
            <table className="w-full text-sm">
              <thead><tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                <th className="text-left px-4 py-2.5">Student</th><th className="text-left px-4 py-2.5">Score</th><th className="text-left px-4 py-2.5">Submitted</th><th className="text-left px-4 py-2.5">Warnings</th><th className="px-4 py-2.5"></th>
              </tr></thead>
              <tbody>
                {attempts.map((a) => {
                  const student = students.find((s) => s.id === a.studentId);
                  return (
                    <tr key={a.id} className="border-t border-[#EFE9DA]">
                      <td className="px-4 py-2.5">{student ? student.name : "Unknown"}</td>
                      <td className="px-4 py-2.5 font-medium">{a.score}/{exam.totalMarks}</td>
                      <td className="px-4 py-2.5 text-[#6E8F80] text-xs">{new Date(a.submittedAt).toLocaleString()}</td>
                      <td className="px-4 py-2.5 text-xs">{a.violations ? <span className="text-[#B0532B] font-medium">{a.violations} warning{a.violations === 1 ? "" : "s"}{a.autoSubmitted ? " · auto-submitted" : ""}</span> : <span className="text-[#6E8F80]">None</span>}</td>
                      <td className="px-4 py-2.5 text-right">
                        <button onClick={() => { if (window.confirm(`Delete ${student ? student.name : "this student"}'s score of ${a.score}/${exam.totalMarks}? This cannot be undone, and the student can take the exam again if it is open.`)) { if (attemptDeleter.fn) attemptDeleter.fn(a.id); } }} className="text-xs text-[#B0532B] hover:underline">Delete</button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </Section>
    );
  }

  return (
    <Section title="CBT Exams" action={
      <button onClick={() => { setCreating(!creating); setForm(emptyExamForm(teacher)); }} className="flex items-center gap-1.5 bg-[#0B4F3C] text-[#FBF8F1] text-sm px-3 py-1.5 rounded-md hover:bg-[#136B50] transition-colors">
        <Plus size={14} /> New exam
      </button>
    }>
      {creating && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
          <input placeholder="Exam title (e.g. Mathematics 1st CA Test)" value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} className={`w-full ${inputCls}`} />
          <div className="grid grid-cols-2 gap-3">
            <select value={form.subject} onChange={(e) => setForm({ ...form, subject: e.target.value })} className={inputCls}>
              {teacher.subjects.map((s) => <option key={s} value={s}>{s}</option>)}
            </select>
            <select value={form.className} onChange={(e) => setForm({ ...form, className: e.target.value })} className={inputCls}>
              {teacher.classes.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
            <select value={form.term} onChange={(e) => setForm({ ...form, term: e.target.value })} className={inputCls}>
              {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
            </select>
            <div className="grid grid-cols-2 gap-2">
              <input type="number" min="1" placeholder="Minutes" value={form.timeLimitMinutes} onChange={(e) => setForm({ ...form, timeLimitMinutes: e.target.value })} className={inputCls} />
              <input type="number" min="1" placeholder="Total marks" value={form.totalMarks} onChange={(e) => setForm({ ...form, totalMarks: e.target.value })} className={inputCls} />
            </div>
          </div>

          <div className="flex items-center justify-between">
            <p className="text-xs text-[#6E8F80]">Questions</p>
            <div className="flex items-center gap-3">
              <button type="button" onClick={() => setShowBulk(!showBulk)} className="text-xs text-[#0B4F3C] hover:underline">
                {showBulk ? "Hide bulk upload" : "Bulk upload (CSV/Excel)"}
              </button>
              <button type="button" onClick={() => setShowBank(!showBank)} className="text-xs text-[#0B4F3C] hover:underline">
                {showBank ? "Hide question bank" : `Insert from question bank (${myBankQuestions.length})`}
              </button>
            </div>
          </div>

          {showBulk && (
            <div className="border border-[#C9A227]/40 bg-[#C9A227]/5 rounded-lg p-3 space-y-3">
              <div>
                <p className="text-xs font-medium text-[#1D2B26] mb-1">1. Download the template</p>
                <p className="text-[11px] text-[#6E8F80] mb-2">Columns: Question, Option A, Option B, Option C, Option D, Correct Answer (write A, B, C or D). One question per row.</p>
                <div className="flex flex-wrap gap-2">
                  <button type="button" onClick={() => downloadMcqTemplate("xlsx")} className="flex items-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-1.5 rounded-full hover:bg-[#0B4F3C]/5 transition-colors"><Download size={12} /> Excel template</button>
                  <button type="button" onClick={() => downloadMcqTemplate("csv")} className="flex items-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-1.5 rounded-full hover:bg-[#0B4F3C]/5 transition-colors"><Download size={12} /> CSV template</button>
                </div>
              </div>
              <div>
                <p className="text-xs font-medium text-[#1D2B26] mb-1">2. Upload your completed file</p>
                <label className="flex items-center gap-2 border border-dashed border-[#C9A227]/50 rounded-lg px-4 py-3 text-xs text-[#6E8F80] cursor-pointer hover:border-[#C9A227] transition-colors bg-white">
                  <Upload size={14} />
                  {bulkFileName || "Choose a .csv or .xlsx file"}
                  <input type="file" accept=".csv,.xlsx,.xls" onChange={handleBulkFile} className="hidden" />
                </label>
              </div>
              <p className="text-[11px] text-[#6E8F80]">Questions saved to the bank go under the subject selected above: <span className="font-medium">{form.subject}</span>.</p>
              {bulkMsg && <p className="text-xs text-[#0B4F3C] bg-[#0B4F3C]/5 rounded-md px-3 py-2">{bulkMsg}</p>}
              {bulkRows.length > 0 && (
                <div className="space-y-2">
                  <div className="flex items-center justify-between">
                    <p className="text-xs text-[#6E8F80]">{validBulk.length} of {bulkRows.length} question(s) ready</p>
                    <div className="flex gap-2">
                      <button type="button" disabled={validBulk.length === 0} onClick={saveBulkToBank} className="text-xs border border-[#0B4F3C] text-[#0B4F3C] px-3 py-1.5 rounded-md disabled:opacity-50">Save {validBulk.length} to bank</button>
                      <button type="button" disabled={validBulk.length === 0} onClick={addBulkQuestions} className="text-xs bg-[#0B4F3C] text-white px-3 py-1.5 rounded-md disabled:opacity-50">Add {validBulk.length} to exam</button>
                    </div>
                  </div>
                  <div className="max-h-64 overflow-y-auto space-y-1.5">
                    {bulkRows.map((r, i) => (
                      <div key={i} className={`text-xs bg-white border rounded-md px-2.5 py-2 ${r.errors.length ? "border-[#B0532B]/40" : "border-[#EFE9DA]"}`}>
                        <div className="flex gap-2"><span className="text-[#6E8F80]">{i + 1}.</span><span className="flex-1">{r.text || "(no question text)"}</span></div>
                        {r.errors.length > 0
                          ? <p className="text-[#B0532B] mt-1">{r.errors.join(" · ")}</p>
                          : <p className="text-[#6E8F80] mt-1">Answer: {"ABCD"[r.correctIndex]}. {r.options[r.correctIndex]}</p>}
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}

          {showBank && (
            <div className="border border-[#C9A227]/40 bg-[#C9A227]/5 rounded-lg p-3 space-y-2">
              {myBankQuestions.length === 0 ? (
                <p className="text-xs text-[#6E8F80]">No saved questions for {form.subject} yet. Use "Save to bank" on a question below to build your bank.</p>
              ) : (
                <>
                  {myBankQuestions.map((q) => (
                    <label key={q.id} className="flex items-start gap-2 text-xs bg-white border border-[#EFE9DA] rounded-md px-2.5 py-2 cursor-pointer">
                      <input type="checkbox" checked={bankPicks.includes(q.id)} onChange={() => toggleBankPick(q.id)} className="accent-[#0B4F3C] mt-0.5" />
                      <span className="flex-1">{q.text}</span>
                      <button type="button" onClick={(e) => { e.preventDefault(); deleteBankQuestion(q.id); }} className="text-[#B0532B]"><Trash2 size={12} /></button>
                    </label>
                  ))}
                  <button type="button" disabled={bankPicks.length === 0} onClick={insertFromBank} className="text-xs bg-[#0B4F3C] text-white px-3 py-1.5 rounded-md disabled:opacity-50">Add {bankPicks.length || ""} selected to this exam</button>
                </>
              )}
            </div>
          )}

          {unsavedComplete.length > 0 && (
            <div className="flex items-center gap-3">
              <button type="button" onClick={saveAllToBank} className="text-xs border border-[#0B4F3C] text-[#0B4F3C] px-3 py-1.5 rounded-md hover:bg-[#0B4F3C]/5">Save all {unsavedComplete.length} to question bank</button>
              {bankMsg && <p className="text-xs text-[#0B4F3C]">{bankMsg}</p>}
            </div>
          )}
          {unsavedComplete.length === 0 && bankMsg && <p className="text-xs text-[#0B4F3C]">{bankMsg}</p>}
          <div className="space-y-3">
            {form.questions.map((q, qi) => (
              <div key={q.id} className="border border-[#EFE9DA] rounded-lg p-3">
                <div className="flex items-start gap-2 mb-2">
                  <span className="text-xs text-[#6E8F80] mt-2">Q{qi + 1}</span>
                  <input placeholder="Question text" value={q.text} onChange={(e) => updateQuestion(q.id, { text: e.target.value })} className={`flex-1 ${inputCls}`} />
                  {form.questions.length > 1 && <button onClick={() => removeQuestion(q.id)} className="text-[#B0532B] mt-2"><Trash2 size={14} /></button>}
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 pl-6">
                  {q.options.map((opt, oi) => (
                    <label key={oi} className="flex items-center gap-2">
                      <input type="radio" name={`correct-${q.id}`} checked={q.correctIndex === oi} onChange={() => updateQuestion(q.id, { correctIndex: oi })} className="accent-[#0B4F3C]" />
                      <input placeholder={`Option ${oi + 1}`} value={opt} onChange={(e) => updateOption(q.id, oi, e.target.value)} className={`flex-1 ${inputCls} py-1.5`} />
                    </label>
                  ))}
                </div>
                <div className="flex items-center justify-between mt-1 pl-6">
                  <p className="text-[10px] text-[#6E8F80]">Select the radio button next to the correct option.</p>
                  <button type="button" disabled={savedToBank.includes(q.id)} onClick={() => saveQuestionToBank(q)} className="text-[10px] text-[#0B4F3C] hover:underline disabled:opacity-50 disabled:no-underline whitespace-nowrap">
                    {savedToBank.includes(q.id) ? "Saved to bank" : "Save to bank"}
                  </button>
                </div>
              </div>
            ))}
          </div>
          <button onClick={addQuestion} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline"><Plus size={13} /> Add question</button>
          {!canSave && <p className="text-xs text-[#B0532B]">{!form.title.trim() ? "Enter the exam title." : `Question ${form.questions.findIndex((q) => !q.text.trim() || q.options.some((o) => !o.trim())) + 1} is incomplete. Fill the question and all 4 options.`}</p>}
          <button disabled={!canSave} onClick={saveExam} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2.5 hover:brightness-95 transition-all disabled:opacity-50">Save exam</button>
        </div>
      )}

      {myExams.length === 0 ? <EmptyState text="No CBT exams created yet." /> : (
        <div className="space-y-2">
          {myExams.map((e) => {
            const attemptCount = examAttempts.filter((a) => a.examId === e.id).length;
            return (
              <div key={e.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4 flex items-center justify-between">
                <div>
                  <div className="font-medium text-sm">{e.title}</div>
                  <div className="text-xs text-[#6E8F80] mt-0.5">{e.subject} · {e.className} · {e.term} · {e.questions.length} questions · {e.timeLimitMinutes} min</div>
                  <div className="text-xs text-[#C9A227] mt-0.5">{attemptCount} student{attemptCount === 1 ? "" : "s"} attempted</div>
                  <div className={`text-xs mt-0.5 font-medium ${e.open ? "text-[#0B4F3C]" : "text-[#B0532B]"}`}>{e.open ? "OPEN: students can see and start this exam" : "CLOSED: hidden from students"}</div>
                </div>
                <div className="flex items-center gap-3">
                  <button onClick={() => patchExam(e.id, { open: !e.open })} className={`text-xs font-medium px-3 py-1.5 rounded-full text-white whitespace-nowrap ${e.open ? "bg-[#B0532B]" : "bg-[#0B4F3C]"}`}>{e.open ? "Close exam" : "Open exam"}</button>
                  <button onClick={() => setViewingId(e.id)} className="text-xs text-[#0B4F3C] hover:underline">View scores</button>
                  <button onClick={() => deleteExam(e.id)} className="text-[#B0532B] hover:text-[#8a3f21]"><Trash2 size={14} /></button>
                </div>
              </div>
            );
          })}
        </div>
      )}
    </Section>
  );
}

// ================= AI THEORY MARKING =================
// ================= AI THEORY MARKING =================
async function callClaudeOld(prompt) {
  const response = await fetch(`${import.meta.env.VITE_SUPABASE_URL}/functions/v1/grade-theory`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${import.meta.env.VITE_SUPABASE_ANON_KEY}`,
    },
    body: JSON.stringify({ prompt }),
  });
  if (!response.ok) {
    throw new Error(`AI marking request failed (${response.status})`);
  }
  const data = await response.json();
  return data.text || "";
}

const emptyTheoryExamFormOld = (teacher) => ({
  title: "", subject: teacher?.subjects?.[0] || "", className: teacher?.classes?.[0] || "",
  term: TERMS[0], questions: "", markingScheme: "",
  maxMarks: theoryMaxFor(teacher?.classes?.[0] || ""),
});

function TheoryMarkingTabOld({ teacher, students, results, setResults, theoryExams, setTheoryExams }) {
  const [creating, setCreating] = useState(false);
  const [form, setForm] = useState(emptyTheoryExamForm(teacher));
  const [generating, setGenerating] = useState(false);
  const [gradingExamId, setGradingExamId] = useState(null);

  const myExams = theoryExams.filter((e) => e.teacherId === teacher.id);

  const generateScheme = async () => {
    if (!form.questions.trim()) return;
    setGenerating(true);
    try {
      const text = await callClaude(
        `You are an experienced Nigerian secondary school examiner. Based on the following theory exam questions (total obtainable marks: ${form.maxMarks}), write a clear, concise marking scheme allocating marks per question or per expected key point. Keep it practical for a teacher to mark against. Do not add any preamble or headings — just the marking scheme itself.\n\nQUESTIONS:\n${form.questions}`
      );
      setForm((f) => ({ ...f, markingScheme: text.trim() }));
    } catch (e) {
      console.error(e);
    }
    setGenerating(false);
  };

  const saveExam = () => {
    if (!form.title.trim() || !form.questions.trim()) return;
    setTheoryExams([...theoryExams, { id: uid(), teacherId: teacher.id, ...form }]);
    setForm(emptyTheoryExamForm(teacher));
    setCreating(false);
  };
  const deleteExam = (id) => setTheoryExams(theoryExams.filter((e) => e.id !== id));

  if (gradingExamId) {
    const exam = theoryExams.find((e) => e.id === gradingExamId);
    return (
      <TheoryGradingView
        exam={exam}
        students={students.filter((s) => s.className === exam.className)}
        results={results} setResults={setResults}
        onBack={() => setGradingExamId(null)}
      />
    );
  }

  return (
    <Section title="AI Theory Marking" action={
      <button onClick={() => { setCreating(!creating); setForm(emptyTheoryExamForm(teacher)); }} className="flex items-center gap-1.5 bg-[#0B4F3C] text-[#FBF8F1] text-sm px-3 py-1.5 rounded-md hover:bg-[#136B50] transition-colors">
        <Plus size={14} /> New theory exam
      </button>
    }>
      <p className="text-xs text-[#6E8F80] mb-4">Set your theory questions once, then paste each student's typed script to get an AI-suggested score. You always review and confirm the score before it's saved — nothing posts automatically.</p>
      {creating && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
          <input placeholder="Exam title (e.g. Mathematics 1st Term Theory)" value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} className={`w-full ${inputCls}`} />
          <div className="grid grid-cols-2 gap-3">
            <select value={form.subject} onChange={(e) => setForm({ ...form, subject: e.target.value })} className={inputCls}>
              {teacher.subjects.map((s) => <option key={s} value={s}>{s}</option>)}
            </select>
            <select value={form.className} onChange={(e) => setForm({ ...form, className: e.target.value, maxMarks: theoryMaxFor(e.target.value) })} className={inputCls}>
              {teacher.classes.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
            <select value={form.term} onChange={(e) => setForm({ ...form, term: e.target.value })} className={inputCls}>
              {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
            </select>
            <input type="number" min="1" placeholder="Max marks" value={form.maxMarks} onChange={(e) => setForm({ ...form, maxMarks: e.target.value })} className={inputCls} />
          </div>
          <p className="text-[10px] text-[#6E8F80] -mt-1">Max marks auto-fills based on class: 40 for JSS/SS (CBT classes), 60 for Basic/Nursery/KG (no CBT). You can still adjust it manually if needed.</p>
          <textarea placeholder="Paste or type the theory questions here" value={form.questions} onChange={(e) => setForm({ ...form, questions: e.target.value })} rows={4} className={`w-full ${inputCls}`} />
          <div className="flex items-center justify-between">
            <p className="text-xs text-[#6E8F80]">Marking scheme (optional — used to guide the AI's grading)</p>
            <button disabled={generating || !form.questions.trim()} onClick={generateScheme} className="text-xs text-[#0B4F3C] hover:underline disabled:opacity-50 disabled:no-underline">
              {generating ? "Generating…" : "Generate with AI"}
            </button>
          </div>
          <textarea placeholder="Leave blank to let the AI infer one from the questions, or write your own" value={form.markingScheme} onChange={(e) => setForm({ ...form, markingScheme: e.target.value })} rows={4} className={`w-full ${inputCls}`} />
          <button disabled={!form.title.trim() || !form.questions.trim()} onClick={saveExam} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2.5 hover:brightness-95 transition-all disabled:opacity-50">Save theory exam</button>
        </div>
      )}
      {myExams.length === 0 ? <EmptyState text="No theory exams set up yet." /> : (
        <div className="space-y-2">
          {myExams.map((e) => (
            <div key={e.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4 flex items-center justify-between">
              <div>
                <div className="font-medium text-sm">{e.title}</div>
                <div className="text-xs text-[#6E8F80] mt-0.5">{e.subject} · {e.className} · {e.term} · /{e.maxMarks}</div>
              </div>
              <div className="flex items-center gap-3">
                <button onClick={() => setGradingExamId(e.id)} className="text-xs text-[#0B4F3C] hover:underline">Grade scripts</button>
                <button onClick={() => deleteExam(e.id)} className="text-[#B0532B] hover:text-[#8a3f21]"><Trash2 size={14} /></button>
              </div>
            </div>
          ))}
        </div>
      )}
    </Section>
  );
}

function TheoryGradingViewOld({ exam, students, results, setResults, onBack }) {
  const [scripts, setScripts] = useState({});
  const [suggestions, setSuggestions] = useState({});
  const [scores, setScores] = useState({});

  const gradeStudent = async (studentId) => {
    const answer = (scripts[studentId] || "").trim();
    if (!answer) return;
    setSuggestions((s) => ({ ...s, [studentId]: { grading: true } }));
    try {
      const text = await callClaude(
        `You are grading a Nigerian secondary school student's theory exam script. Maximum obtainable marks: ${exam.maxMarks}.\n\nQUESTIONS:\n${exam.questions}\n\nMARKING SCHEME:\n${exam.markingScheme || "(none provided — use your best judgement based on the questions and typical curriculum expectations)"}\n\nSTUDENT'S ANSWER:\n${answer}\n\nReturn ONLY a JSON object in exactly this shape, with no markdown formatting and no extra text: {"score": <number between 0 and ${exam.maxMarks}>, "feedback": "<one or two sentence justification for the score>"}`
      );
      const clean = text.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);
      setSuggestions((s) => ({ ...s, [studentId]: { score: parsed.score, feedback: parsed.feedback, grading: false } }));
      setScores((sc) => ({ ...sc, [studentId]: parsed.score }));
    } catch (e) {
      setSuggestions((s) => ({ ...s, [studentId]: { error: true, grading: false } }));
    }
  };

  const saveScore = (studentId) => {
    const score = Number(scores[studentId]);
    if (Number.isNaN(score)) return;
    const existing = results.find((r) => r.studentId === studentId && r.subject === exam.subject && r.term === exam.term);
    if (existing) setResults(results.map((r) => r.id === existing.id ? { ...r, theory: score } : r));
    else setResults([...results, { id: uid(), studentId, subject: exam.subject, term: exam.term, ca: "", theory: score }]);
  };

  return (
    <Section title={`Grade — ${exam.title}`} action={<button onClick={onBack} className="text-xs text-[#6E8F80] hover:text-[#0B4F3C]">Back to theory exams</button>}>
      <div className="bg-[#F5F1E6] border border-[#EFE9DA] rounded-lg p-3 mb-4 text-xs text-[#6E8F80]">
        <p className="font-medium text-[#0B4F3C] mb-1">Questions</p>
        <p className="whitespace-pre-wrap">{exam.questions}</p>
      </div>
      {students.length === 0 ? <EmptyState text={`No students recorded in ${exam.className} yet.`} /> : (
        <div className="space-y-4">
          {students.map((s) => {
            const sug = suggestions[s.id];
            const existingResult = results.find((r) => r.studentId === s.id && r.subject === exam.subject && r.term === exam.term);
            const savedTheory = existingResult?.theory;
            return (
              <div key={s.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4">
                <p className="text-sm font-medium mb-2">{s.name}{savedTheory !== undefined && savedTheory !== "" ? <span className="text-xs text-[#0B4F3C] font-normal"> — saved: {savedTheory}/{exam.maxMarks}</span> : ""}</p>
                <textarea placeholder="Paste or type the student's typed script here…" value={scripts[s.id] || ""} onChange={(e) => setScripts((sc) => ({ ...sc, [s.id]: e.target.value }))} rows={3} className={`w-full ${inputCls} mb-2`} />
                <div className="flex items-center gap-2 flex-wrap">
                  <button disabled={sug?.grading || !(scripts[s.id] || "").trim()} onClick={() => gradeStudent(s.id)} className="text-xs bg-[#0B4F3C] text-white px-3 py-1.5 rounded-md disabled:opacity-50">
                    {sug?.grading ? "Grading…" : "Grade with AI"}
                  </button>
                  {sug && !sug.grading && !sug.error && (
                    <>
                      <span className="text-xs text-[#6E8F80]">Score:</span>
                      <input type="number" min="0" max={exam.maxMarks} value={scores[s.id] ?? sug.score} onChange={(e) => setScores((sc) => ({ ...sc, [s.id]: e.target.value }))} className="w-16 border border-[#EFE9DA] rounded-md px-2 py-1 text-sm text-center focus:outline-none focus:border-[#C9A227]" />
                      <span className="text-xs text-[#6E8F80]">/{exam.maxMarks}</span>
                      <button onClick={() => saveScore(s.id)} className="text-xs bg-[#C9A227] text-[#0B4F3C] font-medium px-3 py-1 rounded-md hover:brightness-95 transition-all">Save score</button>
                    </>
                  )}
                  {sug?.error && <span className="text-xs text-[#B0532B]">Couldn't grade that — try again.</span>}
                </div>
                {sug?.feedback && <p className="text-xs text-[#6E8F80] italic mt-2">AI note: {sug.feedback}</p>}
              </div>
            );
          })}
        </div>
      )}
    </Section>
  );
      }
// ================= AI THEORY MARKING (v2) =================
// Secondary classes only (JSS1-SS3). Teachers can upload photos of the
// handwritten script, or paste typed text. The AI returns a score, a short
// note and a transcription, and the teacher confirms before anything saves.

const MAX_SCRIPT_PHOTOS = 4;

// Shrinks a phone photo to ~1600px so handwriting stays readable but uploads fast.
function compressScriptPhoto(file, maxSize = 1600, quality = 0.72) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("Could not read photo"));
    reader.onload = (e) => {
      const img = new Image();
      img.onerror = () => reject(new Error("Could not open photo"));
      img.onload = () => {
        let w = img.width, h = img.height;
        const longest = Math.max(w, h);
        if (longest > maxSize) {
          const scale = maxSize / longest;
          w = Math.round(w * scale);
          h = Math.round(h * scale);
        }
        const canvas = document.createElement("canvas");
        canvas.width = w;
        canvas.height = h;
        canvas.getContext("2d").drawImage(img, 0, 0, w, h);
        const dataUrl = canvas.toDataURL("image/jpeg", quality);
        resolve({ mimeType: "image/jpeg", data: dataUrl.split(",")[1], preview: dataUrl });
      };
      img.src = e.target.result;
    };
    reader.readAsDataURL(file);
  });
}

async function callClaude(prompt, { images, asJson } = {}) {
  const response = await fetch(`${import.meta.env.VITE_SUPABASE_URL}/functions/v1/grade-theory`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${import.meta.env.VITE_SUPABASE_ANON_KEY}`,
    },
    body: JSON.stringify({ prompt, images, asJson }),
  });
  if (!response.ok) {
    throw new Error(`AI marking request failed (${response.status})`);
  }
  const data = await response.json();
  return data.text || "";
}

const secondaryClassesOf = (teacher) => (teacher?.classes || []).filter(isCbtClass);

const emptyTheoryExamForm = (teacher) => {
  const cls = secondaryClassesOf(teacher)[0] || "";
  return {
    title: "", subject: teacher?.subjects?.[0] || "", className: cls,
    term: TERMS[0], questions: "", markingScheme: "",
    maxMarks: theoryMaxFor(cls),
  };
};

function TheoryMarkingTab({ teacher, students, results, setResults, theoryExams, setTheoryExams, questionBank = [], setQuestionBank = () => {} }) {
  const [creating, setCreating] = useState(false);
  const [form, setForm] = useState(emptyTheoryExamForm(teacher));
  const [generating, setGenerating] = useState(false);
  const [gradingExamId, setGradingExamId] = useState(null);
  const [showTBulk, setShowTBulk] = useState(false);
  const [tBulkRows, setTBulkRows] = useState([]);
  const [tBulkFileName, setTBulkFileName] = useState("");
  const [tBulkMsg, setTBulkMsg] = useState("");
  const [showTBank, setShowTBank] = useState(false);
  const [tBankPicks, setTBankPicks] = useState([]);
  const [tBankMsg, setTBankMsg] = useState("");

  const myTheoryBank = questionBank.filter((q) => q.teacherId === teacher.id && q.type === "theory" && q.subject === form.subject);
  const addTheoryToBank = (items) => {
    const seen = new Set(myTheoryBank.map((b) => b.text.trim().toLowerCase()));
    const fresh = [];
    items.forEach((it) => {
      const key = it.text.trim().toLowerCase();
      if (!key || seen.has(key)) return;
      seen.add(key);
      fresh.push({ id: uid(), teacherId: teacher.id, subject: form.subject, type: "theory", text: it.text.trim(), marks: it.marks || "" });
    });
    if (fresh.length) setQuestionBank([...questionBank, ...fresh]);
    return { added: fresh.length, skipped: items.length - fresh.length };
  };
  const appendToExam = (items) => {
    setForm((f) => {
      const have = splitTheoryQuestions(f.questions).length;
      const lines = items.map((q, i) => `${have + i + 1}. ${q.text}${q.marks ? ` (${q.marks} marks)` : ""}`);
      return { ...f, questions: [f.questions.trim(), ...lines].filter(Boolean).join("\n\n") };
    });
  };
  const handleTBulkFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setTBulkFileName(file.name);
    setTBulkMsg("");
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        const parsed = json.filter((r) => Object.values(r).some((v) => String(v).trim() !== "")).map(parseTheoryRow);
        if (parsed.length === 0) setTBulkMsg("No questions found in that file. Please use the template.");
        setTBulkRows(parsed);
      } catch {
        setTBulkMsg("Could not read that file. Make sure it is a valid .csv or .xlsx file.");
        setTBulkRows([]);
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  };
  const validTBulk = tBulkRows.filter((r) => r.errors.length === 0);
  const tBulkBad = tBulkRows.length - validTBulk.length;
  const addTBulkToExam = () => {
    appendToExam(validTBulk);
    setTBulkMsg(`Added ${validTBulk.length} question${validTBulk.length === 1 ? "" : "s"} to this exam.${tBulkBad > 0 ? ` ${tBulkBad} row(s) skipped due to errors.` : ""}`);
    setTBulkRows([]); setTBulkFileName("");
  };
  const saveTBulkToBank = () => {
    const r = addTheoryToBank(validTBulk);
    setTBulkMsg(`Saved ${r.added} question${r.added === 1 ? "" : "s"} to your ${form.subject} theory bank${r.skipped ? ` (${r.skipped} already there)` : ""}.${tBulkBad > 0 ? ` ${tBulkBad} row(s) skipped due to errors.` : ""}`);
    setTBulkRows([]); setTBulkFileName("");
  };
  const typedQuestions = splitTheoryQuestions(form.questions).map((t) => ({ text: t, marks: "" }));
  const saveTypedToBank = () => {
    const r = addTheoryToBank(typedQuestions);
    setTBankMsg(`Saved ${r.added} question${r.added === 1 ? "" : "s"} to your ${form.subject} theory bank${r.skipped ? ` (${r.skipped} already there)` : ""}.`);
  };
  const toggleTPick = (id) => setTBankPicks((p) => p.includes(id) ? p.filter((x) => x !== id) : [...p, id]);
  const insertTFromBank = () => {
    appendToExam(myTheoryBank.filter((q) => tBankPicks.includes(q.id)));
    setTBankPicks([]);
    setShowTBank(false);
  };
  const deleteTBankQuestion = (id) => setQuestionBank(questionBank.filter((q) => q.id !== id));

  const secondaryClasses = secondaryClassesOf(teacher);
  const myExams = theoryExams.filter((e) => e.teacherId === teacher.id && isCbtClass(e.className));

  const generateScheme = async () => {
    if (!form.questions.trim()) return;
    setGenerating(true);
    try {
      const text = await callClaude(
        `You are an experienced Nigerian secondary school examiner. Based on the following theory exam questions (total obtainable marks: ${form.maxMarks}), write a clear, concise marking scheme allocating marks per question or per expected key point. Keep it practical for a teacher to mark against. Do not add any preamble or headings — just the marking scheme itself.\n\nQUESTIONS:\n${form.questions}`
      );
      setForm((f) => ({ ...f, markingScheme: text.trim() }));
    } catch (e) {
      console.error(e);
    }
    setGenerating(false);
  };

  const saveExam = () => {
    if (!form.title.trim() || !form.questions.trim() || !form.className) return;
    const newExam = { id: uid(), teacherId: teacher.id, ...form };
    if (theoryTools.add) theoryTools.add(newExam); else setTheoryExams([...theoryExams, newExam]);
    setForm(emptyTheoryExamForm(teacher));
    setTBankMsg(""); setTBulkMsg("");
    setCreating(false);
  };
  const deleteExam = (id) => setTheoryExams(theoryExams.filter((e) => e.id !== id));

  if (gradingExamId) {
    const exam = theoryExams.find((e) => e.id === gradingExamId);
    return (
      <TheoryGradingView
        exam={exam}
        students={students.filter((s) => s.className === exam.className)}
        results={results} setResults={setResults}
        onBack={() => setGradingExamId(null)}
      />
    );
  }

  if (secondaryClasses.length === 0) {
    return (
      <Section title="AI Theory Marking">
        <EmptyState text="AI theory marking is for JSS1 to SS3 only. You have no secondary classes assigned." />
      </Section>
    );
  }

  return (
    <Section title="AI Theory Marking" action={
      <button onClick={() => { setCreating(!creating); setForm(emptyTheoryExamForm(teacher)); }} className="flex items-center gap-1.5 bg-[#0B4F3C] text-[#FBF8F1] text-sm px-3 py-1.5 rounded-md hover:bg-[#136B50] transition-colors">
        <Plus size={14} /> New theory exam
      </button>
    }>
      <p className="text-xs text-[#6E8F80] mb-4">Set your theory questions once, then upload photos of each student's written script (or paste typed text) to get an AI-suggested score. You always review and confirm the score before it's saved — nothing posts automatically.</p>
      {creating && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
          <input placeholder="Exam title (e.g. Mathematics 1st Term Theory)" value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} className={`w-full ${inputCls}`} />
          <div className="grid grid-cols-2 gap-3">
            <select value={form.subject} onChange={(e) => setForm({ ...form, subject: e.target.value })} className={inputCls}>
              {teacher.subjects.map((s) => <option key={s} value={s}>{s}</option>)}
            </select>
            <select value={form.className} onChange={(e) => setForm({ ...form, className: e.target.value, maxMarks: theoryMaxFor(e.target.value) })} className={inputCls}>
              {secondaryClasses.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
            <select value={form.term} onChange={(e) => setForm({ ...form, term: e.target.value })} className={inputCls}>
              {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
            </select>
            <input type="number" min="1" placeholder="Max marks" value={form.maxMarks} onChange={(e) => setForm({ ...form, maxMarks: e.target.value })} className={inputCls} />
          </div>
          <p className="text-[10px] text-[#6E8F80] -mt-1">Max marks is 40 for JSS and SS (CA 40 + CBT 20 + Paper 40). You can still adjust it manually if needed.</p>
          <div className="flex flex-wrap items-center gap-x-4 gap-y-1">
            <button type="button" onClick={() => setShowTBulk(!showTBulk)} className="text-xs text-[#0B4F3C] hover:underline">{showTBulk ? "Hide bulk upload" : "Upload questions (CSV / Excel)"}</button>
            <button type="button" onClick={() => setShowTBank(!showTBank)} className="text-xs text-[#0B4F3C] hover:underline">{showTBank ? "Hide question bank" : `Insert from question bank (${myTheoryBank.length})`}</button>
          </div>
          {showTBulk && (
            <div className="border border-[#C9A227]/40 bg-[#C9A227]/5 rounded-lg p-3 space-y-3">
              <div>
                <p className="text-xs font-medium text-[#1D2B26] mb-1">1. Download the template</p>
                <p className="text-[11px] text-[#6E8F80] mb-2">Columns: Question, Marks (optional). One question per row.</p>
                <div className="flex flex-wrap gap-2">
                  <button type="button" onClick={() => downloadTheoryTemplate("xlsx")} className="flex items-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-1.5 rounded-full hover:bg-[#0B4F3C]/5 transition-colors"><Download size={12} /> Excel template</button>
                  <button type="button" onClick={() => downloadTheoryTemplate("csv")} className="flex items-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-1.5 rounded-full hover:bg-[#0B4F3C]/5 transition-colors"><Download size={12} /> CSV template</button>
                </div>
              </div>
              <div>
                <p className="text-xs font-medium text-[#1D2B26] mb-1">2. Upload your completed file</p>
                <label className="flex items-center gap-2 border border-dashed border-[#C9A227]/50 rounded-lg px-4 py-3 text-xs text-[#6E8F80] cursor-pointer hover:border-[#C9A227] transition-colors bg-white">
                  <Upload size={14} />
                  {tBulkFileName || "Choose a .csv or .xlsx file"}
                  <input type="file" accept=".csv,.xlsx,.xls" onChange={handleTBulkFile} className="hidden" />
                </label>
              </div>
              <p className="text-[11px] text-[#6E8F80]">Questions saved to the bank go under the subject selected above: <span className="font-medium">{form.subject}</span>.</p>
              {tBulkMsg && <p className="text-xs text-[#0B4F3C] bg-[#0B4F3C]/5 rounded-md px-3 py-2">{tBulkMsg}</p>}
              {tBulkRows.length > 0 && (
                <div className="space-y-2">
                  <div className="flex items-center justify-between gap-2 flex-wrap">
                    <p className="text-xs text-[#6E8F80]">{validTBulk.length} of {tBulkRows.length} question(s) ready</p>
                    <div className="flex gap-2">
                      <button type="button" disabled={validTBulk.length === 0} onClick={saveTBulkToBank} className="text-xs border border-[#0B4F3C] text-[#0B4F3C] px-3 py-1.5 rounded-md disabled:opacity-50">Save {validTBulk.length} to bank</button>
                      <button type="button" disabled={validTBulk.length === 0} onClick={addTBulkToExam} className="text-xs bg-[#0B4F3C] text-white px-3 py-1.5 rounded-md disabled:opacity-50">Add {validTBulk.length} to exam</button>
                    </div>
                  </div>
                  <div className="max-h-64 overflow-y-auto space-y-1.5">
                    {tBulkRows.map((r, i) => (
                      <div key={i} className={`text-xs bg-white border rounded-md px-2.5 py-2 ${r.errors.length ? "border-[#B0532B]/40" : "border-[#EFE9DA]"}`}>
                        <div className="flex gap-2"><span className="text-[#6E8F80]">{i + 1}.</span><span className="flex-1">{r.text || "(no question text)"}{r.marks ? ` (${r.marks} marks)` : ""}</span></div>
                        {r.errors.length > 0 && <p className="text-[#B0532B] mt-1">{r.errors.join(" · ")}</p>}
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}
          {showTBank && (
            <div className="border border-[#C9A227]/40 bg-[#C9A227]/5 rounded-lg p-3 space-y-2">
              {myTheoryBank.length === 0 ? (
                <p className="text-xs text-[#6E8F80]">No saved theory questions for {form.subject} yet. Type or upload questions, then use "Save to bank".</p>
              ) : (
                <>
                  <div className="max-h-48 overflow-y-auto space-y-1.5">
                    {myTheoryBank.map((q) => (
                      <label key={q.id} className="flex items-start gap-2 text-xs bg-white border border-[#EFE9DA] rounded-md px-2.5 py-2">
                        <input type="checkbox" checked={tBankPicks.includes(q.id)} onChange={() => toggleTPick(q.id)} className="accent-[#0B4F3C] mt-0.5" />
                        <span className="flex-1">{q.text}{q.marks ? ` (${q.marks} marks)` : ""}</span>
                        <button type="button" onClick={(e) => { e.preventDefault(); deleteTBankQuestion(q.id); }} className="text-[#B0532B]"><Trash2 size={12} /></button>
                      </label>
                    ))}
                  </div>
                  <button type="button" disabled={tBankPicks.length === 0} onClick={insertTFromBank} className="text-xs bg-[#0B4F3C] text-white px-3 py-1.5 rounded-md disabled:opacity-50">Add {tBankPicks.length || ""} selected to this exam</button>
                </>
              )}
            </div>
          )}
          <textarea placeholder="Paste or type the theory questions here" value={form.questions} onChange={(e) => setForm({ ...form, questions: e.target.value })} rows={4} className={`w-full ${inputCls}`} />
          {typedQuestions.length > 0 && (
            <div className="flex items-center gap-3">
              <button type="button" onClick={saveTypedToBank} className="text-xs border border-[#0B4F3C] text-[#0B4F3C] px-3 py-1.5 rounded-md hover:bg-[#0B4F3C]/5">Save {typedQuestions.length} question{typedQuestions.length === 1 ? "" : "s"} to bank</button>
              {tBankMsg && <p className="text-xs text-[#0B4F3C]">{tBankMsg}</p>}
            </div>
          )}
          <div className="flex items-center justify-between">
            <p className="text-xs text-[#6E8F80]">Marking scheme (optional — used to guide the AI's grading)</p>
            <button disabled={generating || !form.questions.trim()} onClick={generateScheme} className="text-xs text-[#0B4F3C] hover:underline disabled:opacity-50 disabled:no-underline">
              {generating ? "Generating…" : "Generate with AI"}
            </button>
          </div>
          <textarea placeholder="Leave blank to let the AI infer one from the questions, or write your own" value={form.markingScheme} onChange={(e) => setForm({ ...form, markingScheme: e.target.value })} rows={4} className={`w-full ${inputCls}`} />
          <button disabled={!form.title.trim() || !form.questions.trim()} onClick={saveExam} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2.5 hover:brightness-95 transition-all disabled:opacity-50">Save theory exam</button>
        </div>
      )}
      {myExams.length === 0 ? <EmptyState text="No theory exams set up yet." /> : (
        <div className="space-y-2">
          {myExams.map((e) => (
            <div key={e.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4 flex items-center justify-between gap-3 flex-wrap">
              <div>
                <div className="font-medium text-sm">{e.title}</div>
                <div className="text-xs text-[#6E8F80] mt-0.5">{e.subject} · {e.className} · {e.term} · /{e.maxMarks}</div>
                <div className={`text-xs mt-0.5 font-medium ${e.open ? "text-[#0B4F3C]" : "text-[#B0532B]"}`}>{e.open ? "UNLOCKED: students can read the questions in their portal" : "LOCKED: hidden from students"}</div>
              </div>
              <div className="flex items-center gap-3 flex-wrap">
                <button onClick={() => theoryTools.patch && theoryTools.patch(e.id, { open: !e.open })} className={`text-xs font-medium px-3 py-1.5 rounded-full text-white whitespace-nowrap ${e.open ? "bg-[#B0532B]" : "bg-[#0B4F3C]"}`}>{e.open ? "Lock questions" : "Unlock for students"}</button>
                <button onClick={() => setGradingExamId(e.id)} className="text-xs text-[#0B4F3C] hover:underline">Grade scripts</button>
                <button onClick={() => deleteExam(e.id)} className="text-[#B0532B] hover:text-[#8a3f21]"><Trash2 size={14} /></button>
              </div>
            </div>
          ))}
        </div>
      )}
    </Section>
  );
}

function TheoryGradingView({ exam, students, results, setResults, onBack }) {
  const resultsRef = useRef(results);
  resultsRef.current = results;
  const [scripts, setScripts] = useState({});
  const [photos, setPhotos] = useState({});
  const [photoBusy, setPhotoBusy] = useState(null);
  const [suggestions, setSuggestions] = useState({});
  const [scores, setScores] = useState({});

  const addPhotos = async (studentId, fileList) => {
    const files = Array.from(fileList || []);
    if (files.length === 0) return;
    setPhotoBusy(studentId);
    try {
      const added = [];
      for (const f of files) added.push(await compressScriptPhoto(f));
      setPhotos((p) => ({ ...p, [studentId]: [...(p[studentId] || []), ...added].slice(0, MAX_SCRIPT_PHOTOS) }));
    } catch (e) {
      console.error(e);
    }
    setPhotoBusy(null);
  };
  const removePhoto = (studentId, idx) =>
    setPhotos((p) => ({ ...p, [studentId]: (p[studentId] || []).filter((_, i) => i !== idx) }));

  const gradeStudent = async (studentId) => {
    const answer = (scripts[studentId] || "").trim();
    const pics = photos[studentId] || [];
    if (!answer && pics.length === 0) return;
    setSuggestions((s) => ({ ...s, [studentId]: { grading: true } }));
    try {
      const hasPhotos = pics.length > 0;
      const answerPart = hasPhotos
        ? `The student's answers are in the attached photo(s) of their handwritten script, in page order. First read the handwriting carefully and transcribe what the student wrote. If any word or figure is unclear, write [unclear] instead of guessing.${answer ? `\n\nADDITIONAL TYPED ANSWER:\n${answer}` : ""}`
        : `STUDENT'S ANSWER:\n${answer}`;
      const text = await callClaude(
        `You are grading a Nigerian secondary school student's theory exam script. Maximum obtainable marks: ${exam.maxMarks}.\n\nQUESTIONS:\n${exam.questions}\n\nMARKING SCHEME:\n${exam.markingScheme || "(none provided — use your best judgement based on the questions and typical curriculum expectations)"}\n\n${answerPart}\n\nReturn ONLY a JSON object in exactly this shape, with no markdown formatting and no extra text: {"transcription": "<what the student wrote, or an empty string if the script was typed>", "score": <number between 0 and ${exam.maxMarks}>, "feedback": "<one or two sentence justification for the score>"}`,
        { images: pics.map(({ mimeType, data }) => ({ mimeType, data })), asJson: true }
      );
      const clean = text.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);
      const score = Math.max(0, Math.min(Number(exam.maxMarks), Number(parsed.score) || 0));
      setSuggestions((s) => ({ ...s, [studentId]: { score, feedback: parsed.feedback, transcription: parsed.transcription, grading: false } }));
      setScores((sc) => ({ ...sc, [studentId]: score }));
      saveScore(studentId, score);
    } catch (e) {
      console.error(e);
      setSuggestions((s) => ({ ...s, [studentId]: { error: true, grading: false } }));
    }
  };

  const saveScore = (studentId, override) => {
    const raw = Number(override !== undefined ? override : scores[studentId]);
    if (Number.isNaN(raw)) return;
    const score = Math.max(0, Math.min(Number(exam.maxMarks), theoryMaxFor(exam.className), raw));
    if (resultSaver.fn) { resultSaver.fn(studentId, exam.subject, exam.term, { theory: score }); return; }
    const list = resultsRef.current;
    const existing = list.find((r) => r.studentId === studentId && r.subject === exam.subject && r.term === exam.term);
    const next = existing
      ? list.map((r) => r.id === existing.id ? { ...r, theory: score } : r)
      : [...list, { id: uid(), studentId, subject: exam.subject, term: exam.term, ca: "", theory: score }];
    resultsRef.current = next;
    setResults(next);
  };

  return (
    <Section title={`Grade — ${exam.title}`} action={<button onClick={onBack} className="text-xs text-[#6E8F80] hover:text-[#0B4F3C]">Back to theory exams</button>}>
      <div className="bg-[#F5F1E6] border border-[#EFE9DA] rounded-lg p-3 mb-4 text-xs text-[#6E8F80]">
        <p className="font-medium text-[#0B4F3C] mb-1">Questions</p>
        <p className="whitespace-pre-wrap">{exam.questions}</p>
      </div>
      {students.length === 0 ? <EmptyState text={`No students recorded in ${exam.className} yet.`} /> : (
        <div className="space-y-4">
          {students.map((s) => {
            const sug = suggestions[s.id];
            const pics = photos[s.id] || [];
            const existingResult = results.find((r) => r.studentId === s.id && r.subject === exam.subject && r.term === exam.term);
            const savedTheory = existingResult?.theory;
            const hasInput = pics.length > 0 || (scripts[s.id] || "").trim();
            return (
              <div key={s.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4">
                <p className="text-sm font-medium mb-2">{s.name}{savedTheory !== undefined && savedTheory !== "" ? <span className="text-xs text-[#0B4F3C] font-normal"> — saved: {savedTheory}/{exam.maxMarks}</span> : ""}</p>

                <div className="flex items-center gap-2 flex-wrap mb-2">
                  <label className={`text-xs border border-[#0B4F3C] text-[#0B4F3C] px-3 py-1.5 rounded-md cursor-pointer hover:bg-[#F5F1E6] ${pics.length >= MAX_SCRIPT_PHOTOS || photoBusy === s.id ? "opacity-50 pointer-events-none" : ""}`}>
                    {photoBusy === s.id ? "Preparing photo…" : "Upload photo of script"}
                    <input type="file" accept="image/*" multiple className="hidden" onChange={(e) => { addPhotos(s.id, e.target.files); e.target.value = ""; }} />
                  </label>
                  <span className="text-[10px] text-[#6E8F80]">Up to {MAX_SCRIPT_PHOTOS} photos, one page each, flat and well lit.</span>
                </div>
                {pics.length > 0 && (
                  <div className="flex gap-2 flex-wrap mb-2">
                    {pics.map((p, i) => (
                      <div key={i} className="relative">
                        <img src={p.preview} alt={`Page ${i + 1}`} className="h-20 w-16 object-cover rounded-md border border-[#EFE9DA]" />
                        <button onClick={() => removePhoto(s.id, i)} className="absolute -top-1.5 -right-1.5 bg-[#B0532B] text-white rounded-full p-0.5"><X size={12} /></button>
                      </div>
                    ))}
                  </div>
                )}

                <textarea placeholder="Or paste or type the student's script here…" value={scripts[s.id] || ""} onChange={(e) => setScripts((sc) => ({ ...sc, [s.id]: e.target.value }))} rows={2} className={`w-full ${inputCls} mb-2`} />
                <div className="flex items-center gap-2 flex-wrap">
                  <button disabled={sug?.grading || photoBusy === s.id || !hasInput} onClick={() => gradeStudent(s.id)} className="text-xs bg-[#0B4F3C] text-white px-3 py-1.5 rounded-md disabled:opacity-50">
                    {sug?.grading ? "Grading…" : "Grade with AI"}
                  </button>
                  {sug && !sug.grading && !sug.error && (
                    <>
                      <span className="text-xs text-[#6E8F80]">Score:</span>
                      <input type="number" min="0" max={exam.maxMarks} value={scores[s.id] ?? sug.score} onChange={(e) => setScores((sc) => ({ ...sc, [s.id]: e.target.value }))} className="w-16 border border-[#EFE9DA] rounded-md px-2 py-1 text-sm text-center focus:outline-none focus:border-[#C9A227]" />
                      <span className="text-xs text-[#6E8F80]">/{exam.maxMarks}</span>
                      <button onClick={() => saveScore(s.id)} className="text-xs bg-[#C9A227] text-[#0B4F3C] font-medium px-3 py-1 rounded-md hover:brightness-95 transition-all">Save changes</button>
                    </>
                  )}
                  {sug?.error && <span className="text-xs text-[#B0532B]">Couldn't grade that — try again{pics.length > 0 ? ", or retake the photo in better light." : "."}</span>}
                </div>
                {sug?.feedback && <p className="text-xs text-[#6E8F80] italic mt-2">AI note: {sug.feedback}</p>}
                {sug?.transcription && (
                  <details className="mt-2">
                    <summary className="text-xs text-[#0B4F3C] cursor-pointer">Check what the AI read from the script</summary>
                    <p className="text-xs text-[#6E8F80] mt-1 whitespace-pre-wrap">{sug.transcription}</p>
                  </details>
                )}
              </div>
            );
          })}
        </div>
      )}
    </Section>
  );
}

// ================= E-NOTES =================
const emptyNoteForm = (teacher) => ({ title: "", subject: teacher?.subjects?.[0] || "", className: teacher?.classes?.[0] || "", term: TERMS[0], content: "" });

function TeacherNotesTab({ teacher, notes, setNotes }) {
  const [creating, setCreating] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [form, setForm] = useState(emptyNoteForm(teacher));

  const myNotes = notes.filter((n) => n.teacherId === teacher.id).sort((a, b) => (b.createdAt || "").localeCompare(a.createdAt || ""));

  const startAdd = () => { setForm(emptyNoteForm(teacher)); setEditingId(null); setCreating(true); };
  const startEdit = (n) => { setForm({ title: n.title, subject: n.subject, className: n.className, term: n.term, content: n.content }); setEditingId(n.id); setCreating(true); };

  const save = () => {
    if (!form.title.trim() || !form.content.trim()) return;
    if (editingId) {
      setNotes(notes.map((n) => n.id === editingId ? { ...n, ...form } : n));
    } else {
      setNotes([...notes, { id: uid(), teacherId: teacher.id, ...form, createdAt: new Date().toISOString() }]);
    }
    setCreating(false);
    setEditingId(null);
  };
  const deleteNote = (id) => setNotes(notes.filter((n) => n.id !== id));

  return (
    <Section title="E-Notes" action={
      <button onClick={() => creating ? setCreating(false) : startAdd()} className="flex items-center gap-1.5 bg-[#0B4F3C] text-[#FBF8F1] text-sm px-3 py-1.5 rounded-md hover:bg-[#136B50] transition-colors">
        <Plus size={14} /> New note
      </button>
    }>
      {creating && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
          <input placeholder="Note title (e.g. Introduction to Fractions)" value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} className={`w-full ${inputCls}`} />
          <div className="grid grid-cols-2 gap-3">
            <select value={form.subject} onChange={(e) => setForm({ ...form, subject: e.target.value })} className={inputCls}>
              {teacher.subjects.map((s) => <option key={s} value={s}>{s}</option>)}
            </select>
            <select value={form.className} onChange={(e) => setForm({ ...form, className: e.target.value })} className={inputCls}>
              {teacher.classes.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
            <select value={form.term} onChange={(e) => setForm({ ...form, term: e.target.value })} className={`col-span-2 ${inputCls}`}>
              {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
            </select>
          </div>
          <textarea placeholder="Write the lecture note here…" value={form.content} onChange={(e) => setForm({ ...form, content: e.target.value })} rows={8} className={`w-full ${inputCls}`} />
          <button onClick={save} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2.5 hover:brightness-95 transition-all">{editingId ? "Save changes" : "Publish note"}</button>
        </div>
      )}
      {myNotes.length === 0 ? <EmptyState text="No notes published yet." /> : (
        <div className="space-y-2">
          {myNotes.map((n) => (
            <div key={n.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4">
              <div className="flex items-start justify-between">
                <div>
                  <p className="font-medium text-sm">{n.title}</p>
                  <p className="text-xs text-[#6E8F80] mt-0.5">{n.subject} · {n.className} · {n.term}</p>
                </div>
                <div className="flex items-center gap-2">
                  <button onClick={() => startEdit(n)} className="text-xs text-[#0B4F3C] hover:underline">Edit</button>
                  <button onClick={() => deleteNote(n.id)} className="text-[#B0532B] hover:text-[#8a3f21]"><Trash2 size={14} /></button>
                </div>
              </div>
              <p className="text-xs text-[#6E8F80] mt-2 line-clamp-2 whitespace-pre-wrap">{n.content}</p>
            </div>
          ))}
        </div>
      )}
    </Section>
  );
}

// ================= LIVE CLASSES =================
const emptyLiveClassForm = (teacher) => ({ title: "", subject: teacher?.subjects?.[0] || "", className: teacher?.classes?.[0] || "", term: TERMS[0], dateTime: "", link: "", details: "" });

function TeacherLiveClassesTab({ teacher, liveClasses, setLiveClasses }) {
  const [creating, setCreating] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [form, setForm] = useState(emptyLiveClassForm(teacher));

  const myClasses = liveClasses.filter((c) => c.teacherId === teacher.id).sort((a, b) => (a.dateTime || "").localeCompare(b.dateTime || ""));

  const startAdd = () => { setForm(emptyLiveClassForm(teacher)); setEditingId(null); setCreating(true); };
  const startEdit = (c) => { setForm({ title: c.title, subject: c.subject, className: c.className, term: c.term, dateTime: c.dateTime, link: c.link, details: c.details || "" }); setEditingId(c.id); setCreating(true); };

  const save = () => {
    if (!form.title.trim() || !form.dateTime || !form.link.trim()) return;
    if (editingId) {
      setLiveClasses(liveClasses.map((c) => c.id === editingId ? { ...c, ...form } : c));
    } else {
      setLiveClasses([...liveClasses, { id: uid(), teacherId: teacher.id, ...form }]);
    }
    setCreating(false);
    setEditingId(null);
  };
  const deleteClass = (id) => setLiveClasses(liveClasses.filter((c) => c.id !== id));

  return (
    <Section title="Live Classes" action={
      <button onClick={() => creating ? setCreating(false) : startAdd()} className="flex items-center gap-1.5 bg-[#0B4F3C] text-[#FBF8F1] text-sm px-3 py-1.5 rounded-md hover:bg-[#136B50] transition-colors">
        <Plus size={14} /> Schedule class
      </button>
    }>
      <p className="text-xs text-[#6E8F80] mb-3">This schedules a class with a link to your video platform of choice (Zoom, Google Meet, WhatsApp video, etc.) — it doesn't host video calls itself.</p>
      {creating && (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 mb-4 space-y-3">
          <input placeholder="Class title (e.g. Algebra Revision)" value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} className={`w-full ${inputCls}`} />
          <div className="grid grid-cols-2 gap-3">
            <select value={form.subject} onChange={(e) => setForm({ ...form, subject: e.target.value })} className={inputCls}>
              {teacher.subjects.map((s) => <option key={s} value={s}>{s}</option>)}
            </select>
            <select value={form.className} onChange={(e) => setForm({ ...form, className: e.target.value })} className={inputCls}>
              {teacher.classes.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
            <input type="datetime-local" value={form.dateTime} onChange={(e) => setForm({ ...form, dateTime: e.target.value })} className={inputCls} />
            <select value={form.term} onChange={(e) => setForm({ ...form, term: e.target.value })} className={inputCls}>
              {TERMS.map((t) => <option key={t} value={t}>{t}</option>)}
            </select>
          </div>
          <input placeholder="Meeting link (Zoom, Google Meet, etc.)" value={form.link} onChange={(e) => setForm({ ...form, link: e.target.value })} className={`w-full ${inputCls}`} />
          <textarea placeholder="Notes for students (optional)" value={form.details} onChange={(e) => setForm({ ...form, details: e.target.value })} rows={2} className={`w-full ${inputCls}`} />
          <button onClick={save} className="w-full bg-[#C9A227] text-[#0B4F3C] font-medium text-sm rounded-md py-2.5 hover:brightness-95 transition-all">{editingId ? "Save changes" : "Schedule class"}</button>
        </div>
      )}
      {myClasses.length === 0 ? <EmptyState text="No live classes scheduled yet." /> : (
        <div className="space-y-2">
          {myClasses.map((c) => {
            const isPast = c.dateTime && new Date(c.dateTime) < new Date();
            return (
              <div key={c.id} className={`bg-white border rounded-lg p-4 ${isPast ? "border-[#EFE9DA] opacity-60" : "border-[#EFE9DA]"}`}>
                <div className="flex items-start justify-between">
                  <div>
                    <p className="font-medium text-sm">{c.title}</p>
                    <p className="text-xs text-[#6E8F80] mt-0.5">{c.subject} · {c.className} · {c.dateTime ? new Date(c.dateTime).toLocaleString("en-GB", { dateStyle: "medium", timeStyle: "short" }) : "No time set"}</p>
                  </div>
                  <div className="flex items-center gap-2">
                    <button onClick={() => startEdit(c)} className="text-xs text-[#0B4F3C] hover:underline">Edit</button>
                    <button onClick={() => deleteClass(c.id)} className="text-[#B0532B] hover:text-[#8a3f21]"><Trash2 size={14} /></button>
                  </div>
                </div>
                {isPast && <span className="text-[10px] text-[#6E8F80] bg-[#F5F1E6] px-2 py-0.5 rounded-full mt-2 inline-block">Ended</span>}
              </div>
            );
          })}
        </div>
      )}
    </Section>
  );
}

// ================= PARENT =================
function ParentView({ student: selected, attendance, results, feeLedger, exams, examAttempts, notes, liveClasses, busRoutes, hostels, onOpenReportCard, onOpenBill, onOpenReceipt }) {
  if (!selected) return <div className="max-w-md mx-auto px-4 py-8"><EmptyState text="Student not found. Please log out and log in again." /></div>;

  const studentAttendance = attendance.filter((a) => a.studentId === selected.id);
  const present = studentAttendance.filter((a) => a.status === "Present").length;
  const attendanceRate = studentAttendance.length ? Math.round((present / studentAttendance.length) * 100) : null;
  const cbtOnlyRows = [];
  exams.forEach((e) => {
    if (!examAttempts.some((a) => a.examId === e.id && a.studentId === selected.id)) return;
    const has = results.some((r) => r.studentId === selected.id && normKey(r.subject) === normKey(e.subject) && normKey(r.term) === normKey(e.term))
      || cbtOnlyRows.some((r) => normKey(r.subject) === normKey(e.subject) && normKey(r.term) === normKey(e.term));
    if (!has) cbtOnlyRows.push({ id: `cbt-${e.id}`, studentId: selected.id, subject: e.subject, term: e.term, ca: "", theory: "" });
  });
  const studentResults = [...results.filter((r) => r.studentId === selected.id), ...cbtOnlyRows];
  const studentNotes = notes.filter((n) => n.className === selected.className).sort((a, b) => (b.createdAt || "").localeCompare(a.createdAt || ""));
  const studentLiveClasses = liveClasses.filter((c) => c.className === selected.className).sort((a, b) => (a.dateTime || "").localeCompare(b.dateTime || ""));

  return (
    <div className="max-w-2xl mx-auto px-4 py-5">
      <div className="bg-[#0B4F3C] text-white rounded-lg p-5 mb-6">
        <div className="font-serif text-xl">{selected.name}</div>
        <div className="text-[#8FB5A5] text-sm mt-1">{selected.className} · Adm. No. {selected.admissionNo}</div>
      </div>
      <Section title="Attendance">
        {attendanceRate === null ? <EmptyState text="No attendance recorded yet." /> : (
          <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 flex items-center justify-between">
            <span className="text-sm text-[#6E8F80]">{present} of {studentAttendance.length} days present</span>
            <span className="font-serif text-2xl text-[#0B4F3C]">{attendanceRate}%</span>
          </div>
        )}
      </Section>
      <Section title="Results">
        {studentResults.length === 0 ? <EmptyState text="No results entered yet." /> : isCommentClass(selected.className) ? (
          <>
            <div className="bg-white border border-[#EFE9DA] rounded-lg overflow-hidden mb-3">
              <table className="w-full text-sm">
                <thead><tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                  <th className="text-left px-3 py-2.5">Subject</th><th className="text-left px-3 py-2.5">Term</th><th className="text-left px-3 py-2.5">Teacher's comment</th>
                </tr></thead>
                <tbody>
                  {studentResults.filter((r) => isCommentResult(r) && r.comment).map((r) => (
                    <tr key={r.id} className="border-t border-[#EFE9DA] align-top">
                      <td className="px-3 py-2.5">{r.subject}</td>
                      <td className="px-3 py-2.5 text-[#6E8F80] whitespace-nowrap">{r.term}</td>
                      <td className="px-3 py-2.5">{r.comment}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="flex flex-wrap gap-2">
              {TERMS.filter((t) => studentResults.some((r) => r.term === t)).map((t) => (
                <button key={t} onClick={() => onOpenReportCard(selected.id, t)}
                  className="flex items-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-1.5 rounded-full hover:bg-[#0B4F3C]/5 transition-colors">
                  <Printer size={12} /> {t} report card
                </button>
              ))}
            </div>
          </>
        ) : (
          <>
            <div className="bg-white border border-[#EFE9DA] rounded-lg overflow-hidden mb-3">
              <table className="w-full text-sm">
                <thead><tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                  <th className="text-left px-3 py-2.5">Subject</th><th className="text-left px-3 py-2.5">Term</th>
                  <th className="text-left px-3 py-2.5">C.A</th><th className="text-left px-3 py-2.5">CBT</th><th className="text-left px-3 py-2.5">Theory</th><th className="text-left px-3 py-2.5">Total</th>
                </tr></thead>
                <tbody>
                  {studentResults.filter((r) => !isCommentResult(r)).map((r) => {
                    const cbt = getCbtScore(selected.id, r.subject, r.term, exams, examAttempts);
                    const total = resultTotal(r, cbt);
                    return (
                      <tr key={r.id} className="border-t border-[#EFE9DA]">
                        <td className="px-3 py-2.5">{r.subject}</td>
                        <td className="px-3 py-2.5 text-[#6E8F80]">{r.term}</td>
                        <td className="px-3 py-2.5">{r.ca || 0}</td>
                        <td className="px-3 py-2.5">{cbt === null ? "—" : cbt}</td>
                        <td className="px-3 py-2.5">{r.theory || 0}</td>
                        <td className="px-3 py-2.5 font-medium">{total}/100</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            <div className="flex flex-wrap gap-2">
              {TERMS.filter((t) => studentResults.some((r) => r.term === t)).map((t) => (
                <button key={t} onClick={() => onOpenReportCard(selected.id, t)}
                  className="flex items-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-1.5 rounded-full hover:bg-[#0B4F3C]/5 transition-colors">
                  <Printer size={12} /> {t} report card
                </button>
              ))}
            </div>
          </>
        )}
      </Section>
      <Section title="Fees">
        {(() => {
          const studentEntries = ledgerFor(selected.id, feeLedger);
          const accountTotals = ledgerTotals(studentEntries);
          if (studentEntries.length === 0) return <EmptyState text="No fee records yet." />;
          return (
            <>
              <div className="grid grid-cols-3 gap-2 mb-3">
                <div className="bg-white border border-[#EFE9DA] rounded-lg p-3 text-center">
                  <p className="text-[10px] text-[#6E8F80] uppercase">Charged</p>
                  <p className="text-sm font-medium text-[#1D2B26]">₦{accountTotals.charged.toLocaleString()}</p>
                </div>
                <div className="bg-white border border-[#EFE9DA] rounded-lg p-3 text-center">
                  <p className="text-[10px] text-[#6E8F80] uppercase">Paid</p>
                  <p className="text-sm font-medium text-[#1D2B26]">₦{accountTotals.paid.toLocaleString()}</p>
                </div>
                <div className={`rounded-lg p-3 text-center border ${accountTotals.balance > 0 ? "bg-[#B0532B]/5 border-[#B0532B]/30" : "bg-white border-[#EFE9DA]"}`}>
                  <p className="text-[10px] text-[#6E8F80] uppercase">Balance</p>
                  <p className={`text-sm font-medium ${accountTotals.balance > 0 ? "text-[#B0532B]" : "text-[#0B4F3C]"}`}>{accountTotals.balance > 0 ? `₦${accountTotals.balance.toLocaleString()}` : "Clear"}</p>
                </div>
              </div>
              <p className="text-[11px] text-[#6E8F80] mb-3">This balance covers all terms — a part-payment made in any term reduces it, even if it started as a previous term's bill.</p>
              <div className="flex flex-wrap gap-2 mb-3">
                {TERMS.map((t) => (
                  <button key={t} onClick={() => onOpenBill(selected.id, t)} className="flex items-center gap-1.5 text-xs border border-[#0B4F3C]/30 text-[#0B4F3C] px-3 py-1.5 rounded-full hover:bg-[#0B4F3C]/5 transition-colors">
                    <Printer size={12} /> {t} bill
                  </button>
                ))}
              </div>
              <div className="bg-white border border-[#EFE9DA] rounded-lg overflow-hidden">
                <table className="w-full text-xs">
                  <tbody>
                    {studentEntries.map((e) => (
                      <tr key={e.id} className="border-t border-[#EFE9DA] first:border-t-0">
                        <td className="px-3 py-2 text-[#6E8F80] whitespace-nowrap">{e.date}</td>
                        <td className="px-3 py-2">{e.description}</td>
                        <td className={`px-3 py-2 text-right whitespace-nowrap ${e.type === "payment" ? "text-[#0B4F3C]" : "text-[#B0532B]"}`}>
                          {e.type === "payment" ? `+₦${Number(e.amount).toLocaleString()}` : `₦${Number(e.amount).toLocaleString()}`}
                        </td>
                        <td className="px-2 py-2 text-right">
                          {e.type === "payment" && onOpenReceipt && (
                            <button onClick={() => onOpenReceipt(selected.id, e.id)} className="flex items-center gap-1 text-[#0B4F3C] hover:underline ml-auto"><Printer size={11} /> Receipt</button>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          );
        })()}
      </Section>

      {(() => {
        const route = (busRoutes || []).find((r) => r.id === selected.busRouteId);
        if (!route) return null;
        return (
          <Section title="School Bus">
            <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 text-sm space-y-1.5">
              <div><span className="text-[#6E8F80]">Route: </span><span className="font-medium">{route.name}</span></div>
              {selected.busPickup && <div><span className="text-[#6E8F80]">Pickup point: </span><span className="font-medium">{selected.busPickup}</span></div>}
              {route.driverName && <div><span className="text-[#6E8F80]">Driver: </span><span className="font-medium">{route.driverName}</span></div>}
              {route.driverPhone && <div><span className="text-[#6E8F80]">Driver's phone: </span><a href={`tel:${route.driverPhone}`} className="font-medium text-[#0B4F3C] underline">{route.driverPhone}</a></div>}
              {Number(selected.busFee) > 0 && <div><span className="text-[#6E8F80]">Bus fee per term: </span><span className="font-medium">{naira(selected.busFee)}</span></div>}
            </div>
          </Section>
        );
      })()}

      {(() => {
        const hostel = (hostels || []).find((h) => h.id === selected.hostelId);
        if (!hostel) return null;
        return (
          <Section title="Hostel">
            <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 text-sm space-y-1.5">
              <div><span className="text-[#6E8F80]">Hostel: </span><span className="font-medium">{hostel.name}</span></div>
              {selected.hostelRoom && <div><span className="text-[#6E8F80]">Room / bed: </span><span className="font-medium">{selected.hostelRoom}</span></div>}
              {hostel.wardenName && <div><span className="text-[#6E8F80]">Hostel master/matron: </span><span className="font-medium">{hostel.wardenName}</span></div>}
              {hostel.wardenPhone && <div><span className="text-[#6E8F80]">Phone: </span><a href={`tel:${hostel.wardenPhone}`} className="font-medium text-[#0B4F3C] underline">{hostel.wardenPhone}</a></div>}
              {Number(selected.hostelFee) > 0 && <div><span className="text-[#6E8F80]">Hostel fee per term: </span><span className="font-medium">{naira(selected.hostelFee)}</span></div>}
            </div>
          </Section>
        );
      })()}

      <Section title="Live Classes">
        {studentLiveClasses.length === 0 ? <EmptyState text="No live classes scheduled for this class yet." /> : (
          <div className="space-y-2">
            {studentLiveClasses.map((c) => <LiveClassCard key={c.id} liveClass={c} />)}
          </div>
        )}
      </Section>

      <Section title="E-Notes">
        {studentNotes.length === 0 ? <EmptyState text="No notes have been published for this class yet." /> : (
          <div className="space-y-2">
            {studentNotes.map((n) => <NoteCard key={n.id} note={n} />)}
          </div>
        )}
      </Section>

      <ChangePinCard student={selected} />
    </div>
  );
}

// Lets a logged-in parent change the PIN themselves.
function ChangePinCard({ student }) {
  const [open, setOpen] = useState(false);
  const [cur, setCur] = useState("");
  const [n1, setN1] = useState("");
  const [n2, setN2] = useState("");
  const [msg, setMsg] = useState("");
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);
  const submit = async () => {
    setErr(""); setMsg("");
    if (!/^\d{4,6}$/.test(n1)) return setErr("New PIN must be 4 to 6 digits (numbers only).");
    if (n1 !== n2) return setErr("The two new PINs don't match.");
    setBusy(true);
    try {
      const list = await latestStudents([student]);
      const st = list.find((s) => s.id === student.id) || student;
      if ((await hashCode(cur)) !== st.pinHash) throw new Error("Your current PIN is not correct.");
      const pinHash = await hashCode(n1);
      const at = new Date().toISOString();
      const ok = await patchItem("students", student.id, { pinHash, pinResetBy: "parent", pinResetAt: at });
      if (!ok) throw new Error("Could not save the new PIN. Check your internet and try again.");
      await upsertItem("pinVault", student.id, { id: student.id, pin: n1, by: "parent", at });
      setCur(""); setN1(""); setN2(""); setOpen(false);
      setMsg("Your PIN has been changed. Use the new PIN the next time you log in.");
    } catch (e) {
      setErr(e.message || "Something went wrong. Please try again.");
    }
    setBusy(false);
  };
  return (
    <div className="max-w-sm mt-6 mb-8">
      {msg && <p className="text-xs text-[#0B4F3C] mb-2">{msg}</p>}
      {!open ? (
        <button onClick={() => { setOpen(true); setMsg(""); }} className="text-xs text-[#0B4F3C] hover:underline flex items-center gap-1"><KeyRound size={12} /> Change my PIN</button>
      ) : (
        <div className="bg-white border border-[#EFE9DA] rounded-lg p-4 space-y-2">
          <p className="text-sm font-medium text-[#1D2B26]">Change PIN</p>
          <input type="password" inputMode="numeric" placeholder="Current PIN" value={cur} onChange={(e) => setCur(e.target.value)} className={`w-full ${inputCls}`} />
          <input type="password" inputMode="numeric" placeholder="New PIN (4 to 6 digits)" value={n1} onChange={(e) => setN1(e.target.value)} className={`w-full ${inputCls}`} />
          <input type="password" inputMode="numeric" placeholder="Repeat new PIN" value={n2} onChange={(e) => setN2(e.target.value)} className={`w-full ${inputCls}`} />
          {err && <p className="text-xs text-[#B0532B]">{err}</p>}
          <div className="flex gap-2">
            <button disabled={busy} onClick={submit} className="flex-1 bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2 disabled:opacity-60">{busy ? "Saving…" : "Save new PIN"}</button>
            <button onClick={() => { setOpen(false); setErr(""); }} className="text-xs text-[#6E8F80] px-2">Cancel</button>
          </div>
        </div>
      )}
    </div>
  );
}
// ================= REPORT CARD (PRINT) =================
// A signature line: shows the uploaded signature picture (if any) above the line, with the signer's name.
function SignatureLine({ label, name, image }) {
  return (
    <div>
      <div className="h-14 flex items-end justify-center pb-1">
        {image ? <img src={image} alt="" className="max-h-12 max-w-full object-contain" /> : null}
      </div>
      <div className="border-t border-[#1D2B26] pt-1.5 text-[#6E8F80]">
        {label}
        {name ? <span className="block text-[#1D2B26] text-xs mt-0.5">{name}</span> : null}
      </div>
    </div>
  );
}

function ReportCardPrint({ student, term, results, attendance, feeLedger, exams, examAttempts, schoolSettings, onBack }) {
  if (!student) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#FBF8F1]">
        <div className="text-center">
          <p className="text-[#6E8F80] mb-3">Student not found.</p>
          <button onClick={onBack} className="text-sm text-[#0B4F3C] underline">Go back</button>
        </div>
      </div>
    );
  }

  const totalForSubjectTerm = (subject, t) => {
    const r = findResultRow(results, student.id, subject, t, exams, examAttempts);
    if (!r) return null;
    const cbt = getCbtScore(student.id, subject, t, exams, examAttempts);
    return resultTotal(r, cbt);
  };

  const cbtSubjectsOf = (t) => exams
    .filter((e) => (t ? normKey(e.term) === normKey(t) : true) && examAttempts.some((a) => a.examId === e.id && a.studentId === student.id))
    .map((e) => e.subject);
  // Only show subjects that belong to the student's class (old saved scores for removed subjects stay hidden)
  const isClassSubject = (subject) => CLASS_GROUP[student.className] === "ss" || subjectsForStudent(student).includes(subject);
  const subjectsInTerm = [...new Set([
    ...results.filter((r) => r.studentId === student.id && r.term === term).map((r) => r.subject),
    ...cbtSubjectsOf(term),
  ])].filter(isClassSubject);
  const termRows = subjectsInTerm.map((subject) => ({ subject, total: totalForSubjectTerm(subject, term) }));
  const average = termRows.length ? (termRows.reduce((sum, row) => sum + row.total, 0) / termRows.length).toFixed(1) : null;

  const isThirdTerm = term === "3rd Term";
  const allSubjects = isThirdTerm ? [...new Set([
    ...results.filter((r) => r.studentId === student.id).map((r) => r.subject),
    ...cbtSubjectsOf(null),
  ])].filter(isClassSubject) : [];
  const cumulativeRows = isThirdTerm ? allSubjects.map((subject) => {
    const perTerm = TERMS.map((t) => totalForSubjectTerm(subject, t)).filter((v) => v !== null);
    return { subject, average: perTerm.length ? (perTerm.reduce((a, b) => a + b, 0) / perTerm.length).toFixed(1) : null };
  }).filter((r) => r.average !== null) : [];
  const cumulativeAverage = cumulativeRows.length ? (cumulativeRows.reduce((sum, r) => sum + Number(r.average), 0) / cumulativeRows.length).toFixed(1) : null;

  const studentAttendance = attendance.filter((a) => a.studentId === student.id);
  const present = studentAttendance.filter((a) => a.status === "Present").length;
  const attendanceRate = studentAttendance.length ? Math.round((present / studentAttendance.length) * 100) : null;
  const accountBalance = ledgerTotals(ledgerFor(student.id, feeLedger));
  const today = new Date().toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" });

  // Creche: comment-based progress report (no scores, grades, totals or averages)
  if (isCommentClass(student.className)) {
    const commentFor = (subject) => {
      const r = results.find((rr) => rr.studentId === student.id && rr.subject === subject && rr.term === term);
      return r && isCommentResult(r) ? r.comment : "";
    };
    const anyComment = subjectsForClass(student.className).some((subj) => commentFor(subj));
    return (
      <div className="min-h-screen bg-[#E9E4D6] py-6 px-3">
        <style>{"@media print { .no-print { display: none !important; } .report-page { box-shadow: none !important; margin: 0 !important; } body { background: white !important; } }"}</style>
        <div className="no-print max-w-2xl mx-auto flex items-center justify-between mb-4">
          <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline">
            <ArrowLeft size={14} /> Back
          </button>
          <button onClick={() => window.print()} className="flex items-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium px-4 py-2 rounded-md hover:bg-[#136B50] transition-colors">
            <Printer size={14} /> Print / Save as PDF
          </button>
        </div>
        <div className="report-page max-w-2xl mx-auto bg-white shadow-lg rounded-lg p-8">
          <div className="text-center border-b-2 border-[#0B4F3C] pb-4 mb-5">
            {SCHOOL.bismillah && <p className="text-[#C9A227] text-xs tracking-[0.25em] uppercase mb-1">Bismillah</p>}
            <h1 className="font-serif text-2xl text-[#0B4F3C]">{SCHOOL.name}</h1>
            <p className="text-[#6E8F80] text-xs mt-1">Ota, Ogun State, Nigeria</p>
            <p className="text-[#1D2B26] text-sm font-medium mt-3 tracking-wide uppercase">Creche Progress Report — {term}</p>
          </div>
          <div className="grid grid-cols-2 gap-x-6 gap-y-1.5 text-sm mb-6">
            <div><span className="text-[#6E8F80]">Name: </span><span className="font-medium">{student.name}</span></div>
            <div><span className="text-[#6E8F80]">Admission No: </span><span className="font-medium">{student.admissionNo}</span></div>
            <div><span className="text-[#6E8F80]">Class: </span><span className="font-medium">{student.className}</span></div>
            <div><span className="text-[#6E8F80]">Date: </span><span className="font-medium">{today}</span></div>
          </div>
          {!anyComment ? (
            <p className="text-sm text-[#6E8F80] italic mb-6">No comments have been entered for {term} yet.</p>
          ) : (
            <table className="w-full text-sm mb-6 border-collapse">
              <thead>
                <tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                  <th className="text-left px-3 py-2 border border-[#EFE9DA] w-1/3">Subject</th>
                  <th className="text-left px-3 py-2 border border-[#EFE9DA]">Teacher's Comment</th>
                </tr>
              </thead>
              <tbody>
                {subjectsForClass(student.className).map((subj) => (
                  <tr key={subj} className="align-top">
                    <td className="px-3 py-3 border border-[#EFE9DA] font-medium">{subj}</td>
                    <td className="px-3 py-3 border border-[#EFE9DA]">{commentFor(subj) || <span className="text-[#6E8F80] italic">—</span>}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
          <div className="grid grid-cols-2 gap-4 mb-8 text-sm">
            <div className="border border-[#EFE9DA] rounded-md p-3">
              <p className="text-[#6E8F80] text-xs uppercase mb-1">Attendance</p>
              <p className="font-medium">{attendanceRate === null ? "No record" : `${present}/${studentAttendance.length} days (${attendanceRate}%)`}</p>
            </div>
            <div className="border border-[#EFE9DA] rounded-md p-3">
              <p className="text-[#6E8F80] text-xs uppercase mb-1">Account Balance</p>
              <p className="font-medium">
                {accountBalance.charged === 0 && accountBalance.paid === 0 ? "No record" : (accountBalance.balance <= 0 ? "Fully paid" : `₦${accountBalance.balance.toLocaleString()} owing`)}
              </p>
            </div>
          </div>
          <div className="grid grid-cols-2 gap-8 mt-10 text-sm">
            <SignatureLine label="Class Teacher's Signature" name={((schoolSettings && schoolSettings.classTeachers) || {})[student.className]?.name} image={((schoolSettings && schoolSettings.classTeachers) || {})[student.className]?.signature} />
            <SignatureLine label="Principal's Signature" name={schoolSettings && schoolSettings.principalName} image={schoolSettings && schoolSettings.principalSignature} />
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[#E9E4D6] py-6 px-3">
      <style>{"@media print { .no-print { display: none !important; } .report-page { box-shadow: none !important; margin: 0 !important; } body { background: white !important; } }"}</style>

      <div className="no-print max-w-2xl mx-auto flex items-center justify-between mb-4">
        <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline">
          <ArrowLeft size={14} /> Back
        </button>
        <button onClick={() => window.print()} className="flex items-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium px-4 py-2 rounded-md hover:bg-[#136B50] transition-colors">
          <Printer size={14} /> Print / Save as PDF
        </button>
      </div>

      <div className="report-page max-w-2xl mx-auto bg-white shadow-lg rounded-lg p-8">
        <div className="text-center border-b-2 border-[#0B4F3C] pb-4 mb-5">
          {SCHOOL.bismillah && <p className="text-[#C9A227] text-xs tracking-[0.25em] uppercase mb-1">Bismillah</p>}
          <h1 className="font-serif text-2xl text-[#0B4F3C]">{SCHOOL.name}</h1>
          <p className="text-[#6E8F80] text-xs mt-1">Ota, Ogun State, Nigeria</p>
          <p className="text-[#1D2B26] text-sm font-medium mt-3 tracking-wide uppercase">Student Report Card — {term}</p>
        </div>

        <div className="grid grid-cols-2 gap-x-6 gap-y-1.5 text-sm mb-6">
          <div><span className="text-[#6E8F80]">Name: </span><span className="font-medium">{student.name}</span></div>
          <div><span className="text-[#6E8F80]">Admission No: </span><span className="font-medium">{student.admissionNo}</span></div>
          <div><span className="text-[#6E8F80]">Class: </span><span className="font-medium">{student.className}{student.department ? ` (${student.department})` : ""}</span></div>
          <div><span className="text-[#6E8F80]">Date: </span><span className="font-medium">{today}</span></div>
        </div>

        {termRows.length === 0 ? (
          <p className="text-sm text-[#6E8F80] italic mb-6">No results have been entered for {term} yet.</p>
        ) : (
          <table className="w-full text-sm mb-6 border-collapse">
            <thead>
              <tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                <th className="text-left px-3 py-2 border border-[#EFE9DA]">Subject</th>
                <th className="text-left px-3 py-2 border border-[#EFE9DA]">Total /100</th>
                <th className="text-left px-3 py-2 border border-[#EFE9DA]">Grade</th>
                <th className="text-left px-3 py-2 border border-[#EFE9DA]">Remark</th>
              </tr>
            </thead>
            <tbody>
              {termRows.map((row) => {
                const g = gradeFor(row.total);
                return (
                  <tr key={row.subject}>
                    <td className="px-3 py-2 border border-[#EFE9DA]">{row.subject}</td>
                    <td className="px-3 py-2 border border-[#EFE9DA]">{row.total}/100</td>
                    <td className="px-3 py-2 border border-[#EFE9DA] font-medium">{g.grade}</td>
                    <td className="px-3 py-2 border border-[#EFE9DA] text-[#6E8F80]">{g.remark}</td>
                  </tr>
                );
              })}
              <tr className="bg-[#F5F1E6] font-medium">
                <td className="px-3 py-2 border border-[#EFE9DA]">Average</td>
                <td className="px-3 py-2 border border-[#EFE9DA]" colSpan={3}>{average}/100 — {gradeFor(average).grade} ({gradeFor(average).remark})</td>
              </tr>
            </tbody>
          </table>
        )}

        {isThirdTerm && cumulativeRows.length > 0 && (
          <div className="mb-6">
            <p className="text-xs font-medium text-[#0B4F3C] uppercase tracking-wide mb-2">Annual Summary — Average of 1st, 2nd &amp; 3rd Term</p>
            <table className="w-full text-sm border-collapse">
              <thead>
                <tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                  <th className="text-left px-3 py-2 border border-[#EFE9DA]">Subject</th>
                  <th className="text-left px-3 py-2 border border-[#EFE9DA]">Annual Average /100</th>
                  <th className="text-left px-3 py-2 border border-[#EFE9DA]">Grade</th>
                </tr>
              </thead>
              <tbody>
                {cumulativeRows.map((row) => {
                  const g = gradeFor(row.average);
                  return (
                    <tr key={row.subject}>
                      <td className="px-3 py-2 border border-[#EFE9DA]">{row.subject}</td>
                      <td className="px-3 py-2 border border-[#EFE9DA]">{row.average}/100</td>
                      <td className="px-3 py-2 border border-[#EFE9DA] font-medium">{g.grade}</td>
                    </tr>
                  );
                })}
                <tr className="bg-[#F5F1E6] font-medium">
                  <td className="px-3 py-2 border border-[#EFE9DA]">Overall Annual Average</td>
                  <td className="px-3 py-2 border border-[#EFE9DA]" colSpan={2}>{cumulativeAverage}/100 — {gradeFor(cumulativeAverage).grade} ({gradeFor(cumulativeAverage).remark})</td>
                </tr>
              </tbody>
            </table>
          </div>
        )}

        <div className="grid grid-cols-2 gap-4 mb-8 text-sm">
          <div className="border border-[#EFE9DA] rounded-md p-3">
            <p className="text-[#6E8F80] text-xs uppercase mb-1">Attendance</p>
            <p className="font-medium">{attendanceRate === null ? "No record" : `${present}/${studentAttendance.length} days (${attendanceRate}%)`}</p>
          </div>
          <div className="border border-[#EFE9DA] rounded-md p-3">
            <p className="text-[#6E8F80] text-xs uppercase mb-1">Account Balance</p>
            <p className="font-medium">
              {accountBalance.charged === 0 && accountBalance.paid === 0 ? "No record" : (accountBalance.balance <= 0 ? "Fully paid" : `₦${accountBalance.balance.toLocaleString()} owing`)}
            </p>
          </div>
        </div>

        <div className="grid grid-cols-2 gap-8 mt-10 text-sm">
          <SignatureLine label="Class Teacher's Signature" name={((schoolSettings && schoolSettings.classTeachers) || {})[student.className]?.name} image={((schoolSettings && schoolSettings.classTeachers) || {})[student.className]?.signature} />
          <SignatureLine label="Principal's Signature" name={schoolSettings && schoolSettings.principalName} image={schoolSettings && schoolSettings.principalSignature} />
        </div>
      </div>
    </div>
  );
    }
// ================= STUDENT =================
// ---------- Exam safety: full screen, tab-switch watch, copy/paste block ----------
const MAX_VIOLATIONS = 3;
const FS_SUPPORTED = typeof document !== "undefined" && !!document.documentElement.requestFullscreen;
const enterFullscreen = () => {
  try { if (FS_SUPPORTED && !document.fullscreenElement) document.documentElement.requestFullscreen().catch(() => {}); } catch (e) { /* ignore */ }
};
const exitFullscreen = () => {
  try { if (document.fullscreenElement) document.exitFullscreen().catch(() => {}); } catch (e) { /* ignore */ }
};
const clearClipboard = () => {
  try { navigator.clipboard && navigator.clipboard.writeText(" ").catch(() => {}); } catch (e) { /* ignore */ }
};

function StudentView({ student, exams, examAttempts, addExamAttempt, reloadExams, theoryExams, reloadTheoryExams, notes, liveClasses }) {
  const [activeExamId, setActiveExamId] = useState(null);
  const [tab, setTab] = useState("cbt");

  useEffect(() => {
    if (!reloadExams || activeExamId) return undefined;
    const tick = () => { reloadExams(); if (reloadTheoryExams) reloadTheoryExams(); };
    tick();
    const id = setInterval(tick, 15000);
    return () => clearInterval(id);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeExamId]);

  if (!student) return <div className="max-w-md mx-auto px-4 py-10"><EmptyState text="Your account could not be found. Contact admin." /></div>;

  if (activeExamId) {
    const exam = exams.find((e) => e.id === activeExamId);
    return <ExamTaker exam={exam} student={student} examAttempts={examAttempts} addExamAttempt={addExamAttempt} onDone={() => setActiveExamId(null)} />;
  }

  const hasAttempt = (examId) => examAttempts.some((a) => a.studentId === student.id && a.examId === examId);
  const myExams = exams.filter((e) => e.className === student.className && (e.open || hasAttempt(e.id)));
  const myTheory = (theoryExams || []).filter((t) => t.open && t.className === student.className && subjectsForStudent(student).includes(t.subject));
  const attemptFor = (examId) => examAttempts.find((a) => a.studentId === student.id && a.examId === examId);
  const myNotes = notes.filter((n) => n.className === student.className).sort((a, b) => (b.createdAt || "").localeCompare(a.createdAt || ""));
  const myLiveClasses = liveClasses.filter((c) => c.className === student.className).sort((a, b) => (a.dateTime || "").localeCompare(b.dateTime || ""));

  return (
    <div className="max-w-2xl mx-auto px-4 py-5">
      <div className="text-sm text-[#6E8F80] mb-4">Welcome, <span className="text-[#0B4F3C] font-medium">{student.name}</span> · {student.className}</div>
      <div className="flex gap-1 mb-4 bg-[#EFE9DA] p-1 rounded-lg w-fit overflow-x-auto max-w-full">
        {[{ key: "cbt", label: "CBT Exams" }, { key: "theory", label: "Theory Questions" }, { key: "notes", label: "E-Notes" }, { key: "live", label: "Live Classes" }].map((t) => (
          <button key={t.key} onClick={() => setTab(t.key)} className={`px-4 py-2 text-sm rounded-md whitespace-nowrap transition-colors ${tab === t.key ? "bg-[#0B4F3C] text-[#FBF8F1]" : "text-[#6E8F80]"}`}>{t.label}</button>
        ))}
      </div>

      {tab === "cbt" && (
        <Section title="CBT Exams">
          <div className="bg-[#F5F1E6] border border-[#EFE9DA] rounded-lg p-3 mb-3 text-xs text-[#6E8F80]">
            Only exams your teacher has opened are shown. During an exam, stay on the exam screen. Leaving the screen, switching tabs or apps, or exiting full screen is recorded as a warning, and your exam is submitted automatically after {MAX_VIOLATIONS} warnings. Copy and paste are disabled.
          </div>
          {myExams.length === 0 ? <EmptyState text="No exam is open for your class right now. Your teacher will open it when it is time." /> : (
            <div className="space-y-2">
              {myExams.map((e) => {
                const attempt = attemptFor(e.id);
                return (
                  <div key={e.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4 flex items-center justify-between">
                    <div className="flex items-start gap-3">
                      <div className="w-9 h-9 rounded-full bg-[#0B4F3C]/10 flex items-center justify-center flex-shrink-0"><HelpCircle size={16} className="text-[#0B4F3C]" /></div>
                      <div>
                        <div className="font-medium text-sm">{e.title}</div>
                        <div className="text-xs text-[#6E8F80] mt-0.5">{e.subject} · {e.term} · {e.questions.length} questions · {e.timeLimitMinutes} min</div>
                      </div>
                    </div>
                    {attempt ? (
                      <span className="text-xs bg-[#0B4F3C]/10 text-[#0B4F3C] px-2.5 py-1 rounded-full whitespace-nowrap">Score: {attempt.score}/{e.totalMarks}</span>
                    ) : (
                      <button onClick={() => { enterFullscreen(); setActiveExamId(e.id); }} className="text-xs bg-[#C9A227] text-[#0B4F3C] font-medium px-3 py-1.5 rounded-full hover:brightness-95 transition-all whitespace-nowrap">Start exam</button>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </Section>
      )}

      {tab === "theory" && (
        <Section title="Theory Questions">
          <div className="bg-[#F5F1E6] border border-[#EFE9DA] rounded-lg p-3 mb-3 text-xs text-[#6E8F80]">
            Your teacher unlocks the theory questions when it is time. Read the questions here and write your answers on your answer paper. Copying is disabled.
          </div>
          {myTheory.length === 0 ? <EmptyState text="No theory questions are unlocked for your class right now. Your teacher will unlock them when it is time." /> : (
            <div className="space-y-3 select-none" style={{ userSelect: "none", WebkitUserSelect: "none", WebkitTouchCallout: "none" }} onCopy={(e) => e.preventDefault()} onCut={(e) => e.preventDefault()} onContextMenu={(e) => e.preventDefault()}>
              {myTheory.map((t) => (
                <div key={t.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4">
                  <div className="font-medium text-sm">{t.title}</div>
                  <div className="text-xs text-[#6E8F80] mt-0.5 mb-3">{t.subject} · {t.term} · Total marks: {t.maxMarks}</div>
                  <div className="text-sm whitespace-pre-wrap leading-relaxed">{t.questions}</div>
                </div>
              ))}
            </div>
          )}
        </Section>
      )}

      {tab === "notes" && (
        <Section title="E-Notes">
          {myNotes.length === 0 ? <EmptyState text="No notes have been published for your class yet." /> : (
            <div className="space-y-2">
              {myNotes.map((n) => <NoteCard key={n.id} note={n} />)}
            </div>
          )}
        </Section>
      )}

      {tab === "live" && (
        <Section title="Live Classes">
          {myLiveClasses.length === 0 ? <EmptyState text="No live classes scheduled for your class yet." /> : (
            <div className="space-y-2">
              {myLiveClasses.map((c) => <LiveClassCard key={c.id} liveClass={c} />)}
            </div>
          )}
        </Section>
      )}
    </div>
  );
}

function NoteCard({ note }) {
  const [open, setOpen] = useState(false);
  return (
    <div className="bg-white border border-[#EFE9DA] rounded-lg p-4">
      <button onClick={() => setOpen(!open)} className="w-full text-left">
        <p className="font-medium text-sm">{note.title}</p>
        <p className="text-xs text-[#6E8F80] mt-0.5">{note.subject} · {note.term}</p>
      </button>
      {open ? (
        <p className="text-sm text-[#1D2B26] mt-3 whitespace-pre-wrap">{note.content}</p>
      ) : (
        <p className="text-xs text-[#6E8F80] mt-2 line-clamp-2 whitespace-pre-wrap">{note.content}</p>
      )}
      <button onClick={() => setOpen(!open)} className="text-xs text-[#0B4F3C] hover:underline mt-2">{open ? "Show less" : "Read more"}</button>
    </div>
  );
}

function LiveClassCard({ liveClass }) {
  const isPast = liveClass.dateTime && new Date(liveClass.dateTime) < new Date();
  return (
    <div className={`bg-white border border-[#EFE9DA] rounded-lg p-4 ${isPast ? "opacity-60" : ""}`}>
      <div className="flex items-center justify-between gap-3">
        <div>
          <p className="font-medium text-sm">{liveClass.title}</p>
          <p className="text-xs text-[#6E8F80] mt-0.5">{liveClass.subject} · {liveClass.dateTime ? new Date(liveClass.dateTime).toLocaleString("en-GB", { dateStyle: "medium", timeStyle: "short" }) : "No time set"}</p>
          {liveClass.details && <p className="text-xs text-[#6E8F80] mt-1">{liveClass.details}</p>}
        </div>
        {isPast ? (
          <span className="text-[10px] text-[#6E8F80] bg-[#F5F1E6] px-2.5 py-1 rounded-full whitespace-nowrap">Ended</span>
        ) : (
          <a href={liveClass.link} target="_blank" rel="noopener noreferrer" className="text-xs bg-[#C9A227] text-[#0B4F3C] font-medium px-3 py-1.5 rounded-full hover:brightness-95 transition-all whitespace-nowrap">Join</a>
        )}
      </div>
    </div>
  );
}

function ExamTaker({ exam, student, examAttempts, addExamAttempt, onDone }) {
  const [answers, setAnswers] = useState(Array(exam.questions.length).fill(null));
  const [secondsLeft, setSecondsLeft] = useState(Number(exam.timeLimitMinutes) * 60);
  const [result, setResult] = useState(null);
  const answersRef = useRef(answers);
  const submittedRef = useRef(false);
  const attemptRef = useRef(null);
  const [saveState, setSaveState] = useState("idle");
  const [violations, setViolations] = useState(0);
  const [warning, setWarning] = useState(null);
  const violationsRef = useRef(0);
  const lastViolationRef = useRef(0);

  const setAnswer = (qi, oi) => {
    const next = [...answersRef.current];
    next[qi] = oi;
    answersRef.current = next;
    setAnswers(next);
  };

  const handleSubmit = (auto) => {
    if (submittedRef.current) return;
    submittedRef.current = true;
    exitFullscreen();
    const correct = exam.questions.reduce((count, q, i) => count + (answersRef.current[i] === q.correctIndex ? 1 : 0), 0);
    const score = Math.round((correct / exam.questions.length) * Number(exam.totalMarks));
    const attempt = { id: uid(), examId: exam.id, studentId: student.id, score, correctCount: correct, totalQuestions: exam.questions.length, submittedAt: new Date().toISOString(), violations: violationsRef.current, autoSubmitted: auto === true };
    attemptRef.current = attempt;
    setResult({ score, correct, total: exam.questions.length });
    saveAttempt();
  };

  const saveAttempt = async () => {
    setSaveState("saving");
    const ok = await addExamAttempt(attemptRef.current);
    setSaveState(ok ? "saved" : "failed");
  };

  useEffect(() => {
    const id = setInterval(() => {
      setSecondsLeft((s) => {
        if (s <= 1) {
          clearInterval(id);
          handleSubmit();
          return 0;
        }
        return s - 1;
      });
    }, 1000);
    return () => clearInterval(id);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    window.__examActive = true;
    const startedAt = Date.now();
    const flag = (why) => {
      if (submittedRef.current) return;
      const now = Date.now();
      if (now - startedAt < 2500) return;
      if (now - lastViolationRef.current < 1500) return;
      lastViolationRef.current = now;
      violationsRef.current += 1;
      setViolations(violationsRef.current);
      if (violationsRef.current >= MAX_VIOLATIONS) handleSubmit(true);
      else setWarning(why);
    };
    const onVis = () => { if (document.hidden) flag("You left the exam screen."); };
    const onBlur = () => flag("You left the exam screen.");
    const onFs = () => { if (FS_SUPPORTED && !document.fullscreenElement) flag("You exited full screen."); };
    const stop = (e) => e.preventDefault();
    const onKey = (e) => {
      if ((e.ctrlKey || e.metaKey) && ["c", "x", "v", "a", "p", "s", "u"].includes((e.key || "").toLowerCase())) e.preventDefault();
      if (e.key === "PrintScreen") clearClipboard();
    };
    document.addEventListener("visibilitychange", onVis);
    window.addEventListener("blur", onBlur);
    document.addEventListener("fullscreenchange", onFs);
    document.addEventListener("keydown", onKey);
    const blocked = ["copy", "cut", "paste", "contextmenu", "dragstart", "selectstart"];
    blocked.forEach((ev) => document.addEventListener(ev, stop));
    return () => {
      document.removeEventListener("visibilitychange", onVis);
      window.removeEventListener("blur", onBlur);
      document.removeEventListener("fullscreenchange", onFs);
      document.removeEventListener("keydown", onKey);
      blocked.forEach((ev) => document.removeEventListener(ev, stop));
      window.__examActive = false;
      exitFullscreen();
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  if (result) {
    return (
      <div className="max-w-md mx-auto px-4 py-12 text-center">
        <div className="bg-white border border-[#EFE9DA] rounded-xl p-6">
          <p className="text-sm text-[#6E8F80] mb-1">{exam.title}</p>
          <p className="font-serif text-4xl text-[#0B4F3C] my-3">{result.score}/{exam.totalMarks}</p>
          <p className="text-xs text-[#6E8F80] mb-3">{result.correct} of {result.total} answered correctly</p>
          {attemptRef.current && attemptRef.current.autoSubmitted && <p className="text-xs text-[#B0532B] mb-3">Your exam was submitted automatically after repeated warnings.</p>}
          {saveState === "saving" && <p className="text-xs text-[#6E8F80] mb-4">Saving your score… please wait.</p>}
          {saveState === "saved" && <p className="text-xs text-[#0B4F3C] mb-4">Score saved.</p>}
          {saveState === "failed" && (
            <div className="mb-4">
              <p className="text-xs text-red-700 mb-2">Your score could not be saved. Check your internet and tap Retry. Do not leave this page.</p>
              <button onClick={saveAttempt} className="w-full border border-red-300 text-red-700 text-sm font-medium rounded-md py-2 hover:bg-red-50 transition-colors">Retry saving</button>
            </div>
          )}
          <button onClick={onDone} disabled={saveState === "saving" || saveState === "failed"} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2.5 hover:bg-[#136B50] transition-colors disabled:opacity-50">Back to exams</button>
        </div>
      </div>
    );
  }

  const mm = String(Math.floor(secondsLeft / 60)).padStart(2, "0");
  const ss = String(secondsLeft % 60).padStart(2, "0");

  return (
    <div className="max-w-2xl mx-auto px-4 py-5 select-none" style={{ userSelect: "none", WebkitUserSelect: "none", WebkitTouchCallout: "none" }}>
      {warning && (
        <div className="fixed inset-0 z-50 bg-black/85 flex items-center justify-center p-6">
          <div className="bg-white rounded-xl p-6 max-w-sm text-center">
            <p className="font-serif text-lg text-[#B0532B] mb-2">Warning {violations} of {MAX_VIOLATIONS}</p>
            <p className="text-sm mb-2">{warning}</p>
            <p className="text-xs text-[#6E8F80] mb-4">This has been recorded for your teacher. On warning {MAX_VIOLATIONS} your exam is submitted automatically. The timer is still running.</p>
            <button onClick={() => { setWarning(null); enterFullscreen(); clearClipboard(); }} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-2.5">Return to exam</button>
          </div>
        </div>
      )}
      <div className="sticky top-0 z-10 bg-[#FBF8F1] pb-3 pt-1 flex items-center justify-between border-b border-[#EFE9DA] mb-4">
        <div>
          <p className="font-serif text-lg text-[#0B4F3C]">{exam.title}</p>
          <p className="text-xs text-[#6E8F80]">{exam.subject} · {exam.questions.length} questions</p>
        </div>
        <div className={`flex items-center gap-1.5 text-sm font-medium px-3 py-1.5 rounded-full ${secondsLeft < 60 ? "bg-[#B0532B]/10 text-[#B0532B]" : "bg-[#0B4F3C]/10 text-[#0B4F3C]"}`}>
          <Clock size={14} /> {mm}:{ss}
        </div>
      </div>
      <div className="space-y-4 mb-6">
        {exam.questions.map((q, qi) => (
          <div key={q.id} className="bg-white border border-[#EFE9DA] rounded-lg p-4">
            <p className="text-sm font-medium mb-3">{qi + 1}. {q.text}</p>
            <div className="space-y-2">
              {q.options.map((opt, oi) => (
                <label key={oi} className={`flex items-center gap-2 border rounded-md px-3 py-2 cursor-pointer text-sm transition-colors ${answers[qi] === oi ? "border-[#0B4F3C] bg-[#0B4F3C]/5" : "border-[#EFE9DA]"}`}>
                  <input type="radio" name={`q-${q.id}`} checked={answers[qi] === oi} onChange={() => setAnswer(qi, oi)} className="accent-[#0B4F3C]" />
                  {opt}
                </label>
              ))}
            </div>
          </div>
        ))}
      </div>
      <button onClick={() => handleSubmit(false)} className="w-full bg-[#0B4F3C] text-white text-sm font-medium rounded-md py-3 hover:bg-[#136B50] transition-colors">Submit exam</button>
    </div>
  );
}

// ================= BROADSHEET (PRINT) =================
function rankRows(rows) {
  const ranked = [...rows].sort((a, b) => (b.average ?? -1) - (a.average ?? -1));
  let rank = 0;
  let prevAvg = null;
  ranked.forEach((row, i) => {
    if (row.average === null) { row.position = "—"; return; }
    if (row.average !== prevAvg) { rank = i + 1; prevAvg = row.average; }
    row.position = rank;
  });
  return ranked;
}

function BillPrint({ student, term, feeLedger, feeStructures, busRoutes, hostels, schoolSettings, onBack }) {
  if (!student) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#FBF8F1]">
        <div className="text-center">
          <p className="text-[#6E8F80] mb-3">Student not found.</p>
          <button onClick={onBack} className="text-sm text-[#0B4F3C] underline">Go back</button>
        </div>
      </div>
    );
  }
  const structure = feeStructures.find((f) => f.className === student.className && f.term === term);
  const items = structure ? structure.items : [];
  const busRoute = (busRoutes || []).find((r) => r.id === student.busRouteId);
  const busFee = busRoute ? Number(student.busFee) || 0 : 0;
  const hostel = (hostels || []).find((h) => h.id === student.hostelId);
  const hostelFee = hostel ? Number(student.hostelFee) || 0 : 0;
  const total = items.reduce((s, it) => s + (Number(it.amount) || 0), 0) + busFee + hostelFee;
  const entries = ledgerFor(student.id, feeLedger);
  const account = ledgerTotals(entries);
  const today = new Date().toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" });

  return (
    <div className="min-h-screen bg-[#E9E4D6] py-6 px-3">
      <style>{"@media print { .no-print { display: none !important; } .bill-page { box-shadow: none !important; margin: 0 !important; } body { background: white !important; } }"}</style>

      <div className="no-print max-w-md mx-auto flex items-center justify-between mb-4">
        <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline">
          <ArrowLeft size={14} /> Back
        </button>
        <button onClick={() => window.print()} className="flex items-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium px-4 py-2 rounded-md hover:bg-[#136B50] transition-colors">
          <Printer size={14} /> Print / Save as PDF
        </button>
      </div>

      <div className="bill-page max-w-md mx-auto bg-white shadow-lg rounded-lg p-8">
        <div className="text-center border-b-2 border-[#0B4F3C] pb-4 mb-5">
          {SCHOOL.bismillah && <p className="text-[#C9A227] text-xs tracking-[0.25em] uppercase mb-1">Bismillah</p>}
          <h1 className="font-serif text-2xl text-[#0B4F3C]">{SCHOOL.name}</h1>
          <p className="text-[#6E8F80] text-xs mt-1">Ota, Ogun State, Nigeria</p>
          <p className="text-[#1D2B26] text-sm font-medium mt-3 tracking-wide uppercase">School Bill — {term}</p>
        </div>

        <div className="grid grid-cols-2 gap-x-6 gap-y-1.5 text-sm mb-6">
          <div><span className="text-[#6E8F80]">Name: </span><span className="font-medium">{student.name}</span></div>
          <div><span className="text-[#6E8F80]">Admission No: </span><span className="font-medium">{student.admissionNo}</span></div>
          <div><span className="text-[#6E8F80]">Class: </span><span className="font-medium">{student.className}{student.department ? ` (${student.department})` : ""}</span></div>
          <div><span className="text-[#6E8F80]">Date: </span><span className="font-medium">{today}</span></div>
        </div>

        {items.length === 0 && busFee === 0 && hostelFee === 0 ? (
          <p className="text-sm text-[#6E8F80] italic mb-6">No fee items have been set for {student.className} — {term} yet.</p>
        ) : (
          <table className="w-full text-sm mb-4 border-collapse">
            <thead>
              <tr className="bg-[#F5F1E6] text-[#6E8F80] text-xs uppercase tracking-wide">
                <th className="text-left px-3 py-2 border border-[#EFE9DA]">Item</th>
                <th className="text-right px-3 py-2 border border-[#EFE9DA]">Amount</th>
              </tr>
            </thead>
            <tbody>
              {items.map((it) => (
                <tr key={it.id}>
                  <td className="px-3 py-2 border border-[#EFE9DA]">{it.name}</td>
                  <td className="px-3 py-2 border border-[#EFE9DA] text-right">₦{Number(it.amount).toLocaleString()}</td>
                </tr>
              ))}
              {busFee > 0 && (
                <tr>
                  <td className="px-3 py-2 border border-[#EFE9DA]">School bus ({busRoute.name})</td>
                  <td className="px-3 py-2 border border-[#EFE9DA] text-right">₦{busFee.toLocaleString()}</td>
                </tr>
              )}
              {hostelFee > 0 && (
                <tr>
                  <td className="px-3 py-2 border border-[#EFE9DA]">Hostel ({hostel.name})</td>
                  <td className="px-3 py-2 border border-[#EFE9DA] text-right">₦{hostelFee.toLocaleString()}</td>
                </tr>
              )}
              <tr className="bg-[#F5F1E6] font-medium">
                <td className="px-3 py-2 border border-[#EFE9DA]">Total</td>
                <td className="px-3 py-2 border border-[#EFE9DA] text-right">₦{total.toLocaleString()}</td>
              </tr>
            </tbody>
          </table>
        )}

        <div className="grid grid-cols-3 gap-3 mb-4 text-sm">
          <div className="border border-[#EFE9DA] rounded-md p-3">
            <p className="text-[#6E8F80] text-xs uppercase mb-1">Total Charged</p>
            <p className="font-medium">₦{account.charged.toLocaleString()}</p>
          </div>
          <div className="border border-[#EFE9DA] rounded-md p-3">
            <p className="text-[#6E8F80] text-xs uppercase mb-1">Total Paid</p>
            <p className="font-medium">₦{account.paid.toLocaleString()}</p>
          </div>
          <div className={`border rounded-md p-3 ${account.balance > 0 ? "border-[#B0532B]/30 bg-[#B0532B]/5" : "border-[#EFE9DA]"}`}>
            <p className="text-[#6E8F80] text-xs uppercase mb-1">Account Balance</p>
            <p className={`font-medium ${account.balance > 0 ? "text-[#B0532B]" : "text-[#0B4F3C]"}`}>{account.balance > 0 ? `₦${account.balance.toLocaleString()} owing` : "Fully paid"}</p>
          </div>
        </div>
        <p className="text-[10px] text-[#6E8F80] mb-6">Account balance covers all terms to date — payments made in any term reduce this total.</p>

        {entries.length > 0 && (
          <div className="mb-6">
            <p className="text-xs font-medium text-[#0B4F3C] uppercase tracking-wide mb-2">Payment History</p>
            <table className="w-full text-xs border-collapse">
              <tbody>
                {entries.map((e) => (
                  <tr key={e.id} className="border-t border-[#EFE9DA]">
                    <td className="px-2 py-1.5 text-[#6E8F80]">{e.date}</td>
                    <td className="px-2 py-1.5">{e.description}</td>
                    <td className="px-2 py-1.5 text-right">{e.type === "charge" ? `₦${Number(e.amount).toLocaleString()} charged` : `₦${Number(e.amount).toLocaleString()} paid`}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}

        <div className="grid grid-cols-2 gap-8 mt-6 text-sm">
          <SignatureLine label="Bursar's Signature" name={schoolSettings && schoolSettings.bursarName} image={schoolSettings && schoolSettings.bursarSignature} />
          <SignatureLine label="Parent/Guardian Signature" />
        </div>
      </div>
    </div>
  );
}

function ReceiptPrint({ student, entryId, feeLedger, schoolSettings, onBack }) {
  const entries = student ? ledgerFor(student.id, feeLedger) : [];
  const idx = entries.findIndex((e) => e.id === entryId && e.type === "payment");
  if (!student || idx < 0) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#FBF8F1]">
        <div className="text-center">
          <p className="text-[#6E8F80] mb-3">This payment could not be found. It may have been removed.</p>
          <button onClick={onBack} className="text-sm text-[#0B4F3C] underline">Go back</button>
        </div>
      </div>
    );
  }
  const payment = entries[idx];
  const upToNow = ledgerTotals(entries.slice(0, idx + 1));
  const balanceAfter = upToNow.balance;
  const printedOn = new Date().toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" });
  const paidOn = payment.date ? new Date(payment.date).toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" }) : "—";

  return (
    <div className="min-h-screen bg-[#E9E4D6] py-6 px-3">
      <style>{"@media print { .no-print { display: none !important; } .receipt-page { box-shadow: none !important; margin: 0 !important; } body { background: white !important; } }"}</style>

      <div className="no-print max-w-md mx-auto flex items-center justify-between mb-4">
        <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline">
          <ArrowLeft size={14} /> Back
        </button>
        <button onClick={() => window.print()} className="flex items-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium px-4 py-2 rounded-md hover:bg-[#136B50] transition-colors">
          <Printer size={14} /> Print / Save as PDF
        </button>
      </div>

      <div className="receipt-page max-w-md mx-auto bg-white shadow-lg rounded-lg p-8">
        <div className="text-center border-b-2 border-[#0B4F3C] pb-4 mb-5">
          {SCHOOL.bismillah && <p className="text-[#C9A227] text-xs tracking-[0.25em] uppercase mb-1">Bismillah</p>}
          <h1 className="font-serif text-2xl text-[#0B4F3C]">{SCHOOL.name}</h1>
          <p className="text-[#6E8F80] text-xs mt-1">Ota, Ogun State, Nigeria</p>
          <p className="text-[#1D2B26] text-sm font-medium mt-3 tracking-wide uppercase">Official Payment Receipt</p>
        </div>

        <div className="flex items-center justify-between text-sm mb-5">
          <div><span className="text-[#6E8F80]">Receipt No: </span><span className="font-medium">{receiptNoFor(payment)}</span></div>
          <div><span className="text-[#6E8F80]">Date: </span><span className="font-medium">{paidOn}</span></div>
        </div>

        <div className="grid grid-cols-2 gap-x-6 gap-y-1.5 text-sm mb-5">
          <div className="col-span-2"><span className="text-[#6E8F80]">Student: </span><span className="font-medium">{student.name}</span></div>
          <div><span className="text-[#6E8F80]">Admission No: </span><span className="font-medium">{student.admissionNo}</span></div>
          <div><span className="text-[#6E8F80]">Class: </span><span className="font-medium">{student.className}{student.department ? ` (${student.department})` : ""}</span></div>
          {student.parentName && <div className="col-span-2"><span className="text-[#6E8F80]">Received from: </span><span className="font-medium">{student.parentName}</span></div>}
          {payment.term && <div className="col-span-2"><span className="text-[#6E8F80]">Payment for: </span><span className="font-medium">{payment.term}</span></div>}
        </div>

        <div className="border-2 border-[#0B4F3C] rounded-md p-4 mb-4 text-center">
          <p className="text-[#6E8F80] text-xs uppercase mb-1">Amount Received</p>
          <p className="font-serif text-3xl text-[#0B4F3C]">{naira(payment.amount)}</p>
          <p className="text-xs text-[#1D2B26] mt-2 italic">{amountInWords(payment.amount)}</p>
        </div>

        {payment.description && <p className="text-sm mb-4"><span className="text-[#6E8F80]">Note: </span>{payment.description}</p>}

        <div className="grid grid-cols-3 gap-3 mb-6 text-sm">
          <div className="border border-[#EFE9DA] rounded-md p-2.5">
            <p className="text-[#6E8F80] text-[10px] uppercase mb-1">Charged to date</p>
            <p className="font-medium">{naira(upToNow.charged)}</p>
          </div>
          <div className="border border-[#EFE9DA] rounded-md p-2.5">
            <p className="text-[#6E8F80] text-[10px] uppercase mb-1">Paid to date</p>
            <p className="font-medium">{naira(upToNow.paid)}</p>
          </div>
          <div className={`border rounded-md p-2.5 ${balanceAfter > 0 ? "border-[#B0532B]/30 bg-[#B0532B]/5" : "border-[#EFE9DA]"}`}>
            <p className="text-[#6E8F80] text-[10px] uppercase mb-1">Balance</p>
            <p className={`font-medium ${balanceAfter > 0 ? "text-[#B0532B]" : "text-[#0B4F3C]"}`}>{balanceAfter > 0 ? naira(balanceAfter) : "Fully paid"}</p>
          </div>
        </div>
        <p className="text-[10px] text-[#6E8F80] mb-6">Balance is as at the time of this payment. Fees paid are not refundable. Printed on {printedOn}.</p>

        <div className="grid grid-cols-2 gap-8 mt-6 text-sm">
          <SignatureLine label="Received by (Bursar)" name={schoolSettings && schoolSettings.bursarName} image={schoolSettings && schoolSettings.bursarSignature} />
          <SignatureLine label="Parent/Guardian" />
        </div>
      </div>
    </div>
  );
}

function BroadsheetPrint({ className, department, term, students, results, exams, examAttempts, onBack }) {
  const classStudents = students.filter((s) => s.className === className && (department ? s.department === department : true));
  const subjects = [...new Set(classStudents.flatMap((s) => subjectsForStudent(s)))];

  const studentSubjectTotal = (studentId, subject, t) => {
    const r = findResultRow(results, studentId, subject, t, exams, examAttempts);
    if (!r) return null;
    const cbt = getCbtScore(studentId, subject, t, exams, examAttempts);
    return resultTotal(r, cbt);
  };

  const rows = classStudents.map((s) => {
    const subjectTotals = subjects.map((subj) => studentSubjectTotal(s.id, subj, term));
    const valid = subjectTotals.filter((v) => v !== null);
    const average = valid.length ? valid.reduce((a, b) => a + b, 0) / valid.length : null;
    return { student: s, subjectTotals, average: average !== null ? Math.round(average * 10) / 10 : null };
  });
  const ranked = rankRows(rows);

  const isThirdTerm = term === "3rd Term";
  let cumulativeRanked = [];
  if (isThirdTerm) {
    const cumulativeSubjectAvg = (studentId, subject) => {
      const perTerm = TERMS.map((t) => studentSubjectTotal(studentId, subject, t)).filter((v) => v !== null);
      return perTerm.length ? perTerm.reduce((a, b) => a + b, 0) / perTerm.length : null;
    };
    const cumRows = classStudents.map((s) => {
      const subjectAvgs = subjects.map((subj) => cumulativeSubjectAvg(s.id, subj));
      const valid = subjectAvgs.filter((v) => v !== null);
      const average = valid.length ? valid.reduce((a, b) => a + b, 0) / valid.length : null;
      return { student: s, subjectTotals: subjectAvgs.map((v) => v !== null ? Math.round(v * 10) / 10 : null), average: average !== null ? Math.round(average * 10) / 10 : null };
    });
    cumulativeRanked = rankRows(cumRows);
  }

  const heading = `${className}${department ? ` — ${department}` : ""}`;

  if (isCommentClass(className)) {
    const commentOf = (studentId, subject) => {
      const r = results.find((rr) => rr.studentId === studentId && rr.subject === subject && rr.term === term);
      return r && isCommentResult(r) ? r.comment : "";
    };
    return (
      <div className="min-h-screen bg-[#E9E4D6] py-6 px-3">
        <style>{"@media print { .no-print { display: none !important; } .report-page { box-shadow: none !important; margin: 0 !important; } body { background: white !important; } }"}</style>
        <div className="no-print max-w-4xl mx-auto flex items-center justify-between mb-4">
          <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline">
            <ArrowLeft size={14} /> Back
          </button>
          <button onClick={() => window.print()} className="flex items-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium px-4 py-2 rounded-md hover:bg-[#136B50] transition-colors">
            <Printer size={14} /> Print / Save as PDF
          </button>
        </div>
        <div className="report-page max-w-4xl mx-auto bg-white shadow-lg rounded-lg p-6 sm:p-8">
          <div className="text-center border-b-2 border-[#0B4F3C] pb-4 mb-6">
            {SCHOOL.bismillah && <p className="text-[#C9A227] text-xs tracking-[0.25em] uppercase mb-1">Bismillah</p>}
            <h1 className="font-serif text-2xl text-[#0B4F3C]">{SCHOOL.name}</h1>
            <p className="text-[#6E8F80] text-xs mt-1">Ota, Ogun State, Nigeria</p>
            <p className="text-[#1D2B26] text-sm font-medium mt-3 tracking-wide uppercase">{heading} — {term} Comment Sheet</p>
          </div>
          {classStudents.length === 0 ? (
            <EmptyState text="No students found for this class." />
          ) : (
            <div className="overflow-x-auto">
              <table className="text-sm border-collapse min-w-full">
                <thead>
                  <tr className="bg-[#F5F1E6] text-[#6E8F80] text-[10px] uppercase tracking-wide">
                    <th className="text-left px-2 py-2 border border-[#EFE9DA]">Name</th>
                    {subjects.map((subj) => <th key={subj} className="text-left px-2 py-2 border border-[#EFE9DA]">{subj}</th>)}
                  </tr>
                </thead>
                <tbody>
                  {classStudents.map((s) => (
                    <tr key={s.id} className="align-top">
                      <td className="px-2 py-2 border border-[#EFE9DA] font-medium whitespace-nowrap">{s.name}</td>
                      {subjects.map((subj) => <td key={subj} className="px-2 py-2 border border-[#EFE9DA] min-w-[160px]">{commentOf(s.id, subj) || "—"}</td>)}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </div>
    );
  }

  const Table = ({ rows: tableRows, title }) => (
    <div className="mb-8">
      {title && <p className="text-xs font-medium text-[#0B4F3C] uppercase tracking-wide mb-2">{title}</p>}
      <div className="overflow-x-auto">
        <table className="text-sm border-collapse min-w-full">
          <thead>
            <tr className="bg-[#F5F1E6] text-[#6E8F80] text-[10px] uppercase tracking-wide">
              <th className="text-left px-2 py-2 border border-[#EFE9DA] sticky left-0 bg-[#F5F1E6] z-10">Student</th>
              {subjects.map((subj) => <th key={subj} className="text-center px-2 py-2 border border-[#EFE9DA] whitespace-nowrap">{subj}</th>)}
              <th className="text-center px-2 py-2 border border-[#EFE9DA]">Avg</th>
              <th className="text-center px-2 py-2 border border-[#EFE9DA]">Pos.</th>
            </tr>
          </thead>
          <tbody>
            {tableRows.map((row) => (
              <tr key={row.student.id}>
                <td className="px-2 py-2 border border-[#EFE9DA] font-medium whitespace-nowrap sticky left-0 bg-white z-10">{row.student.name}</td>
                {row.subjectTotals.map((v, i) => <td key={i} className="text-center px-2 py-2 border border-[#EFE9DA]">{v === null ? "—" : v}</td>)}
                <td className="text-center px-2 py-2 border border-[#EFE9DA] font-medium">{row.average === null ? "—" : row.average}</td>
                <td className="text-center px-2 py-2 border border-[#EFE9DA] font-medium text-[#0B4F3C]">{row.position}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );

  return (
    <div className="min-h-screen bg-[#E9E4D6] py-6 px-3">
      <style>{"@media print { .no-print { display: none !important; } .report-page { box-shadow: none !important; margin: 0 !important; } body { background: white !important; } }"}</style>

      <div className="no-print max-w-4xl mx-auto flex items-center justify-between mb-4">
        <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline">
          <ArrowLeft size={14} /> Back
        </button>
        <button onClick={() => window.print()} className="flex items-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium px-4 py-2 rounded-md hover:bg-[#136B50] transition-colors">
          <Printer size={14} /> Print / Save as PDF
        </button>
      </div>

      <div className="report-page max-w-4xl mx-auto bg-white shadow-lg rounded-lg p-6 sm:p-8">
        <div className="text-center border-b-2 border-[#0B4F3C] pb-4 mb-6">
          {SCHOOL.bismillah && <p className="text-[#C9A227] text-xs tracking-[0.25em] uppercase mb-1">Bismillah</p>}
          <h1 className="font-serif text-2xl text-[#0B4F3C]">{SCHOOL.name}</h1>
          <p className="text-[#6E8F80] text-xs mt-1">Ota, Ogun State, Nigeria</p>
          <p className="text-[#1D2B26] text-sm font-medium mt-3 tracking-wide uppercase">{heading} — {term} Broadsheet</p>
        </div>

        {classStudents.length === 0 ? (
          <EmptyState text="No students found for this class/department." />
        ) : (
          <>
            <Table rows={ranked} />
            {isThirdTerm && cumulativeRanked.length > 0 && (
              <Table rows={cumulativeRanked} title="Annual Broadsheet — Average of 1st, 2nd & 3rd Term" />
            )}
          </>
        )}
      </div>
    </div>
  );
}

// ================= ID CARDS (PRINT) =================
function initials(name) {
  return (name || "").split(" ").filter(Boolean).slice(0, 2).map((n) => n[0].toUpperCase()).join("");
}
function academicSession() {
  const now = new Date();
  const y = now.getFullYear();
  return now.getMonth() >= 7 ? `${y}/${y + 1}` : `${y - 1}/${y}`;
}
const CARD_STYLE = { width: "3.375in", height: "2.125in", breakInside: "avoid" };

function IdCardFront({ type, item }) {
  const isStudent = type === "student";
  return (
    <div className="bg-white rounded-xl overflow-hidden border border-[#EFE9DA] shadow-sm" style={CARD_STYLE}>
      <div className="bg-[#0B4F3C] px-3 py-2 flex items-center gap-1.5">
        <Rosette size={12} className="text-[#C9A227]" />
        <span className="text-[#FBF8F1] text-[10px] font-serif tracking-wide">{SCHOOL.name}</span>
      </div>
      <div className="flex gap-3 px-3 py-2.5">
        {item.photo ? (
          <img src={item.photo} alt={item.name} className="w-14 h-16 rounded-md object-cover border-2 border-[#C9A227] flex-shrink-0" />
        ) : (
          <div className="w-14 h-16 rounded-md bg-[#C9A227]/20 border-2 border-[#C9A227] flex items-center justify-center flex-shrink-0">
            <span className="text-[#0B4F3C] font-serif text-lg">{initials(item.name)}</span>
          </div>
        )}
        <div className="flex-1 min-w-0 pt-0.5">
          <p className="text-[#1D2B26] font-medium text-sm leading-tight truncate">{item.name}</p>
          <p className="text-[9px] uppercase tracking-wide text-[#C9A227] font-medium mt-0.5">{isStudent ? "Student" : "Staff"}</p>
          {isStudent ? (
            <>
              <p className="text-[10px] text-[#6E8F80] mt-1.5">Class: <span className="text-[#1D2B26]">{item.className}{item.department ? ` (${item.department})` : ""}</span></p>
              <p className="text-[10px] text-[#6E8F80]">Adm. No: <span className="text-[#1D2B26]">{item.admissionNo}</span></p>
            </>
          ) : (
            <>
              <p className="text-[10px] text-[#6E8F80] mt-1.5 truncate">Subjects: <span className="text-[#1D2B26]">{(item.subjects || []).slice(0, 2).join(", ") || "—"}</span></p>
              <p className="text-[10px] text-[#6E8F80] truncate">Classes: <span className="text-[#1D2B26]">{(item.classes || []).join(", ") || "—"}</span></p>
            </>
          )}
        </div>
      </div>
      <div className="px-3 py-1 bg-[#F5F1E6] border-t border-[#EFE9DA] flex items-center justify-between">
        <span className="text-[8px] text-[#6E8F80]">Ota, Ogun State</span>
        <span className="text-[8px] text-[#6E8F80]">{academicSession()} Session</span>
      </div>
    </div>
  );
}

function IdCardBack({ item, schoolSettings }) {
  const statement = schoolSettings.statement?.trim() ||
    `This card certifies that the bearer is a bona fide member of ${SCHOOL.name}. If found, kindly return to the school address below.`;
  return (
    <div className="bg-white rounded-xl overflow-hidden border border-[#EFE9DA] shadow-sm flex flex-col justify-between px-3 py-2.5" style={CARD_STYLE}>
      <div>
        <p className="text-[8px] text-[#1D2B26] leading-snug">{statement}</p>
        <div className="mt-2 text-[8px] text-[#6E8F80] leading-snug">
          <p>{schoolSettings.address}</p>
          {schoolSettings.phone && <p>Tel: {schoolSettings.phone}</p>}
        </div>
      </div>
      <div className="flex items-end justify-between gap-2 mt-2">
        <div className="flex-1">
          <div className="h-8 flex items-end">
            {item.signature && <img src={item.signature} alt="Holder signature" className="h-7 object-contain" />}
          </div>
          <div className="border-t border-[#1D2B26] pt-0.5"><span className="text-[7px] text-[#6E8F80]">Holder's Signature</span></div>
        </div>
        <div className="flex-1">
          <div className="h-8 flex items-end">
            {schoolSettings.directorSignature && <img src={schoolSettings.directorSignature} alt="Director signature" className="h-7 object-contain" />}
          </div>
          <div className="border-t border-[#1D2B26] pt-0.5">
            <span className="text-[7px] text-[#6E8F80]">{schoolSettings.directorName || schoolSettings.directorTitle || "Director of Studies"}</span>
          </div>
        </div>
      </div>
    </div>
  );
}

function IdCardPrint({ type, items, schoolSettings, onBack }) {
  return (
    <div className="min-h-screen bg-[#E9E4D6] py-6 px-3">
      <style>{"@media print { .no-print { display: none !important; } body { background: white !important; } }"}</style>

      <div className="no-print max-w-3xl mx-auto flex items-center justify-between mb-4">
        <button onClick={onBack} className="flex items-center gap-1.5 text-sm text-[#0B4F3C] hover:underline">
          <ArrowLeft size={14} /> Back
        </button>
        <button onClick={() => window.print()} className="flex items-center gap-2 bg-[#0B4F3C] text-white text-sm font-medium px-4 py-2 rounded-md hover:bg-[#136B50] transition-colors">
          <Printer size={14} /> Print / Save as PDF
        </button>
      </div>

      {items.length === 0 ? (
        <div className="max-w-md mx-auto"><EmptyState text="No records selected." /></div>
      ) : (
        <div className="max-w-3xl mx-auto flex flex-wrap gap-4 justify-center">
          {items.map((item) => (
            <div key={item.id} className="flex gap-2">
              <IdCardFront type={type} item={item} />
              <IdCardBack item={item} schoolSettings={schoolSettings} />
            </div>
          ))}
        </div>
      )}
      <p className="no-print max-w-3xl mx-auto text-center text-xs text-[#6E8F80] mt-4">Front (left) and back (right) print together — laminate both sides per card.</p>
    </div>
  );
                                                    }
