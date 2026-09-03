import React, { useState, useEffect, useRef } from "react";
import {
  Home, BookOpen, MessagesSquare, CalendarDays, ShieldCheck,
  LogOut, Search, ChevronDown, ChevronLeft, Plus, Trash2, Pencil, Pin, Send, Upload,
  Check, X, AlertTriangle, Siren, Loader2, Eye, EyeOff, RefreshCw, Users, Info,
  Link2, GraduationCap, ClipboardCheck, Video, Settings2, Stethoscope, Bell,
  BellOff, Image as ImageIcon, Camera, Moon, Sun, Download, Paperclip, UserCheck, FileText,
  ChevronRight, ArrowLeft, Phone, Syringe, Baby, Building2, ClipboardList, CalendarPlus,
  Monitor, Mail, RotateCcw, Save, Repeat, ArrowRight, Lock, MessageCircle, MapPin, Clock, User
} from "lucide-react";
import * as XLSX from "xlsx";
import {
  doc, getDoc, setDoc, updateDoc, deleteDoc, addDoc, getDocs,
  collection, onSnapshot, query, orderBy, limit, where
} from "firebase/firestore";
import { db, authReady, isConfigured } from "./firebase.js";

/* ================= NHS-style palette ================= */
const NHS = "var(--nhs-blue)";
const NHS_DARK = "var(--nhs-dark-blue)";
const NHS_TINT = "var(--nhs-tint)";

/* ================= helpers ================= */
async function sha256(text) {
  try {
    const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text));
    return Array.from(new Uint8Array(buf)).map(b => b.toString(16).padStart(2, "0")).join("");
  } catch (e) {
    let h = 5381;
    for (const ch of text) h = ((h << 5) + h + ch.charCodeAt(0)) >>> 0;
    return "x" + h.toString(16);
  }
}
const BUILD = "Clinical Pulse · v2.6";
const initialsOf = (name) => String(name || "").trim().split(/\s+/).map(w => w[0] || "").slice(0, 2).join("").toUpperCase();
/* A profile picture is stored as a small square JPEG data URL on the user's own document —
   192px at q0.72 is ~10 KB, so it travels with the directory without needing Firebase Storage. */
const AVATAR_TINTS = [
  { id: "blue", label: "NHS blue", bg: "var(--nhs-tint)", fg: "var(--on-nhs-tint)" },
  { id: "solid", label: "Solid", bg: "var(--nhs-blue)", fg: "#ffffff" },
  { id: "sand", label: "Sand", bg: "var(--warn-container)", fg: "var(--on-warn-container)" },
  { id: "rose", label: "Rose", bg: "var(--danger-container)", fg: "var(--on-danger-container)" },
  { id: "slate", label: "Slate", bg: "var(--surface-container-high)", fg: "var(--on-surface-variant)" }
];
const tintOf = (id) => AVATAR_TINTS.find(t => t.id === id) || AVATAR_TINTS[0];
async function readAvatarImage(file) {
  const dataUrl = await new Promise((res, rej) => {
    const fr = new FileReader();
    fr.onload = () => res(fr.result);
    fr.onerror = () => rej(new Error("read failed"));
    fr.readAsDataURL(file);
  });
  const img = await new Promise((res, rej) => {
    const i = new Image();
    i.onload = () => res(i);
    i.onerror = () => rej(new Error("not an image"));
    i.src = dataUrl;
  });
  const S = 192;
  const canvas = document.createElement("canvas");
  canvas.width = S; canvas.height = S;
  const side = Math.min(img.width, img.height);
  canvas.getContext("2d").drawImage(img, (img.width - side) / 2, (img.height - side) / 2, side, side, 0, 0, S, S);
  return canvas.toDataURL("image/jpeg", 0.72);
}
function Avatar({ person, size = 36, ring }) {
  const p = person || {};
  const t = tintOf(p.avatarColor);
  const base = { width: size, height: size };
  if (ring) { base.boxShadow = "0 0 0 2px var(--surface-container), 0 0 0 3px " + NHS; }
  if (p.avatar) return <img src={p.avatar} alt="" className="flex-none rounded-full object-cover" style={base} />;
  return (
    <div className="flex flex-none items-center justify-center rounded-full font-mono font-semibold uppercase"
      style={{ ...base, backgroundColor: t.bg, color: t.fg, fontSize: Math.round(size * 0.34) }}>
      {initialsOf(p.name)}
    </div>
  );
}
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
function fmtWhen(ts) {
  const d = new Date(ts); const now = new Date();
  const time = d.toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit" });
  if (d.toDateString() === now.toDateString()) return time;
  return d.toLocaleDateString("en-GB", { day: "numeric", month: "short" }) + " · " + time;
}
function linkFor(v) {
  if (typeof v !== "string") return null;
  if (v.includes("@")) return "mailto:" + v;
  const digits = v.replace(/[^0-9]/g, "");
  if (v.trim().startsWith("0") && digits.length === 11) return "tel:" + digits;
  return null;
}

/* Department sheets are typed by hand, so a date cell is as often text ("17.08.2026", "17/08/26",
   "Mon 17 Aug") as a real Excel date. Read all of those, day-first, and nothing else. */
const MONTH_ABBR = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
function parseSheetDate(v, hintYear) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === "number") {
    if (v > 20000 && v < 80000) {
      const d = new Date(Date.UTC(1899, 11, 30) + v * 86400000);
      return isNaN(d) ? null : d;
    }
    return null;
  }
  if (typeof v !== "string") return null;
  const year = hintYear || new Date().getFullYear();
  const sane = (d) => (d && !isNaN(d) && d.getFullYear() > 2000 && d.getFullYear() < 2100) ? d : null;
  // drop a leading weekday, then the whole cell must be a date and nothing else
  let s = v.trim().toLowerCase()
    .replace(/^(mon|tue|tues|wed|weds|thu|thur|thurs|fri|sat|sun)[a-z]*\.?,?\s*/, "")
    .replace(/\s+/g, " ")
    .trim();
  if (!s) return null;
  let m = s.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{2,4})$/);
  if (m) {
    let y = Number(m[3]);
    if (y < 100) y += 2000;
    return sane(new Date(y, Number(m[2]) - 1, Number(m[1])));
  }
  m = s.match(/^(\d{1,2})[.\/-](\d{1,2})$/);
  if (m) return sane(new Date(year, Number(m[2]) - 1, Number(m[1])));
  m = s.match(/^(\d{1,2})(?:st|nd|rd|th)? ([a-z]{3,})\.?,? ?(\d{2,4})?$/);
  if (m) {
    const mi = MONTH_ABBR.indexOf(m[2].slice(0, 3));
    if (mi < 0) return null;
    let y = m[3] ? Number(m[3]) : year;
    if (y < 100) y += 2000;
    return sane(new Date(y, mi, Number(m[1])));
  }
  m = s.match(/^([a-z]{3,})\.? (\d{1,2})(?:st|nd|rd|th)?,? ?(\d{2,4})?$/);
  if (m) {
    const mi = MONTH_ABBR.indexOf(m[1].slice(0, 3));
    if (mi < 0) return null;
    let y = m[3] ? Number(m[3]) : year;
    if (y < 100) y += 2000;
    return sane(new Date(y, mi, Number(m[2])));
  }
  return null;
}

/* Find which column (if any) in a rota's date row matches the given day. This is the day's
   "anchor" column — the day may also have further sub-columns (e.g. a PM column) after it. */
function findColumnForDate(rota, targetDate) {
  if (!rota || !rota.dateCols) return null;
  const target = targetDate.toDateString();
  for (const [colStr, iso] of Object.entries(rota.dateCols)) {
    if (new Date(iso).toDateString() === target) return Number(colStr);
  }
  return null;
}
/* All the dates a rota actually covers, sorted, for a day-picker. */
function rotaDateList(rota) {
  if (!rota || !rota.dateCols) return [];
  return Object.entries(rota.dateCols)
    .map(([col, iso]) => ({ col: Number(col), date: new Date(iso) }))
    .sort((a, b) => a.date - b.date);
}
/* Which uploaded rota actually covers a given day. Rotas arrive newest-upload-first, but the
   order they were uploaded in says nothing about which week each sheet is for — so pick by the
   dates inside the sheet, never by upload time. Prefers a covering rota that has its on-call rows
   mapped; falls back to the next rota starting after that day, then the most recent finished one. */
function rotaSpan(rota) {
  const list = rotaDateList(rota);
  return list.length ? { start: list[0].date, end: list[list.length - 1].date } : null;
}
function pickRotaForDate(rotas, date) {
  const all = rotas || [];
  const dated = all.filter(r => rotaSpan(r));
  if (!dated.length) return { rota: all[0] || null, covers: false, next: null };
  const covering = dated.filter(r => findColumnForDate(r, date) !== null);
  if (covering.length) {
    const mapped = covering.filter(r => r.roleMapping);
    const pool = mapped.length ? mapped : covering;
    return { rota: pool.slice().sort((a, b) => (b.at || 0) - (a.at || 0))[0], covers: true, next: null };
  }
  const upcoming = dated
    .filter(r => rotaSpan(r).start > date)
    .sort((a, b) => rotaSpan(a).start - rotaSpan(b).start);
  if (upcoming.length) return { rota: upcoming[0], covers: false, next: upcoming[0] };
  const past = dated.slice().sort((a, b) => rotaSpan(b).end - rotaSpan(a).end);
  return { rota: past[0], covers: false, next: null };
}
/* Rotas in week order for the picker — earliest week first, undated sheets last. */
function rotasInWeekOrder(rotas) {
  return (rotas || []).slice().sort((a, b) => {
    const sa = rotaSpan(a), sb = rotaSpan(b);
    if (sa && sb) return sa.start - sb.start;
    if (sa) return -1;
    if (sb) return 1;
    return (a.at || 0) - (b.at || 0);
  });
}
const spanLabel = (rota) => {
  const s = rotaSpan(rota);
  if (!s) return "";
  const f = (d) => d.toLocaleDateString("en-GB", { day: "numeric", month: "short" });
  return s.start.toDateString() === s.end.toDateString() ? f(s.start) : f(s.start) + " – " + f(s.end);
};

/* A day's full column range — from its own date column up to (but not including) the next
   day's date column, so AM/PM (or any other) sub-columns for the same day are included. */
function getDaySpan(rota, anchorCol) {
  const cols = Object.keys(rota.dateCols || {}).map(Number).sort((a, b) => a - b);
  const idx = cols.indexOf(anchorCol);
  const lastPossibleCol = (rota.rows[0] ? rota.rows[0].length : anchorCol + 1) - 1;
  const endCol = (idx >= 0 && idx < cols.length - 1) ? cols[idx + 1] - 1 : lastPossibleCol;
  return [anchorCol, Math.max(anchorCol, endCol)];
}
/* Distinct, non-blank values for a row across a day's column span, each paired with its
   sub-column label (from the row just under the dates, e.g. "AM"/"PM") when there's more
   than one distinct value worth telling apart. */
function valuesAcrossSpan(rota, row, startCol, endCol) {
  const subHeaderRow = (rota.dateRowIndex != null && rota.rows[rota.dateRowIndex + 1]) || [];
  const found = [];
  for (let c = startCol; c <= endCol; c++) {
    const v = row[c];
    if (v && String(v).trim() !== "") found.push({ val: String(v).trim(), label: subHeaderRow[c] || "" });
  }
  const uniqueVals = [...new Set(found.map(f => f.val))];
  if (uniqueVals.length <= 1) return uniqueVals[0] || null;
  return found.map(f => f.val + (f.label ? ` (${f.label})` : "")).join(" · ");
}
/* Today's on-call names, using the rota's saved role mapping. Returns null if not set up or date not found.
   Supports the current 5-role mapping (day/evening for 1st on-call, day/night for 2nd on-call), and
   falls back sensibly if an older 3-role mapping was saved before this split existed. */
function getOnCallToday(rota) {
  if (!rota || !rota.roleMapping) return null;
  const anchor = findColumnForDate(rota, new Date());
  if (anchor === null) return null;
  const [startCol, endCol] = getDaySpan(rota, anchor);
  const m = rota.roleMapping;
  const at = (r) => (r != null && rota.rows[r]) ? (valuesAcrossSpan(rota, rota.rows[r], startCol, endCol) || "—") : null;
  return {
    consultant: at(m.consultantRow) || "—",
    firstCallDay: at(m.firstCallDayRow ?? m.firstCallRow) || "—",
    firstCallEvening: at(m.firstCallEveningRow),
    secondCallDay: at(m.secondCallDayRow ?? m.middleGradeRow) || "—",
    secondCallNight: at(m.secondCallNightRow)
  };
}
/* Group a rota's rows into sections (split on fully-blank rows), keeping only entries
   that have a value somewhere in the given day's full column span (AM and PM alike) —
   this is what makes the rota readable per day regardless of how the sheet is laid out. */
function buildDayView(rota, anchorCol) {
  if (!rota || anchorCol === null) return [];
  const [startCol, endCol] = getDaySpan(rota, anchorCol);
  const sections = [];
  let current = [];
  rota.rows.forEach((row, r) => {
    if (r === rota.dateRowIndex || r === rota.dateRowIndex + 1) return;
    const isBlank = row.every(v => String(v).trim() === "");
    if (isBlank) { if (current.length) { sections.push(current); current = []; } return; }
    const label = row[0] || "";
    const display = valuesAcrossSpan(rota, row, startCol, endCol);
    if (display) current.push([label, display]);
  });
  if (current.length) sections.push(current);
  return sections;
}

/* ================= reference data (Quick reference) ================= */
const BLEEP_HOW = [
  "Dial 76, wait, then the bleep number (e.g. 666 / 051 / 096). You'll be asked for your extension — the number on the top right of the phone you're calling from (not 84036, that's voicemail).",
  "Bleeps starting 8 — internal to the hospital.",
  "Bleeps starting 51 — external to RBH/BGH; answer promptly.",
  "Bleeps starting 15 — Burnley / Accrington.",
  "Night doctors (OMFS): 76 → 096 or 051 → your extension.",
  "Can't find a number? Dial 0 for switchboard from an internal phone, or use the Accurx Switch app (it can call departments straight from your phone)."
];
const KEY_NUMBERS = [
  ["OMFS Bleep", "051"],
  ["General Surgery SHO (Bleep)", "096"],
  ["OMFS Reception (RBH)", ""],
  ["OMFS BGH", "14192"],
  ["SAECU", "82521"],
  ["COAU", "82624"],
  ["B14", "83059"],
  ["C22 (ESU)", "85200"],
  ["Theatre 6 (Emergency) (Bleep)", "666"],
  ["Duty Anaesthetist (Bleep)", "111"]
];
const BOOKING_GLANCE = [
  ["RXR / encounter", "Reception · SAECU · IT"],
  ["X-rays", "Cerner"],
  ["Blood / swab / biopsy forms", "ICE"],
  ["Urgent / trauma clinic appt", "RevCycle"],
  ["Trauma theatre", "Schaptbook"],
  ["Emergency theatre", "Cerner + bleep 666"]
];
const KEY_EMAILS = [
  ["Elective / MOPS chase-up", "Lauren.Ingham2@elht.nhs.uk"],
  ["Elective / MOPS chase-up", "Michaela.Stapleton@elht.nhs.uk"],
  ["Ophthalmology (RBH/BGH)", "Ward6aereferrals@elht.nhs.net"],
  ["Orthoptics", "nabilla.aslam@elht.nhs.uk"],
  ["Ophthalmology (Bolton)", "bohtr.boltonacuteophthalmicreferrals@nhs.net"]
];
const ROLES = ["DCT", "JCF", "StR / Registrar", "SAS / Staff grade", "Consultant", "Nurse / ACP", "Secretary / Admin", "Other"];
/* ---------- on-call swaps ---------- */
const SWAP_SHIFTS = [
  "1st on-call — day (08:00–17:00)",
  "1st on-call — evening (17:00–22:00)",
  "1st on-call — day + evening",
  "2nd on-call — day (08:00–17:00)",
  "2nd on-call — night (17:00–08:00)",
  "Weekend day",
  "Night shift",
  "Other (see note)"
];
const SWAP_STATUS = {
  open: { label: "Open — anyone can pick it up", tone: "flat" },
  pending_requester: { label: "Waiting for the requester", tone: "warn" },
  pending_peer: { label: "Waiting for colleague", tone: "warn" },
  pending_admin: { label: "Waiting for admin", tone: "warn" },
  approved: { label: "Approved", tone: "ok" },
  declined_peer: { label: "Declined by colleague", tone: "bad" },
  declined_admin: { label: "Not approved", tone: "bad" },
  cancelled: { label: "Withdrawn", tone: "flat" }
};
const SWAP_TONE = {
  warn: "border-warn-outline bg-warn-container text-on-warn-container",
  ok: "border-nhs-blue bg-nhs-tint text-on-nhs-tint",
  bad: "border-danger-outline bg-danger-container text-on-danger-container",
  flat: "border-outline-variant bg-surface text-clinical-gray"
};
const swapDate = (iso) => iso
  ? new Date(iso + "T12:00:00").toLocaleDateString("en-GB", { weekday: "short", day: "2-digit", month: "short" })
  : "";
const swapNeedsMe = (s, me) =>
  (s.status === "pending_peer" && s.toUn === me.username) ||
  (s.status === "pending_requester" && s.fromUn === me.username) ||
  (s.status === "pending_admin" && me.isAdmin);
const SWAP_OFFICIAL_NOTE = "This doesn't replace the official email to your rota team or manager — it's just to find someone available without messaging everyone one by one.";

const GUIDE_CATS = ["Guideline", "SOP", "Protocol", "Reminder", "Teaching", "Other"];

/* ================= Night SHO guide =================
   Reformatted from the department's "OMFS Abscess & Infection — Quick Clinical Handbook",
   itself taken from the OMFS SHO cheat sheet. Nothing clinical has been added to the source.
   Admins can edit, hide or add to any of it in the app; this is what shows until they do. */
const NIGHT_TOPICS = [
  { id: "ludwigs", label: "Ludwig's angina", icon: "Siren" },
  { id: "submandibular", label: "Submandibular space", icon: "Stethoscope" },
  { id: "abscess", label: "Dental abscess", icon: "Syringe" },
  { id: "orbital", label: "Periorbital & orbital", icon: "Eye" },
  { id: "oneminute", label: "One-minute guide", icon: "ClipboardList" },
  { id: "about", label: "About this guide", icon: "Info" }
];
const NIGHT_GUIDE = [
  { id: "n1", n: "1.1", title: "Recognise", topicId: "ludwigs", blocks: [
    { t: "red", x: "Surgical and airway emergency." },
    { t: "ul", x: [
      "Bilateral swelling of the neck.",
      "Poor mouth opening.",
      "Bilateral floor-of-mouth swelling with displaced tongue.",
      "Temperature, tachycardia or septic picture.",
      "Difficulty swallowing and \"hot potato\" voice.",
      "Stridor is a late sign.",
      "\"Bull neck\" appearance."
    ] }
  ] },
  { id: "n2", n: "1.2", title: "Immediate assessment", topicId: "ludwigs", blocks: [
    { t: "ul", x: [
      "Involve A&E seniors; use the resus bay if severe.",
      "Contact the OMFS registrar / on-call senior immediately.",
      "Involve anaesthetics."
    ] },
    { t: "h", x: "Imaging" },
    { t: "p", x: "Await assessment by the OMFS registrar. The patient may be too unwell to lie flat for scans/imaging. Severe cases go straight to theatre." }
  ] },
  { id: "n3", n: "1.3", title: "Immediate pathway", topicId: "ludwigs", blocks: [
    { t: "ul", x: [
      "Bloods and IV cannula at the same time.",
      "Call the maxillofacial registrar and anaesthetics.",
      "IV antibiotics.",
      "IV dexamethasone 6.6 mg.",
      "Analgesia.",
      "Keep NBM.",
      "If not already in resus, move the patient there.",
      "Continue monitoring and keep the patient sitting upright."
    ] }
  ] },
  { id: "n4", n: "2.1", title: "Key clinical findings", topicId: "submandibular", blocks: [
    { t: "p", x: "Admit." },
    { t: "h", x: "Intra-oral" },
    { t: "ul", x: [
      "Key finding: inability to palpate the lower border of the mandible.",
      "Poor mouth opening.",
      "Intra-oral swelling.",
      "Pain on palpation.",
      "Possible oozing abscess.",
      "Foul smell or taste."
    ] },
    { t: "h", x: "Extra-oral" },
    { t: "ul", x: [
      "Swelling under the jaw.",
      "Document exactly which spaces it tracks to.",
      "Pain on palpation over the mandible.",
      "Fluctuant swelling."
    ] },
    { t: "warn", x: "Can you feel the lower border of the mandible? If not — likely submandibular space abscess." }
  ] },
  { id: "n5", n: "2.2", title: "Investigations & escalation", topicId: "submandibular", blocks: [
    { t: "ul", x: ["FBC", "CRP", "HbA1c", "X-ray OPG"] },
    { t: "red", x: "Escalate immediately to the OMFS registrar for any airway concerns, worrying signs, or tracking to the neck." }
  ] },
  { id: "n6", n: "2.3", title: "Management pathway", topicId: "submandibular", blocks: [
    { t: "ul", x: [
      "Bloods and IV cannula.",
      "X-ray PA mandible; OPG if airway concerns.",
      "Contact the maxillofacial registrar and anaesthetics.",
      "Admit.",
      "NBM from 00:00.",
      "Add to emergency list.",
      "IV co-amoxiclav.",
      "IV dexamethasone 6.6 mg.",
      "IV paracetamol.",
      "IV fluids.",
      "Chlorhexidine mouthwash."
    ] }
  ] },
  { id: "n7", n: "3.1", title: "Typical features & assessment", topicId: "abscess", blocks: [
    { t: "p", x: "Discharge or admit — based on clinical features." },
    { t: "ul", x: [
      "Localised swelling.",
      "Pain.",
      "Foul smell or taste.",
      "Possible discharge from the site.",
      "Heat/cold intolerance."
    ] },
    { t: "h", x: "Assessment" },
    { t: "ul", x: [
      "Perform intra-oral and extra-oral examination.",
      "Check for spread around the face, neck and eye — this guides the decision."
    ] }
  ] },
  { id: "n8", n: "3.2", title: "Investigations & reasons to admit", topicId: "abscess", blocks: [
    { t: "ul", x: ["FBC and CRP.", "X-ray PA mandible.", "X-ray OPG — a must."] },
    { t: "h", x: "Reasons to admit" },
    { t: "ul", x: [
      "Extensive swelling.",
      "Trismus.",
      "Sepsis.",
      "Failed oral antibiotics.",
      "Tracking to the eye.",
      "Immunosuppression."
    ] }
  ] },
  { id: "n9", n: "3.3", title: "Decision pathway", topicId: "abscess", blocks: [
    { t: "kv", x: [
      ["No swelling + no significantly raised infection markers", "Managed by the regular / emergency dentist. Hand over the details so the day team can decide whether further hospital review is needed."],
      ["Limited swelling + no significantly raised infection markers", "Managed by the dentist; home with oral antibiotics. Hand over the details for the day team."],
      ["Meets a reason for admission", "IV antibiotics + IV fluids + IV dexamethasone if significant swelling + add to the emergency list + chlorhexidine mouthwash."]
    ] }
  ] },
  { id: "n10", n: "4.1", title: "Typical features", topicId: "orbital", blocks: [
    { t: "p", x: "Admit — distinguish pre-septal from post-septal." },
    { t: "ul", x: [
      "Erythema, swelling, warmth and tenderness around the eye.",
      "Post-septal (orbital cellulitis): infection within the orbit, pressing on the optic nerve and other cranial nerves.",
      "Pain on eye movement.",
      "Decreased eye movement.",
      "Visual changes.",
      "Abnormal pupil reflex.",
      "Proptosis.",
      "Fever.",
      "Tense globe."
    ] }
  ] },
  { id: "n11", n: "4.2", title: "Pre-septal vs post-septal", topicId: "orbital", blocks: [
    { t: "red", x: "Post-septal / orbital cellulitis is an emergency." },
    { t: "h", x: "Pre-septal" },
    { t: "ul", x: [
      "No eye symptoms.",
      "If clinically well with no vision changes — admit and give IV co-amoxiclav."
    ] },
    { t: "h", x: "Post-septal / orbital cellulitis" },
    { t: "ul", x: [
      "Vision changes OR painful eye movements OR red eye / corneal injection.",
      "Admit.",
      "IV antibiotics as per the microbiology guide.",
      "CT orbits.",
      "Ophthalmology referral.",
      "Discuss with the maxillofacial registrar."
    ] }
  ] },
  { id: "n12", n: "4.3", title: "Imaging & warnings", topicId: "orbital", blocks: [
    { t: "h", x: "Imaging" },
    { t: "p", x: "CT orbits." },
    { t: "warn", x: "Sinusitis can present with orbital cellulitis. If sinusitis is suspected or confirmed on CT, refer to ENT rather than OMFS." },
    { t: "warn", x: "Any periorbital infection can spread retrograde through veins and cause cavernous sinus thrombosis; the source advises aggressive treatment." }
  ] },
  { id: "n13", n: "5.1", title: "If you see… think, do", topicId: "oneminute", blocks: [
    { t: "p", x: "For rapid orientation — refer to the full sections for the source detail." },
    { t: "kv", x: [
      ["Bilateral floor-of-mouth + neck swelling, tongue displacement, sepsis or airway concern", "Ludwig's angina — airway emergency. OMFS + anaesthetics + senior A&E; resus if severe."],
      ["Cannot feel the lower border of the mandible", "Submandibular space abscess. Admit — OMFS + anaesthetics."],
      ["Dental abscess", "Assess spread + systemic markers. Admission triggers include extensive swelling, trismus, sepsis, failed oral antibiotics, eye tracking or immunosuppression."],
      ["Periorbital infection", "Distinguish pre-septal from post-septal. Painful eye movement, visual change or red eye — post-septal emergency pathway."]
    ] }
  ] },
  { id: "n14", n: "6.1", title: "About this guide", topicId: "about", blocks: [
    { t: "p", x: "Rapid recognition, assessment, escalation and initial management for the OMFS bleep overnight." },
    { t: "warn", x: "Always follow local hospital protocols, antimicrobial guidance and emergency pathways." },
    { t: "p", x: "A reformatted version of the uploaded one-page OMFS Abscess & Infections mind map. Clinical details such as drug choices and doses are reproduced from that source and should be checked against current local guidance before use." }
  ] }
];
const NIGHT_BASE_IDS = {};
NIGHT_GUIDE.forEach(s => { NIGHT_BASE_IDS[s.id] = true; });

/* ================= handbook content (DCT Handbook 2026/27) ================= */
const HANDBOOK = [
  {
    part: "Part 1", label: "General information",
    sections: [
      { id: "s11", n: "1.1", title: "Hospital levels", blocks: [
        { t: "p", x: "Royal Blackburn Hospital is organised across four main levels. Knowing this layout quickly is one of the most useful things on your first on-call shift." },
        { t: "kv", x: [
          ["Level 1 · ground floor", "SAECU · ED · Paediatric ED · Urgent Treatment Centre (UTC) · UIT"],
          ["Level 2 · 1st floor", "OMFS · Theatres · COAU · 'B' wards + children's wards (B14 — mostly cancer)"],
          ["Level 3 · 2nd floor", "'C' wards (C22 — mostly emergency patients; covered overnight by the general surgery night team)"],
          ["Level 4 · 3rd floor", "Cardiac Care Ward (CCW)"]
        ] }
      ]},
      { id: "s12", n: "1.2", title: "General points", blocks: [
        { t: "h", x: "Theatre lists" },
        { t: "ul", x: [
          "Elective theatres.",
          "Trauma theatres — Tues AM (Mr Cousin), Thurs PM (Mr Johnston), Sun AM (on-call consultant).",
          "Emergency list — for the whole hospital."
        ] },
        { t: "h", x: "Clinics" },
        { t: "ul", x: [
          "Urgent Clinic runs Monday–Thursday mornings at RBH, run by the DCTs/JCFs.",
          "Fridays: trauma clinic, alternating between Mr Johnston at BGH and Mr Cousin at RBH.",
          "MOPS — one treatment room at RBH and one at BGH."
        ] }
      ]},
      { id: "s13", n: "1.3", title: "Handover", blocks: [
        { t: "ul", x: [
          "The handover document is on the V drive: Head and Neck Hand Over → OMFS 2025 → [month]. You may need to ask IT for V-drive access.",
          "Overnight, the OMFS bleep is covered by the General Surgery SHO, based in the C22 doctors' office.",
          "Collect the bleep at 7:30am on weekdays / 8am on weekends. Hand it back on B14 at 9:30pm weekdays / 8pm weekends.",
          "Bleep them on 096 to arrange when and where to do handover.",
          "Day → evening handover happens in the OMFS drs' office at 4pm. Evening handover usually happens on C22 (doctors' office ext. 84373)."
        ] },
        { t: "h", x: "What a handover should include" },
        { t: "ul", x: [
          "RXR/MRN, name, DOB, bloods, relevant medical history, background, location, plan and outstanding jobs (jobs normally go in the right-hand column).",
          "Always flag key safety details, e.g. DNACPR.",
          "There is an outliers section for patients not admitted under OMFS but who may still need an OMFS review or follow-up.",
          "Keep an updated list of trauma theatre patients at the bottom of the handover.",
          "A job list can also sit at the bottom — initial your own jobs and remove them once done."
        ] }
      ]},
      { id: "s14", n: "1.4", title: "Understanding bleeps", blocks: [
        { t: "ol", x: [
          "Dial 76 and wait.",
          "Enter the bleep number (e.g. 666 / 051 / 096).",
          "When asked, enter your extension — the number on the top right of the phone you're calling from (not 84036, that's voicemail)."
        ] },
        { t: "ul", x: [
          "Bleeps starting 8 are internal to the hospital.",
          "Bleeps starting 51 are external to RBH/BGH — try to answer quickly.",
          "Bleeps starting 15 are Burnley/Accrington.",
          "Night doctors: 76 → 096 / 051 → your number."
        ] },
        { t: "p", x: "Download the Accurx Switch app — it shows how to call each department and lets you call directly from your phone. Can't find a number? Dial 0 for switchboard from an internal phone, or search 'switch external number' in Accurx." }
      ]},
      { id: "s15", n: "1.5", title: "Patient lists", blocks: [
        { t: "ul", x: [
          "On PowerChart, press Home (or use Ambulatory Organiser). 'Patients for:' lets you check theatre/clinic lists.",
          "Urgent Clinics — Max Fac Urg Clinic. MOPS Burnley — BGH MOS Theatre Trolley. MOPS RBH — RBH MOS Theatre Trolley. You can also search by consultant name.",
          "The Perioperative Tracking toolbar (separate, top of screen) tracks theatre lists live.",
          "On FirstNet, use ED LaunchPoint to search patients in SAECU/COAU."
        ] },
        { t: "h", x: "Find an ED patient's cubicle" },
        { t: "p", x: "FirstNet → ED LaunchPoint → button to the right of your name → Change Location → RBH Royal Blackburn Emergency Department → type the patient's name." }
      ]},
      { id: "s16", n: "1.6", title: "Discharges", blocks: [
        { t: "ul", x: [
          "Every hospital visit creates an encounter, shown on the patient banner under their location — always check you're on the right one.",
          "Outpatient appointments don't need a discharge. Everything else does — MOPS, theatre, or leaving ED/UTC/SAECU/COAU.",
          "If a patient has had theatre and is staying overnight, prepare the discharge in theatre but don't sign it until they're actually going home."
        ] },
        { t: "kv", x: [
          ["Leaving SAECU / COAU", "FirstNet — SDEC view (ED/UTC staff do ED/UTC discharges; ask them to include anything you need)"],
          ["Leaving theatre / inpatient stay", "PowerChart — Doctor's View"]
        ] }
      ]},
      { id: "s17", n: "1.7", title: "Admitting", blocks: [
        { t: "ul", x: [
          "Patients can be admitted from UTC, ED or COAU.",
          "Patients cannot be admitted from SAECU unless cleared by SAECU.",
          "Patients from other hospitals (e.g. Bolton/BGH) or from OMFS clinics can sometimes be admitted directly to the ward — this needs clearing with the surgical bed manager first (bleep 050).",
          "The bed manager helps find beds, especially for special/urgent cases or an urgent theatre bed.",
          "Whenever a patient is admitted from clinic/ED/SAECU/COAU/UTC, complete an admission clerking document with HPC, background, medical history and plan.",
          "Record home medications and doses precisely — these will need re-ordering. LPRES is useful for the GP record."
        ] }
      ]},
      { id: "s18", n: "1.8", title: "Wards", blocks: [
        { t: "ul", x: [
          "'B' wards are on Level 2 (1st floor); 'C' wards are on Level 3 (2nd floor).",
          "B14 is usually for cancer patients and complex emergency cases.",
          "C22 takes most emergency surgical patients, e.g. abscesses. Other patients may go to C14 or C18.",
          "Patients can be moved between wards overnight — check locations before every ward round and update the handover."
        ] }
      ]},
      { id: "s19", n: "1.9", title: "Ward rounds", blocks: [
        { t: "p", x: "Held every morning — all OMFS patients are seen by the DCT and second on-call." },
        { t: "h", x: "Before the ward round" },
        { t: "ul", x: [
          "Check whether any patients moved beds/bays overnight.",
          "Check overnight bloods and whether any are still needed — print the form from ICE.",
          "Order bloods early so the phlebotomist can do them: hand to the ward and log in the phlebotomy book (red book on B14, black book on C22). For urgent bloods or anything outside the AM round: take them yourself, ask the ward nurse, or ask the on-call FY1 for that ward.",
          "If post-op imaging has been done, have it ready on Sectra for the second on-call to review and document.",
          "Check which patients are on the E-list.",
          "Collect the bleep from C22 (doctors' office) and note down anything handed over — a verbal handover by phone while updating the written one helps, as night doctors don't always update it themselves.",
          "Take a laptop, and grab trolley stands from each ward.",
          "See children in COAU first."
        ] },
        { t: "h", x: "Documenting" },
        { t: "p", x: "PowerChart → + next to Documentation → letter type OMFS Ward Round → Free Text Note → save as 'OMFS WR'." },
        { t: "ul", x: [
          "Include, in order: who's present (most senior first); Obs/EWS (Doctor's View → Admission → Vital Signs); day post-op; VTE status (high/low — check it's still valid); impression / patient complaints; drains, lines or catheters (appearance and amounts); O/E findings — flap, neck, intra-oral; plan.",
          "Check the drug chart against the plan, and update the ward nurse on next steps."
        ] }
      ]},
      { id: "s110", n: "1.10", title: "Booking", blocks: [
        { t: "p", x: "To book anything for a patient you need an RXR and an encounter. No RXR (e.g. a Bolton or other external patient)? Contact IT, secretaries, or reception. Always confirm you're on the correct encounter before ordering or booking anything." },
        { t: "kv", x: BOOKING_GLANCE },
        { t: "ul", x: [
          "ICE uses the same username/password as your very first computer log-in — changing your computer password later does not change your ICE password.",
          "Discharging an inpatient who needs follow-up? Write it on the discharge, e.g. 'please book OMFS f/up with Mr X in X weeks' — the ward clerk will book it.",
          "For an outpatient (e.g. attending Urgent Clinic), use the Requests section on Cerner to request the clinic you want.",
          "Patient calls with no encounter? Contact the relevant secretary to book an appointment, or create them an RXR/encounter yourself and book an Urgent Clinic slot.",
          "OMFS reception (9am–5pm) can also help book Urgent/Trauma clinic slots."
        ] }
      ]},
      { id: "s111", n: "1.11", title: "Booking flowchart", blocks: [
        { t: "h", x: "Inpatient" },
        { t: "ul", x: [
          "Blood / swab / biopsy form → ICE.",
          "Follow-up appt → on the ward discharge (if the ward clerk is unsure, or it's complex/urgent, contact the consultant's secretary directly).",
          "Future MOPS → Requests on Cerner.",
          "Theatre — Emergency → Cerner + Th6 · Trauma → Schaptbook · Elective → Requests on Cerner."
        ] },
        { t: "h", x: "Outpatient" },
        { t: "ul", x: [
          "Blood / swab / biopsy form → ICE.",
          "Appt / MOPS → Requests on Cerner.",
          "Theatre — Emergency → Cerner + contact Th6 · Trauma → Schaptbook (needs an emergency encounter) · Elective → Requests on Cerner."
        ] },
        { t: "h", x: "No encounter (e.g. a phone call from a patient)" },
        { t: "ul", x: [
          "Urgent Clinic → RevCycle to make an RXR, then book the appt (or just book if they already have an RXR).",
          "Other clinic → email the secretary to make an appointment.",
          "Emergency theatre → wait for the patient to have an RXR, or ask reception/ED/SAECU to make one, then request on Cerner.",
          "Trauma theatre → ask reception to make an RXR (or use RevCycle), make an encounter on Schaptbook, then book the theatre appt on Schaptbook."
        ] }
      ]},
      { id: "s112", n: "1.12", title: "Where to assess patients", blocks: [
        { t: "h", x: "UTC / ED" },
        { t: "ul", x: [
          "External referrals likely to need admission should come here.",
          "If a patient is unwell or medically unstable, assess them here. If it's unclear whether it's OMFS or another specialty, see them here too.",
          "Busy departments — difficult to do suturing or I&D here; if admission isn't needed, take the patient to SAECU instead.",
          "Once OMFS has accepted a patient who needs admission, complete an admission clerking document."
        ] },
        { t: "h", x: "SAECU — 82521 · ward clerk 85144" },
        { t: "ul", x: [
          "Closes at 11pm; last patient accepted at 8pm (sometimes earlier).",
          "Cannot admit from SAECU — if a patient may need admitting, review them in UTC/ED instead. If admission does become necessary, inform SAECU and find a bed via the surgical bed manager (bleep 050).",
          "Once a patient is accepted to SAECU under OMFS, it's harder to get a review from another specialty.",
          "Fully equipped OMFS/ENT room. For patients aged 16+ (16–17-year-olds: check with SAECU, may go to COAU instead).",
          "Can bring patients here for assessment, treatment or follow-up.",
          "All patients need a discharge when leaving. No need to formally 'book in' — just let SAECU know and put it on the handover."
        ] },
        { t: "h", x: "COAU — 82624 · open 24 hours" },
        { t: "ul", x: [
          "For children. For 16–18-year-olds, clarify COAU vs SAECU.",
          "Can admit from COAU. Once a patient is accepted here under OMFS, it's harder to get a review from another specialty.",
          "Can bring patients here for assessment, treatment, follow-up, or if admission is needed. All patients need a discharge when leaving."
        ] },
        { t: "h", x: "Urgent Clinic" },
        { t: "ul", x: [
          "Not for patients under 16.",
          "Appropriate: lacerations, infected cysts, haematomas, dry sockets, first-attendance facial injuries, post-op complications.",
          "Not appropriate: treatment planning for fractures/trauma, extractions or listing for extractions, and their follow-ups/reviews.",
          "Ward clerks or A&E reception can book Urgent Clinic appointments; use RevCycle."
        ] },
        { t: "warn", x: "After every Urgent Clinic patient, dictate a letter via WinScribe covering: patient name, RXR, address; consultant on-call at first presentation and today; diagnosis; treatment done; a short history and any prior treatment; clinical findings; outcome/plan and any review. Sign off 'Yours sincerely, [name], DCT OMFS'." }
      ]},
      { id: "s113", n: "1.13", title: "Emergency list", blocks: [
        { t: "ul", x: [
          "Usually Theatre 6 — the emergency theatre for the whole hospital.",
          "Runs in priority order; surgery on any given day can't be guaranteed. Always warn patients about possible delays.",
          "Review potential E-list patients first on the ward round, and inform Th6.",
          "Better to add a patient to the E-list and remove them later if not needed, than to add them late.",
          "To book the emergency list, dial extension 29."
        ] },
        { t: "warn", x: "Requesting on Cerner is not enough on its own — the patient isn't truly on the list until you've bleeped Th6 / the anaesthetist." }
      ]}
    ]
  },
  {
    part: "Part 2", label: "Dental & medical",
    sections: [
      { id: "s21", n: "2.1", title: "Dental abscess / swelling", blocks: [
        { t: "h", x: "Telephone assessment — work through" },
        { t: "ul", x: [
          "Where is the call coming from? Doctor or nurse?",
          "Patient details — RXR, DOB, name.",
          "Medical history — anticoagulants? Allergies? Epilepsy, and how well controlled?",
          "Observations — sepsis clear? EWS score? Temperature? Systemically well? Any fever or raised HR — if so, and they're outside hospital, they need A&E first.",
          "Extra-oral: where is the swelling (uni/bilateral)? Previous toothache? Any trismus? Able to complete full sentences? Can you feel the border of the mandible (if submandibular)? Is the eye opening, or affected (if buccal)?",
          "Intra-oral: is the tongue protruded/swollen? Floor of mouth soft or firm? Any drooling or 'hot potato' speech?",
          "Any previous courses of antibiotics? Do they have a dentist?",
          "Relevant investigations — bloods (FBC, CRP, HbA1c, U&E, LFTs), OPG, cannula if needed.",
          "Any other medical concerns or injuries?",
          "Are they safe to sit in UTC/ED/SAECU, or fit for transfer?"
        ] },
        { t: "warn", x: "If a patient may need admission, don't keep them in SAECU (unless cleared by SAECU). Keep them nil by mouth until seen." }
      ]},
      { id: "s22", n: "2.2", title: "Trauma", blocks: [
        { t: "h", x: "Telephone assessment — work through" },
        { t: "ul", x: [
          "Where is the call coming from? Doctor or nurse? Patient details — RXR, DOB, name.",
          "Medical history — anticoagulants? Allergies?",
          "Mechanism of injury — assault, foreign object? If a fall, was it mechanical?",
          "Are they clear of a head injury? What's the GCS? If a CT head has been done, it needs reporting before you can accept — any base-of-skull fractures or intracranial bleeds need Preston neuro advice or neuro obs.",
          "Any loss of consciousness or vomiting? (Indications for a CT head.) Has the cervical spine been cleared?",
          "Any other medical concerns or injuries? Are they safe to sit in SAECU, or fit for transfer? Keep NBM until seen."
        ] },
        { t: "red", x: "Do not accept skull or temple bone fractures — these need Preston neuro input." },
        { t: "h", x: "Mandible fracture (OPG & PA mandible)" },
        { t: "p", x: "Will likely need admission and to go on the E-list/T-list, depending on the fracture site. If undisplaced, discuss with the on-call consultant — an outpatient appointment may suffice, but ask about occlusion." },
        { t: "h", x: "Zygoma fracture (OM10 & OM30 / facial views)" },
        { t: "p", x: "If no eye signs: OMFS assessment, then review the findings with a senior and confirm they're happy with a 1-week follow-up." },
        { t: "warn", x: "Tell the patient to avoid nose blowing." }
      ]},
      { id: "s23", n: "2.3", title: "Orbital floor fractures", blocks: [
        { t: "ul", x: [
          "Examine the eye for any eye signs: check EOM/PEARL, no diplopia, no change to vision, no loss of colour vision; check for subconjunctival haemorrhage (and whether you can see the border/end of it); check for enophthalmos/exophthalmos.",
          "Request a CT orbits as urgent (unless already reported on the A&E CT). Request through ICE, then chase with CT downstairs — it needs vetting first, then an appointment will be allocated.",
          "Needs ophthalmology and orthoptics review — Burnley if outpatient, Blackburn if inpatient.",
          "Ideally only refer to orthoptics once the fracture is confirmed on CT. State the next outpatient appointment date in the email.",
          "Once all of the above is done, arrange the outpatient appointment."
        ] },
        { t: "kv", x: [
          ["Ophthalmology referral", "Ward6aereferrals@elht.nhs.net"],
          ["Orthoptics referral", "nabilla.aslam@elht.nhs.uk"]
        ] },
        { t: "warn", x: "Tell the patient to avoid nose blowing. Orbital floor, zygoma and lateral-sinus-wall fractures rarely need admission — consult a senior. Once accepted, the patient is likely to be sent to SAECU for OMFS assessment if medically stable." }
      ]},
      { id: "s24", n: "2.4", title: "Retrobulbar haemorrhage", blocks: [
        { t: "red", x: "SIGHT-THREATENING EMERGENCY — inform your registrar immediately." },
        { t: "p", x: "Ward nurses will be doing eye observations and will contact you with any concerns. Loss of the colour red is an early sign (colour differentiation)." },
        { t: "h", x: "Symptoms" },
        { t: "ul", x: [
          "Ocular pain",
          "Diplopia",
          "Disturbance of visual acuity",
          "Ophthalmoplegia (paralysis of eye movement)",
          "Proptosis",
          "Fixed, dilated pupils"
        ] },
        { t: "h", x: "Treatment" },
        { t: "p", x: "Hydrocortisone 200mg IV STAT and acetazolamide 500mg IV — check BNF/Microguide for current dosing. Needs surgical intervention by a senior as soon as possible." }
      ]},
      { id: "s25", n: "2.5", title: "What to admit", blocks: [
        { t: "ul", x: [
          "Mandible fractures (may not need admitting if undisplaced, isolated, and occlusion is stable — discuss with the second on-call).",
          "Fractures with eye signs.",
          "Infections spreading towards the eye, raising the floor of mouth, restricting mouth opening to under 2 fingers, causing systemic/observation changes, that haven't responded to oral antibiotics, or with breathing/swallowing problems.",
          "Lacerations — rarely, but if large or needing a GA (adults).",
          "Orbital floor fractures in children (up to 18) needing emergency surgery — a red flag is vomiting or crying on attempted eye movement."
        ] }
      ]},
      { id: "s26", n: "2.6", title: "Children", blocks: [
        { t: "ul", x: [
          "If young, review at the time of the call; otherwise bring them back to COAU the next morning.",
          "Advise relevant children to be NBM from 2am and to attend COAU at 7:30am. See them first on the ward round.",
          "Prepare them on the E-list and write up the consent.",
          "If they need doing that morning, discuss with Th6/the duty anaesthetist. If they don't need doing, remove the Cerner request and inform Th6.",
          "OMFS children's admissions are usually also reviewed jointly with paediatrics."
        ] },
        { t: "kv", x: [
          ["COAU → theatre → back to COAU", "Discharge on FirstNet"],
          ["Discharged via the ward (even if they came from COAU)", "Discharge on PowerChart"]
        ] }
      ]}
    ]
  },
  {
    part: "Part 3", label: "Cerner how-to guides",
    sections: [
      { id: "s31", n: "3.1", title: "Operation note — theatre / MOPS", blocks: [
        { t: "ol", x: [
          "Cerner → PowerChart → search for the patient, or find them via the patient lists.",
          "Blue sidebar → Diagnosis and Problems — fill in both the diagnosis (e.g. carious tooth / skin lesion) and procedure (e.g. extraction) sections.",
          "Blue sidebar → Surgeon → grey tab Operation Note → scroll to the bottom and press Create Note: Operation Note.",
          "Under the 'Operation' heading, press the refresh button to pull the completed procedure onto the note.",
          "Complete the relevant sections, then press Sign/Submit.",
          "Title the document with the operation's name, then press Sign."
        ] }
      ]},
      { id: "s32", n: "3.2", title: "Discharge — inpatients / theatre / MOPS", blocks: [
        { t: "ol", x: [
          "Cerner → PowerChart → find the patient.",
          "Blue sidebar → Doctor's View → grey tab Discharge.",
          "Fill in the red-starred sections: Problem List (pick what the patient was in for, e.g. carious tooth, dental abscess) and Person Completing Record (your job title, e.g. DCT or JCF, and GDC/GMC number).",
          "Clinical Summary — a short summary of the operation or inpatient stay. Plan — the home plan, e.g. 'home today with antibiotics'.",
          "The red-starred Key Discharge Information and Nursing Discharge Checklist are for nursing staff.",
          "For inpatients or theatre patients, that's the end — nursing staff create the discharge letter when the patient leaves.",
          "For MOPS: wait for nursing to complete their sections, then press Create Note: Inpatient Discharge Summary, delete any empty sections, and sign/save (this goes to the GP). Afterwards, press End Visit → Discharge to close the encounter."
        ] }
      ]},
      { id: "s33", n: "3.3", title: "Discharge medications", blocks: [
        { t: "ol", x: [
          "PowerChart → Patient's Record → Doctor's View → Discharge Meds.",
          "Scroll down to Discharge Medications, then press the blue 'Discharge' text — this opens a pop-up box.",
          "SAECU/COAU patients are discharged the same way, but on FirstNet → SDEC View instead of PowerChart / Doctor's View."
        ] }
      ]},
      { id: "s34", n: "3.4", title: "SAECU/COAU assessment note", blocks: [
        { t: "p", x: "Two ways to do this:" },
        { t: "ol", x: [
          "FirstNet → press + Add next to Documentation on the blue banner → create a document, type OMFS Assessment, template Free Text Note → OK → Sign/Submit.",
          "FirstNet → SDEC View (blue left banner) → grey tab SDEC Workflow → fill out the relevant components (e.g. Clinical Narrative, History of Presenting Complaint, Review of Systems, Examination Findings, My Plan — press Save after each) → scroll to the bottom of the grey banner → Create Note: SDEC Clinical Note → delete empty subheadings → Sign/Submit."
        ] }
      ]},
      { id: "s35", n: "3.5", title: "SAECU/COAU discharge", blocks: [
        { t: "ol", x: [
          "FirstNet → SDEC View → grey banner SDEC Discharge Workflow.",
          "Fill out the relevant sections, e.g. Clinical Narrative, Team Plan. You must complete the red-starred areas — press the downward arrow next to the + on the right of each section to open its form.",
          "Scroll to the bottom of the grey left banner and create the note: SAECU Discharge Letter for SAECU patients, or COAU Discharge Letter for COAU patients."
        ] }
      ]},
      { id: "s36", n: "3.6", title: "Book Urgent / Trauma Clinic — RevCycle", blocks: [
        { t: "ol", x: [
          "Cerner → open RevCycle.",
          "In 'Search by MRN' (patient needs an MRN/RXR), type the number — RXRs must be entered with 'RXR' before the number.",
          "Double-click the highlighted blue line with the patient's name, then close any pop-ups.",
          "Top-right corner → + Add, then fill the yellow boxes: Hospital Trust Royal Blackburn · Pathway information East Lancashire (or 'Add New Pathway') · Source of referral Self · Treatment function Maxillofacial Service · choose routine / urgent / cancer 2WW · Referral received date: today · Pathway issuer East Lancashire Hospitals NHS Trust · RTT pathway: the relevant option → Save.",
          "Right-click the new 'Maxillofacial pathway' → Accept. Right-click again → Schedule.",
          "Appointment type: Max Fac Surg Emergency Pts New. Urgent Clinic, or Trauma Clinic with Mr Cousin at RBH → RBH MFSU. Trauma Clinic with Mr Johnston at BGH → BGH Oral Op.",
          "Press Schedule (bottom right), choose a date and time, select the slot, then press Select (bottom right).",
          "Check the appointment on the bottom banner in RevCycle."
        ] },
        { t: "warn", x: "The patient will not get an automatic letter or call this way — make sure they know when and where to come." }
      ]},
      { id: "s37", n: "3.7", title: "Make an RXR", blocks: [
        { t: "ul", x: [
          "Ask reception, SAECU (if a SAECU patient), or the IT department.",
          "Patients attending SAECU, UTC, ED or an outpatient appointment will get one made automatically.",
          "If you're the one booking their appointment, contact the relevant department to make an RXR yourself.",
          "Details needed: NHS number, address, GP practice address, telephone number — then ask IT to create the RXR."
        ] }
      ]},
      { id: "s38", n: "3.8", title: "Make a patient encounter — Schaptbook", blocks: [
        { t: "p", x: "Mainly needed for theatre bookings with no previous encounter — e.g. a Bolton patient being booked onto an RBH theatre list. If the patient has no RXR/MRN, make that first (3.7)." },
        { t: "ol", x: [
          "Click the Appointment tab, then under Appointment type click the 3 dots.",
          "Select Surgery from the list that appears.",
          "Click the three dots next to Patient name.",
          "Input the patient's RXR/MRN number (MRN begins with 600…) and click Search.",
          "As there is no current encounter, click Add Encounter at the bottom.",
          "Start typing 'roy…' until RBH comes up. Click OK once selected.",
          "'Is this a Waiting List encounter?' box appears — select Yes.",
          "Once the box appears, right-click on Unattached encounters and Add Episode.",
          "A box appears to add a new pathway. There is only one option, 18wk wait pathway — click OK.",
          "Once done it will appear on the list.",
          "Select the now-showing episode and click OK.",
          "An Inpatient Waiting List box shows up — fill in accordingly. Decided-to-admit date is today. Under Referral to Treatment Information, type 'Bolton', press search, and select Bolton NHS Foundation Trust. RTT Status — 10 First Activity."
        ] }
      ]},
      { id: "s39", n: "3.9", title: "Book trauma theatre — Schaptbook", blocks: [
        { t: "p", x: "Needs an RXR and an encounter (see 3.7–3.8)." },
        { t: "ol", x: [
          "Open Schaptbook → under Books, double-click Bookshelf → RBH Theatres → OK.",
          "Double-click the first left-hand book, RBH Main Theatres. Select the date, time and theatre slot you want.",
          "Double-click the time you want (hover over the theatre block — it will read 'TH-MAX-FAC COUSIN/JOHNSTON').",
          "Press the three dots next to Appointment Type → scroll to Surgery. Appointment location: RBH Main Theatres.",
          "Press the three dots next to Patient Name and search for the patient. Set Priority, and Consultant Surgeon (Mr Cousin / Mr Johnston).",
          "IP Preparation Text: daycase, inpatient, or the relevant location the patient is coming from. Scheduling Comments: write the operation, e.g. 'ORIF Right Angle Mandible' — then press Move.",
          "Search for the operation, e.g. 'dental extractions' (confirm it says OMFS next to it — if not found, use 'Procedure not found'). Double-click the highlighted procedure and fill out the yellow sections on the right, then press OK.",
          "Press the slot you want and press Schedule. Enter the duration → OK → Confirm.",
          "TCI location: where the patient will come from (SADU on weekdays, SAECU on weekends; if already inpatient, choose Inpatient or the ward/COAU) → OK.",
          "Confirm the patient is on the correct encounter (it won't let you book on an outpatient-only encounter — if needed, go back to 3.8) → OK.",
          "Enter the TCI date and time → OK.",
          "Check on Schaptbook/PowerChart that the booking has gone through."
        ] },
        { t: "warn", x: "This does not notify the patient — call and tell them when and where to come." }
      ]},
      { id: "s310", n: "3.10", title: "Book emergency theatre", blocks: [
        { t: "ol", x: [
          "Cerner → PowerChart/FirstNet → Patient's Record → press + Add next to Requests/Care Plans.",
          "Type the procedure, e.g. 'Dental extractions (OMFS) (S) (EM)' — emergency listings should show (OMFS) and (EM) at the end. Double-click the relevant procedure and fill out the yellow boxes.",
          "In Scheduling Comments, write out the full procedure, then press Sign.",
          "Bleep 666 and tell the emergency theatre coordinator whether it's for today or tomorrow. If it's for today and the anaesthetist isn't aware, call the duty anaesthetist directly.",
          "Make sure the consent form is completed."
        ] },
        { t: "warn", x: "A Cerner request alone is not enough — the patient isn't on the list until you've bleeped Th6 / the anaesthetist." }
      ]},
      { id: "s311", n: "3.11", title: "Request elective treatment under GA", blocks: [
        { t: "ol", x: [
          "Cerner → PowerChart → Patient's Record → press + Add next to Requests/Care Plans.",
          "Type the procedure, e.g. 'Dental extractions (OMFS) (S)' — non-emergency listings should show (OMFS) but not (EM). Double-click the relevant procedure and fill out the yellow boxes.",
          "In Scheduling Comments, write out the full procedure, then press Sign.",
          "To chase these requests, email Lauren.Ingham2@elht.nhs.uk or Michaela.Stapleton@elht.nhs.uk."
        ] }
      ]},
      { id: "s312", n: "3.12", title: "Request MOPS / NT procedure", blocks: [
        { t: "p", x: "NT = Non-Theatre, used for MOPS appointments." },
        { t: "ol", x: [
          "Cerner → PowerChart → Patient's Record → press + Add next to Requests/Care Plans.",
          "Type the procedure, e.g. 'extractions' or 'biopsy' — non-theatre listings should show (OMFS) and (NT) after them. Find the closest match.",
          "Fill out the yellow boxes, write the full procedure in Scheduling Comments, then press Sign.",
          "To chase these requests, email Lauren.Ingham2@elht.nhs.uk or Michaela.Stapleton@elht.nhs.uk."
        ] }
      ]},
      { id: "s313", n: "3.13", title: "Request an appointment on Cerner", blocks: [
        { t: "ol", x: [
          "Cerner → PowerChart → Patient's Record → press + Add next to Requests/Care Plans.",
          "Type 'max', then choose the relevant option — Urgent/Trauma Clinics come under Max Fac Surg Emergency Pts.",
          "Write the appointment request details and sign. Book under the correct consultant, or specify if it needs a staff-grade/associate-specialist clinic.",
          "To chase it up, contact the consultant's secretary.",
          "'Unable to book on this encounter'? Confirm you're on the right encounter — if not, email the secretary to book it instead."
        ] }
      ]},
      { id: "s314", n: "3.14", title: "Request on ICE (bloods, swabs, biopsies)", blocks: [
        { t: "warn", x: "Never open ICE in Google Chrome. Your ICE login is your very first computer log-in password — changing your computer password later does not change your ICE password." },
        { t: "h", x: "Biopsies" },
        { t: "ol", x: [
          "ICE → type the RXR → select the patient.",
          "Press Requesting → New Request → Oral Surgery (yellow left banner) → Oral Surgery Histology Tests → Biopsy.",
          "Add details, e.g. 'excision lesion left ear, suture 12 o'clock', then scroll down and press the green Continue Request button.",
          "Add the consultant, OMFS department number, and comments (e.g. '?BCC excision left ear'). Tick urgent on the right if urgent.",
          "Press Accept Request — it prints at the location you're logged in on (you may need to log in / scan your card at that printer). On the green form, sign who took/sent the specimen and attach the green patient sticker to the bottle."
        ] },
        { t: "h", x: "C+S swabs (culture & sensitivity)" },
        { t: "ol", x: [
          "ICE → type the RXR → select the patient → Requesting → New Request → Oral Surgery.",
          "Choose from: Mouth Swab · Throat Swab · Superficial Wound · Deep Seated Wound (all C&S).",
          "Continue Request → add consultant / OMFS department number / comments (e.g. 'dental abscess UR5'). Tick urgent on the right if urgent.",
          "Accept Request, print, then sign and label the specimen as above."
        ] },
        { t: "h", x: "Bloods" },
        { t: "ol", x: [
          "ICE → type the RXR → select the patient → Requesting → New Request → Oral Surgery.",
          "Tick the bloods you want — FBC, renal profile (eGFR/AKI), liver, coag studies, CRP, random glucose, bone, gamma GT, B12, folate, ferritin, iron & transferrin saturation (TIBC), zinc.",
          "Continue Request → add consultant / OMFS department number / comments. Tick urgent on the right if urgent.",
          "Accept Request, print, then sign and label as above."
        ] }
      ]}
    ]
  },
  {
    part: "Part 4", label: "Contacts & other",
    sections: [
      { id: "s41", n: "4.1", title: "Bolton patients", blocks: [
        { t: "ul", x: [
          "For all Bolton referrals, collect their NHS number, name, date, and phone number.",
          "OMFS staff capacity at Bolton (RBH/BGH) is reduced — clinics there are limited.",
          "If follow-up is needed and can't be done at RBH/BGH, email Lucy Glynn and Katie Hodgson with the patient's details — they'll discuss with the second on-call if appropriate.",
          "To access Bolton x-rays: browser → ELHT Bookmarks → Hospital Services → NHS PACS Web Portal → Register New Account. When logging in, choose Central Manchester (MFT & Trafford).",
          "If a Bolton patient is being reviewed in Blackburn, email or call PACS to get their images transferred over — especially important for trauma clinics."
        ] }
      ]},
      { id: "s42", n: "4.2", title: "Ophthalmology / orthoptics referrals", blocks: [
        { t: "kv", x: [
          ["RBH/BGH Ophthalmology", "Ward6aereferrals@elht.nhs.net"],
          ["RBH/BGH Orthoptics", "nabilla.aslam@elht.nhs.uk"],
          ["Bolton Ophthalmology", "bohtr.boltonacuteophthalmicreferrals@nhs.net"]
        ] }
      ]},
      { id: "s43", n: "4.3", title: "Skin nurses", blocks: [
        { t: "kv", x: [["Skin nurses number to give patients", "01254 735061"]] },
        { t: "p", x: "Answered at some point Monday–Friday. As a safeguard, if the patient is bleeding or has concerns about infection, direct them to the GP, urgent care, or 111." },
        { t: "h", x: "Skin nurse secretaries" },
        { t: "kv", x: [
          ["Donna Oiller — 01282 803340 · internal 13340", "Gwen Riddoch (ANP) · Catherine Coe (tACP) · Linzi George (Cancer Nurse Specialist) · Joanne Ashton (Skin Cancer Nurse)"],
          ["Emma Mayer — 01254 734476 · ext. 84476", "Megan Quinn (skin nurse)"]
        ] }
      ]},
      { id: "s44", n: "4.4", title: "Elective bookings", blocks: [
        { t: "p", x: "For MOPS/elective theatre bookings, once requested on Cerner, chase up appointments by emailing Lauren.Ingham2@elht.nhs.uk and/or Michaela.Stapleton@elht.nhs.uk." }
      ]},
      { id: "s45", n: "4.5", title: "Secretaries", blocks: [
        { t: "kv", x: [
          ["Sarah Allen — 01254 734389 · ext. 84389", "Mr Gary Cousin (GCSC) · Mr Alex Daly (AFD)"],
          ["Emma Mayer — 01254 734476 · ext. 84476", "Mr Ken McAlister (KNM) · Mr Jeet Rao · Megan Quinn (skin nurse)"],
          ["Robyn Whitehead — 01254 735409 · ext. 85409", "Mr Simon Watkinson (SWAT) · Mrs Sarah Glossop (SEG) · Mrs Charlotte Dugdale (CAD) · Ms Amy Gallagher (AG)"],
          ["Donna Baird — 01254 732994 · ext. 82994", "Mr Andrew Goodall (AFG) · Mr Danny Adam (DA)"],
          ["Julia Athersmith / Hannah Crosby — 01282 804191 · ext. 14191", "Mr Colin Johnston (CJJ) · Ms Raheela Rafiq (RRA) · Mr Patrick Hesketh (PH)"],
          ["Sarah Mead — 01254 732025 · ext. 82025", "Mr Geoff Chiu (GAC)"],
          ["Elaine Logan — 01254 735092 · ext. 85092", "Ms Funmi Oluwajana (FQ)"]
        ] }
      ]}
    ]
  }
];

const ALL_SECTIONS = HANDBOOK.flatMap(part =>
  part.sections.map(s => ({ id: s.id, label: `${part.part} — ${s.n} ${s.title}` }))
);

/* Handbook sections grouped into the tiles you see first. Every base section belongs to exactly
   one tile; admins can add their own tiles simply by typing a new group name on a new section. */
const HANDBOOK_TOPICS = [
  { id: "bleeps", label: "Bleeps & handover", icon: "Phone", ids: ["s14", "s13"] },
  { id: "abscess", label: "Dental abscess", icon: "Syringe", ids: ["s21"] },
  { id: "trauma", label: "Trauma", icon: "Siren", ids: ["s22", "s25"] },
  { id: "eyes", label: "Eyes & orbit", icon: "Eye", ids: ["s23", "s24"] },
  { id: "children", label: "Children", icon: "Baby", ids: ["s26"] },
  { id: "hospital", label: "Around the hospital", icon: "Building2", ids: ["s11", "s18", "s112"] },
  { id: "clinics", label: "Clinics, theatres & ward rounds", icon: "Stethoscope", ids: ["s12", "s19", "s113"] },
  { id: "admissions", label: "Admissions & discharges", icon: "ClipboardList", ids: ["s17", "s16"] },
  { id: "booking", label: "Booking & requests", icon: "CalendarPlus", ids: ["s110", "s111", "s36", "s39", "s310", "s311", "s312", "s313", "s37", "s38"] },
  { id: "cerner", label: "Cerner notes & lists", icon: "Monitor", ids: ["s31", "s32", "s33", "s34", "s35", "s314", "s15"] },
  { id: "contacts", label: "Contacts", icon: "Mail", ids: ["s41", "s42", "s43", "s44", "s45"] }
];
const TOPIC_OF = {};
HANDBOOK_TOPICS.forEach(t => t.ids.forEach(id => { TOPIC_OF[id] = t.id; }));

const TOPIC_ICONS = {
  Phone, Syringe, Siren, Eye, Baby, Building2, Stethoscope, ClipboardList, CalendarPlus,
  Monitor, Mail, BookOpen, Moon, FileText, Info, Users, Bell, Link2, AlertTriangle, Video
};
const TOPIC_ICON_NAMES = Object.keys(TOPIC_ICONS);
function topicIcon(name) { return TOPIC_ICONS[name] || FileText; }
const slug = (s) => String(s || "").toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "") || "general";

/* The admin editor works in plain text, so anyone can maintain the handbook without knowing the
   block format. These two functions convert between the two. */
function textToBlocks(text) {
  const lines = String(text || "").replace(/\r/g, "").split("\n");
  const out = [];
  let cur = null;
  const flush = () => { if (cur) { out.push(cur); cur = null; } };
  lines.forEach(raw => {
    const line = raw.trim();
    if (!line) { flush(); return; }
    if (line.startsWith("## ")) { flush(); out.push({ t: "h", x: line.slice(3).trim() }); return; }
    if (line.startsWith("!! ")) { flush(); out.push({ t: "red", x: line.slice(3).trim() }); return; }
    if (line.startsWith("! ")) { flush(); out.push({ t: "warn", x: line.slice(2).trim() }); return; }
    const ol = line.match(/^\d+[.)]\s+(.*)$/);
    if (ol) {
      if (!cur || cur.t !== "ol") { flush(); cur = { t: "ol", x: [] }; }
      cur.x.push(ol[1].trim());
      return;
    }
    if (/^[-*\u2022]\s+/.test(line)) {
      if (!cur || cur.t !== "ul") { flush(); cur = { t: "ul", x: [] }; }
      cur.x.push(line.replace(/^[-*\u2022]\s+/, ""));
      return;
    }
    const sep = line.indexOf("::");
    if (sep > 0) {
      if (!cur || cur.t !== "kv") { flush(); cur = { t: "kv", x: [] }; }
      cur.x.push([line.slice(0, sep).trim(), line.slice(sep + 2).trim()]);
      return;
    }
    flush();
    out.push({ t: "p", x: line });
  });
  flush();
  return out;
}
function blocksToText(blocks) {
  const parts = [];
  (blocks || []).forEach(b => {
    if (b.t === "h") parts.push("## " + b.x);
    else if (b.t === "p") parts.push(b.x);
    else if (b.t === "warn") parts.push("! " + b.x);
    else if (b.t === "red") parts.push("!! " + b.x);
    else if (b.t === "ul") parts.push(b.x.map(v => "- " + v).join("\n"));
    else if (b.t === "ol") parts.push(b.x.map((v, i) => (i + 1) + ". " + v).join("\n"));
    else if (b.t === "kv") parts.push(b.x.map(r => r[0] + " :: " + r[1]).join("\n"));
  });
  return parts.join("\n\n");
}

/* Scroll an element into view inside whichever ancestor is doing the scrolling. */
function scrollToEl(el) {
  if (!el) return;
  let p = el.parentElement;
  while (p && p !== document.body) {
    const oy = getComputedStyle(p).overflowY;
    if ((oy === "auto" || oy === "scroll") && p.scrollHeight > p.clientHeight + 4) break;
    p = p.parentElement;
  }
  if (p && p !== document.body) {
    const top = el.getBoundingClientRect().top - p.getBoundingClientRect().top + p.scrollTop - 8;
    p.scrollTo({ top, behavior: "smooth" });
  } else {
    window.scrollTo({ top: el.getBoundingClientRect().top + window.scrollY - 8, behavior: "smooth" });
  }
}

/* ================= small shared components ================= */
function Card({ children, className }) {
  return <div className={"rounded-lg border border-outline-variant bg-surface-container p-4 " + (className || "")}>{children}</div>;
}
function KV({ rows }) {
  return (
    <div className="divide-y divide-outline-variant">
      {rows.map((r, i) => {
        const href = linkFor(r[1]);
        const blank = !r[1] || !String(r[1]).trim();
        return (
          <div key={i} className="flex items-start justify-between gap-3 py-2">
            <div className="text-sm text-on-surface-variant">{r[0]}</div>
            {blank
              ? <div className="text-right text-sm font-semibold text-clinical-gray">to be added</div>
              : href
                ? <a href={href} className="max-w-full break-all text-right text-sm font-semibold underline decoration-2 underline-offset-2" style={{ color: NHS }}>{r[1]}</a>
                : <div className="text-right text-sm font-semibold text-on-surface">{r[1]}</div>}
          </div>
        );
      })}
    </div>
  );
}
function Blocks({ blocks }) {
  return (
    <div className="space-y-3">
      {blocks.map((b, i) => {
        if (b.t === "p") return <p key={i} className="text-sm leading-relaxed text-on-surface-variant">{b.x}</p>;
        if (b.t === "h") return <div key={i} className="pt-1 font-mono text-label-caps uppercase text-clinical-gray">{b.x}</div>;
        if (b.t === "ul") return (
          <ul key={i} className="space-y-1.5">
            {b.x.map((li, j) => (
              <li key={j} className="flex gap-2 text-sm leading-relaxed text-on-surface-variant">
                <span className="mt-2 h-1.5 w-1.5 flex-none rounded-full" style={{ backgroundColor: NHS }}></span>
                <span>{li}</span>
              </li>
            ))}
          </ul>
        );
        if (b.t === "ol") return (
          <ol key={i} className="space-y-2">
            {b.x.map((li, j) => (
              <li key={j} className="flex gap-2.5 text-sm leading-relaxed text-on-surface-variant">
                <span className="flex-none font-mono text-xs font-bold leading-5" style={{ color: NHS }}>{j + 1}</span>
                <span>{li}</span>
              </li>
            ))}
          </ol>
        );
        if (b.t === "warn") return (
          <div key={i} className="flex gap-2 rounded border border-warn-outline bg-warn-container p-3 text-sm leading-relaxed text-on-warn-container">
            <AlertTriangle size={16} className="mt-0.5 flex-none" /><span>{b.x}</span>
          </div>
        );
        if (b.t === "red") return (
          <div key={i} className="flex gap-2 rounded border border-danger-outline bg-danger-container p-3 text-sm font-medium leading-relaxed text-on-danger-container">
            <Siren size={16} className="mt-0.5 flex-none" /><span>{b.x}</span>
          </div>
        );
        if (b.t === "kv") return <KV key={i} rows={b.x} />;
        return null;
      })}
    </div>
  );
}
function ConfirmBtn({ icon: Icon, label, confirmLabel, onConfirm, className }) {
  const [armed, setArmed] = useState(false);
  useEffect(() => {
    if (!armed) return;
    const t = setTimeout(() => setArmed(false), 3000);
    return () => clearTimeout(t);
  }, [armed]);
  return (
    <button
      onClick={() => { if (armed) { setArmed(false); onConfirm(); } else setArmed(true); }}
      className={(armed ? "bg-danger text-white " : "text-danger ") + "flex items-center gap-1 rounded px-2 py-1 text-xs font-semibold transition-colors " + (className || "")}
    >
      {Icon && !armed ? <Icon size={14} /> : null}
      {armed ? (confirmLabel || "Tap to confirm") : (label || "")}
    </button>
  );
}
function PasswordInput({ value, onChange, placeholder }) {
  const [show, setShow] = useState(false);
  return (
    <div className="relative">
      <input
        type={show ? "text" : "password"}
        value={value}
        onChange={e => onChange(e.target.value)}
        placeholder={placeholder}
        className="w-full rounded border border-outline bg-surface-container px-3 py-2.5 pr-10 text-sm outline-none focus:border-nhs-blue focus:ring-1 focus:ring-nhs-blue"
      />
      <button onClick={() => setShow(s => !s)} className="absolute right-2 top-2.5 text-clinical-gray">
        {show ? <EyeOff size={18} /> : <Eye size={18} />}
      </button>
    </div>
  );
}
const inputCls = "w-full rounded border border-outline bg-surface-container px-3 py-2.5 text-sm outline-none focus:border-nhs-blue focus:ring-1 focus:ring-nhs-blue";
const btnPrimary = "w-full rounded py-2.5 text-sm font-bold text-white disabled:opacity-60";

/* ================= main app ================= */
/* ================= main app ================= */
export default function OMFSApp() {
  const [phase, setPhase] = useState("loading"); // loading | notconfigured | authfailed | setup | auth | in
  const [me, setMe] = useState(null);
  const [tab, setTab] = useState("home");
  const [boardView, setBoardView] = useState("chat");
  const [boardSeen, setBoardSeen] = useState(() => {
    try { return Number(localStorage.getItem("omfs.boardSeen") || 0); } catch (e) { return 0; }
  });
  const [dark, setDark] = useState(() => {
    try { return localStorage.getItem("omfs.theme") === "dark"; } catch (e) { return false; }
  });
  useEffect(() => {
    document.documentElement.classList.toggle("dark", dark);
    try { localStorage.setItem("omfs.theme", dark ? "dark" : "light"); } catch (e) {}
  }, [dark]);
  const openTab = (id) => {
    setTab(id);
    if (id === "board") {
      const now = Date.now();
      setBoardSeen(now);
      try { localStorage.setItem("omfs.boardSeen", String(now)); } catch (e) {}
    }
  };
  const [users, setUsers] = useState([]);
  const [pending, setPending] = useState([]);
  const [notices, setNotices] = useState([]);
  const [guides, setGuides] = useState([]);
  const [chat, setChat] = useState([]);
  const [rotas, setRotas] = useState([]);
  const [quickLinks, setQuickLinks] = useState([]);
  const [emergencyShortcut, setEmergencyShortcut] = useState({
    title: "Retrobulbar haemorrhage", subtitle: "Sight-threatening emergency — open the steps", sectionId: "s24"
  });
  const [directory, setDirectory] = useState([]);
  const [handbookEdits, setHandbookEdits] = useState([]);
  const [nightsSections, setNightsSections] = useState([]);
  const [swaps, setSwaps] = useState([]);
  const [keyNumbers, setKeyNumbers] = useState(KEY_NUMBERS);
  const [audits, setAudits] = useState([]);
  const [auditMeta, setAuditMeta] = useState({});
  const [dms, setDms] = useState([]);
  const [pageDocs, setPageDocs] = useState({});
  const [teaching, setTeaching] = useState([]);
  const [notifPermission, setNotifPermission] = useState(
    typeof Notification !== "undefined" ? Notification.permission : "unsupported"
  );
  const [mappingRota, setMappingRota] = useState(null);
  const [toastMsg, setToastMsg] = useState(null);
  const [jumpTo, setJumpTo] = useState(null);
  const [editor, setEditor] = useState(null); // {kind:'notice'|'guide', item}
  const toastTimer = useRef(null);

  const toast = (msg) => {
    setToastMsg(msg);
    if (toastTimer.current) clearTimeout(toastTimer.current);
    toastTimer.current = setTimeout(() => setToastMsg(null), 2600);
  };

  /* ---------- boot ---------- */
  useEffect(() => {
    let cancelled = false;
    (async () => {
      if (!isConfigured) { setPhase("notconfigured"); return; }
      try {
        await Promise.race([
          authReady,
          new Promise((_, reject) => setTimeout(() => reject(new Error("timeout")), 10000))
        ]);
      } catch (e) {
        if (!cancelled) setPhase("authfailed");
        return;
      }
      if (cancelled) return;
      try {
        const cfgSnap = await getDoc(doc(db, "meta", "config"));
        if (cancelled) return;
        if (!cfgSnap.exists()) { setPhase("setup"); return; }
        const sessRaw = localStorage.getItem("omfs-session");
        if (sessRaw) {
          try {
            const sess = JSON.parse(sessRaw);
            const uSnap = await getDoc(doc(db, "users", sess.username));
            if (uSnap.exists() && !cancelled) {
              setMe({ username: sess.username, ...uSnap.data() });
              setPhase("in");
              return;
            }
          } catch (e) { /* ignore bad local session */ }
        }
        if (!cancelled) setPhase("auth");
      } catch (e) {
        if (!cancelled) setPhase("authfailed");
      }
    })();
    return () => { cancelled = true; };
  }, []);

  /* ---------- always-on listeners once logged in: notices + guides + quick links + directory ---------- */
  useEffect(() => {
    if (phase !== "in") return;
    const unsubN = onSnapshot(
      query(collection(db, "notices"), orderBy("at", "desc"), limit(40)),
      (snap) => setNotices(snap.docs.map(d => ({ id: d.id, ...d.data() }))),
      (err) => console.error("notices listener:", err)
    );
    const unsubG = onSnapshot(
      query(collection(db, "guides"), orderBy("at", "desc"), limit(150)),
      (snap) => setGuides(snap.docs.map(d => ({ id: d.id, ...d.data() }))),
      (err) => console.error("guides listener:", err)
    );
    const unsubQ = onSnapshot(
      collection(db, "quickLinks"),
      (snap) => setQuickLinks(snap.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => (a.order || 0) - (b.order || 0))),
      (err) => console.error("quickLinks listener:", err)
    );
    const unsubE = onSnapshot(
      doc(db, "meta", "emergencyShortcut"),
      (snap) => { if (snap.exists()) setEmergencyShortcut(snap.data()); },
      (err) => console.error("emergencyShortcut listener:", err)
    );
    // handbook edits, the Night SHO page and page-level documents are small and needed on more than
    // one tab, so they ride along with the always-on listeners
    const unsubH = onSnapshot(
      collection(db, "handbookEdits"),
      (snap) => setHandbookEdits(snap.docs.map(d => ({ id: d.id, ...d.data() }))),
      (err) => console.error("handbookEdits listener:", err)
    );
    const unsubSw = onSnapshot(
      query(collection(db, "swaps"), orderBy("at", "desc"), limit(200)),
      (snap) => setSwaps(snap.docs.map(d => ({ id: d.id, ...d.data() }))),
      (err) => console.error("swaps listener:", err)
    );
    const unsubKN = onSnapshot(
      doc(db, "meta", "keyNumbers"),
      (snap) => {
        const rows = snap.exists() ? snap.data().rows : null;
        setKeyNumbers(Array.isArray(rows) && rows.length ? rows.map(r => [r.label || "", r.value || ""]) : KEY_NUMBERS);
      },
      (err) => console.error("keyNumbers listener:", err)
    );
    const unsubAu = onSnapshot(
      collection(db, "audits"),
      (snap) => setAudits(snap.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => (b.at || 0) - (a.at || 0))),
      (err) => console.error("audits listener:", err)
    );
    const unsubAM = onSnapshot(
      doc(db, "meta", "auditMeeting"),
      (snap) => setAuditMeta(snap.exists() ? snap.data() : {}),
      (err) => console.error("auditMeeting listener:", err)
    );
    const unsubNi = onSnapshot(
      collection(db, "nightsSections"),
      (snap) => setNightsSections(snap.docs.map(d => ({ id: d.id, ...d.data() }))),
      (err) => console.error("nightsSections listener:", err)
    );
    const unsubPD = onSnapshot(
      collection(db, "pageDocs"),
      (snap) => {
        const map = {};
        snap.docs.forEach(d => { map[d.id] = d.data().files || []; });
        setPageDocs(map);
      },
      (err) => console.error("pageDocs listener:", err)
    );
    // the team directory — name, grade and profile picture, used for @mentions, DMs and profile cards
    const unsubD = onSnapshot(
      collection(db, "users"),
      (snap) => setDirectory(snap.docs.map(d => {
        const u = d.data();
        return {
          username: d.id, name: u.name, role: u.role || "", designation: u.designation || "",
          intro: u.intro || "", avatar: u.avatar || "", avatarColor: u.avatarColor || "blue"
        };
      })),
      (err) => console.error("directory listener:", err)
    );
    return () => {
      unsubN(); unsubG(); unsubQ(); unsubD(); unsubE(); unsubH(); unsubNi(); unsubPD(); unsubSw();
      unsubKN(); unsubAu(); unsubAM();
    };
  }, [phase]);

  /* ---------- chat listener (only while Chat tab is open) ---------- */
  useEffect(() => {
    if (phase !== "in" || (tab !== "chat" && tab !== "board")) return;
    const unsub = onSnapshot(
      query(collection(db, "chat"), orderBy("at", "desc"), limit(200)),
      (snap) => setChat(snap.docs.map(d => ({ id: d.id, ...d.data() })).reverse()),
      (err) => console.error("chat listener:", err)
    );
    return () => unsub();
  }, [phase, tab]);

  /* ---------- direct messages: only the two people in a thread ever load it ---------- */
  useEffect(() => {
    if (phase !== "in" || !me || tab !== "board") return;
    const unsub = onSnapshot(
      query(collection(db, "dms"), where("members", "array-contains", me.username), limit(500)),
      (snap) => setDms(snap.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => (a.at || 0) - (b.at || 0))),
      (err) => console.error("dms listener:", err)
    );
    return () => unsub();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [phase, tab, me && me.username]);

  /* ---------- rota listener (Home needs the latest one for the on-call box; Rota tab needs the full list) ---------- */
  useEffect(() => {
    if (phase !== "in" || (tab !== "rota" && tab !== "home")) return;
    const unsub = onSnapshot(
      query(collection(db, "rotas"), orderBy("at", "desc"), limit(12)),
      (snap) => setRotas(snap.docs.map(d => {
        const data = d.data();
        let rows = [];
        try { rows = JSON.parse(data.rowsJson || "[]"); } catch (e) {}
        let dateCols = {};
        try { dateCols = JSON.parse(data.dateColsJson || "{}"); } catch (e) {}
        return {
          id: d.id, label: data.label, by: data.by, at: data.at, rows,
          dateRowIndex: data.dateRowIndex ?? null, dateCols, roleMapping: data.roleMapping || null
        };
      })),
      (err) => console.error("rotas listener:", err)
    );
    return () => unsub();
  }, [phase, tab]);

  /* ---------- admin listeners (users + pending, only while Admin tab is open) ---------- */
  useEffect(() => {
    if (phase !== "in" || tab !== "admin" || !me || !me.isAdmin) return;
    const unsubU = onSnapshot(collection(db, "users"), (snap) => {
      setUsers(snap.docs.map(d => ({ id: d.id, ...d.data() })));
    }, (err) => console.error("users listener:", err));
    const unsubP = onSnapshot(collection(db, "pending"), (snap) => {
      setPending(snap.docs.map(d => ({ id: d.id, ...d.data() })));
    }, (err) => console.error("pending listener:", err));
    return () => { unsubU(); unsubP(); };
  }, [phase, tab, me]);

  /* ---------- teaching listener (loads when the Teaching screen is opened) ---------- */
  useEffect(() => {
    if (phase !== "in" || tab !== "teaching") return;
    const unsub = onSnapshot(collection(db, "teaching"), (snap) => {
      setTeaching(snap.docs.map(d => ({ id: d.id, ...d.data() })));
    }, (err) => console.error("teaching listener:", err));
    return () => unsub();
  }, [phase, tab]);

  /* ---------- seed the two starter quick links once, the first time an admin sees an empty grid ---------- */
  useEffect(() => {
    if (phase === "in" && me && me.isAdmin && quickLinks.length === 0) {
      const t = setTimeout(ensureDefaultQuickLinks, 1500);
      return () => clearTimeout(t);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [phase, me, quickLinks.length]);

  /* ---------- foreground notifications: a browser notification while this tab is open, for new chat mentions/messages ---------- */
  const lastSeenChatId = useRef(null);
  useEffect(() => {
    if (phase !== "in" || !me) return;
    if (chat.length === 0) return;
    const last = chat[chat.length - 1];
    if (lastSeenChatId.current === null) { lastSeenChatId.current = last.id; return; }
    if (last.id !== lastSeenChatId.current) {
      lastSeenChatId.current = last.id;
      if (last.un !== me.username && notifPermission === "granted" && document.visibilityState !== "visible") {
        const mentioned = (last.mentions || []).includes(me.username);
        try {
          new Notification(mentioned ? `${last.name} mentioned you` : "New OMFS chat message", { body: last.text });
        } catch (e) {}
      }
    }
  }, [chat, me, notifPermission, phase]);

  /* ---------- swap alerts (same foreground-only notifications as chat) ---------- */
  const lastSwapAlertId = useRef(null);
  useEffect(() => {
    if (phase !== "in" || !me) return;
    const mine = swaps.filter(s => swapNeedsMe(s, me));
    if (mine.length === 0) return;
    const top = mine[0];
    if (lastSwapAlertId.current === null) { lastSwapAlertId.current = top.id + top.status; return; }
    if (lastSwapAlertId.current === top.id + top.status) return;
    lastSwapAlertId.current = top.id + top.status;
    if (notifPermission === "granted" && document.visibilityState !== "visible") {
      try {
        new Notification(
          top.status === "pending_peer" ? top.fromName + " wants to swap an on-call" : "On-call swap needs approval",
          { body: top.mineShift + " · " + swapDate(top.mineDate) }
        );
      } catch (e) {}
    }
  }, [swaps, me, notifPermission, phase]);

  /* ---------- auth actions ---------- */
  const doSetup = async ({ name, role, username, password }) => {
    const un = username.trim().toLowerCase();
    if (!name.trim()) return "Please enter your name.";
    if (!/^[a-z0-9._-]{3,20}$/.test(un)) return "Username: 3–20 characters, letters/numbers/dots only, no spaces.";
    if (password.length < 6) return "Password needs at least 6 characters.";
    try {
      const cfgSnap = await getDoc(doc(db, "meta", "config"));
      if (cfgSnap.exists()) { setPhase("auth"); return "This app is already set up — please log in."; }
      const passHash = await sha256(un + "|" + password);
      const founder = { name: name.trim(), role, username: un, passHash, isAdmin: true, at: Date.now() };
      await setDoc(doc(db, "users", un), founder);
      await addDoc(collection(db, "notices"), {
        title: "Log every on-call patient",
        body: "On-call doctors should log every patient seen on their shift — it records activity and feeds into M&Ms and audits. All DCTs receive a QI certificate at the end of the year. Queries — contact Mr Chiu, Consultant OMFS.",
        pinned: true, author: name.trim(), at: Date.now()
      });
      await setDoc(doc(db, "meta", "config"), { setup: true, at: Date.now() });
      localStorage.setItem("omfs-session", JSON.stringify({ username: un }));
      setMe(founder);
      setPhase("in"); setTab("home");
      toast("You're set up as the founding admin");
      return null;
    } catch (e) {
      console.error(e);
      return "Something went wrong talking to Firebase — check src/firebase.js has your real config, and that Firestore is created in the Firebase console.";
    }
  };

  const doLogin = async (username, password) => {
    const un = username.trim().toLowerCase();
    if (!un || !password) return "Enter your username and password.";
    try {
      const uSnap = await getDoc(doc(db, "users", un));
      if (!uSnap.exists()) {
        const pSnap = await getDoc(doc(db, "pending", un));
        if (pSnap.exists()) return "Your account request is still awaiting admin approval.";
        return "No account found with that username — request one below.";
      }
      const u = uSnap.data();
      const h = await sha256(un + "|" + password);
      if (h !== u.passHash) return "Incorrect password.";
      setMe({ username: un, ...u });
      localStorage.setItem("omfs-session", JSON.stringify({ username: un }));
      setPhase("in"); setTab("home");
      return null;
    } catch (e) {
      console.error(e);
      return "Couldn't reach the database — check your internet connection and try again.";
    }
  };

  const doRequest = async ({ name, role, username, password, confirm }) => {
    const un = username.trim().toLowerCase();
    if (!name.trim()) return "Please enter your name.";
    if (!/^[a-z0-9._-]{3,20}$/.test(un)) return "Username: 3–20 characters, letters/numbers/dots only, no spaces.";
    if (password.length < 6) return "Password needs at least 6 characters.";
    if (password !== confirm) return "Passwords don't match.";
    try {
      const [uSnap, pSnap] = await Promise.all([getDoc(doc(db, "users", un)), getDoc(doc(db, "pending", un))]);
      if (uSnap.exists() || pSnap.exists()) return "That username is taken — try another.";
      const passHash = await sha256(un + "|" + password);
      await setDoc(doc(db, "pending", un), { name: name.trim(), role, username: un, passHash, at: Date.now() });
      return null;
    } catch (e) {
      console.error(e);
      return "Couldn't reach the database — check your internet connection and try again.";
    }
  };

  const logout = () => {
    localStorage.removeItem("omfs-session");
    setMe(null); setPhase("auth"); setTab("home");
  };

  /* ---------- my profile ---------- */
  const saveProfile = async (data) => {
    if (!String(data.name || "").trim()) { toast("A name is needed"); return; }
    const patch = {
      name: data.name.trim(), role: data.role || me.role || "",
      designation: String(data.designation || "").trim(),
      intro: String(data.intro || "").trim(),
      avatar: data.avatar || "", avatarColor: data.avatarColor || "blue"
    };
    try {
      await updateDoc(doc(db, "users", me.username), patch);
      setMe(m => ({ ...m, ...patch }));
      toast("Profile saved");
    } catch (e) { console.error(e); toast("Couldn't save your profile"); }
  };
  /* Username is the account's key, so a change copies the account across and re-points the session.
     Older chat messages keep the name they were sent under — the profile screen says so. */
  const changeMyUsername = async (nextRaw) => {
    const next = String(nextRaw || "").trim().toLowerCase();
    if (!/^[a-z0-9._-]{3,20}$/.test(next)) { toast("Username: 3–20 characters, letters/numbers/dots"); return false; }
    if (next === me.username) return false;
    try {
      const [uSnap, pSnap] = await Promise.all([getDoc(doc(db, "users", next)), getDoc(doc(db, "pending", next))]);
      if (uSnap.exists() || pSnap.exists()) { toast("That username is taken"); return false; }
      const mine = await getDoc(doc(db, "users", me.username));
      if (!mine.exists()) { toast("Couldn't find your account"); return false; }
      await setDoc(doc(db, "users", next), { ...mine.data(), username: next });
      await deleteDoc(doc(db, "users", me.username));
      localStorage.setItem("omfs-session", JSON.stringify({ username: next }));
      setMe(m => ({ ...m, username: next }));
      toast("Username changed — use it to log in from now on");
      return true;
    } catch (e) { console.error(e); toast("Couldn't change your username"); return false; }
  };

  /* ---------- notices & guides ---------- */
  const saveEditor = async (kind, data, item) => {
    if (!data.title.trim()) { toast("A title is needed"); return; }
    try {
      if (kind === "notice") {
        if (item) await updateDoc(doc(db, "notices", item.id), { ...data, at: Date.now() });
        else await addDoc(collection(db, "notices"), { ...data, author: me.name, at: Date.now() });
        toast(item ? "Notice updated" : "Notice posted");
      } else {
        if (item) await updateDoc(doc(db, "guides", item.id), { ...data, at: Date.now() });
        else await addDoc(collection(db, "guides"), { ...data, author: me.name, at: Date.now() });
        toast(item ? "Updated" : "Added");
      }
      setEditor(null);
    } catch (e) {
      console.error(e);
      toast("Couldn't save that — check your connection and try again");
    }
  };
  const deleteNotice = async (id) => {
    try { await deleteDoc(doc(db, "notices", id)); toast("Notice deleted"); }
    catch (e) { console.error(e); toast("Couldn't delete that notice"); }
  };
  const deleteGuide = async (id) => {
    try { await deleteDoc(doc(db, "guides", id)); toast("Deleted"); }
    catch (e) { console.error(e); toast("Couldn't delete that"); }
  };

  /* ---------- chat ---------- */
  const sendChat = async (text, mentions) => {
    const t = text.trim();
    if (!t) return;
    try {
      await addDoc(collection(db, "chat"), { un: me.username, name: me.name, role: me.role, text: t, mentions: mentions || [], at: Date.now() });
    } catch (e) { console.error(e); toast("Message didn't send — check your connection"); }
  };
  const deleteChatMsg = async (id) => {
    try { await deleteDoc(doc(db, "chat", id)); }
    catch (e) { console.error(e); }
  };
  const clearChat = async () => {
    try {
      const snap = await getDocs(collection(db, "chat"));
      await Promise.all(snap.docs.map(d => deleteDoc(d.ref)));
      toast("Chat cleared");
    } catch (e) { console.error(e); toast("Couldn't clear the chat"); }
  };

  /* ---------- direct messages ---------- */
  const sendDm = async (toUn, text) => {
    const t = String(text || "").trim();
    if (!t || !toUn) return;
    const peer = directory.find(d => d.username === toUn);
    try {
      await addDoc(collection(db, "dms"), {
        members: [me.username, toUn].sort(),
        fromUn: me.username, fromName: me.name,
        toUn, toName: peer ? peer.name : toUn,
        text: t, at: Date.now()
      });
    } catch (e) { console.error(e); toast("Message didn't send — check your connection"); }
  };
  const deleteDm = async (id) => {
    try { await deleteDoc(doc(db, "dms", id)); }
    catch (e) { console.error(e); toast("Couldn't delete that"); }
  };

  /* ---------- key numbers on Home ---------- */
  const saveKeyNumbers = async (rows) => {
    const clean = (rows || [])
      .map(r => ({ label: String(r[0] || "").trim(), value: String(r[1] || "").trim() }))
      .filter(r => r.label || r.value);
    try {
      await setDoc(doc(db, "meta", "keyNumbers"), { rows: clean, by: me.name, at: Date.now() });
      toast("Key numbers saved");
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };

  /* ---------- audits ----------
     Anyone can add a programme; it only appears department-wide once an admin approves it. */
  const createAudit = async (data) => {
    try {
      const rec = {
        title: data.title, authors: data.authors || [], status: data.status || "ongoing",
        notes: data.notes || "", approved: !!me.isAdmin,
        byUn: me.username, by: me.name, at: Date.now()
      };
      if (me.isAdmin) { rec.approvedBy = me.name; rec.approvedAt = Date.now(); }
      await addDoc(collection(db, "audits"), rec);
      toast(me.isAdmin ? "Added" : "Sent to the admins for approval");
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const updateAudit = async (audit, data) => {
    try {
      await updateDoc(doc(db, "audits", audit.id), {
        title: data.title, authors: data.authors || [],
        status: data.status, notes: data.notes || "",
        editedBy: me.name, editedAt: Date.now()
      });
      toast("Saved");
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const setAuditStatus = async (audit, status) => {
    try { await updateDoc(doc(db, "audits", audit.id), { status, statusBy: me.name, statusAt: Date.now() }); }
    catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const approveAudit = async (audit, ok) => {
    try {
      if (ok) await updateDoc(doc(db, "audits", audit.id), { approved: true, approvedBy: me.name, approvedAt: Date.now() });
      else await deleteDoc(doc(db, "audits", audit.id));
      toast(ok ? "Published to the team" : "Rejected");
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const deleteAudit = async (audit) => {
    try { await deleteDoc(doc(db, "audits", audit.id)); toast("Deleted"); }
    catch (e) { console.error(e); toast("Couldn't delete that"); }
  };
  const saveAuditMeta = async (data) => {
    try {
      await setDoc(doc(db, "meta", "auditMeeting"), { ...data, by: me.name, at: Date.now() }, { merge: true });
      toast("Saved");
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };

  /* ---------- rota ---------- */
  const uploadRota = async (file, label) => {
    try {
      const buf = await file.arrayBuffer();
      const bytes = new Uint8Array(buf);

      // Pass 1: formatted text, for display (unchanged from before).
      const wb1 = XLSX.read(bytes, { type: "array" });
      const ws1 = wb1.Sheets[wb1.SheetNames[0]];
      const rawFull = XLSX.utils.sheet_to_json(ws1, { header: 1, raw: false, defval: "" });

      // Pass 2: real Date objects, so we can find which row/columns hold actual dates.
      const wb2 = XLSX.read(bytes, { type: "array", cellDates: true });
      const ws2 = wb2.Sheets[wb2.SheetNames[0]];
      const datesFull = XLSX.utils.sheet_to_json(ws2, { header: 1, raw: true, defval: null });

      const keepIdx = [];
      rawFull.forEach((r, i) => { if (Array.isArray(r) && r.some(c => String(c).trim() !== "")) keepIdx.push(i); });
      const kept = keepIdx.slice(0, 150);
      if (!kept.length) { toast("That sheet looks empty"); return; }

      const rows = kept.map(i => rawFull[i].slice(0, 40).map(c => String(c)));
      const rowsDates = kept.map(i => (datesFull[i] || []).slice(0, 40));

      let dateRowIndex = -1, bestCount = 0, dateCols = {};
      rowsDates.forEach((row, r) => {
        const map = {}; let count = 0;
        const textRow = rows[r] || [];
        const width = Math.max(row.length, textRow.length);
        for (let c = 0; c < width; c++) {
          const d = parseSheetDate(row[c]) || parseSheetDate(textRow[c]);
          if (d) { map[c] = d.toISOString(); count++; }
        }
        if (count > bestCount) { bestCount = count; dateRowIndex = r; dateCols = map; }
      });

      /* The sheet keeps the same shape most weeks, so reuse the last rota's on-call rows —
         matched on each row's label rather than its position, in case rows have shifted. */
      let carried = null;
      const prev = rotas.find(r => r.roleMapping);
      if (prev) {
        const norm = (s) => String(s == null ? "" : s).toLowerCase().replace(/\s+/g, " ").trim();
        const labels = rows.map(r => norm(r[0]));
        const required = ["consultantRow", "firstCallDayRow", "secondCallDayRow"];
        const next = {};
        let ok = true;
        Object.entries(prev.roleMapping).forEach(([key, idx]) => {
          if (idx === null || idx === undefined || idx === "") { next[key] = null; return; }
          const wanted = norm((prev.rows[idx] || [])[0]);
          let found = wanted ? labels.indexOf(wanted) : -1;
          if (found < 0 && rows[idx] && norm(rows[idx][0]) === wanted) found = Number(idx);
          if (found < 0) { next[key] = null; if (required.includes(key)) ok = false; }
          else next[key] = found;
        });
        if (ok) carried = next;
      }
      await addDoc(collection(db, "rotas"), {
        label: label.trim() || ("Rota — " + new Date().toLocaleDateString("en-GB")),
        by: me.name, at: Date.now(),
        rowsJson: JSON.stringify(rows),
        dateRowIndex: bestCount > 0 ? dateRowIndex : null,
        dateColsJson: bestCount > 0 ? JSON.stringify(dateCols) : null,
        roleMapping: carried
      });
      toast(bestCount === 0
        ? "Uploaded, but no row of dates was recognised — check the dates row reads like 17.08.2026"
        : carried
          ? "Rota uploaded — dates found and on-call rows carried over"
          : "Rota uploaded — dates found automatically");
    } catch (e) {
      console.error(e);
      toast("Couldn't read that file — is it .xlsx or .csv?");
    }
  };
  const saveRoleMapping = async (rotaId, mapping) => {
    try { await updateDoc(doc(db, "rotas", rotaId), { roleMapping: mapping }); toast("On-call roles saved"); }
    catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const deleteRota = async (id) => {
    try { await deleteDoc(doc(db, "rotas", id)); toast("Rota deleted"); }
    catch (e) { console.error(e); toast("Couldn't delete that rota"); }
  };

  /* ---------- quick links ---------- */
  const saveQuickLink = async (item, data) => {
    try {
      if (item) await updateDoc(doc(db, "quickLinks", item.id), data);
      else await addDoc(collection(db, "quickLinks"), { ...data, order: quickLinks.length, at: Date.now() });
      toast(item ? "Quick link updated" : "Quick link added");
    } catch (e) { console.error(e); toast("Couldn't save that quick link"); }
  };
  const deleteQuickLink = async (id) => {
    try { await deleteDoc(doc(db, "quickLinks", id)); toast("Quick link removed"); }
    catch (e) { console.error(e); toast("Couldn't remove that"); }
  };
  const ensureDefaultQuickLinks = async () => {
    if (quickLinks.length > 0) return;
    try {
      await addDoc(collection(db, "quickLinks"), {
        label: "Acute Activity Audit", icon: "ClipboardCheck", type: "external",
        url: "https://forms.office.com/Pages/DesignPageV2.aspx?subpage=design&FormId=klpmVKbhEUWwrQsJZ20Vjv8m4tEkf1tNjKVBr3PMTiRUNkkxT0tEN1dEU0RSRkdJSjFKWUhSSlVHNi4u&Token=3da14898d25449c69058100c89677a73",
        order: 0, at: Date.now()
      });
      await addDoc(collection(db, "quickLinks"), { label: "DCT Teaching", icon: "GraduationCap", type: "teaching", order: 1, at: Date.now() });
    } catch (e) { console.error(e); }
  };
  const saveEmergencyShortcut = async (data) => {
    try { await setDoc(doc(db, "meta", "emergencyShortcut"), data); toast("Emergency shortcut updated"); }
    catch (e) { console.error(e); toast("Couldn't save that"); }
  };

  /* ---------- on-call swaps ----------
     A swap moves through two gates: the colleague agrees, then an admin approves. Only approved
     swaps are visible department-wide; everyone involved keeps the full history either way. */
  const createSwap = async (data) => {
    const peer = directory.find(d => d.username === data.toUn);
    const isOpen = !!data.open;
    try {
      await addDoc(collection(db, "swaps"), {
        fromUn: me.username, fromName: me.name, fromRole: me.role,
        toUn: isOpen ? "" : data.toUn, toName: isOpen ? "" : (peer ? peer.name : data.toUn),
        open: isOpen, wantsBack: !!data.theirsShift,
        mineDate: data.mineDate, mineShift: data.mineShift,
        theirsDate: data.theirsDate || "", theirsShift: data.theirsShift || "",
        note: data.note || "",
        status: isOpen ? "open" : "pending_peer", at: Date.now(), rotaUpdated: false
      });
      toast(isOpen ? "Posted — anyone in the department can pick it up" : (peer ? peer.name : "They") + " will be asked to agree first");
    } catch (e) { console.error(e); toast("Couldn't send that request"); }
  };
  /* An open request: someone offers to take it, then the person who asked confirms, then an admin approves. */
  const offerOnSwap = async (swap) => {
    try {
      await updateDoc(doc(db, "swaps", swap.id), {
        toUn: me.username, toName: me.name, toRole: me.role || "",
        status: "pending_requester", offeredAt: Date.now()
      });
      toast(swap.fromName.split(" ")[0] + " will be asked to confirm");
    } catch (e) { console.error(e); toast("Couldn't send that"); }
  };
  const requesterRespondOffer = async (swap, agreed) => {
    try {
      if (agreed) {
        await updateDoc(doc(db, "swaps", swap.id), {
          status: "pending_admin", peerAt: Date.now(), peerBy: me.name
        });
        toast("Agreed — an admin will approve it next");
      } else {
        await updateDoc(doc(db, "swaps", swap.id), {
          status: "open", toUn: "", toName: "",
          passedOn: [...(swap.passedOn || []), swap.toName].filter(Boolean)
        });
        toast("Back open for anyone else to pick up");
      }
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const peerRespondSwap = async (swap, agreed) => {
    try {
      await updateDoc(doc(db, "swaps", swap.id), {
        status: agreed ? "pending_admin" : "declined_peer",
        peerAt: Date.now(), peerBy: me.name
      });
      toast(agreed ? "Agreed — an admin will approve it next" : "Declined");
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const adminRespondSwap = async (swap, approved, reason) => {
    try {
      await updateDoc(doc(db, "swaps", swap.id), {
        status: approved ? "approved" : "declined_admin",
        adminAt: Date.now(), adminName: me.name,
        declineReason: approved ? "" : (reason || "")
      });
      toast(approved
        ? "Approved — remember to update the rota sheet and the NHS system"
        : "Marked as not approved");
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const deleteSwap = async (swap) => {
    try { await deleteDoc(doc(db, "swaps", swap.id)); toast("Deleted"); }
    catch (e) { console.error(e); toast("Couldn't delete that"); }
  };
  const clearSwapHistory = async () => {
    const done = swaps.filter(s => s.status !== "pending_peer" && s.status !== "pending_admin");
    if (!done.length) { toast("Nothing to clear"); return; }
    try {
      await Promise.all(done.map(s => deleteDoc(doc(db, "swaps", s.id))));
      toast("Swap history cleared");
    } catch (e) { console.error(e); toast("Couldn't clear the history"); }
  };
  const cancelSwap = async (swap) => {
    try { await updateDoc(doc(db, "swaps", swap.id), { status: "cancelled", cancelledAt: Date.now() }); toast("Withdrawn"); }
    catch (e) { console.error(e); toast("Couldn't withdraw that"); }
  };
  const markSwapRotaUpdated = async (swap) => {
    try { await updateDoc(doc(db, "swaps", swap.id), { rotaUpdated: true, rotaUpdatedAt: Date.now(), rotaUpdatedBy: me.name }); }
    catch (e) { console.error(e); toast("Couldn't save that"); }
  };

  /* ---------- documents (PDFs and the like) ----------
     Firestore caps a document at 1 MB, so a file is stored as one parent doc plus base64 chunks in
     a subcollection. That keeps whole handbook PDFs working without enabling Firebase Storage. */
  const DOC_CHUNK = 600000;
  const DOC_MAX = 15 * 1024 * 1024;
  const uploadDocFile = async (file, onProgress) => {
    if (file.size > DOC_MAX) { toast("That file is over 15 MB — compress it, or add it as a link"); return null; }
    try {
      const dataUrl = await new Promise((res, rej) => {
        const fr = new FileReader();
        fr.onload = () => res(fr.result);
        fr.onerror = () => rej(new Error("read failed"));
        fr.readAsDataURL(file);
      });
      const chunks = [];
      for (let i = 0; i < dataUrl.length; i += DOC_CHUNK) chunks.push(dataUrl.slice(i, i + DOC_CHUNK));
      const parent = await addDoc(collection(db, "docFiles"), {
        name: file.name, type: file.type || "application/octet-stream",
        size: file.size, chunks: chunks.length, by: me.name, at: Date.now()
      });
      for (let i = 0; i < chunks.length; i++) {
        await setDoc(doc(db, "docFiles", parent.id, "chunks", String(i)), { d: chunks[i] });
        if (onProgress) onProgress(Math.round(((i + 1) / chunks.length) * 100));
      }
      return { label: file.name, fileId: parent.id, size: file.size, type: file.type || "" };
    } catch (e) {
      console.error(e);
      toast("Couldn't upload that file");
      return null;
    }
  };
  const openDocFile = async (fileId) => {
    try {
      const head = await getDoc(doc(db, "docFiles", fileId));
      if (!head.exists()) { toast("That file is no longer here"); return; }
      const d = head.data();
      let dataUrl = d.data || "";
      if (!dataUrl) {
        const snap = await getDocs(collection(db, "docFiles", fileId, "chunks"));
        dataUrl = snap.docs
          .slice()
          .sort((x, y) => Number(x.id) - Number(y.id))
          .map(c => c.data().d)
          .join("");
      }
      if (!dataUrl) { toast("That file didn't finish uploading"); return; }
      const blob = await (await fetch(dataUrl)).blob();
      const url = URL.createObjectURL(new Blob([blob], { type: d.type || "application/octet-stream" }));
      const win = window.open(url, "_blank");
      if (!win) {
        const el = document.createElement("a");
        el.href = url; el.download = d.name || "document";
        document.body.appendChild(el); el.click(); el.remove();
      }
      setTimeout(() => URL.revokeObjectURL(url), 60000);
    } catch (e) { console.error(e); toast("Couldn't open that file"); }
  };
  const deleteDocFile = async (fileId) => {
    try {
      const snap = await getDocs(collection(db, "docFiles", fileId, "chunks"));
      await Promise.all(snap.docs.map(c => deleteDoc(c.ref)));
      await deleteDoc(doc(db, "docFiles", fileId));
    } catch (e) { console.error(e); }
  };

  /* page-level documents (e.g. the whole handbook as a PDF) */
  const addPageDoc = async (page, material) => {
    const files = [...(pageDocs[page] || []), material];
    try { await setDoc(doc(db, "pageDocs", page), { files, at: Date.now(), by: me.name }); toast("Document added"); }
    catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const removePageDoc = async (page, index) => {
    const list = pageDocs[page] || [];
    const gone = list[index];
    try {
      await setDoc(doc(db, "pageDocs", page), { files: list.filter((_, i) => i !== index), at: Date.now(), by: me.name });
      if (gone && gone.fileId) deleteDocFile(gone.fileId);
    } catch (e) { console.error(e); toast("Couldn't remove that"); }
  };

  /* ---------- handbook edits ---------- */
  const saveHandbookSection = async (section, data) => {
    try {
      if (section && !section.custom) {
        await setDoc(doc(db, "handbookEdits", section.id), {
          title: data.title, textBody: data.textBody,
          topicId: data.topicId || section.topicId, topicLabel: data.topicLabel || "",
          topicIcon: data.topicIcon || "", files: section.files || [],
          custom: false, hidden: false, by: me.name, at: Date.now()
        });
      } else if (section && section.custom) {
        await updateDoc(doc(db, "handbookEdits", section.id), {
          title: data.title, textBody: data.textBody,
          topicId: data.topicId, topicLabel: data.topicLabel || "",
          topicIcon: data.topicIcon || "", by: me.name, at: Date.now()
        });
      } else {
        await addDoc(collection(db, "handbookEdits"), {
          title: data.title, textBody: data.textBody,
          topicId: data.topicId, topicLabel: data.topicLabel || "",
          topicIcon: data.topicIcon || "", files: [],
          custom: true, hidden: false, by: me.name, at: Date.now()
        });
      }
      toast("Saved");
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const resetHandbookSection = async (id) => {
    try { await deleteDoc(doc(db, "handbookEdits", id)); toast("Back to the original text"); }
    catch (e) { console.error(e); toast("Couldn't undo that"); }
  };
  const hideHandbookSection = async (section) => {
    try {
      if (section.custom) await deleteDoc(doc(db, "handbookEdits", section.id));
      else await setDoc(doc(db, "handbookEdits", section.id), {
        title: section.title, textBody: blocksToText(section.blocks), topicId: section.topicId,
        files: section.files || [], custom: false, hidden: true, by: me.name, at: Date.now()
      });
      toast("Removed");
    } catch (e) { console.error(e); toast("Couldn't remove that"); }
  };
  const setHandbookFiles = async (section, files) => {
    try {
      await setDoc(doc(db, "handbookEdits", section.id), {
        title: section.title,
        textBody: section.textBody != null ? section.textBody : blocksToText(section.blocks),
        topicId: section.topicId, topicLabel: section.topicLabel || "", topicIcon: section.topicIcon || "",
        files, custom: !!section.custom, hidden: false, by: me.name, at: Date.now()
      }, { merge: true });
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };

  /* ---------- Night SHO page ---------- */
  const saveNightsSection = async (section, data) => {
    try {
      if (section && !section.custom) {
        await setDoc(doc(db, "nightsSections", section.id), {
          title: data.title, textBody: data.textBody,
          topicId: data.topicId || section.topicId, topicLabel: data.topicLabel || "",
          topicIcon: data.topicIcon || "", files: section.files || [],
          hidden: false, by: me.name, at: Date.now()
        });
      } else if (section) {
        await updateDoc(doc(db, "nightsSections", section.id), {
          title: data.title, textBody: data.textBody,
          topicId: data.topicId, topicLabel: data.topicLabel || "",
          topicIcon: data.topicIcon || "", by: me.name, at: Date.now()
        });
      } else {
        await addDoc(collection(db, "nightsSections"), {
          title: data.title, textBody: data.textBody,
          topicId: data.topicId, topicLabel: data.topicLabel || "",
          topicIcon: data.topicIcon || "", files: [],
          order: nightsSections.length, by: me.name, at: Date.now()
        });
      }
      toast("Saved");
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };
  const resetNightsSection = async (id) => {
    try { await deleteDoc(doc(db, "nightsSections", id)); toast("Back to the original text"); }
    catch (e) { console.error(e); toast("Couldn't undo that"); }
  };
  const deleteNightsSection = async (section) => {
    try {
      if (section.custom) await deleteDoc(doc(db, "nightsSections", section.id));
      else await setDoc(doc(db, "nightsSections", section.id), {
        title: section.title,
        textBody: section.textBody != null ? section.textBody : blocksToText(section.blocks),
        topicId: section.topicId, files: section.files || [], hidden: true, by: me.name, at: Date.now()
      });
      toast("Removed");
    } catch (e) { console.error(e); toast("Couldn't remove that"); }
  };
  const setNightsFiles = async (section, files) => {
    try {
      await setDoc(doc(db, "nightsSections", section.id), {
        title: section.title,
        textBody: section.textBody != null ? section.textBody : blocksToText(section.blocks),
        topicId: section.topicId, topicLabel: section.topicLabel || "", topicIcon: section.topicIcon || "",
        files, hidden: false, by: me.name, at: Date.now()
      }, { merge: true });
    } catch (e) { console.error(e); toast("Couldn't save that"); }
  };

  /* ---------- teaching ---------- */
  const uploadTeaching = async (file) => {
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(new Uint8Array(buf), { type: "array", cellDates: true });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: "" });
      if (!rows.length) { toast("That sheet looks empty"); return; }
      const header = rows[0].map(h => String(h).toLowerCase());
      const topicCol = header.findIndex(h => h.includes("topic"));
      const dateCol = header.findIndex(h => h.includes("date"));
      const speakerCol = header.findIndex(h => h.includes("speaker"));
      if (topicCol === -1 || dateCol === -1) {
        toast("Couldn't find Topic/Date columns — check the sheet's header row");
        return;
      }
      let added = 0;
      for (const row of rows.slice(1)) {
        const topic = row[topicCol];
        if (!topic || !String(topic).trim()) continue;
        const rawDate = row[dateCol];
        let iso = null;
        const d = parseSheetDate(rawDate) || (rawDate ? new Date(rawDate) : null);
        if (d && !isNaN(d)) iso = d.toISOString();
        await addDoc(collection(db, "teaching"), {
          topic: String(topic).trim(),
          dateText: String(rawDate || ""),
          dateIso: iso,
          speaker: speakerCol > -1 ? String(row[speakerCol] || "") : "",
          teamsLink: "",
          by: me.name, at: Date.now()
        });
        added++;
      }
      toast(added ? `Added ${added} teaching session${added === 1 ? "" : "s"}` : "No rows matched — check Topic/Date/Speaker columns");
    } catch (e) {
      console.error(e);
      toast("Couldn't read that file — is it .xlsx or .csv?");
    }
  };
  const saveTeachingLink = async (id, teamsLink) => {
    try { await updateDoc(doc(db, "teaching", id), { teamsLink }); toast("Teams link saved"); }
    catch (e) { console.error(e); toast("Couldn't save that link"); }
  };
  const toggleAttendance = async (session) => {
    const list = Array.isArray(session.attendance) ? session.attendance : [];
    const next = list.includes(me.username) ? list.filter(u => u !== me.username) : [...list, me.username];
    try { await updateDoc(doc(db, "teaching", session.id), { attendance: next }); }
    catch (e) { console.error(e); toast("Couldn't save your attendance"); }
  };
  const addTeachingMaterial = async (session, material, quiet) => {
    const list = Array.isArray(session.materials) ? session.materials : [];
    try {
      await updateDoc(doc(db, "teaching", session.id), { materials: [...list, material] });
      if (!quiet) toast("Pre-reading added");
    } catch (e) { console.error(e); toast("Couldn't add that"); }
  };
  const removeTeachingMaterial = async (session, index) => {
    const list = (session.materials || []).filter((_, j) => j !== index);
    try { await updateDoc(doc(db, "teaching", session.id), { materials: list }); }
    catch (e) { console.error(e); toast("Couldn't remove that"); }
  };
  const uploadTeachingFile = async (session, file, onProgress) => {
    const material = await uploadDocFile(file, onProgress);
    if (!material) return;
    await addTeachingMaterial(session, material, true);
    toast("Pre-reading uploaded");
  };
  const deleteTeaching = async (id) => {
    try { await deleteDoc(doc(db, "teaching", id)); toast("Session removed"); }
    catch (e) { console.error(e); toast("Couldn't remove that"); }
  };

  /* ---------- notifications (free, foreground-only: fires while the app is open in a tab) ---------- */
  const enableNotifications = async () => {
    if (typeof Notification === "undefined") { toast("Notifications aren't supported in this browser"); return; }
    const perm = await Notification.requestPermission();
    setNotifPermission(perm);
    if (perm !== "granted") toast("Notifications weren't allowed — check your browser's site settings");
  };

  /* ---------- admin: accounts ---------- */
  const approve = async (req) => {
    try {
      const uSnap = await getDoc(doc(db, "users", req.username));
      if (uSnap.exists()) {
        await deleteDoc(doc(db, "pending", req.username));
        toast("That username was already taken — request removed");
        return;
      }
      await setDoc(doc(db, "users", req.username), {
        name: req.name, role: req.role, username: req.username, passHash: req.passHash, isAdmin: false, at: Date.now()
      });
      await deleteDoc(doc(db, "pending", req.username));
      toast(req.name + " approved — they can log in now");
    } catch (e) { console.error(e); toast("Couldn't approve that request"); }
  };
  const reject = async (req) => {
    try { await deleteDoc(doc(db, "pending", req.username)); toast("Request rejected"); }
    catch (e) { console.error(e); toast("Couldn't reject that request"); }
  };
  const setAdminFlag = async (target, flag) => {
    if (target.username === me.username) { toast("You can't change your own admin status"); return; }
    try {
      if (flag) {
        const snap = await getDocs(collection(db, "users"));
        const adminCount = snap.docs.filter(d => d.data().isAdmin).length;
        if (adminCount >= 5) { toast("Admin limit is 5 — remove one first"); return; }
      }
      await updateDoc(doc(db, "users", target.username), { isAdmin: flag });
      toast(flag ? (target.name + " is now an admin") : ("Admin removed from " + target.name));
    } catch (e) { console.error(e); toast("Couldn't update that account"); }
  };
  const removeUser = async (target) => {
    if (target.username === me.username) { toast("You can't remove yourself"); return; }
    try { await deleteDoc(doc(db, "users", target.username)); toast(target.name + " removed"); }
    catch (e) { console.error(e); toast("Couldn't remove that account"); }
  };
  const refreshAdmin = () => { /* live listeners keep this current automatically */ toast("Already up to date — this updates live"); };

  /* ================= render ================= */
  if (phase === "loading") return (
    <div className="flex min-h-screen items-center justify-center bg-surface-muted">
      <div className="flex flex-col items-center gap-3">
        <Loader2 className="animate-spin" style={{ color: NHS }} size={28} />
        <div className="text-sm font-semibold text-clinical-gray">Opening the OMFS app…</div>
      </div>
    </div>
  );

  if (phase === "notconfigured") return (
    <div className="flex min-h-screen items-center justify-center bg-surface-muted p-6">
      <Card className="max-w-sm text-center">
        <Info className="mx-auto mb-2" style={{ color: NHS }} />
        <div className="mb-1 text-sm font-bold text-on-surface">Firebase isn't set up yet</div>
        <div className="text-sm text-on-surface-variant">Open <code className="rounded bg-surface-muted px-1">src/firebase.js</code> and paste in your Firebase project's config (from Project settings → Your apps in the Firebase console), then redeploy.</div>
      </Card>
    </div>
  );

  if (phase === "authfailed") return (
    <div className="flex min-h-screen items-center justify-center bg-surface-muted p-6">
      <Card className="max-w-sm text-center">
        <AlertTriangle className="mx-auto mb-2 text-warn" />
        <div className="mb-1 text-sm font-bold text-on-surface">Couldn't connect to Firebase</div>
        <div className="text-sm text-on-surface-variant">Two common causes: Firestore hasn't been created yet in the Firebase console, or Anonymous sign-in isn't enabled under Authentication → Sign-in method. Fix that, then reload this page.</div>
      </Card>
    </div>
  );

  if (phase === "setup") return <SetupScreen onSubmit={doSetup} />;
  if (phase === "auth") return <AuthScreen onLogin={doLogin} onRequest={doRequest} />;

  const pendingCount = pending.length;
  const todayRota = pickRotaForDate(rotas, new Date());
  const latestBoardAt = Math.max(0, ...chat.map(m => m.at || 0), ...guides.map(g => g.at || 0));
  const boardUnread = latestBoardAt > boardSeen;
  const tabs = [
    { id: "home", icon: Home, label: "Home" },
    { id: "handbook", icon: BookOpen, label: "Handbook" },
    { id: "nights", icon: Moon, label: "Nights" },
    { id: "board", icon: MessagesSquare, label: "Board", dot: boardUnread },
    { id: "rota", icon: CalendarDays, label: "Rota" }
  ];

  return (
    <div className="min-h-screen bg-surface-muted">
      <div className="mx-auto flex min-h-screen w-full max-w-md flex-col bg-surface shadow-xl">

        {/* header */}
        <header className="sticky top-0 z-30 border-b border-outline-variant bg-surface-container px-4 py-2.5">
          <div className="flex items-center justify-between gap-2">
            <div className="flex min-w-0 items-center gap-2.5">
              <button onClick={() => openTab("profile")} title="Your profile" className="flex-none rounded-full">
                <Avatar person={me} size={36} ring={tab === "profile"} />
              </button>
              <button onClick={() => openTab("profile")} className="min-w-0 text-left">
                <div className="truncate text-headline-md text-nhs-blue">ELHT · OMFS</div>
                <div className="truncate font-mono text-label-caps uppercase text-clinical-gray">{me.designation || me.role} · RBH &amp; BGH</div>
              </button>
            </div>
            <div className="flex flex-none items-center gap-0.5 text-clinical-gray">
              {notifPermission !== "unsupported" && notifPermission !== "granted" && (
                <button onClick={enableNotifications} className="rounded p-2" title="Turn on chat alerts"><BellOff size={18} /></button>
              )}
              <button onClick={() => setDark(d => !d)} className="rounded p-2" title="Switch light / dark">
                {dark ? <Sun size={18} /> : <Moon size={18} />}
              </button>
              {me.isAdmin && (
                <button onClick={() => openTab("admin")} className="relative rounded p-2" style={{ color: tab === "admin" ? NHS : undefined }}>
                  <ShieldCheck size={18} />
                  {pendingCount > 0 && (
                    <span className="absolute right-0.5 top-0.5 flex h-4 w-4 items-center justify-center rounded-full bg-danger text-[10px] font-bold text-white">{pendingCount}</span>
                  )}
                </button>
              )}
              <button onClick={logout} className="rounded p-2" title="Log out"><LogOut size={18} /></button>
            </div>
          </div>
        </header>

        {/* body */}
        <div className="flex-1 px-4 pb-6 pt-4">
          <>
              {tab === "home" && (
                <HomeTab
                  me={me} notices={notices} isAdmin={me.isAdmin}
                  latestRota={todayRota.rota} rotaCovers={todayRota.covers} rotaNext={todayRota.next}
                  quickLinks={quickLinks}
                  emergencyShortcut={emergencyShortcut}
                  onAddNotice={() => setEditor({ kind: "notice", item: null })}
                  onEditNotice={(n) => setEditor({ kind: "notice", item: n })}
                  onDeleteNotice={deleteNotice}
                  onJump={(id) => { setJumpTo(id); setTab("handbook"); }}
                  onOpenTeaching={() => openTab("teaching")}
                  onOpenSwaps={() => openTab("swaps")}
                  swapBadge={swaps.filter(s => swapNeedsMe(s, me)).length}
                  onOpenAudits={() => openTab("audits")}
                  auditBadge={me.isAdmin ? audits.filter(a => !a.approved).length : 0}
                  keyNumbers={keyNumbers} onSaveKeyNumbers={saveKeyNumbers}
                  onOpenMapping={(rota) => setMappingRota(rota)}
                  onSaveQuickLink={saveQuickLink} onDeleteQuickLink={deleteQuickLink}
                  onSaveEmergencyShortcut={saveEmergencyShortcut}
                />
              )}
              {tab === "handbook" && (
                <HandbookTab
                  jumpTo={jumpTo} clearJump={() => setJumpTo(null)}
                  edits={handbookEdits} isAdmin={me.isAdmin}
                  pageFiles={pageDocs.handbook || []}
                  onSaveSection={saveHandbookSection} onResetSection={resetHandbookSection}
                  onRemoveSection={hideHandbookSection} onSetSectionFiles={setHandbookFiles}
                  onUploadFile={uploadDocFile} onOpenFile={openDocFile}
                  onAddPageDoc={(m) => addPageDoc("handbook", m)} onRemovePageDoc={(i) => removePageDoc("handbook", i)}
                />
              )}
              {tab === "swaps" && (
                <SwapsTab
                  swaps={swaps} me={me} directory={directory}
                  onBack={() => openTab("home")}
                  onCreate={createSwap} onPeerRespond={peerRespondSwap}
                  onAdminRespond={adminRespondSwap} onCancel={cancelSwap}
                  onMarkRotaUpdated={markSwapRotaUpdated}
                  onDelete={deleteSwap} onClearHistory={clearSwapHistory}
                  onOffer={offerOnSwap} onRequesterRespond={requesterRespondOffer}
                />
              )}
              {tab === "profile" && (
                <ProfileTab
                  me={me} onBack={() => openTab("home")}
                  onSave={saveProfile} onChangeUsername={changeMyUsername} onLogout={logout}
                />
              )}
              {tab === "audits" && (
                <AuditsTab
                  audits={audits} meta={auditMeta} me={me} directory={directory} isAdmin={me.isAdmin}
                  onBack={() => openTab("home")}
                  onCreate={createAudit} onUpdate={updateAudit} onSetStatus={setAuditStatus}
                  onApprove={approveAudit} onDelete={deleteAudit} onSaveMeta={saveAuditMeta}
                  onUploadFile={uploadDocFile} onOpenFile={openDocFile}
                />
              )}
              {tab === "nights" && (
                <NightsTab
                  sections={nightsSections} isAdmin={me.isAdmin}
                  pageFiles={pageDocs.nights || []}
                  onSaveSection={saveNightsSection} onResetSection={resetNightsSection}
                  onRemoveSection={deleteNightsSection} onSetSectionFiles={setNightsFiles}
                  onUploadFile={uploadDocFile} onOpenFile={openDocFile}
                  onAddPageDoc={(m) => addPageDoc("nights", m)} onRemovePageDoc={(i) => removePageDoc("nights", i)}
                />
              )}
              {tab === "board" && (
                <BoardTab
                  view={boardView} setView={setBoardView}
                  chat={chat} me={me} directory={directory} onSend={sendChat} onDelete={deleteChatMsg}
                  dms={dms} onSendDm={sendDm} onDeleteDm={deleteDm}
                  guides={guides} isAdmin={me.isAdmin}
                  onAddGuide={() => setEditor({ kind: "guide", item: null })}
                  onEditGuide={(g) => setEditor({ kind: "guide", item: g })}
                  onDeleteGuide={deleteGuide}
                />
              )}
              {tab === "teaching" && (
                <TeachingTab
                  sessions={teaching} isAdmin={me.isAdmin} me={me} directory={directory}
                  onUpload={uploadTeaching} onSaveLink={saveTeachingLink} onDelete={deleteTeaching}
                  onToggleAttendance={toggleAttendance}
                  onAddMaterial={addTeachingMaterial} onRemoveMaterial={removeTeachingMaterial}
                  onUploadFile={uploadTeachingFile} onOpenFile={openDocFile}
                  onBack={() => openTab("home")}
                />
              )}
              {tab === "rota" && (
                <RotaTab rotas={rotas} isAdmin={me.isAdmin} onUpload={uploadRota} onDelete={deleteRota}
                  onOpenMapping={(rota) => setMappingRota(rota)} />
              )}
              {tab === "admin" && me.isAdmin && (
                <AdminTab
                  me={me} users={users} pending={pending}
                  onApprove={approve} onReject={reject}
                  onPromote={(u) => setAdminFlag(u, true)} onDemote={(u) => setAdminFlag(u, false)}
                  onRemove={removeUser} onClearChat={clearChat} onRefresh={refreshAdmin}
                />
              )}
          </>
        </div>

        {mappingRota && (
          <RoleMappingModal rota={mappingRota} onClose={() => setMappingRota(null)}
            onSave={(mapping) => { saveRoleMapping(mappingRota.id, mapping); setMappingRota(null); }} />
        )}

        {/* bottom nav */}
        <nav className="sticky bottom-0 z-30 border-t border-outline-variant bg-surface-container">
          <div className="flex">
            {tabs.map(t => {
              const active = tab === t.id;
              const Icon = t.icon;
              return (
                <button key={t.id} onClick={() => openTab(t.id)}
                  className="relative flex min-h-[56px] flex-1 flex-col items-center justify-center gap-1 py-2"
                  style={{ color: active ? NHS : "var(--clinical-gray)" }}>
                  {t.dot && !active && <span className="absolute top-2 h-1.5 w-1.5 translate-x-3.5 rounded-full bg-danger"></span>}
                  <Icon size={20} strokeWidth={2} />
                  <span className="text-label-status">{t.label}</span>
                  <span className={"h-1 w-1 rounded-full " + (active ? "bg-nhs-blue" : "bg-transparent")}></span>
                </button>
              );
            })}
          </div>
        </nav>

        {/* straight to the board */}
        {tab !== "board" && (
          <button onClick={() => openTab("board")} aria-label="Open the noticeboard"
            className="fixed bottom-20 z-40 flex h-14 w-14 items-center justify-center rounded-full text-white shadow-lg"
            style={{ backgroundColor: NHS, right: "max(1rem, calc(50vw - 13rem))" }}>
            <MessagesSquare size={22} />
            {boardUnread && <span className="absolute right-3 top-3 h-2.5 w-2.5 rounded-full bg-danger"></span>}
          </button>
        )}

        {/* editor modal */}
        {editor && (
          <EditorModal
            key={editor.item ? editor.item.id : "new-" + editor.kind}
            kind={editor.kind} item={editor.item}
            onClose={() => setEditor(null)}
            onSave={(data) => saveEditor(editor.kind, data, editor.item)}
            toast={toast}
          />
        )}

        {/* toast */}
        {toastMsg && (
          <div className="fixed bottom-20 left-1/2 z-50 -translate-x-1/2 rounded bg-inverse-surface px-4 py-2 text-sm font-medium text-inverse-on-surface shadow-lg">
            {toastMsg}
          </div>
        )}
      </div>
    </div>
  );
}

function SetupScreen({ onSubmit }) {
  const [name, setName] = useState("");
  const [role, setRole] = useState("Consultant");
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [err, setErr] = useState(null);
  const [busy, setBusy] = useState(false);
  const go = async () => {
    setBusy(true); setErr(null);
    const e = await onSubmit({ name, role, username, password });
    if (e) setErr(e);
    setBusy(false);
  };
  return (
    <AuthShell subtitle="One-time setup">
      <Card>
        <div className="mb-1 text-base font-bold text-on-surface">Create the founding admin</div>
        <p className="mb-4 text-sm text-on-surface-variant">You're the first person here, so this account becomes the app's first admin. You can promote up to 4 more admins later.</p>
        <div className="space-y-3">
          <input className={inputCls} placeholder="Full name (e.g. Mr A Surgeon)" value={name} onChange={e => setName(e.target.value)} />
          <select className={inputCls} value={role} onChange={e => setRole(e.target.value)}>
            {ROLES.map(r => <option key={r}>{r}</option>)}
          </select>
          <input className={inputCls} placeholder="Choose a username" value={username} onChange={e => setUsername(e.target.value)} autoCapitalize="none" />
          <PasswordInput value={password} onChange={setPassword} placeholder="Choose a password (6+ characters)" />
          <p className="text-xs text-clinical-gray">Use a fresh password — not your NHS or Trust password.</p>
          {err && <div className="rounded bg-danger-container p-2.5 text-sm text-on-danger-container">{err}</div>}
          <button onClick={go} disabled={busy} className={btnPrimary} style={{ backgroundColor: NHS }}>
            {busy ? "Setting up…" : "Set up the app"}
          </button>
        </div>
      </Card>
    </AuthShell>
  );
}

function AuthScreen({ onLogin, onRequest }) {
  const [mode, setMode] = useState("login"); // login | request | sent
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [name, setName] = useState("");
  const [role, setRole] = useState("DCT");
  const [confirm, setConfirm] = useState("");
  const [err, setErr] = useState(null);
  const [busy, setBusy] = useState(false);

  const login = async () => {
    setBusy(true); setErr(null);
    const e = await onLogin(username, password);
    if (e) setErr(e);
    setBusy(false);
  };
  const request = async () => {
    setBusy(true); setErr(null);
    const e = await onRequest({ name, role, username, password, confirm });
    if (e) setErr(e); else setMode("sent");
    setBusy(false);
  };

  return (
    <AuthShell subtitle="RBH & BGH · on-call companion">
      <Card>
        {mode !== "sent" && (
          <div className="mb-4 flex rounded bg-surface-muted p-1">
            {[["login", "Log in"], ["request", "Request an account"]].map(([m, l]) => (
              <button key={m} onClick={() => { setMode(m); setErr(null); }}
                className={"flex-1 rounded py-2 text-sm font-bold " + (mode === m ? "bg-surface-container text-on-surface shadow-sm" : "text-clinical-gray")}>
                {l}
              </button>
            ))}
          </div>
        )}

        {mode === "login" && (
          <div className="space-y-3">
            <input className={inputCls} placeholder="Username" value={username} onChange={e => setUsername(e.target.value)} autoCapitalize="none" />
            <PasswordInput value={password} onChange={setPassword} placeholder="Password" />
            {err && <div className="rounded bg-danger-container p-2.5 text-sm text-on-danger-container">{err}</div>}
            <button onClick={login} disabled={busy} className={btnPrimary} style={{ backgroundColor: NHS }}>
              {busy ? "Checking…" : "Log in"}
            </button>
            <p className="text-xs text-clinical-gray">Forgotten your password? Ask an admin to remove your account, then request a new one.</p>
          </div>
        )}

        {mode === "request" && (
          <div className="space-y-3">
            <input className={inputCls} placeholder="Full name" value={name} onChange={e => setName(e.target.value)} />
            <select className={inputCls} value={role} onChange={e => setRole(e.target.value)}>
              {ROLES.map(r => <option key={r}>{r}</option>)}
            </select>
            <input className={inputCls} placeholder="Choose a username" value={username} onChange={e => setUsername(e.target.value)} autoCapitalize="none" />
            <PasswordInput value={password} onChange={setPassword} placeholder="Choose a password (6+ characters)" />
            <PasswordInput value={confirm} onChange={setConfirm} placeholder="Repeat the password" />
            <p className="text-xs text-clinical-gray">Use a fresh password — not your NHS or Trust password. An admin approves requests before you can log in.</p>
            {err && <div className="rounded bg-danger-container p-2.5 text-sm text-on-danger-container">{err}</div>}
            <button onClick={request} disabled={busy} className={btnPrimary} style={{ backgroundColor: NHS }}>
              {busy ? "Sending…" : "Send request"}
            </button>
          </div>
        )}

        {mode === "sent" && (
          <div className="space-y-3 text-center">
            <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-full" style={{ backgroundColor: NHS_TINT }}>
              <Check style={{ color: NHS }} />
            </div>
            <div className="text-base font-bold text-on-surface">Request sent</div>
            <p className="text-sm text-on-surface-variant">An admin will approve your account. Once approved, log in with the username and password you chose.</p>
            <button onClick={() => setMode("login")} className={btnPrimary} style={{ backgroundColor: NHS }}>Back to log in</button>
          </div>
        )}
      </Card>
      <p className="mt-4 text-center text-xs text-clinical-gray">Internal departmental tool · no patient-identifiable information</p>
    </AuthShell>
  );
}

function AuthShell({ children, subtitle }) {
  return (
    <div className="min-h-screen bg-surface-muted">
      <div className="mx-auto flex min-h-screen w-full max-w-md flex-col bg-surface">
        <div className="border-b border-outline-variant bg-surface-container px-6 pb-8 pt-12">
          <div className="text-headline-lg tracking-tight text-nhs-blue">ELHT · OMFS</div>
          <div className="mt-1 font-mono text-label-caps uppercase text-clinical-gray">{subtitle}</div>
        </div>
        <div className="flex-1 px-4 pb-8 pt-4">{children}</div>
      </div>
    </div>
  );
}

/* ================= Home ================= */
const QUICK_LINK_ICONS = { ClipboardCheck, GraduationCap, Link2, BookOpen, CalendarDays, MessagesSquare, Bell };
function iconFor(name) { return QUICK_LINK_ICONS[name] || Link2; }

function OnCallBox({ rota, covers, next, isAdmin, onOpenMapping }) {
  if (!rota) {
    return isAdmin ? (
      <Card className="border-dashed text-sm text-clinical-gray">Upload this week's rota to show today's on-call team here.</Card>
    ) : null;
  }
  if (covers === false) {
    return (
      <Card className="text-sm text-clinical-gray">
        {next
          ? "None of the uploaded rotas covers today. The next one on the app is " + (next.label || "the next sheet") + " (" + spanLabel(next) + ")."
          : "None of the uploaded rotas covers today" + (isAdmin ? " — upload the current week and this box fills in automatically." : ".")}
      </Card>
    );
  }
  if (!rota.roleMapping) {
    return isAdmin ? (
      <button onClick={onOpenMapping} className="flex w-full items-center gap-3 rounded-lg border-2 border-dashed border-outline p-3 text-left">
        <Settings2 className="flex-none text-clinical-gray" size={20} />
        <div>
          <div className="text-sm font-bold text-on-surface-variant">Set up the on-call box</div>
          <div className="text-xs text-clinical-gray">One-time — tell it which rows are which role</div>
        </div>
      </button>
    ) : null;
  }
  const onCall = getOnCallToday(rota);
  if (!onCall) {
    return isAdmin ? (
      <Card className="text-sm text-clinical-gray">Today is in {rota.label || "this rota"}, but its on-call rows aren't mapped yet — tap "On-call rows" on the Rota tab.</Card>
    ) : null;
  }
  return (
    <div className="relative overflow-hidden rounded-lg border border-outline-variant bg-surface-container">
      <div className="absolute left-0 top-0 h-full w-1.5" style={{ backgroundColor: NHS }}></div>
      <div className="p-4 pl-5">
        <div className="flex items-start justify-between gap-2">
          <span className="inline-flex items-center gap-1.5 rounded-full bg-danger-container px-2 py-1 text-label-status text-on-danger-container">
            <span className="h-1.5 w-1.5 animate-pulse rounded-full bg-danger"></span>
            On call now
          </span>
          <div className="flex items-center gap-2">
            <span className="font-mono text-label-caps uppercase text-clinical-gray">{new Date().toLocaleDateString("en-GB", { weekday: "short", day: "2-digit", month: "short" })}</span>
            {isAdmin && <button onClick={onOpenMapping} className="text-clinical-gray"><Settings2 size={16} /></button>}
          </div>
        </div>
        <div className="mt-3 flex items-center gap-1.5 font-mono text-label-caps uppercase text-clinical-gray">
          <Stethoscope size={13} /> Today's on-call team
        </div>
        <div className="mt-2 space-y-3">
        <div className="flex justify-between text-sm"><span className="text-clinical-gray">Consultant</span><span className="font-bold text-on-surface">{onCall.consultant}</span></div>

        <div>
          <div className="mb-1 text-xs font-bold text-clinical-gray">1st on-call (DCT/JCF/SHO)</div>
          <div className="flex justify-between text-sm"><span className="text-clinical-gray">Day (08:00–17:00)</span><span className="font-bold text-on-surface">{onCall.firstCallDay}</span></div>
          {onCall.firstCallEvening !== null && (
            <div className="flex justify-between text-sm"><span className="text-clinical-gray">Evening (17:00–22:00)</span><span className="font-bold text-on-surface">{onCall.firstCallEvening}</span></div>
          )}
        </div>

        <div>
          <div className="mb-1 text-xs font-bold text-clinical-gray">2nd on-call (Middle grade)</div>
          <div className="flex justify-between text-sm"><span className="text-clinical-gray">Day (08:00–17:00)</span><span className="font-bold text-on-surface">{onCall.secondCallDay}</span></div>
          {onCall.secondCallNight !== null && (
            <div className="flex justify-between text-sm"><span className="text-clinical-gray">Night (17:00–08:00)</span><span className="font-bold text-on-surface">{onCall.secondCallNight}</span></div>
          )}
        </div>
        </div>
      </div>
    </div>
  );
}

function RoleMappingModal({ rota, onSave, onClose }) {
  const options = rota.rows.map((r, i) => ({ i, label: r[0] || `Row ${i + 1}` })).filter(o => o.i !== rota.dateRowIndex);
  const existing = rota.roleMapping || {};
  const [consultantRow, setConsultantRow] = useState(existing.consultantRow ?? "");
  const [firstCallDayRow, setFirstCallDayRow] = useState(existing.firstCallDayRow ?? existing.firstCallRow ?? "");
  const [firstCallEveningRow, setFirstCallEveningRow] = useState(existing.firstCallEveningRow ?? "");
  const [secondCallDayRow, setSecondCallDayRow] = useState(existing.secondCallDayRow ?? existing.middleGradeRow ?? "");
  const [secondCallNightRow, setSecondCallNightRow] = useState(existing.secondCallNightRow ?? "");

  const ready = consultantRow !== "" && firstCallDayRow !== "" && secondCallDayRow !== "";

  const requiredFields = [
    ["Consultant on-call row", consultantRow, setConsultantRow],
    ["1st on-call — day (08:00–17:00) row", firstCallDayRow, setFirstCallDayRow],
    ["2nd on-call — day (08:00–17:00) row", secondCallDayRow, setSecondCallDayRow]
  ];
  const optionalFields = [
    ["1st on-call — evening (17:00–22:00) row", firstCallEveningRow, setFirstCallEveningRow],
    ["2nd on-call — night (17:00–08:00) row", secondCallNightRow, setSecondCallNightRow]
  ];

  return (
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black/40 backdrop-blur-sm sm:items-center">
      <div className="max-h-[90vh] w-full max-w-md overflow-y-auto rounded-t-lg bg-surface-container p-5 sm:rounded-lg">
        <div className="mb-1 flex items-center justify-between">
          <div className="text-base font-bold text-on-surface">On-call roles for "{rota.label}"</div>
          <button onClick={onClose} className="rounded p-1 text-clinical-gray"><X size={20} /></button>
        </div>
        <p className="mb-3 text-sm text-on-surface-variant">Pick which row in this rota is which — a one-off, and it'll read today's names automatically from now on.</p>
        <div className="space-y-3">
          {requiredFields.map(([label, val, setter], i) => (
            <div key={"req" + i}>
              <div className="mb-1 text-xs font-bold text-clinical-gray">{label}</div>
              <select className={inputCls} value={val} onChange={e => setter(Number(e.target.value))}>
                <option value="" disabled>Choose a row…</option>
                {options.map(o => <option key={o.i} value={o.i}>{o.label}</option>)}
              </select>
            </div>
          ))}
          <div className="border-t border-outline-variant pt-3">
            <div className="mb-2 font-mono text-label-caps uppercase text-clinical-gray">Optional — only if your rota splits these separately</div>
            <div className="space-y-3">
              {optionalFields.map(([label, val, setter], i) => (
                <div key={"opt" + i}>
                  <div className="mb-1 text-xs font-bold text-clinical-gray">{label}</div>
                  <select className={inputCls} value={val} onChange={e => setter(e.target.value === "" ? "" : Number(e.target.value))}>
                    <option value="">— Not tracked separately —</option>
                    {options.map(o => <option key={o.i} value={o.i}>{o.label}</option>)}
                  </select>
                </div>
              ))}
            </div>
          </div>
        </div>
        <button disabled={!ready} onClick={() => onSave({
          consultantRow, firstCallDayRow, secondCallDayRow,
          firstCallEveningRow: firstCallEveningRow === "" ? null : firstCallEveningRow,
          secondCallNightRow: secondCallNightRow === "" ? null : secondCallNightRow
        })}
          className={btnPrimary + " mt-4"} style={{ backgroundColor: NHS }}>
          Save mapping
        </button>
      </div>
    </div>
  );
}

function QuickLinksGrid({ quickLinks, isAdmin, onOpenTeaching, onOpenSwaps, swapBadge, onOpenAudits, auditBadge, onAdd, onEdit }) {
  const used = 2 + quickLinks.length;
  const slotCount = Math.max(4, used);
  const slots = [...quickLinks, ...Array(Math.max(0, slotCount - used)).fill(null)];
  return (
    <div>
      <div className="mb-2 flex items-center justify-between">
        <div className="font-mono text-label-caps uppercase text-clinical-gray">Quick links</div>
        {isAdmin && (
          <button onClick={onAdd} className="flex items-center gap-1 rounded px-2 py-1 text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>
            <Plus size={14} /> Add
          </button>
        )}
      </div>
      <div className="grid grid-cols-4 gap-2">
        <button onClick={onOpenSwaps}
          className="relative flex aspect-square w-full flex-col items-center justify-center gap-1.5 rounded-lg p-2 text-center"
          style={{ backgroundColor: NHS_TINT }}>
          <Repeat size={22} style={{ color: NHS }} />
          <span className="text-[11px] font-bold leading-tight text-on-surface-variant">On-call swaps</span>
          {swapBadge > 0 && (
            <span className="absolute -right-1 -top-1 flex h-5 w-5 items-center justify-center rounded-full bg-danger text-[10px] font-bold text-white">{swapBadge}</span>
          )}
        </button>
        <button onClick={onOpenAudits}
          className="relative flex aspect-square w-full flex-col items-center justify-center gap-1.5 rounded-lg p-2 text-center"
          style={{ backgroundColor: NHS_TINT }}>
          <ClipboardCheck size={22} style={{ color: NHS }} />
          <span className="text-[11px] font-bold leading-tight text-on-surface-variant">Audits</span>
          {auditBadge > 0 && (
            <span className="absolute -right-1 -top-1 flex h-5 w-5 items-center justify-center rounded-full bg-danger text-[10px] font-bold text-white">{auditBadge}</span>
          )}
        </button>
        {slots.map((q, i) => {
          if (!q) return (
            <div key={"empty" + i} className={"flex aspect-square flex-col items-center justify-center rounded-lg border-2 border-dashed border-outline-variant " + (isAdmin ? "" : "opacity-0")}>
              {isAdmin && <Plus size={18} className="text-outline" />}
            </div>
          );
          const Icon = iconFor(q.icon);
          const action = q.type === "teaching" ? onOpenTeaching : undefined;
          const href = q.type === "external" ? q.url : undefined;
          const Wrapper = href ? "a" : "button";
          return (
            <div key={q.id} className="group relative">
              <Wrapper {...(href ? { href, target: "_blank", rel: "noreferrer" } : { onClick: action })}
                className="flex aspect-square w-full flex-col items-center justify-center gap-1.5 rounded-lg p-2 text-center" style={{ backgroundColor: NHS_TINT }}>
                <Icon size={22} style={{ color: NHS }} />
                <span className="text-[11px] font-bold leading-tight text-on-surface-variant">{q.label}</span>
              </Wrapper>
              {isAdmin && (
                <button onClick={() => onEdit(q)} className="absolute -right-1 -top-1 rounded-full bg-surface-container p-1 text-clinical-gray shadow"><Pencil size={11} /></button>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

function QuickLinkEditor({ item, onSave, onDelete, onClose }) {
  const [label, setLabel] = useState(item ? item.label : "");
  const [icon, setIcon] = useState(item ? item.icon : "Link2");
  const [type, setType] = useState(item ? item.type : "external");
  const [url, setUrl] = useState(item && item.url ? item.url : "");
  return (
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black/40 backdrop-blur-sm sm:items-center">
      <div className="w-full max-w-md rounded-t-lg bg-surface-container p-5 sm:rounded-lg">
        <div className="mb-3 flex items-center justify-between">
          <div className="text-base font-bold text-on-surface">{item ? "Edit" : "New"} quick link</div>
          <button onClick={onClose} className="rounded p-1 text-clinical-gray"><X size={20} /></button>
        </div>
        <div className="space-y-3">
          <input className={inputCls} placeholder="Label" value={label} onChange={e => setLabel(e.target.value)} />
          <select className={inputCls} value={icon} onChange={e => setIcon(e.target.value)}>
            {Object.keys(QUICK_LINK_ICONS).map(k => <option key={k} value={k}>{k}</option>)}
          </select>
          <select className={inputCls} value={type} onChange={e => setType(e.target.value)}>
            <option value="external">Opens a web link</option>
            <option value="teaching">Opens the Teaching page</option>
          </select>
          {type === "external" && (
            <input className={inputCls} placeholder="https://…" value={url} onChange={e => setUrl(e.target.value)} />
          )}
          <button onClick={() => onSave(item, { label, icon, type, url: type === "external" ? url : "" })}
            className={btnPrimary} style={{ backgroundColor: NHS }}>
            {item ? "Save changes" : "Add quick link"}
          </button>
          {item && (
            <ConfirmBtn label="Remove this quick link" confirmLabel="Really remove?" onConfirm={() => { onDelete(item.id); onClose(); }} className="w-full justify-center border border-danger-outline py-2" />
          )}
        </div>
      </div>
    </div>
  );
}

function EmergencyShortcutEditor({ current, onSave, onClose }) {
  const [title, setTitle] = useState(current.title);
  const [subtitle, setSubtitle] = useState(current.subtitle);
  const [sectionId, setSectionId] = useState(current.sectionId);
  return (
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black/40 backdrop-blur-sm sm:items-center">
      <div className="w-full max-w-md rounded-t-lg bg-surface-container p-5 sm:rounded-lg">
        <div className="mb-3 flex items-center justify-between">
          <div className="text-base font-bold text-on-surface">Edit the emergency shortcut</div>
          <button onClick={onClose} className="rounded p-1 text-clinical-gray"><X size={20} /></button>
        </div>
        <p className="mb-3 text-sm text-on-surface-variant">This is the red shortcut at the top of Home — change it to whichever emergency topic should be one tap away right now.</p>
        <div className="space-y-3">
          <input className={inputCls} placeholder="Title (e.g. Retrobulbar haemorrhage)" value={title} onChange={e => setTitle(e.target.value)} />
          <input className={inputCls} placeholder="Subtitle" value={subtitle} onChange={e => setSubtitle(e.target.value)} />
          <div>
            <div className="mb-1 text-xs font-bold text-clinical-gray">Opens this handbook section</div>
            <select className={inputCls} value={sectionId} onChange={e => setSectionId(e.target.value)}>
              {ALL_SECTIONS.map(s => <option key={s.id} value={s.id}>{s.label}</option>)}
            </select>
          </div>
          <button onClick={() => onSave({ title, subtitle, sectionId })} className={btnPrimary} style={{ backgroundColor: NHS }}>
            Save changes
          </button>
        </div>
      </div>
    </div>
  );
}

function KeyNumbersEditor({ rows, onSave, onClose }) {
  const [list, setList] = useState((rows || []).map(r => [r[0], r[1]]));
  const set = (i, j, v) => setList(l => l.map((row, k) => k === i ? (j === 0 ? [v, row[1]] : [row[0], v]) : row));
  return (
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black/40 backdrop-blur-sm sm:items-center">
      <div className="max-h-[90vh] w-full max-w-md overflow-y-auto rounded-t-lg bg-surface-container p-5 sm:rounded-lg">
        <div className="mb-1 flex items-center justify-between">
          <div className="text-base font-bold text-on-surface">Key numbers</div>
          <button onClick={onClose} className="rounded p-1 text-clinical-gray"><X size={20} /></button>
        </div>
        <p className="mb-3 text-sm text-on-surface-variant">The list everyone sees under Quick reference on Home — bleeps, extensions, mobiles.</p>
        <div className="space-y-2">
          {list.map((row, i) => (
            <div key={i} className="flex items-center gap-1.5">
              <input className={inputCls} placeholder="What it is (e.g. OMFS Bleep)" value={row[0]} onChange={e => set(i, 0, e.target.value)} />
              <input className={inputCls + " max-w-[112px]"} placeholder="051" value={row[1]} onChange={e => set(i, 1, e.target.value)} />
              <button onClick={() => setList(l => l.filter((_, k) => k !== i))} className="flex-none rounded p-2 text-clinical-gray"><Trash2 size={14} /></button>
            </div>
          ))}
          <button onClick={() => setList(l => [...l, ["", ""]])}
            className="flex w-full items-center justify-center gap-1.5 rounded border-2 border-dashed border-outline py-2.5 text-sm font-bold text-on-surface-variant">
            <Plus size={15} /> Add a number
          </button>
          <button onClick={() => onSave(list)} className={btnPrimary} style={{ backgroundColor: NHS }}>Save the list</button>
          <ConfirmBtn icon={RotateCcw} label="Back to the built-in list" confirmLabel="Restore the original?" onConfirm={() => onSave([])} />
        </div>
      </div>
    </div>
  );
}

function HomeTab({ me, notices, isAdmin, latestRota, rotaCovers, rotaNext, quickLinks, emergencyShortcut, onAddNotice, onEditNotice, onDeleteNotice, onJump, onOpenTeaching, onOpenSwaps, swapBadge, onOpenAudits, auditBadge, keyNumbers, onSaveKeyNumbers, onOpenMapping, onSaveQuickLink, onDeleteQuickLink, onSaveEmergencyShortcut }) {
  const [openQR, setOpenQR] = useState("numbers");
  const [linkEditor, setLinkEditor] = useState(null); // {item} or {item:null} for new
  const [shortcutEditorOpen, setShortcutEditorOpen] = useState(false);
  const [numbersEditorOpen, setNumbersEditorOpen] = useState(false);
  const numbers = keyNumbers && keyNumbers.length ? keyNumbers : KEY_NUMBERS;
  const hour = new Date().getHours();
  const greet = hour < 12 ? "Morning" : hour < 18 ? "Afternoon" : "Evening";
  const firstName = me.name.split(" ")[0];
  const sorted = [...notices].sort((a, b) => (b.pinned ? 1 : 0) - (a.pinned ? 1 : 0) || b.at - a.at);

  const qrCards = [
    { id: "numbers", title: "Key numbers", body: <KV rows={numbers} />, edit: isAdmin ? () => setNumbersEditorOpen(true) : null },
    { id: "bleeps", title: "Bleep basics", body: (
      <ul className="space-y-1.5">{BLEEP_HOW.map((b, i) => (
        <li key={i} className="flex gap-2 text-sm leading-relaxed text-on-surface-variant">
          <span className="mt-2 h-1.5 w-1.5 flex-none rounded-full" style={{ backgroundColor: NHS }}></span><span>{b}</span>
        </li>
      ))}</ul>
    ) },
    { id: "booking", title: "Booking, at a glance", body: <KV rows={BOOKING_GLANCE} /> },
    { id: "emails", title: "Key emails", body: <KV rows={KEY_EMAILS} /> }
  ];

  return (
    <div className="space-y-4">
      <div>
        <div className="text-headline-lg-mobile text-on-surface">{greet}, {firstName}</div>
        <div className="text-sm text-clinical-gray">{new Date().toLocaleDateString("en-GB", { weekday: "long", day: "numeric", month: "long" })}</div>
      </div>

      <OnCallBox rota={latestRota} covers={rotaCovers} next={rotaNext} isAdmin={isAdmin} onOpenMapping={() => onOpenMapping(latestRota)} />

      <div className="group relative">
        <button onClick={() => onJump(emergencyShortcut.sectionId)} className="flex w-full items-center gap-3 rounded-lg border border-danger-outline bg-danger-container p-3 text-left">
          <Siren className="flex-none text-danger" size={20} />
          <div>
            <div className="text-sm font-bold text-on-danger-container">{emergencyShortcut.title}</div>
            <div className="text-xs text-on-danger-container">{emergencyShortcut.subtitle}</div>
          </div>
        </button>
        {isAdmin && (
          <button onClick={() => setShortcutEditorOpen(true)} className="absolute -right-1 -top-1 rounded-full bg-surface-container p-1 text-clinical-gray shadow"><Pencil size={11} /></button>
        )}
      </div>

      {/* noticeboard */}
      <div>
        <div className="mb-2 flex items-center justify-between">
          <div className="font-mono text-label-caps uppercase text-clinical-gray">Noticeboard</div>
          {isAdmin && (
            <button onClick={onAddNotice} className="flex items-center gap-1 rounded px-2 py-1 text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>
              <Plus size={14} /> Post a notice
            </button>
          )}
        </div>
        <div className="space-y-2">
          {sorted.length === 0 && <Card className="text-sm text-clinical-gray">Nothing on the board yet. Admins can post reminders, alerts and announcements here.</Card>}
          {sorted.map(n => (
            <Card key={n.id} className={n.pinned ? "border-warn-outline bg-warn-container" : ""}>
              <div className="flex items-start justify-between gap-2">
                <div className="flex items-center gap-1.5">
                  {n.pinned && <Pin size={14} className="text-warn" />}
                  <div className="text-sm font-bold text-on-surface">{n.title}</div>
                </div>
                {isAdmin && (
                  <div className="flex flex-none items-center gap-1">
                    <button onClick={() => onEditNotice(n)} className="rounded p-1 text-clinical-gray"><Pencil size={14} /></button>
                    <ConfirmBtn icon={Trash2} confirmLabel="Delete?" onConfirm={() => onDeleteNotice(n.id)} />
                  </div>
                )}
              </div>
              {n.body && <div className="mt-1 whitespace-pre-wrap text-sm leading-relaxed text-on-surface-variant">{n.body}</div>}
              <div className="mt-2 text-xs text-clinical-gray">{n.author} · {fmtWhen(n.at)}</div>
            </Card>
          ))}
        </div>
      </div>

      <QuickLinksGrid
        quickLinks={quickLinks} isAdmin={isAdmin} onOpenTeaching={onOpenTeaching}
        onOpenSwaps={onOpenSwaps} swapBadge={swapBadge}
        onOpenAudits={onOpenAudits} auditBadge={auditBadge}
        onAdd={() => setLinkEditor({ item: null })} onEdit={(q) => setLinkEditor({ item: q })}
      />

      {/* quick reference */}
      <div>
        <div className="mb-2 font-mono text-label-caps uppercase text-clinical-gray">Quick reference</div>
        <div className="space-y-2">
          {qrCards.map(c => (
            <Card key={c.id} className="p-0">
              <div className="flex items-center">
                <button onClick={() => setOpenQR(openQR === c.id ? null : c.id)} className="flex flex-1 items-center justify-between p-4">
                  <div className="text-sm font-bold text-on-surface">{c.title}</div>
                  <ChevronDown size={18} className={"text-clinical-gray transition-transform " + (openQR === c.id ? "rotate-180" : "")} />
                </button>
                {c.edit && (
                  <button onClick={c.edit} className="mr-3 flex-none rounded p-2 text-clinical-gray" title="Edit these"><Pencil size={13} /></button>
                )}
              </div>
              {openQR === c.id && <div className="border-t border-outline-variant p-4 pt-2">{c.body}</div>}
            </Card>
          ))}
        </div>
      </div>

      {linkEditor && (
        <QuickLinkEditor item={linkEditor.item} onClose={() => setLinkEditor(null)}
          onSave={(item, data) => { onSaveQuickLink(item, data); setLinkEditor(null); }}
          onDelete={onDeleteQuickLink} />
      )}
      {shortcutEditorOpen && (
        <EmergencyShortcutEditor current={emergencyShortcut} onClose={() => setShortcutEditorOpen(false)}
          onSave={(data) => { onSaveEmergencyShortcut(data); setShortcutEditorOpen(false); }} />
      )}
      {numbersEditorOpen && (
        <KeyNumbersEditor rows={numbers} onClose={() => setNumbersEditorOpen(false)}
          onSave={(rows) => { onSaveKeyNumbers(rows); setNumbersEditorOpen(false); }} />
      )}
    </div>
  );
}

/* ================= reference pages (Handbook, Night SHO) =================
   Both pages work the same way: tiles first, then the sections inside that tile, with admin
   editing in plain text. The shared parts live here so the two pages can't drift apart. */

function FileAdder({ onUploadFile, onAdd, compact }) {
  const [open, setOpen] = useState(false);
  const [label, setLabel] = useState("");
  const [url, setUrl] = useState("");
  const [pct, setPct] = useState(null);
  const fileRef = useRef(null);
  const onFile = async (e) => {
    const f = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!f) return;
    setPct(0);
    const material = await onUploadFile(f, setPct);
    setPct(null);
    if (material) await onAdd(material);
  };
  const btn = "flex items-center gap-1 rounded border px-2 py-1 text-[11px] font-bold";
  return (
    <div className={compact ? "" : "w-full"}>
      <div className="flex items-center gap-1.5">
        <input ref={fileRef} type="file" onChange={onFile} className="hidden" />
        <button onClick={() => fileRef.current && fileRef.current.click()} disabled={pct !== null}
          className={btn + " border-outline text-on-surface-variant disabled:opacity-60"}>
          {pct !== null ? <Loader2 size={12} className="animate-spin" /> : <Upload size={12} />}
          {pct !== null ? "Uploading " + pct + "%" : "PDF / file"}
        </button>
        <button onClick={() => setOpen(o => !o)} className={btn + " border-nhs-blue text-nhs-blue"}>
          <Link2 size={12} /> Link
        </button>
      </div>
      {open && (
        <div className="mt-2 flex flex-col gap-1.5">
          <input className={inputCls} placeholder="What it is (e.g. Night SHO handbook)" value={label} onChange={e => setLabel(e.target.value)} />
          <div className="flex gap-1.5">
            <input className={inputCls} placeholder="https://…" value={url} onChange={e => setUrl(e.target.value)} />
            <button
              onClick={async () => {
                if (!url.trim()) return;
                await onAdd({ label: label.trim() || url.trim(), url: url.trim() });
                setLabel(""); setUrl(""); setOpen(false);
              }}
              className="flex-none rounded px-3 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>Add</button>
          </div>
        </div>
      )}
    </div>
  );
}

function SectionForm({ initial, topics, onSave, onCancel }) {
  const [title, setTitle] = useState(initial.title || "");
  const [body, setBody] = useState(initial.textBody || "");
  const [topic, setTopic] = useState(initial.topicLabel || "");
  const [icon, setIcon] = useState(initial.topicIcon || "FileText");
  const [help, setHelp] = useState(false);
  const known = topics.find(t => t.label.toLowerCase() === topic.trim().toLowerCase());
  const isNewTopic = topic.trim() && !known;

  return (
    <Card className="border-l-4 border-l-nhs-blue">
      <div className="mb-2 font-mono text-label-caps uppercase text-clinical-gray">
        {initial.id ? "Edit section" : "New section"}
      </div>
      <div className="flex flex-col gap-2">
        <input className={inputCls} placeholder="Section heading" value={title} onChange={e => setTitle(e.target.value)} />
        <div>
          <input className={inputCls} list="ref-topics" placeholder="Which tile it belongs to (e.g. Oncology)"
            value={topic} onChange={e => setTopic(e.target.value)} />
          <datalist id="ref-topics">
            {topics.map(t => <option key={t.id} value={t.label} />)}
          </datalist>
          {isNewTopic && (
            <div className="mt-1.5 flex items-center gap-2">
              <span className="text-xs text-clinical-gray">New tile — icon:</span>
              <select className="rounded border border-outline bg-surface-container px-2 py-1 text-xs" value={icon} onChange={e => setIcon(e.target.value)}>
                {TOPIC_ICON_NAMES.map(n => <option key={n} value={n}>{n}</option>)}
              </select>
            </div>
          )}
        </div>
        <textarea
          className={inputCls + " min-h-[220px] font-mono text-xs leading-relaxed"}
          placeholder={"Type the information here.\n\n## A subheading\n- a bullet\n1. a numbered step\nBleep :: 051\n! amber warning\n!! red critical box"}
          value={body} onChange={e => setBody(e.target.value)}
        />
        <button onClick={() => setHelp(h => !h)} className="self-start text-xs font-bold text-nhs-blue">
          {help ? "Hide formatting" : "How to format"}
        </button>
        {help && (
          <div className="rounded border border-outline-variant bg-surface p-3 text-xs leading-relaxed text-on-surface-variant">
            <div className="mb-1.5 font-bold text-on-surface">One item per line</div>
            <div className="grid gap-1" style={{ gridTemplateColumns: "auto 1fr" }}>
              <span className="font-mono text-nhs-blue">## </span><span>subheading</span>
              <span className="font-mono text-nhs-blue">- </span><span>bullet point</span>
              <span className="font-mono text-nhs-blue">1. </span><span>numbered step</span>
              <span className="font-mono text-nhs-blue">::</span><span>splits a line into label and value (Bleep :: 051)</span>
              <span className="font-mono text-nhs-blue">! </span><span>amber warning box</span>
              <span className="font-mono text-nhs-blue">!! </span><span>red critical box</span>
            </div>
            <div className="mt-2">Anything else becomes ordinary text. Leave a blank line between groups.</div>
          </div>
        )}
        <div className="flex gap-2 pt-1">
          <button
            onClick={() => {
              if (!title.trim()) return;
              const label = topic.trim() || (topics[0] ? topics[0].label : "General");
              const match = topics.find(t => t.label.toLowerCase() === label.toLowerCase());
              onSave({
                title: title.trim(), textBody: body,
                topicId: match ? match.id : slug(label),
                topicLabel: match ? match.label : label,
                topicIcon: match ? (match.icon || "") : icon
              });
            }}
            className="flex flex-1 items-center justify-center gap-1.5 rounded py-2.5 text-sm font-bold text-white"
            style={{ backgroundColor: NHS }}>
            <Save size={15} /> Save
          </button>
          <button onClick={onCancel} className="flex-none rounded border border-outline px-4 text-sm font-bold text-on-surface-variant">Cancel</button>
        </div>
      </div>
    </Card>
  );
}

function SectionCard({ section, isAdmin, innerRef, onEdit, onReset, onRemove, onSetFiles, onUploadFile, onOpenFile }) {
  const files = section.files || [];
  return (
    <Card className="scroll-mt-4">
      <div ref={innerRef} className="flex items-start gap-3">
        <span className="mt-0.5 flex-none rounded px-1.5 py-0.5 font-mono text-xs font-bold"
          style={{ color: NHS, backgroundColor: NHS_TINT }}>{section.n || "•"}</span>
        <div className="min-w-0 flex-1">
          <div className="text-sm font-bold text-on-surface">{section.title}</div>
          {section.edited && <div className="mt-0.5 font-mono text-[10px] uppercase tracking-wider text-clinical-gray">Edited by the department</div>}
        </div>
      </div>
      <div className="mt-3">
        <Blocks blocks={section.blocks} />
      </div>
      {files.length > 0 && (
        <div className="mt-3 flex flex-col gap-1.5 border-t border-outline-variant pt-3">
          {files.map((m, k) => (
            <MaterialRow key={k} material={m} index={k} isAdmin={isAdmin}
              onOpenFile={onOpenFile} onRemove={(idx) => onSetFiles(section, files.filter((_, x) => x !== idx))} />
          ))}
        </div>
      )}
      {isAdmin && (
        <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border-t border-outline-variant pt-3">
          <FileAdder compact onUploadFile={onUploadFile} onAdd={(m) => onSetFiles(section, [...files, m])} />
          <div className="flex flex-none items-center gap-2">
            <button onClick={() => onEdit(section)} className="flex items-center gap-1 text-xs font-bold text-nhs-blue"><Pencil size={13} /> Edit</button>
            {section.edited && !section.custom && (
              <button onClick={() => onReset(section.id)} className="flex items-center gap-1 text-xs font-bold text-clinical-gray"><RotateCcw size={13} /> Undo edits</button>
            )}
            <ConfirmBtn label="Remove" confirmLabel="Remove section?" onConfirm={() => onRemove(section)} />
          </div>
        </div>
      )}
    </Card>
  );
}

function PageDocsCard({ files, isAdmin, onOpenFile, onUploadFile, onAdd, onRemove, label, hint }) {
  if (!isAdmin && files.length === 0) return null;
  return (
    <Card>
      <div className="flex items-center gap-1.5 font-mono text-label-caps uppercase text-clinical-gray">
        <FileText size={12} /> {label}
      </div>
      {files.length > 0 && (
        <div className="mt-2 flex flex-col gap-1.5">
          {files.map((m, k) => (
            <MaterialRow key={k} material={m} index={k} isAdmin={isAdmin} onOpenFile={onOpenFile} onRemove={onRemove} />
          ))}
        </div>
      )}
      {isAdmin && (
        <div className="mt-2.5">
          <FileAdder onUploadFile={onUploadFile} onAdd={onAdd} />
          <p className="mt-1.5 text-xs text-clinical-gray">{hint}</p>
        </div>
      )}
    </Card>
  );
}

function ReferencePage({
  title, subtitle, searchPlaceholder, topics, sections, pageFiles, pageDocsLabel, pageDocsHint,
  isAdmin, emptyText, footer, jumpTo, clearJump,
  onSaveSection, onResetSection, onRemoveSection, onSetSectionFiles,
  onUploadFile, onOpenFile, onAddPageDoc, onRemovePageDoc
}) {
  const [topicId, setTopicId] = useState(null);
  const [query, setQuery] = useState("");
  const [editing, setEditing] = useState(null);
  const refs = useRef({});

  useEffect(() => {
    if (!jumpTo) return;
    const hit = sections.find(s => s.id === jumpTo);
    if (hit) { setTopicId(hit.topicId); setQuery(""); }
    const t = setTimeout(() => { scrollToEl(refs.current[jumpTo]); if (clearJump) clearJump(); }, 240);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [jumpTo]);

  const q = query.trim().toLowerCase();
  const hay = (s) => (String(s.n || "") + " " + s.title + " " + JSON.stringify(s.blocks)).toLowerCase();
  const results = q ? sections.filter(s => hay(s).includes(q)) : [];
  const topic = topics.find(t => t.id === topicId) || null;
  const inTopic = topic ? sections.filter(s => s.topicId === topic.id) : [];

  const cardProps = {
    isAdmin, onEdit: (s) => setEditing({ section: s }), onReset: onResetSection,
    onRemove: onRemoveSection, onSetFiles: onSetSectionFiles, onUploadFile, onOpenFile
  };

  if (editing) {
    const s = editing.section;
    return (
      <div className="space-y-3">
        <SectionForm
          topics={topics}
          initial={s ? {
            id: s.id, title: s.title,
            textBody: s.textBody != null ? s.textBody : blocksToText(s.blocks),
            topicLabel: (topics.find(t => t.id === s.topicId) || {}).label || "",
            topicIcon: s.topicIcon || ""
          } : { topicLabel: topic ? topic.label : "" }}
          onCancel={() => setEditing(null)}
          onSave={async (data) => { await onSaveSection(s || null, data); setEditing(null); }}
        />
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {!topic && (
        <div>
          <div className="text-headline-lg-mobile text-on-surface">{title}</div>
          <div className="text-xs text-clinical-gray">{subtitle}</div>
        </div>
      )}

      <div className="relative">
        <Search size={16} className="absolute left-3 top-3 text-clinical-gray" />
        <input
          className="w-full rounded border border-outline bg-surface-container py-2.5 pl-9 pr-3 text-sm outline-none focus:border-nhs-blue focus:ring-1 focus:ring-nhs-blue"
          placeholder={searchPlaceholder}
          value={query} onChange={e => setQuery(e.target.value)}
        />
      </div>

      {q ? (
        <div className="space-y-2">
          <div className="font-mono text-label-caps uppercase text-clinical-gray">
            {results.length} match{results.length === 1 ? "" : "es"}
          </div>
          {results.map(s => <SectionCard key={s.id} section={s} innerRef={el => { refs.current[s.id] = el; }} {...cardProps} />)}
          {results.length === 0 && <Card className="text-sm text-clinical-gray">Nothing matched that.</Card>}
        </div>
      ) : topic ? (
        <div className="space-y-3">
          <button onClick={() => setTopicId(null)} className="flex items-center gap-1.5 text-xs font-bold text-nhs-blue">
            <ArrowLeft size={14} /> All topics
          </button>
          <div className="flex items-center gap-2.5">
            {React.createElement(topicIcon(topic.icon), { size: 20, style: { color: NHS } })}
            <div className="text-headline-md text-on-surface">{topic.label}</div>
          </div>
          {inTopic.length > 1 && (
            <div className="flex flex-wrap gap-1.5">
              {inTopic.map(s => (
                <button key={s.id} onClick={() => scrollToEl(refs.current[s.id])}
                  className="rounded-full border border-outline-variant bg-surface-container px-2.5 py-1 text-xs font-semibold text-on-surface-variant">
                  {s.title}
                </button>
              ))}
            </div>
          )}
          <div className="space-y-2">
            {inTopic.map(s => <SectionCard key={s.id} section={s} innerRef={el => { refs.current[s.id] = el; }} {...cardProps} />)}
            {inTopic.length === 0 && <Card className="text-sm text-clinical-gray">Nothing in this topic yet.</Card>}
          </div>
          {isAdmin && (
            <button onClick={() => setEditing({ section: null })}
              className="flex w-full items-center justify-center gap-1.5 rounded border-2 border-dashed border-outline py-3 text-sm font-bold text-on-surface-variant">
              <Plus size={16} /> Add a section to {topic.label}
            </button>
          )}
        </div>
      ) : (
        <div className="space-y-4">
          <PageDocsCard
            files={pageFiles} isAdmin={isAdmin} label={pageDocsLabel} hint={pageDocsHint}
            onOpenFile={onOpenFile} onUploadFile={onUploadFile} onAdd={onAddPageDoc} onRemove={onRemovePageDoc}
          />

          {topics.length === 0 ? (
            <Card className="text-sm text-clinical-gray">{emptyText}</Card>
          ) : (
            <div className="grid grid-cols-2 gap-2.5">
              {topics.map(t => {
                const count = sections.filter(s => s.topicId === t.id).length;
                const Icon = topicIcon(t.icon);
                return (
                  <button key={t.id} onClick={() => setTopicId(t.id)}
                    className="flex min-h-[104px] flex-col justify-between rounded-lg border border-outline-variant bg-surface-container p-3 text-left">
                    <Icon size={22} style={{ color: NHS }} />
                    <div>
                      <div className="text-sm font-bold leading-tight text-on-surface">{t.label}</div>
                      <div className="mt-0.5 flex items-center gap-1 font-mono text-[10px] uppercase tracking-wider text-clinical-gray">
                        {count} section{count === 1 ? "" : "s"} <ChevronRight size={11} />
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>
          )}

          {isAdmin && (
            <button onClick={() => setEditing({ section: null })}
              className="flex w-full items-center justify-center gap-1.5 rounded border-2 border-dashed border-outline py-3 text-sm font-bold text-on-surface-variant">
              <Plus size={16} /> Add a section
            </button>
          )}

          {footer && <p className="pt-1 text-center text-xs text-clinical-gray">{footer}</p>}
        </div>
      )}
    </div>
  );
}

/* ================= Handbook ================= */
function HandbookTab({
  jumpTo, clearJump, edits, isAdmin, pageFiles,
  onSaveSection, onResetSection, onRemoveSection, onSetSectionFiles,
  onUploadFile, onOpenFile, onAddPageDoc, onRemovePageDoc
}) {
  const editById = {};
  edits.forEach(e => { editById[e.id] = e; });

  const base = HANDBOOK.flatMap(p => p.sections.map(s => ({ ...s, topicId: TOPIC_OF[s.id] || "other" })));
  const merged = base.map(s => {
    const e = editById[s.id];
    if (!e) return s;
    if (e.hidden) return null;
    return {
      ...s,
      title: e.title || s.title,
      textBody: e.textBody,
      blocks: e.textBody != null ? textToBlocks(e.textBody) : s.blocks,
      topicId: e.topicId || s.topicId,
      files: e.files || [],
      edited: e.textBody != null && e.textBody !== blocksToText(s.blocks)
    };
  }).filter(Boolean);

  const customs = edits.filter(e => e.custom).map(e => ({
    id: e.id, n: null, title: e.title || "Untitled",
    textBody: e.textBody, blocks: textToBlocks(e.textBody || ""),
    topicId: e.topicId || "other", topicIcon: e.topicIcon || "",
    files: e.files || [], custom: true, edited: true
  }));

  const sections = [...merged, ...customs];
  const topics = [...HANDBOOK_TOPICS];
  sections.forEach(s => {
    if (topics.some(t => t.id === s.topicId)) return;
    const e = editById[s.id] || {};
    topics.push({ id: s.topicId, label: e.topicLabel || s.title, icon: e.topicIcon || "FileText" });
  });

  return (
    <ReferencePage
      title="Handbook" subtitle="Pick a topic — everything from the DCT handbook, grouped"
      searchPlaceholder="Search the handbook (e.g. bleep, SAECU, mandible)…"
      topics={topics.filter(t => sections.some(s => s.topicId === t.id))}
      sections={sections}
      pageFiles={pageFiles}
      pageDocsLabel="The handbook as a document"
      pageDocsHint="Upload the handbook PDF (up to 15 MB) or paste a link to it. Everyone can open it from here."
      isAdmin={isAdmin}
      jumpTo={jumpTo} clearJump={clearJump}
      onSaveSection={onSaveSection} onResetSection={onResetSection}
      onRemoveSection={onRemoveSection} onSetSectionFiles={onSetSectionFiles}
      onUploadFile={onUploadFile} onOpenFile={onOpenFile}
      onAddPageDoc={onAddPageDoc} onRemovePageDoc={onRemovePageDoc}
      footer="From the DCT Handbook 2026/27 · made by Dr Rida Azam, DCT (2024–2025)"
    />
  );
}

/* ================= Night SHO ================= */
function NightsTab({
  sections, isAdmin, pageFiles,
  onSaveSection, onResetSection, onRemoveSection, onSetSectionFiles,
  onUploadFile, onOpenFile, onAddPageDoc, onRemovePageDoc
}) {
  const editById = {};
  sections.forEach(e => { if (NIGHT_BASE_IDS[e.id]) editById[e.id] = e; });

  const merged = NIGHT_GUIDE.map(s => {
    const e = editById[s.id];
    if (!e) return s;
    if (e.hidden) return null;
    return {
      ...s,
      title: e.title || s.title,
      textBody: e.textBody,
      blocks: e.textBody != null ? textToBlocks(e.textBody) : s.blocks,
      topicId: e.topicId || s.topicId,
      files: e.files || [],
      edited: e.textBody != null && e.textBody !== blocksToText(s.blocks)
    };
  }).filter(Boolean);

  const customs = sections
    .filter(e => !NIGHT_BASE_IDS[e.id])
    .sort((a, b) => (a.order || 0) - (b.order || 0) || (a.at || 0) - (b.at || 0))
    .map(e => ({
      id: e.id, n: null, title: e.title || "Untitled",
      textBody: e.textBody, blocks: textToBlocks(e.textBody || ""),
      topicId: e.topicId || "general", topicIcon: e.topicIcon || "",
      topicLabel: e.topicLabel || "", files: e.files || [], custom: true, edited: true
    }));

  const list = [...merged, ...customs];
  const topics = [...NIGHT_TOPICS];
  list.forEach(s => {
    if (topics.some(t => t.id === s.topicId)) return;
    topics.push({ id: s.topicId, label: s.topicLabel || s.title, icon: s.topicIcon || "Moon" });
  });

  return (
    <ReferencePage
      title="Night SHO" subtitle="Abscess & infection on the bleep — recognise, escalate, start treatment"
      searchPlaceholder="Search the night guide (e.g. Ludwig, swelling, admit)…"
      topics={topics.filter(t => list.some(s => s.topicId === t.id))} sections={list}
      pageFiles={pageFiles}
      pageDocsLabel="Night SHO documents"
      pageDocsHint="Upload the full PDF (up to 15 MB) or paste a link. Everyone can open it from here."
      isAdmin={isAdmin}
      emptyText={isAdmin
        ? "Nothing here yet. Add a section — a tile appears for each topic you name."
        : "Nothing here yet — the seniors are still putting this page together."}
      onSaveSection={onSaveSection} onResetSection={onResetSection}
      onRemoveSection={onRemoveSection} onSetSectionFiles={onSetSectionFiles}
      onUploadFile={onUploadFile} onOpenFile={onOpenFile}
      onAddPageDoc={onAddPageDoc} onRemovePageDoc={onRemovePageDoc}
      footer="From the OMFS Abscess & Infection quick handbook — check drugs and doses against current local guidance"
    />
  );
}

/* ================= Guides (SOPs) ================= */
function GuidesTab({ guides, isAdmin, onAdd, onEdit, onDelete }) {
  const [cat, setCat] = useState("All");
  const [openId, setOpenId] = useState(null);
  const cats = ["All", ...GUIDE_CATS.filter(c => guides.some(g => g.cat === c))];
  const list = guides.filter(g => cat === "All" || g.cat === cat);

  return (
    <div className="space-y-3">
      <div className="flex items-center justify-between gap-2">
        <div className="font-mono text-label-caps uppercase text-clinical-gray">Guidelines, SOPs &amp; protocols — newest first</div>
        {isAdmin && (
          <button onClick={onAdd} className="flex flex-none items-center gap-1 rounded border border-nhs-blue px-2.5 py-1.5 text-label-status text-nhs-blue">
            <Plus size={14} /> Add
          </button>
        )}
      </div>

      {cats.length > 1 && (
        <div className="flex flex-wrap gap-1.5">
          {cats.map(c => (
            <button key={c} onClick={() => setCat(c)}
              className={"rounded-full px-3 py-1 text-xs font-bold " + (cat === c ? "text-white" : "bg-surface-container text-on-surface-variant border border-outline-variant")}
              style={cat === c ? { backgroundColor: NHS } : {}}>
              {c}
            </button>
          ))}
        </div>
      )}

      {list.length === 0 && (
        <Card className="text-sm text-clinical-gray">
          Nothing here yet. New guidelines, SOPs, protocols and instructions from the seniors will appear in this tab.
        </Card>
      )}

      <div className="space-y-2">
        {list.map(g => {
          const open = openId === g.id;
          return (
            <Card key={g.id} className="p-0">
              <button onClick={() => setOpenId(open ? null : g.id)} className="flex w-full items-center gap-3 p-4 text-left">
                <span className="flex-none rounded-full px-2 py-0.5 text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>{g.cat}</span>
                <span className="flex-1 text-sm font-bold text-on-surface">{g.title}</span>
                <ChevronDown size={18} className={"flex-none text-clinical-gray transition-transform " + (open ? "rotate-180" : "")} />
              </button>
              {open && (
                <div className="border-t border-outline-variant p-4">
                  <div className="whitespace-pre-wrap text-sm leading-relaxed text-on-surface-variant">{g.body}</div>
                  {g.photo && (
                    <img src={g.photo} alt="" className="mt-3 max-h-64 w-full rounded border border-outline-variant object-contain" />
                  )}
                  {g.links && g.links.length > 0 && (
                    <div className="mt-3 flex flex-wrap gap-1.5">
                      {g.links.map((l, i) => (
                        <a key={i} href={l.url} target="_blank" rel="noreferrer"
                          className="flex items-center gap-1 rounded-full border border-outline-variant px-2.5 py-1 text-xs font-semibold text-on-surface-variant">
                          <Link2 size={12} /> {l.label || l.url}
                        </a>
                      ))}
                    </div>
                  )}
                  <div className="mt-3 flex items-center justify-between">
                    <div className="text-xs text-clinical-gray">{g.author} · {fmtWhen(g.at)}</div>
                    {isAdmin && (
                      <div className="flex items-center gap-1">
                        <button onClick={() => onEdit(g)} className="rounded p-1 text-clinical-gray"><Pencil size={14} /></button>
                        <ConfirmBtn icon={Trash2} confirmLabel="Delete?" onConfirm={() => onDelete(g.id)} />
                      </div>
                    )}
                  </div>
                </div>
              )}
            </Card>
          );
        })}
      </div>
    </div>
  );
}

/* ================= Noticeboard: team chat + the seniors' updates ================= */
const DM_SEEN_KEY = "omfs.dmSeen";
/* eslint-disable-next-line no-unused-vars */
function readDmSeen() {
  try { return JSON.parse(localStorage.getItem(DM_SEEN_KEY) || "{}"); } catch (e) { return {}; }
}
function writeDmSeen(map) {
  try { localStorage.setItem(DM_SEEN_KEY, JSON.stringify(map)); } catch (e) {}
}
function BoardTab({ view, setView, chat, me, directory, onSend, onDelete, dms, onSendDm, onDeleteDm, guides, isAdmin, onAddGuide, onEditGuide, onDeleteGuide }) {
  const seen = readDmSeen();
  const dmUnread = (dms || []).filter(m => m.toUn === me.username && (m.at || 0) > (seen[m.fromUn] || 0)).length;
  return (
    <div className="space-y-3">
      <div>
        <div className="text-headline-lg-mobile text-on-surface">Noticeboard</div>
        <div className="text-xs text-clinical-gray">Team chat, private messages and the seniors' updates</div>
      </div>
      <div className="flex rounded border border-outline-variant bg-surface-container p-1">
        {[["chat", "Team"], ["direct", "Direct"], ["updates", "Updates"]].map(([v, l]) => (
          <button key={v} onClick={() => setView(v)}
            className={"relative flex-1 rounded py-2 text-label-status " + (view === v ? "text-white" : "text-clinical-gray")}
            style={view === v ? { backgroundColor: NHS } : {}}>
            {l}
            {v === "direct" && view !== "direct" && dmUnread > 0 && (
              <span className="absolute right-2 top-1.5 h-1.5 w-1.5 rounded-full bg-danger"></span>
            )}
          </button>
        ))}
      </div>
      {view === "chat"
        ? <ChatTab chat={chat} me={me} directory={directory} onSend={onSend} onDelete={onDelete} />
        : view === "direct"
          ? <DirectTab dms={dms || []} me={me} directory={directory} onSend={onSendDm} onDelete={onDeleteDm} />
          : <GuidesTab guides={guides} isAdmin={isAdmin} onAdd={onAddGuide} onEdit={onEditGuide} onDelete={onDeleteGuide} />}
    </div>
  );
}

/* ================= Direct messages =================
   One thread per colleague. A message is stored with both usernames in "members", and the
   listener only ever asks for threads that include you — nobody else's device loads them. */
function DirectTab({ dms, me, directory, onSend, onDelete }) {
  const [withUn, setWithUn] = useState(null);
  const [text, setText] = useState("");
  const [q, setQ] = useState("");
  const [seen, setSeen] = useState(readDmSeen);
  const endRef = useRef(null);
  const peers = directory.filter(d => d.username !== me.username);
  const threadOf = (un) => dms.filter(m => m.fromUn === un || m.toUn === un);
  const unreadOf = (un) => threadOf(un).filter(m => m.fromUn === un && (m.at || 0) > (seen[un] || 0)).length;

  useEffect(() => {
    if (!withUn) return;
    const next = { ...readDmSeen(), [withUn]: Date.now() };
    writeDmSeen(next); setSeen(next);
    const t = setTimeout(() => scrollToEl(endRef.current), 80);
    return () => clearTimeout(t);
  }, [withUn, dms.length]);

  const send = async () => {
    const t = text.trim();
    if (!t) return;
    setText("");
    await onSend(withUn, t);
  };

  if (withUn) {
    const peer = peers.find(p => p.username === withUn) || { username: withUn, name: withUn };
    const thread = threadOf(withUn);
    const firstName = peer.name.split(" ")[0];
    return (
      <div className="space-y-3">
        <div className="flex items-center gap-2">
          <button onClick={() => setWithUn(null)} className="-ml-1 flex-none rounded p-1 text-clinical-gray"><ChevronLeft size={22} /></button>
          <Avatar person={peer} size={36} />
          <div className="min-w-0">
            <div className="truncate text-sm font-bold text-on-surface">{peer.name}</div>
            <div className="flex items-center gap-1 font-mono text-[10px] uppercase tracking-wider text-clinical-gray">
              <Lock size={10} /> Private — just you two
            </div>
          </div>
        </div>

        <div className="space-y-2">
          {thread.length === 0 && (
            <Card className="text-center text-sm text-clinical-gray">No messages yet. Anything you send here is seen only by {firstName}.</Card>
          )}
          {thread.map(m => {
            const mine = m.fromUn === me.username;
            return (
              <div key={m.id} className={"flex " + (mine ? "justify-end" : "justify-start")}>
                <div className={"max-w-xs rounded-lg px-3 py-2 " + (mine ? "text-white" : "border border-outline-variant bg-surface-container")}
                  style={mine ? { backgroundColor: NHS } : {}}>
                  <div className={"whitespace-pre-wrap text-sm leading-relaxed " + (mine ? "" : "text-on-surface")}>{m.text}</div>
                  <div className={"mt-0.5 flex items-center justify-end gap-2 text-xs " + (mine ? "text-primary-fixed" : "text-clinical-gray")}>
                    {fmtWhen(m.at)}
                    {mine && <button onClick={() => onDelete(m.id)} className="text-primary-fixed"><Trash2 size={12} /></button>}
                  </div>
                </div>
              </div>
            );
          })}
          <div ref={endRef}></div>
        </div>

        <div className="sticky bottom-16 flex gap-2">
          <input
            className="flex-1 rounded border border-outline bg-surface-container px-3 py-2.5 text-sm outline-none focus:border-nhs-blue focus:ring-1 focus:ring-nhs-blue"
            placeholder={"Message " + firstName + "…"}
            value={text} onChange={e => setText(e.target.value)}
            onKeyDown={e => { if (e.key === "Enter") send(); }}
          />
          <button onClick={send} className="flex-none rounded p-3 text-white" style={{ backgroundColor: NHS }}><Send size={16} /></button>
        </div>
        <p className="text-center text-xs text-clinical-gray">Private to the two of you · no patient-identifiable details</p>
      </div>
    );
  }

  const needle = q.trim().toLowerCase();
  const list = peers
    .filter(p => !needle || p.name.toLowerCase().includes(needle) || p.username.includes(needle))
    .map(p => {
      const t = threadOf(p.username);
      return { ...p, last: t.length ? t[t.length - 1] : null, unread: unreadOf(p.username) };
    })
    .sort((a, b) => (b.last ? b.last.at : 0) - (a.last ? a.last.at : 0) || a.name.localeCompare(b.name));

  return (
    <div className="space-y-3">
      <div className="flex gap-2 rounded border border-outline-variant bg-surface-container p-3 text-xs leading-relaxed text-on-surface-variant">
        <Lock size={14} className="mt-0.5 flex-none text-nhs-blue" />
        <span>A direct message goes to that person only — it never appears on the team chat. Still no patient-identifiable details.</span>
      </div>

      <div className="relative">
        <Search size={16} className="absolute left-3 top-3 text-clinical-gray" />
        <input
          className="w-full rounded border border-outline bg-surface-container py-2.5 pl-9 pr-3 text-sm outline-none focus:border-nhs-blue focus:ring-1 focus:ring-nhs-blue"
          placeholder="Find a colleague…" value={q} onChange={e => setQ(e.target.value)}
        />
      </div>

      {list.length === 0 ? (
        <Card className="text-sm text-clinical-gray">Nobody matched that.</Card>
      ) : (
        <div className="divide-y divide-outline-variant overflow-hidden rounded-lg border border-outline-variant bg-surface-container">
          {list.map(p => (
            <button key={p.username} onClick={() => setWithUn(p.username)} className="flex w-full items-center gap-3 p-3 text-left">
              <Avatar person={p} size={40} />
              <div className="min-w-0 flex-1">
                <div className="flex items-center justify-between gap-2">
                  <div className="truncate text-sm font-bold text-on-surface">{p.name}</div>
                  {p.last && <div className="flex-none text-[10px] text-clinical-gray">{fmtWhen(p.last.at)}</div>}
                </div>
                <div className="truncate text-xs text-clinical-gray">
                  {p.last
                    ? (p.last.fromUn === me.username ? "You: " : "") + p.last.text
                    : "@" + p.username}
                </div>
              </div>
              {p.unread > 0 && (
                <span className="flex h-5 w-5 flex-none items-center justify-center rounded-full bg-danger text-[10px] font-bold text-white">{p.unread}</span>
              )}
              <MessageCircle size={14} className="flex-none text-clinical-gray" />
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

/* ================= Chat ================= */
function renderWithMentions(text, directory) {
  const known = new Set(directory.map(d => d.username));
  const parts = text.split(/(@[a-zA-Z0-9._-]+)/g);
  return parts.map((p, i) => {
    if (p.startsWith("@") && known.has(p.slice(1).toLowerCase())) {
      return <span key={i} className="rounded bg-nhs-tint px-0.5 font-bold" style={{ color: NHS }}>{p}</span>;
    }
    return <span key={i}>{p}</span>;
  });
}
function extractMentions(text, directory) {
  const known = new Set(directory.map(d => d.username));
  const found = new Set();
  (text.match(/@[a-zA-Z0-9._-]+/g) || []).forEach(m => {
    const un = m.slice(1).toLowerCase();
    if (known.has(un)) found.add(un);
  });
  return Array.from(found);
}

function ChatTab({ chat, me, directory, onSend, onDelete }) {
  const [text, setText] = useState("");
  const [mentionOpen, setMentionOpen] = useState(false);
  const endRef = useRef(null);
  const inputRef = useRef(null);
  useEffect(() => {
    if (endRef.current && endRef.current.scrollIntoView) endRef.current.scrollIntoView({ block: "end" });
  }, [chat.length]);

  const handleChange = (v) => {
    setText(v);
    const lastWord = v.split(/\s/).pop();
    setMentionOpen(lastWord.startsWith("@") && lastWord.length >= 1);
  };
  const lastToken = text.split(/\s/).pop().slice(1).toLowerCase();
  const matches = directory.filter(d => d.username !== me.username && d.username.includes(lastToken)).slice(0, 5);
  const pickMention = (un) => {
    const words = text.split(/\s/);
    words[words.length - 1] = "@" + un + " ";
    setText(words.join(" "));
    setMentionOpen(false);
    inputRef.current && inputRef.current.focus();
  };

  const send = async () => {
    const t = text; setText(""); setMentionOpen(false);
    const mentions = extractMentions(t, directory);
    await onSend(t, mentions);
  };

  return (
    <div className="space-y-3">
      <div className="flex gap-2 rounded border border-warn-outline bg-warn-container p-3 text-xs leading-relaxed text-on-warn-container">
        <AlertTriangle size={14} className="mt-0.5 flex-none" />
        <span>Team chat for the day-to-day. Type @ to tag a teammate. Never include patient-identifiable details — no names, RXR/MRN, DOB or addresses.</span>
      </div>

      <div className="space-y-2">
        {chat.length === 0 && <Card className="text-center text-sm text-clinical-gray">No messages yet — say hello to the team.</Card>}
        {chat.map(m => {
          const mine = m.un === me.username;
          return (
            <div key={m.id} className={"flex " + (mine ? "justify-end" : "justify-start")}>
              <div className={"max-w-xs rounded-lg px-3 py-2 " + (mine ? "text-white" : "bg-surface-container border border-outline-variant")}
                style={mine ? { backgroundColor: NHS } : {}}>
                {!mine && <div className="text-xs font-bold" style={{ color: NHS }}>{m.name} <span className="font-normal text-clinical-gray">· {m.role}</span></div>}
                <div className={"whitespace-pre-wrap text-sm leading-relaxed " + (mine ? "" : "text-on-surface")}>
                  {mine ? m.text : renderWithMentions(m.text, directory)}
                </div>
                <div className={"mt-0.5 flex items-center justify-end gap-2 text-xs " + (mine ? "text-primary-fixed" : "text-clinical-gray")}>
                  {fmtWhen(m.at)}
                  {me.isAdmin && (
                    <button onClick={() => onDelete(m.id)} className={mine ? "text-primary-fixed" : "text-clinical-gray"}><Trash2 size={12} /></button>
                  )}
                </div>
              </div>
            </div>
          );
        })}
        <div ref={endRef}></div>
      </div>

      <div className="sticky bottom-16">
        {mentionOpen && matches.length > 0 && (
          <div className="mb-1 overflow-hidden rounded border border-outline-variant bg-surface-container shadow-lg">
            {matches.map(d => (
              <button key={d.username} onClick={() => pickMention(d.username)} className="flex w-full items-center gap-2 px-3 py-2 text-left text-sm hover:bg-surface-muted">
                <span className="font-bold" style={{ color: NHS }}>@{d.username}</span>
                <span className="text-clinical-gray">{d.name}</span>
              </button>
            ))}
          </div>
        )}
        <div className="flex gap-2">
          <input
            ref={inputRef}
            className="flex-1 rounded border border-outline bg-surface-container px-3 py-2.5 text-sm outline-none focus:border-nhs-blue focus:ring-1 focus:ring-nhs-blue"
            placeholder="Message the team… try @"
            value={text}
            onChange={e => handleChange(e.target.value)}
            onKeyDown={e => { if (e.key === "Enter" && !mentionOpen) send(); }}
          />
          <button onClick={send} className="flex-none rounded p-3 text-white" style={{ backgroundColor: NHS }}><Send size={16} /></button>
        </div>
      </div>
      <p className="text-center text-xs text-clinical-gray">Updates live · keeps the last 200 messages</p>
    </div>
  );
}

/* ================= Rota ================= */
function DaySection({ title, entries, defaultOpen }) {
  const [expanded, setExpanded] = useState(!!defaultOpen);
  const showCount = expanded ? entries.length : Math.min(8, entries.length);
  return (
    <Card className="border-l-4 border-l-nhs-blue">
      <div className="mb-1.5 font-mono text-label-caps uppercase text-clinical-gray">{title}</div>
      <div className="space-y-1">
        {entries.slice(0, showCount).map(([label, val], i) => (
          <div key={i} className="flex justify-between gap-3 text-sm">
            <span className="text-clinical-gray">{label}</span>
            <span className="text-right font-semibold text-on-surface">{val}</span>
          </div>
        ))}
      </div>
      {entries.length > 8 && (
        <button onClick={() => setExpanded(e => !e)} className="mt-2 text-xs font-bold" style={{ color: NHS }}>
          {expanded ? "Show fewer" : `Show all ${entries.length}`}
        </button>
      )}
    </Card>
  );
}

function RotaTab({ rotas, isAdmin, onUpload, onDelete, onOpenMapping }) {
  const [label, setLabel] = useState("");
  const [busy, setBusy] = useState(false);
  const ordered = rotasInWeekOrder(rotas);
  const forToday = pickRotaForDate(rotas, new Date());
  const todayId = forToday.covers && forToday.rota ? forToday.rota.id : null;
  const [rotaId, setRotaId] = useState(forToday.rota ? forToday.rota.id : null);
  const [dayCol, setDayCol] = useState(null);
  const fileRef = useRef(null);

  useEffect(() => {
    if (!rotaId && forToday.rota) setRotaId(forToday.rota.id);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [forToday.rota && forToday.rota.id, rotaId]);

  const rota = rotas.find(r => r.id === rotaId) || forToday.rota || null;
  const dates = rota ? rotaDateList(rota) : [];

  useEffect(() => {
    if (!rota) return;
    const todayCol = findColumnForDate(rota, new Date());
    setDayCol(todayCol !== null ? todayCol : (dates.length ? dates[0].col : null));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rota && rota.id]);

  const pick = () => { if (fileRef.current) fileRef.current.click(); };
  const onFile = async (e) => {
    const f = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!f) return;
    setBusy(true);
    await onUpload(f, label);
    setLabel(""); setBusy(false);
  };

  const sections = rota && dayCol !== null ? buildDayView(rota, dayCol) : [];

  return (
    <div className="space-y-3">
      <div>
        <div className="text-headline-lg-mobile text-on-surface">Rota</div>
        <div className="text-xs text-clinical-gray">Pick a day to see who's where</div>
      </div>

      {isAdmin && (
        <Card>
          <div className="mb-2 text-sm font-bold text-on-surface">Upload this week's rota</div>
          <div className="space-y-2">
            <input className={inputCls} placeholder="Label — e.g. W/C 27 July" value={label} onChange={e => setLabel(e.target.value)} />
            <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={onFile} className="hidden" />
            <button onClick={pick} disabled={busy} className="flex w-full items-center justify-center gap-2 rounded border-2 border-dashed border-outline py-3 text-sm font-bold text-on-surface-variant disabled:opacity-60">
              {busy ? <Loader2 size={16} className="animate-spin" /> : <Upload size={16} />}
              {busy ? "Reading the sheet…" : "Choose the Excel / CSV file"}
            </button>
          </div>
        </Card>
      )}

      {rotas.length === 0 && (
        <Card className="text-sm text-clinical-gray">
          No rota uploaded yet. {isAdmin ? "Add this week's Excel sheet above." : "Admins upload the weekly Excel here — check back soon."}
        </Card>
      )}

      {rotas.length > 1 && (
        <div className="flex gap-1.5 overflow-x-auto pb-1">
          {ordered.map(r => (
            <button key={r.id} onClick={() => setRotaId(r.id)}
              className={"flex-none rounded-full px-3 py-1.5 text-xs font-bold " + (r.id === rotaId ? "text-white" : "border border-outline-variant bg-surface-container text-on-surface-variant")}
              style={r.id === rotaId ? { backgroundColor: NHS } : {}}>
              {r.id === todayId ? "This week · " : ""}{r.label}
            </button>
          ))}
        </div>
      )}

      {rota && (
        <>
          <div className="flex items-center justify-between">
            <div className="text-xs text-clinical-gray">{spanLabel(rota) ? spanLabel(rota) + " · " : ""}uploaded by {rota.by}</div>
            {isAdmin && (
              <button onClick={() => onOpenMapping(rota)} className="flex items-center gap-1 text-xs font-bold" style={{ color: NHS }}>
                <Settings2 size={13} /> On-call rows
              </button>
            )}
            {isAdmin && <ConfirmBtn icon={Trash2} confirmLabel="Delete rota?" onConfirm={() => onDelete(rota.id)} />}
          </div>

          {dates.length > 0 ? (
            <>
              <div className="flex gap-1.5 overflow-x-auto pb-1">
                {dates.map(d => {
                  const active = d.col === dayCol;
                  return (
                    <button key={d.col} onClick={() => setDayCol(d.col)}
                      className={"flex-none rounded px-3 py-2 text-center " + (active ? "text-white" : "border border-outline-variant bg-surface-container")}
                      style={active ? { backgroundColor: NHS } : {}}>
                      <div className="text-[10px] font-bold uppercase">{d.date.toLocaleDateString("en-GB", { weekday: "short" })}</div>
                      <div className="text-sm font-bold">{d.date.getDate()}</div>
                    </button>
                  );
                })}
              </div>

              {sections.length === 0 && <Card className="text-sm text-clinical-gray">Nothing found for this day.</Card>}
              {sections.map((sec, i) => (
                <DaySection key={i} title={i === 0 ? "On-call & key roles" : `Section ${i + 1}`} entries={sec} defaultOpen={i === 0} />
              ))}
            </>
          ) : (
            <div className="overflow-x-auto rounded-lg border border-outline-variant bg-surface-container p-2">
              <p className="px-2 pb-2 text-xs text-clinical-gray">Couldn't automatically spot a dates row in this sheet, so here it is as a plain table.</p>
              <table className="min-w-full text-left text-xs">
                <tbody>
                  {rota.rows.map((row, i) => (
                    <tr key={i} className={i === 0 ? "" : "border-t border-outline-variant"}>
                      {row.map((cell, j) => (
                        i === 0
                          ? <th key={j} className="whitespace-nowrap px-2 py-1.5 font-bold text-white" style={{ backgroundColor: NHS }}>{cell}</th>
                          : <td key={j} className="whitespace-nowrap px-2 py-1.5 text-on-surface-variant">{cell}</td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </>
      )}
    </div>
  );
}

/* ================= Admin ================= */
function AdminTab({ me, users, pending, onApprove, onReject, onPromote, onDemote, onRemove, onClearChat, onRefresh }) {
  const adminCount = users.filter(u => u.isAdmin).length;
  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <div>
          <div className="text-lg font-bold text-on-surface">Admin</div>
          <div className="text-xs text-clinical-gray">Admins: {adminCount} of 5</div>
        </div>
        <button onClick={onRefresh} className="rounded border border-outline-variant bg-surface-container p-2 text-clinical-gray"><RefreshCw size={16} /></button>
      </div>

      {/* pending requests */}
      <div>
        <div className="mb-2 font-mono text-label-caps uppercase text-clinical-gray">Account requests {pending.length > 0 ? "(" + pending.length + ")" : ""}</div>
        {pending.length === 0 && <Card className="text-sm text-clinical-gray">No requests waiting.</Card>}
        <div className="space-y-2">
          {pending.map(p => (
            <Card key={p.id}>
              <div className="flex items-center justify-between gap-2">
                <div>
                  <div className="text-sm font-bold text-on-surface">{p.name}</div>
                  <div className="text-xs text-clinical-gray">{p.role} · @{p.username} · {fmtWhen(p.at)}</div>
                </div>
                <div className="flex flex-none items-center gap-1.5">
                  <button onClick={() => onApprove(p)} className="flex items-center gap-1 rounded px-2.5 py-1.5 text-xs font-bold text-white" style={{ backgroundColor: "var(--success)" }}>
                    <Check size={14} /> Approve
                  </button>
                  <button onClick={() => onReject(p)} className="flex items-center gap-1 rounded bg-surface-muted px-2.5 py-1.5 text-xs font-bold text-on-surface-variant">
                    <X size={14} /> Reject
                  </button>
                </div>
              </div>
            </Card>
          ))}
        </div>
      </div>

      {/* team */}
      <div>
        <div className="mb-2 flex items-center gap-1 font-mono text-label-caps uppercase text-clinical-gray"><Users size={13} /> Team members ({users.length})</div>
        <div className="space-y-2">
          {users.map(u => (
            <Card key={u.id}>
              <div className="flex items-center justify-between gap-2">
                <div>
                  <div className="flex items-center gap-1.5 text-sm font-bold text-on-surface">
                    {u.name}
                    {u.isAdmin && <span className="rounded-full px-1.5 py-0.5 text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>Admin</span>}
                    {u.username === me.username && <span className="text-xs font-normal text-clinical-gray">(you)</span>}
                  </div>
                  <div className="text-xs text-clinical-gray">{u.role} · @{u.username}</div>
                </div>
                {u.username !== me.username && (
                  <div className="flex flex-none items-center gap-1.5">
                    {u.isAdmin
                      ? <button onClick={() => onDemote(u)} className="rounded bg-surface-muted px-2 py-1 text-xs font-bold text-on-surface-variant">Remove admin</button>
                      : <button onClick={() => onPromote(u)} className="rounded px-2 py-1 text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>Make admin</button>}
                    <ConfirmBtn icon={Trash2} confirmLabel="Remove?" onConfirm={() => onRemove(u)} />
                  </div>
                )}
              </div>
            </Card>
          ))}
        </div>
      </div>

      {/* moderation */}
      <div>
        <div className="mb-2 font-mono text-label-caps uppercase text-clinical-gray">Moderation</div>
        <Card>
          <div className="flex items-center justify-between gap-2">
            <div className="text-sm text-on-surface-variant">Clear the entire team chat</div>
            <ConfirmBtn icon={Trash2} label="Clear chat" confirmLabel="Really clear?" onConfirm={onClearChat} className="border border-danger-outline" />
          </div>
          <p className="mt-2 text-xs text-clinical-gray">Individual messages can be deleted from within the Chat tab (bin icon on each message).</p>
        </Card>
      </div>

      {/* notes */}
      <Card>
        <div className="flex gap-2 text-xs leading-relaxed text-clinical-gray">
          <Info size={14} className="mt-0.5 flex-none" />
          <span>
            <b>Interface: {BUILD}.</b>{" "}
            Notices are posted from the Home tab; guidelines, SOPs and protocols from the Noticeboard tab (Updates); rotas from the Rota tab; teaching sessions from the Teaching page (the Teaching tile on Home). Handbook and Night SHO sections are edited in place — open a topic and use Edit, or add a section at the bottom of any topic. On-call swaps arrive here for approval once the other doctor has agreed: open On-call swaps on Home, approve it, then update the rota sheet and the NHS system by hand. Keep patient-identifiable information out of every part of this app.
          </span>
        </div>
      </Card>
    </div>
  );
}

/* ================= My profile =================
   Reached by tapping your own avatar in the header. Everything here lives on your own user
   document, so a change shows up for everyone else through the directory listener. */
function ProfileTab({ me, onBack, onSave, onChangeUsername, onLogout }) {
  const [name, setName] = useState(me.name || "");
  const [role, setRole] = useState(me.role || ROLES[0]);
  const [designation, setDesignation] = useState(me.designation || "");
  const [intro, setIntro] = useState(me.intro || "");
  const [avatar, setAvatar] = useState(me.avatar || "");
  const [avatarColor, setAvatarColor] = useState(me.avatarColor || "blue");
  const [unOpen, setUnOpen] = useState(false);
  const [nextUn, setNextUn] = useState(me.username);
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);
  const fileRef = useRef(null);

  const preview = { name, avatar, avatarColor };
  const dirty =
    name !== (me.name || "") || role !== (me.role || "") ||
    designation !== (me.designation || "") || intro !== (me.intro || "") ||
    avatar !== (me.avatar || "") || avatarColor !== (me.avatarColor || "blue");

  const onFile = async (e) => {
    const f = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!f) return;
    setErr(""); setBusy(true);
    try { setAvatar(await readAvatarImage(f)); }
    catch (x) { console.error(x); setErr("Couldn't read that image — try a JPEG or PNG."); }
    setBusy(false);
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center gap-2">
        <button onClick={onBack} className="-ml-1 flex-none rounded p-1 text-clinical-gray"><ChevronLeft size={22} /></button>
        <div>
          <div className="text-headline-lg-mobile text-on-surface">Your profile</div>
          <div className="text-xs text-clinical-gray">How you appear to the rest of the department</div>
        </div>
      </div>

      <Card>
        <div className="flex items-center gap-4">
          <Avatar person={preview} size={64} />
          <div className="min-w-0 flex-1">
            <div className="truncate text-sm font-bold text-on-surface">{name || "Your name"}</div>
            <div className="truncate text-xs text-clinical-gray">{designation || role}</div>
            <div className="mt-0.5 truncate font-mono text-[10px] uppercase tracking-wider text-clinical-gray">@{me.username}{me.isAdmin ? " · admin" : ""}</div>
          </div>
        </div>

        <div className="mt-4 space-y-2">
          <input ref={fileRef} type="file" accept="image/*" onChange={onFile} className="hidden" />
          <div className="flex gap-2">
            <button onClick={() => fileRef.current && fileRef.current.click()} disabled={busy}
              className="flex flex-1 items-center justify-center gap-1.5 rounded border border-nhs-blue py-2.5 text-label-status text-nhs-blue disabled:opacity-60">
              {busy ? <Loader2 size={14} className="animate-spin" /> : <Camera size={14} />}
              {busy ? "Reading…" : avatar ? "Change photo" : "Upload a photo"}
            </button>
            {avatar && (
              <button onClick={() => setAvatar("")} className="flex-none rounded border border-outline px-4 text-label-status text-on-surface-variant">Remove</button>
            )}
          </div>
          {err && <div className="text-xs text-danger">{err}</div>}
          {!avatar && (
            <div>
              <div className="mb-1.5 text-xs font-bold text-clinical-gray">Or pick an initials avatar</div>
              <div className="flex flex-wrap gap-2">
                {AVATAR_TINTS.map(t => (
                  <button key={t.id} onClick={() => setAvatarColor(t.id)} title={t.label}
                    className="rounded-full p-0.5"
                    style={avatarColor === t.id ? { boxShadow: "0 0 0 2px " + NHS } : {}}>
                    <Avatar person={{ name: name || me.name, avatarColor: t.id }} size={38} />
                  </button>
                ))}
              </div>
            </div>
          )}
        </div>
      </Card>

      <Card>
        <div className="space-y-3">
          <div>
            <div className="mb-1 text-xs font-bold text-clinical-gray">Name</div>
            <input className={inputCls} value={name} onChange={e => setName(e.target.value)} placeholder="e.g. Amal Suresh" />
          </div>
          <div>
            <div className="mb-1 text-xs font-bold text-clinical-gray">Grade</div>
            <select className={inputCls} value={role} onChange={e => setRole(e.target.value)}>
              {ROLES.map(r => <option key={r} value={r}>{r}</option>)}
            </select>
          </div>
          <div>
            <div className="mb-1 text-xs font-bold text-clinical-gray">Designation</div>
            <input className={inputCls} value={designation} onChange={e => setDesignation(e.target.value)} placeholder="e.g. Specialty Doctor in OMFS" />
            <div className="mt-1 text-xs text-clinical-gray">Shown under the department name in the header.</div>
          </div>
          <div>
            <div className="mb-1 text-xs font-bold text-clinical-gray">Short intro</div>
            <textarea className={inputCls + " min-h-[80px]"} value={intro} onChange={e => setIntro(e.target.value)}
              placeholder="A line or two — interests, what you're working on, how best to reach you" />
          </div>
          <button disabled={!dirty || !name.trim()}
            onClick={() => onSave({ name, role, designation, intro, avatar, avatarColor })}
            className={btnPrimary + " disabled:opacity-60"} style={{ backgroundColor: NHS }}>
            <Save size={15} className="mr-1.5 inline" /> Save profile
          </button>
        </div>
      </Card>

      <Card className="p-0">
        <button onClick={() => setUnOpen(o => !o)} className="flex w-full items-center justify-between p-4">
          <div className="text-sm font-bold text-on-surface">Change username</div>
          <ChevronDown size={18} className={"text-clinical-gray transition-transform " + (unOpen ? "rotate-180" : "")} />
        </button>
        {unOpen && (
          <div className="border-t border-outline-variant p-4 pt-3">
            <div className="mb-2 flex gap-2 rounded border border-warn-outline bg-warn-container p-2.5 text-xs leading-relaxed text-on-warn-container">
              <AlertTriangle size={14} className="mt-0.5 flex-none" />
              <span>This is also your login. Messages you've already sent keep the old username on them.</span>
            </div>
            <input className={inputCls} value={nextUn} onChange={e => setNextUn(e.target.value.toLowerCase())} placeholder="3–20 characters, no spaces" />
            <button disabled={!nextUn.trim() || nextUn === me.username}
              onClick={async () => { const ok = await onChangeUsername(nextUn); if (ok) setUnOpen(false); }}
              className="mt-2 w-full rounded border border-nhs-blue py-2.5 text-label-status text-nhs-blue disabled:opacity-60">
              Change my username
            </button>
          </div>
        )}
      </Card>

      <button onClick={onLogout} className="flex w-full items-center justify-center gap-1.5 rounded border border-outline py-2.5 text-sm font-bold text-on-surface-variant">
        <LogOut size={15} /> Log out
      </button>
      <div className="pb-2 text-center font-mono text-[10px] uppercase tracking-wider text-clinical-gray">{BUILD}</div>
    </div>
  );
}

/* ================= On-call swaps ================= */
function SwapStatusTag({ status }) {
  const meta = SWAP_STATUS[status] || SWAP_STATUS.pending_peer;
  return (
    <span className={"flex-none rounded-full border px-2 py-0.5 text-label-status " + SWAP_TONE[meta.tone]}>
      {meta.label}
    </span>
  );
}

function SwapShiftLine({ who, date, shift }) {
  return (
    <div className="min-w-0">
      <div className="font-mono text-[10px] uppercase tracking-wider text-clinical-gray">{who}</div>
      <div className="text-sm font-bold text-on-surface">{shift}</div>
      <div className="text-xs text-clinical-gray">{swapDate(date) || "date to confirm"}</div>
    </div>
  );
}

function SwapCard({ swap, me, onPeerRespond, onAdminRespond, onCancel, onMarkRotaUpdated, onDelete, onOffer, onRequesterRespond }) {
  const [declining, setDeclining] = useState(false);
  const [reason, setReason] = useState("");
  const iAmPeer = swap.toUn === me.username;
  const iAmFrom = swap.fromUn === me.username;
  const needsMe = swapNeedsMe(swap, me);
  const isOpen = swap.status === "open";

  return (
    <Card className={needsMe ? "border-l-4 border-l-nhs-blue" : (isOpen ? "border-l-4 border-l-warn-outline" : "")}>
      <div className="flex items-start justify-between gap-2">
        <div className="min-w-0 text-sm font-bold text-on-surface">
          {swap.fromName} <span className="font-normal text-clinical-gray">→</span>{" "}
          {swap.toName || <span className="font-normal text-clinical-gray">anyone available</span>}
        </div>
        <SwapStatusTag status={swap.status} />
      </div>

      <div className="mt-3 grid grid-cols-[1fr_auto_1fr] items-center gap-2">
        <SwapShiftLine who={swap.fromName + " gives up"} date={swap.mineDate} shift={swap.mineShift} />
        <ArrowRight size={16} className="flex-none text-clinical-gray" />
        {swap.theirsShift
          ? <SwapShiftLine who={(swap.toName || "Whoever takes it") + " gives up"} date={swap.theirsDate} shift={swap.theirsShift} />
          : <div className="min-w-0">
              <div className="font-mono text-[10px] uppercase tracking-wider text-clinical-gray">Cover only</div>
              <div className="text-sm font-bold text-on-surface">{swap.toName || "Whoever takes it"} covers it</div>
              <div className="text-xs text-clinical-gray">nothing back in exchange</div>
            </div>}
      </div>

      {swap.note && <div className="mt-3 rounded border border-outline-variant bg-surface p-2.5 text-sm text-on-surface-variant">{swap.note}</div>}

      <div className="mt-3 flex flex-wrap gap-x-3 gap-y-1 border-t border-outline-variant pt-2.5 font-mono text-[10px] uppercase tracking-wider text-clinical-gray">
        <span>Asked {new Date(swap.at).toLocaleDateString("en-GB", { day: "2-digit", month: "short" })}</span>
        {swap.peerAt && <span>{swap.status === "declined_peer" ? "Declined" : "Agreed"} {new Date(swap.peerAt).toLocaleDateString("en-GB", { day: "2-digit", month: "short" })}</span>}
        {swap.adminAt && <span>{swap.status === "approved" ? "Approved" : "Reviewed"} by {swap.adminName}</span>}
        {swap.rotaUpdated && <span className="text-nhs-blue">Rota sheet updated</span>}
      </div>

      {swap.declineReason && (
        <div className="mt-2 text-xs text-on-danger-container">Reason: {swap.declineReason}</div>
      )}

      {isOpen && !iAmFrom && (
        <button onClick={() => onOffer(swap)}
          className="mt-3 flex w-full items-center justify-center gap-1.5 rounded py-2.5 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>
          <Check size={15} /> I can {swap.theirsShift ? "swap" : "cover"} this
        </button>
      )}

      {isOpen && iAmFrom && (
        <div className="mt-3 text-xs text-clinical-gray">
          Open to the department. You'll be asked to confirm when someone offers.
          {swap.passedOn && swap.passedOn.length > 0 && " Previously offered by " + swap.passedOn.join(", ") + "."}
        </div>
      )}

      {swap.status === "pending_requester" && (
        iAmFrom ? (
          <div className="mt-3">
            <div className="mb-2 text-sm text-on-surface-variant">
              <strong className="text-on-surface">{swap.toName}</strong> offered to {swap.theirsShift ? "swap" : "cover"} this.
            </div>
            <div className="flex gap-2">
              <button onClick={() => onRequesterRespond(swap, true)}
                className="flex flex-1 items-center justify-center gap-1.5 rounded py-2.5 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>
                <Check size={15} /> Accept {swap.toName.split(" ")[0]}
              </button>
              <button onClick={() => onRequesterRespond(swap, false)}
                className="flex-none rounded border border-outline px-4 text-sm font-bold text-on-surface-variant">Keep it open</button>
            </div>
          </div>
        ) : (
          <div className="mt-3 text-xs text-clinical-gray">
            {iAmPeer ? "You offered to take this — waiting for " + swap.fromName.split(" ")[0] + " to confirm." : swap.toName + " offered to take this."}
          </div>
        )
      )}

      {swap.status === "pending_peer" && iAmPeer && (
        <div className="mt-3 flex gap-2">
          <button onClick={() => onPeerRespond(swap, true)}
            className="flex flex-1 items-center justify-center gap-1.5 rounded py-2.5 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>
            <Check size={15} /> Agree to swap
          </button>
          <button onClick={() => onPeerRespond(swap, false)}
            className="flex-none rounded border border-danger-outline px-4 text-sm font-bold text-danger">Decline</button>
        </div>
      )}

      {swap.status === "pending_admin" && me.isAdmin && (
        declining ? (
          <div className="mt-3 flex flex-col gap-2">
            <input className={inputCls} placeholder="Why it can't go ahead (optional)" value={reason} onChange={e => setReason(e.target.value)} autoFocus />
            <div className="flex gap-2">
              <button onClick={() => { onAdminRespond(swap, false, reason); setDeclining(false); }}
                className="flex-1 rounded bg-danger py-2.5 text-sm font-bold text-white">Confirm — not approved</button>
              <button onClick={() => setDeclining(false)} className="flex-none rounded border border-outline px-4 text-sm font-bold text-on-surface-variant">Back</button>
            </div>
          </div>
        ) : (
          <div className="mt-3">
            <div className="mb-2 flex gap-2 rounded border border-warn-outline bg-warn-container p-2.5 text-xs leading-relaxed text-on-warn-container">
              <AlertTriangle size={14} className="mt-0.5 flex-none" />
              <span>Approving publishes this swap to the whole team. <strong>Please update the rota sheet now the swap is agreed</strong> — the app doesn't change the rota, and the official email to the rota team is still needed.</span>
            </div>
            <div className="flex gap-2">
              <button onClick={() => onAdminRespond(swap, true)}
                className="flex flex-1 items-center justify-center gap-1.5 rounded py-2.5 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>
                <ShieldCheck size={15} /> Approve
              </button>
              <button onClick={() => setDeclining(true)}
                className="flex-none rounded border border-danger-outline px-4 text-sm font-bold text-danger">Decline</button>
            </div>
          </div>
        )
      )}

      {swap.status === "approved" && me.isAdmin && !swap.rotaUpdated && (
        <button onClick={() => onMarkRotaUpdated(swap)}
          className="mt-3 flex w-full items-center justify-center gap-1.5 rounded border border-nhs-blue py-2 text-label-status text-nhs-blue">
          <Check size={14} /> Mark the rota sheet as updated
        </button>
      )}

      {iAmFrom && (swap.status === "pending_peer" || swap.status === "pending_admin") && (
        <div className="mt-2 flex justify-end">
          <ConfirmBtn label="Withdraw request" confirmLabel="Withdraw it?" onConfirm={() => onCancel(swap)} />
        </div>
      )}

      {me.isAdmin && onDelete && swap.status !== "pending_peer" && swap.status !== "pending_admin" && (
        <div className="mt-2 flex justify-end">
          <ConfirmBtn icon={Trash2} label="Delete from history" confirmLabel="Delete it?" onConfirm={() => onDelete(swap)} />
        </div>
      )}
    </Card>
  );
}

function SwapForm({ me, directory, onCreate, onCancel }) {
  const peers = directory.filter(d => d.username !== me.username);
  const [mode, setMode] = useState("open");
  const [toUn, setToUn] = useState(peers[0] ? peers[0].username : "");
  const [mineShift, setMineShift] = useState(SWAP_SHIFTS[0]);
  const [mineDate, setMineDate] = useState("");
  const [swapBack, setSwapBack] = useState(true);
  const [theirsShift, setTheirsShift] = useState(SWAP_SHIFTS[0]);
  const [theirsDate, setTheirsDate] = useState("");
  const [note, setNote] = useState("");
  const isOpen = mode === "open";
  const ready = mineDate && (isOpen || toUn) && (!swapBack || theirsDate || isOpen);

  return (
    <Card className="border-l-4 border-l-nhs-blue">
      <div className="mb-3 font-mono text-label-caps uppercase text-clinical-gray">New swap request</div>
      <div className="flex flex-col gap-3">
        <div className="flex rounded border border-outline-variant bg-surface p-1">
          {[["open", "Open to anyone"], ["person", "Someone specific"]].map(([v, l]) => (
            <button key={v} onClick={() => setMode(v)}
              className={"flex-1 rounded py-2 text-label-status " + (mode === v ? "text-white" : "text-clinical-gray")}
              style={mode === v ? { backgroundColor: NHS } : {}}>
              {l}
            </button>
          ))}
        </div>

        {isOpen ? (
          <div className="flex gap-2 rounded border border-outline-variant bg-surface p-2.5 text-xs leading-relaxed text-on-surface-variant">
            <Users size={14} className="mt-0.5 flex-none text-nhs-blue" />
            <span>Everyone sees it and the first person to offer gets sent to you to confirm. {SWAP_OFFICIAL_NOTE}</span>
          </div>
        ) : (
          <div>
            <div className="mb-1 text-xs font-bold text-clinical-gray">Swap with</div>
            <select className={inputCls} value={toUn} onChange={e => setToUn(e.target.value)}>
              {peers.length === 0 && <option value="">No colleagues in the app yet</option>}
              {peers.map(p => <option key={p.username} value={p.username}>{p.name}</option>)}
            </select>
          </div>
        )}

        <div className="rounded border border-outline-variant bg-surface p-3">
          <div className="mb-2 font-mono text-[10px] uppercase tracking-wider text-clinical-gray">The shift you want covered</div>
          <div className="flex flex-col gap-2">
            <select className={inputCls} value={mineShift} onChange={e => setMineShift(e.target.value)}>
              {SWAP_SHIFTS.map(s => <option key={s} value={s}>{s}</option>)}
            </select>
            <input type="date" className={inputCls} value={mineDate} onChange={e => setMineDate(e.target.value)} />
          </div>
        </div>

        <label className="flex items-center gap-2.5 text-sm text-on-surface-variant">
          <input type="checkbox" checked={swapBack} onChange={e => setSwapBack(e.target.checked)} className="h-4 w-4 accent-nhs-blue" />
          {isOpen ? "I want a shift back in exchange (not just cover)" : "I'll take one of theirs in exchange"}
        </label>

        {swapBack && (
          <div className="rounded border border-outline-variant bg-surface p-3">
            <div className="mb-2 font-mono text-[10px] uppercase tracking-wider text-clinical-gray">{isOpen ? "The shift you'd take instead (leave the date blank if flexible)" : "The shift you'll take instead"}</div>
            <div className="flex flex-col gap-2">
              <select className={inputCls} value={theirsShift} onChange={e => setTheirsShift(e.target.value)}>
                {SWAP_SHIFTS.map(s => <option key={s} value={s}>{s}</option>)}
              </select>
              <input type="date" className={inputCls} value={theirsDate} onChange={e => setTheirsDate(e.target.value)} />
            </div>
          </div>
        )}

        <textarea className={inputCls + " min-h-[70px]"} placeholder="Anything the admin should know (optional)" value={note} onChange={e => setNote(e.target.value)} />

        <div className="flex gap-2">
          <button disabled={!ready}
            onClick={() => onCreate({
              open: isOpen, toUn: isOpen ? "" : toUn, mineShift, mineDate,
              theirsShift: swapBack ? theirsShift : "", theirsDate: swapBack ? theirsDate : "",
              note
            })}
            className="flex-1 rounded py-2.5 text-sm font-bold text-white disabled:opacity-60" style={{ backgroundColor: NHS }}>
            {isOpen ? "Post to the department" : "Send request"}
          </button>
          <button onClick={onCancel} className="flex-none rounded border border-outline px-4 text-sm font-bold text-on-surface-variant">Cancel</button>
        </div>
      </div>
    </Card>
  );
}

function SwapsTab({ swaps, me, directory, onBack, onCreate, onPeerRespond, onAdminRespond, onCancel, onMarkRotaUpdated, onDelete, onClearHistory, onOffer, onRequesterRespond }) {
  const [adding, setAdding] = useState(false);
  const [view, setView] = useState("mine");

  const needsMe = swaps.filter(s => swapNeedsMe(s, me));
  const openBoard = swaps.filter(s => s.status === "open");
  const mine = swaps.filter(s => (s.fromUn === me.username || s.toUn === me.username) && s.status !== "open" && !swapNeedsMe(s, me));
  const approved = swaps.filter(s => s.status === "approved");
  const resolved = swaps.filter(s => s.status !== "pending_peer" && s.status !== "pending_admin" && s.status !== "pending_requester" && s.status !== "open");
  const cardProps = { me, onPeerRespond, onAdminRespond, onCancel, onMarkRotaUpdated, onDelete, onOffer, onRequesterRespond };

  return (
    <div className="space-y-4">
      <div className="flex items-center gap-2">
        <button onClick={onBack} className="-ml-1 flex-none rounded p-1 text-clinical-gray"><ChevronLeft size={22} /></button>
        <div>
          <div className="text-headline-lg-mobile text-on-surface">On-call swaps</div>
          <div className="text-xs text-clinical-gray">A colleague agrees, then an admin approves</div>
        </div>
      </div>

      <div className="flex gap-2 rounded border border-outline-variant bg-surface-container p-3 text-xs leading-relaxed text-on-surface-variant">
        <AlertTriangle size={14} className="mt-0.5 flex-none text-warn" />
        <span>{SWAP_OFFICIAL_NOTE}</span>
      </div>

      {needsMe.length > 0 && (
        <div className="space-y-2">
          <div className="font-mono text-label-caps uppercase text-clinical-gray">Needs you ({needsMe.length})</div>
          {needsMe.map(s => <SwapCard key={s.id} swap={s} {...cardProps} />)}
        </div>
      )}

      {adding ? (
        <SwapForm me={me} directory={directory} onCancel={() => setAdding(false)}
          onCreate={async (data) => { await onCreate(data); setAdding(false); }} />
      ) : (
        <button onClick={() => setAdding(true)}
          className="flex w-full items-center justify-center gap-1.5 rounded py-3 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>
          <Plus size={16} /> Request a swap
        </button>
      )}

      <div className="space-y-2">
        <div className="flex items-center justify-between gap-2">
          <div className="font-mono text-label-caps uppercase text-clinical-gray">Open requests ({openBoard.length})</div>
        </div>
        {openBoard.length === 0
          ? <Card className="text-sm text-clinical-gray">Nothing open right now. Post one above and anyone free can pick it up.</Card>
          : openBoard.map(s => <SwapCard key={s.id} swap={s} {...cardProps} />)}
      </div>

      <div className="flex rounded border border-outline-variant bg-surface-container p-1">
        {[["mine", "My swaps"], ["all", "Department"]].map(([v, l]) => (
          <button key={v} onClick={() => setView(v)}
            className={"flex-1 rounded py-2 text-label-status " + (view === v ? "text-white" : "text-clinical-gray")}
            style={view === v ? { backgroundColor: NHS } : {}}>
            {l}
          </button>
        ))}
      </div>

      {view === "mine" ? (
        <div className="space-y-2">
          {mine.length === 0
            ? <Card className="text-sm text-clinical-gray">Nothing yet. Requests you send or receive stay here — agreed, approved or declined.</Card>
            : mine.map(s => <SwapCard key={s.id} swap={s} {...cardProps} />)}
        </div>
      ) : (
        <div className="space-y-2">
          <div className="text-xs text-clinical-gray">Swaps become visible to everyone once an admin has approved them.</div>
          {me.isAdmin && resolved.length > 0 && (
            <div className="flex items-center justify-between gap-2 rounded border border-outline-variant bg-surface-container px-3 py-2">
              <div className="text-xs text-clinical-gray">{resolved.length} finished request{resolved.length === 1 ? "" : "s"} in the history</div>
              <ConfirmBtn icon={Trash2} label="Clear history" confirmLabel="Delete all of them?" onConfirm={onClearHistory} />
            </div>
          )}
          {approved.length === 0
            ? <Card className="text-sm text-clinical-gray">No approved swaps yet.</Card>
            : approved.map(s => <SwapCard key={s.id} swap={s} {...cardProps} />)}
        </div>
      )}
    </div>
  );
}

/* ================= Audits =================
   Any member can add a programme; it stays private to them until an admin approves it.
   The two tiles at the top — meeting details and joining/agenda — are admin-maintained. */
const AUDIT_STATUS = {
  ongoing: { label: "On going", tone: "warn" },
  submitted: { label: "Submitted for approval", tone: "flat" },
  completed: { label: "Completed", tone: "ok" }
};
const AUDIT_STATUS_ORDER = ["ongoing", "submitted", "completed"];
const meetingDate = (iso) => iso
  ? new Date(iso + "T12:00:00").toLocaleDateString("en-GB", { weekday: "long", day: "numeric", month: "long" })
  : "";

function AuditStatusTag({ status }) {
  const s = AUDIT_STATUS[status] || AUDIT_STATUS.ongoing;
  return (
    <span className={"flex-none rounded-full border px-2 py-0.5 font-mono text-[10px] uppercase tracking-wider " + SWAP_TONE[s.tone]}>
      {s.label}
    </span>
  );
}

function MeetingEditor({ meta, onSave, onClose }) {
  const [f, setF] = useState({
    auditDate: meta.auditDate || "", auditTime: meta.auditTime || "", auditVenue: meta.auditVenue || "",
    teamsLink: meta.teamsLink || ""
  });
  const set = (k, v) => setF(o => ({ ...o, [k]: v }));
  const group = (label, dk, tk, vk) => (
    <div className="rounded border border-outline-variant bg-surface p-3">
      <div className="mb-2 font-mono text-label-caps uppercase text-clinical-gray">{label}</div>
      <div className="space-y-2">
        <input className={inputCls} type="date" value={f[dk]} onChange={e => set(dk, e.target.value)} />
        <div className="flex gap-2">
          <input className={inputCls + " max-w-[128px]"} type="time" value={f[tk]} onChange={e => set(tk, e.target.value)} />
          <input className={inputCls} placeholder="Venue (e.g. Seminar room 2, RBH)" value={f[vk]} onChange={e => set(vk, e.target.value)} />
        </div>
      </div>
    </div>
  );
  return (
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black/40 backdrop-blur-sm sm:items-center">
      <div className="max-h-[90vh] w-full max-w-md overflow-y-auto rounded-t-lg bg-surface-container p-5 sm:rounded-lg">
        <div className="mb-1 flex items-center justify-between">
          <div className="text-base font-bold text-on-surface">Meeting details</div>
          <button onClick={onClose} className="rounded p-1 text-clinical-gray"><X size={20} /></button>
        </div>
        <p className="mb-3 text-sm text-on-surface-variant">Shown at the top of the Audits page for everyone.</p>
        <div className="space-y-2.5">
          {group("Next audit & M&M meeting", "auditDate", "auditTime", "auditVenue")}
          <div>
            <div className="mb-1 text-xs font-bold text-clinical-gray">Teams link</div>
            <input className={inputCls} placeholder="https://teams.microsoft.com/…" value={f.teamsLink} onChange={e => set("teamsLink", e.target.value)} />
          </div>
          <button onClick={() => onSave(f)} className={btnPrimary} style={{ backgroundColor: NHS }}>Save details</button>
        </div>
      </div>
    </div>
  );
}

function AuditForm({ initial, me, directory, onSave, onCancel }) {
  const [title, setTitle] = useState(initial ? initial.title : "");
  const [authors, setAuthors] = useState(initial && Array.isArray(initial.authors) && initial.authors.length ? initial.authors : [me.name]);
  const [status, setStatus] = useState(initial ? initial.status : "ongoing");
  const [notes, setNotes] = useState(initial ? (initial.notes || "") : "");
  const [who, setWho] = useState("");
  const addAuthor = (name) => {
    const n = String(name || "").trim();
    setWho("");
    if (!n || authors.indexOf(n) !== -1) return;
    setAuthors(a => [...a, n]);
  };
  const needle = who.trim().toLowerCase();
  const suggestions = needle
    ? directory.filter(d => d.name && authors.indexOf(d.name) === -1 && d.name.toLowerCase().includes(needle)).slice(0, 4)
    : [];

  return (
    <Card>
      <div className="mb-3 flex items-center justify-between">
        <div className="text-sm font-bold text-on-surface">{initial ? "Edit the programme" : "Add an audit programme"}</div>
        <button onClick={onCancel} className="rounded p-1 text-clinical-gray"><X size={18} /></button>
      </div>
      <div className="space-y-3">
        <div>
          <div className="mb-1 text-xs font-bold text-clinical-gray">Title</div>
          <input className={inputCls} placeholder="e.g. Antibiotic prescribing in dental abscesses" value={title} onChange={e => setTitle(e.target.value)} />
        </div>

        <div>
          <div className="mb-1 text-xs font-bold text-clinical-gray">Who's doing it</div>
          {authors.length > 0 && (
            <div className="mb-1.5 flex flex-wrap gap-1.5">
              {authors.map((a, i) => (
                <span key={i} className="flex items-center gap-1 rounded-full border border-nhs-blue bg-nhs-tint px-2 py-0.5 text-xs font-semibold text-on-nhs-tint">
                  {a}
                  <button onClick={() => setAuthors(l => l.filter((_, k) => k !== i))} className="text-clinical-gray"><X size={11} /></button>
                </span>
              ))}
            </div>
          )}
          <div className="flex gap-1.5">
            <input className={inputCls} placeholder="Add a name, then Enter" value={who}
              onChange={e => setWho(e.target.value)}
              onKeyDown={e => { if (e.key === "Enter") { e.preventDefault(); addAuthor(who); } }} />
            <button onClick={() => addAuthor(who)} className="flex-none rounded border border-nhs-blue px-3 text-sm font-bold text-nhs-blue">Add</button>
          </div>
          {suggestions.length > 0 && (
            <div className="mt-1.5 flex flex-wrap gap-1.5">
              {suggestions.map(s => (
                <button key={s.username} onClick={() => addAuthor(s.name)}
                  className="rounded-full border border-outline-variant bg-surface px-2.5 py-1 text-xs font-semibold text-on-surface-variant">
                  {s.name}
                </button>
              ))}
            </div>
          )}
        </div>

        <div>
          <div className="mb-1 text-xs font-bold text-clinical-gray">Status</div>
          <div className="flex flex-wrap gap-1.5">
            {AUDIT_STATUS_ORDER.map(s => (
              <button key={s} onClick={() => setStatus(s)}
                className={"rounded-full border px-2.5 py-1 text-[11px] font-bold " + (status === s ? "border-nhs-blue bg-nhs-tint text-on-nhs-tint" : "border-outline-variant bg-surface text-clinical-gray")}>
                {AUDIT_STATUS[s].label}
              </button>
            ))}
          </div>
        </div>

        <div>
          <div className="mb-1 text-xs font-bold text-clinical-gray">Notes (optional)</div>
          <textarea className={inputCls + " min-h-[72px]"} placeholder="Supervisor, data collection dates, where it's up to…" value={notes} onChange={e => setNotes(e.target.value)} />
        </div>

        {!me.isAdmin && (
          <div className="flex gap-2 rounded border border-warn-outline bg-warn-container p-2.5 text-xs leading-relaxed text-on-warn-container">
            <AlertTriangle size={14} className="mt-0.5 flex-none" />
            <span>An admin approves it before the rest of the department sees it.</span>
          </div>
        )}

        <button disabled={!title.trim() || authors.length === 0}
          onClick={() => onSave({ title: title.trim(), authors, status, notes: notes.trim() })}
          className={btnPrimary} style={{ backgroundColor: NHS }}>
          {initial ? "Save changes" : me.isAdmin ? "Add the programme" : "Send for approval"}
        </button>
      </div>
    </Card>
  );
}

function AuditCard({ audit, me, isAdmin, pending, onApprove, onDelete, onSetStatus, onEdit }) {
  const canManage = isAdmin || audit.byUn === me.username;
  const authors = Array.isArray(audit.authors) ? audit.authors : [];
  return (
    <Card className={pending ? "border-l-4 border-l-warn-outline" : ""}>
      <div className="flex items-start justify-between gap-2">
        <div className="min-w-0 text-sm font-bold text-on-surface">{audit.title}</div>
        <AuditStatusTag status={audit.status} />
      </div>

      {authors.length > 0 && (
        <div className="mt-2 flex flex-wrap gap-1.5">
          {authors.map((a, i) => (
            <span key={i} className="flex items-center gap-1 rounded-full border border-outline-variant bg-surface px-2 py-0.5 text-xs text-on-surface-variant">
              <UserCheck size={11} className="text-clinical-gray" /> {a}
            </span>
          ))}
        </div>
      )}

      {audit.notes && <div className="mt-2 whitespace-pre-wrap text-sm leading-relaxed text-on-surface-variant">{audit.notes}</div>}

      <div className="mt-2.5 flex flex-wrap gap-x-3 gap-y-1 border-t border-outline-variant pt-2 font-mono text-[10px] uppercase tracking-wider text-clinical-gray">
        <span>Added by {audit.by}</span>
        <span>{new Date(audit.at).toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" })}</span>
        {audit.approvedBy && !pending && <span>Approved by {audit.approvedBy}</span>}
      </div>

      {pending && isAdmin && (
        <div className="mt-3 flex gap-2">
          <button onClick={() => onApprove(audit, true)}
            className="flex flex-1 items-center justify-center gap-1.5 rounded py-2.5 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>
            <ShieldCheck size={15} /> Approve
          </button>
          <button onClick={() => onApprove(audit, false)}
            className="flex-none rounded border border-danger-outline px-4 text-sm font-bold text-danger">Reject</button>
        </div>
      )}

      {pending && !isAdmin && (
        <div className="mt-3 flex gap-2 rounded border border-warn-outline bg-warn-container p-2.5 text-xs leading-relaxed text-on-warn-container">
          <Clock size={13} className="mt-0.5 flex-none" />
          <span>Only you can see this until an admin approves it.</span>
        </div>
      )}

      {canManage && (
        <div className="mt-3 space-y-2 border-t border-outline-variant pt-2.5">
          <div className="flex flex-wrap gap-1.5">
            {AUDIT_STATUS_ORDER.map(s => (
              <button key={s} onClick={() => onSetStatus(audit, s)}
                className={"rounded-full border px-2.5 py-1 text-[11px] font-bold " + (audit.status === s ? "border-nhs-blue bg-nhs-tint text-on-nhs-tint" : "border-outline-variant bg-surface text-clinical-gray")}>
                {AUDIT_STATUS[s].label}
              </button>
            ))}
          </div>
          <div className="flex items-center justify-between gap-2">
            <button onClick={onEdit} className="flex items-center gap-1 text-xs font-bold" style={{ color: NHS }}><Pencil size={12} /> Edit</button>
            <ConfirmBtn icon={Trash2} confirmLabel="Delete?" onConfirm={() => onDelete(audit)} />
          </div>
        </div>
      )}
    </Card>
  );
}

function AuditsTab({ audits, meta, me, directory, isAdmin, onBack, onCreate, onUpdate, onSetStatus, onApprove, onDelete, onSaveMeta, onUploadFile, onOpenFile }) {
  const [adding, setAdding] = useState(false);
  const [editing, setEditing] = useState(null);
  const [meetingOpen, setMeetingOpen] = useState(false);
  const [filter, setFilter] = useState("all");

  const live = audits.filter(a => a.approved);
  const waiting = audits.filter(a => !a.approved && (isAdmin || a.byUn === me.username));
  const shown = filter === "all" ? live : live.filter(a => a.status === filter);
  const agenda = meta.agenda || null;
  const cardProps = { me, isAdmin, onApprove, onDelete, onSetStatus };

  return (
    <div className="space-y-4">
      <div className="flex items-center gap-2">
        <button onClick={onBack} className="-ml-1 flex-none rounded p-1 text-clinical-gray"><ChevronLeft size={22} /></button>
        <div>
          <div className="text-headline-lg-mobile text-on-surface">Audits</div>
          <div className="text-xs text-clinical-gray">Departmental audit programmes, meetings and agenda</div>
        </div>
      </div>

      {/* meetings */}
      <Card>
        <div className="mb-2.5 flex items-start justify-between gap-2">
          <div className="font-mono text-label-caps uppercase text-clinical-gray">Next audit & M&M meeting</div>
          {isAdmin && (
            <button onClick={() => setMeetingOpen(true)} className="flex-none rounded p-1 text-clinical-gray"><Pencil size={13} /></button>
          )}
        </div>
        <div className="rounded border border-outline-variant bg-surface p-3">
          {meta.auditDate ? (
            <div>
              <div className="text-sm font-bold text-on-surface">{meetingDate(meta.auditDate)}</div>
              <div className="mt-1 flex flex-wrap gap-x-3 gap-y-1 text-xs text-on-surface-variant">
                {meta.auditTime && <span className="flex items-center gap-1"><Clock size={11} className="text-clinical-gray" /> {meta.auditTime}</span>}
                {meta.auditVenue && <span className="flex items-center gap-1"><MapPin size={11} className="text-clinical-gray" /> {meta.auditVenue}</span>}
              </div>
            </div>
          ) : (
            <div className="text-sm text-clinical-gray">{isAdmin ? "Not set — tap the pencil to add the date, time and venue" : "To be confirmed"}</div>
          )}
        </div>
      </Card>

      {/* joining + agenda */}
      <Card>
        <div className="mb-2.5 font-mono text-label-caps uppercase text-clinical-gray">Joining & agenda</div>
        {meta.teamsLink ? (
          <a href={meta.teamsLink} target="_blank" rel="noreferrer"
            className="flex items-center justify-center gap-2 rounded py-2.5 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>
            <Video size={16} /> Join on Teams
          </a>
        ) : (
          <div className="flex items-center gap-2 rounded border border-outline-variant bg-surface px-3 py-2.5 text-sm text-clinical-gray">
            <Video size={15} className="flex-none text-outline" />
            Teams link — {isAdmin ? "add it in the meeting details above" : "added by an admin when available"}
          </div>
        )}

        <div className="mt-2">
          {agenda ? (
            <div className="flex items-center gap-2 rounded border border-outline-variant bg-surface px-3 py-2.5">
              <FileText size={14} className="flex-none text-nhs-blue" />
              {agenda.fileId
                ? <button onClick={() => onOpenFile(agenda.fileId)} className="min-w-0 flex-1 truncate text-left text-sm font-semibold text-nhs-blue underline decoration-1 underline-offset-2">{agenda.label}</button>
                : <a href={agenda.url} target="_blank" rel="noreferrer" className="min-w-0 flex-1 truncate text-sm font-semibold text-nhs-blue underline decoration-1 underline-offset-2">{agenda.label}</a>}
              {isAdmin && <button onClick={() => onSaveMeta({ agenda: null })} className="flex-none text-clinical-gray"><X size={14} /></button>}
            </div>
          ) : (
            <div className="flex items-center gap-2 rounded border border-outline-variant bg-surface px-3 py-2.5 text-sm text-clinical-gray">
              <FileText size={14} className="flex-none text-outline" />
              Meeting agenda — {isAdmin ? "upload the PDF when it's ready" : "uploaded by an admin when available"}
            </div>
          )}
          {isAdmin && !agenda && (
            <div className="mt-2"><FileAdder onUploadFile={onUploadFile} onAdd={(m) => onSaveMeta({ agenda: m })} /></div>
          )}
        </div>
      </Card>

      {/* programmes */}
      {waiting.length > 0 && (
        <div className="space-y-2">
          <div className="font-mono text-label-caps uppercase text-clinical-gray">
            {isAdmin ? "Waiting for approval (" + waiting.length + ")" : "Yours, waiting for approval"}
          </div>
          {waiting.map(a => (
            <AuditCard key={a.id} audit={a} pending {...cardProps} onEdit={() => setEditing(a)} />
          ))}
        </div>
      )}

      {adding || editing ? (
        <AuditForm
          key={editing ? editing.id : "new"}
          initial={editing} me={me} directory={directory || []}
          onCancel={() => { setAdding(false); setEditing(null); }}
          onSave={async (data) => {
            if (editing) await onUpdate(editing, data); else await onCreate(data);
            setAdding(false); setEditing(null);
          }}
        />
      ) : (
        <button onClick={() => setAdding(true)}
          className="flex w-full items-center justify-center gap-1.5 rounded py-3 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>
          <Plus size={16} /> Add an audit programme
        </button>
      )}

      <div>
        <div className="mb-2 flex flex-wrap gap-1.5">
          {[["all", "All"]].concat(AUDIT_STATUS_ORDER.map(s => [s, AUDIT_STATUS[s].label])).map(([v, l]) => (
            <button key={v} onClick={() => setFilter(v)}
              className={"rounded-full border px-2.5 py-1 text-[11px] font-bold " + (filter === v ? "border-nhs-blue bg-nhs-tint text-on-nhs-tint" : "border-outline-variant bg-surface-container text-clinical-gray")}>
              {l}
            </button>
          ))}
        </div>
        <div className="space-y-2">
          {shown.length === 0
            ? <Card className="text-sm text-clinical-gray">
                {live.length === 0
                  ? "No audit programmes yet. Anyone can add one — an admin approves it before the department sees it."
                  : "Nothing with that status."}
              </Card>
            : shown.map(a => <AuditCard key={a.id} audit={a} {...cardProps} onEdit={() => setEditing(a)} />)}
        </div>
      </div>

      {meetingOpen && (
        <MeetingEditor meta={meta} onClose={() => setMeetingOpen(false)}
          onSave={(data) => { onSaveMeta(data); setMeetingOpen(false); }} />
      )}
    </div>
  );
}

/* ================= Teaching ================= */
function MaterialRow({ material, index, isAdmin, onOpenFile, onRemove }) {
  const isFile = !!material.fileId;
  return (
    <div className="flex items-center gap-2 rounded border border-outline-variant bg-surface px-2.5 py-1.5">
      {isFile ? <FileText size={13} className="flex-none text-nhs-blue" /> : <Link2 size={13} className="flex-none text-nhs-blue" />}
      {isFile
        ? <button onClick={() => onOpenFile(material.fileId)} className="min-w-0 flex-1 truncate text-left text-xs font-semibold text-nhs-blue underline decoration-1 underline-offset-2">{material.label}</button>
        : <a href={material.url} target="_blank" rel="noreferrer" className="min-w-0 flex-1 truncate text-xs font-semibold text-nhs-blue underline decoration-1 underline-offset-2">{material.label || material.url}</a>}
      {isAdmin && <button onClick={() => onRemove(index)} className="flex-none text-clinical-gray"><X size={13} /></button>}
    </div>
  );
}

function TeachingSessionRow({ session, isAdmin, me, onSaveLink, onDelete, onToggleAttendance, onAddMaterial, onRemoveMaterial, onUploadFile, onOpenFile, directory }) {
  const [editing, setEditing] = useState(false);
  const [link, setLink] = useState(session.teamsLink || "");
  const [addLinkOpen, setAddLinkOpen] = useState(false);
  const [mLabel, setMLabel] = useState("");
  const [mUrl, setMUrl] = useState("");
  const [busyFile, setBusyFile] = useState(false);
  const [showWho, setShowWho] = useState(false);
  const fileRef = useRef(null);
  const dateObj = session.dateIso ? new Date(session.dateIso) : null;
  const isPast = dateObj && dateObj < new Date(new Date().setHours(0, 0, 0, 0));
  const materials = Array.isArray(session.materials) ? session.materials : [];
  const attendance = Array.isArray(session.attendance) ? session.attendance : [];
  const iAttended = attendance.includes(me.username);
  const nameFor = (un) => {
    const hit = directory.find(d => d.username === un);
    return hit ? hit.name : "@" + un;
  };
  const pickFile = () => fileRef.current && fileRef.current.click();
  const onFile = async (e) => {
    const f = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!f) return;
    setBusyFile(true);
    await onUploadFile(session, f);
    setBusyFile(false);
  };

  return (
    <Card className={isPast ? "opacity-80" : ""}>
      <div className="flex items-start justify-between gap-3">
        <div className="min-w-0 flex-1">
          <div className="text-sm font-bold text-on-surface">{session.topic}</div>
          <div className="mt-0.5 font-mono text-label-caps uppercase text-clinical-gray">
            {dateObj
              ? dateObj.toLocaleDateString("en-GB", { weekday: "short", day: "2-digit", month: "short" })
              : session.dateText}
            {session.speaker ? " · " + session.speaker : ""}
          </div>
        </div>
        {session.teamsLink ? (
          <a href={session.teamsLink} target="_blank" rel="noreferrer"
            className="flex flex-none flex-col items-center gap-1 rounded p-2" style={{ backgroundColor: NHS_TINT }}>
            <Video size={18} style={{ color: NHS }} />
            <span className="text-[10px] font-bold" style={{ color: NHS }}>Join</span>
          </a>
        ) : isAdmin ? (
          <button onClick={() => setEditing(true)} className="flex flex-none flex-col items-center gap-1 rounded bg-surface-muted p-2">
            <Video size={18} className="text-clinical-gray" />
            <span className="text-[10px] font-bold text-clinical-gray">Add link</span>
          </button>
        ) : (
          <div className="flex flex-none flex-col items-center gap-1 rounded bg-surface-muted p-2">
            <Video size={18} className="text-outline" />
            <span className="text-[10px] font-bold text-clinical-gray">TBC</span>
          </div>
        )}
      </div>

      {/* pre-teaching reading */}
      <div className="mt-3 border-t border-outline-variant pt-3">
        <div className="mb-1.5 flex items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 font-mono text-label-caps uppercase text-clinical-gray">
            <Paperclip size={12} /> Pre-reading{materials.length ? " (" + materials.length + ")" : ""}
          </div>
          {isAdmin && (
            <div className="flex flex-none items-center gap-1.5">
              <input ref={fileRef} type="file" onChange={onFile} className="hidden" />
              <button onClick={pickFile} disabled={busyFile} className="flex items-center gap-1 rounded border border-outline px-2 py-1 text-[11px] font-bold text-on-surface-variant disabled:opacity-60">
                {busyFile ? <Loader2 size={12} className="animate-spin" /> : <Upload size={12} />} File
              </button>
              <button onClick={() => setAddLinkOpen(o => !o)} className="flex items-center gap-1 rounded border border-nhs-blue px-2 py-1 text-[11px] font-bold text-nhs-blue">
                <Link2 size={12} /> Link
              </button>
            </div>
          )}
        </div>
        {materials.length === 0 && !addLinkOpen && (
          <div className="text-xs text-clinical-gray">{isAdmin ? "Nothing set yet — add a file (up to ~700 KB) or a link." : "None set for this topic yet."}</div>
        )}
        {materials.length > 0 && (
          <div className="flex flex-col gap-1.5">
            {materials.map((m, i) => (
              <MaterialRow key={i} material={m} index={i} isAdmin={isAdmin}
                onOpenFile={onOpenFile} onRemove={(idx) => onRemoveMaterial(session, idx)} />
            ))}
          </div>
        )}
        {isAdmin && addLinkOpen && (
          <div className="mt-2 flex flex-col gap-1.5">
            <input className={inputCls} placeholder="What it is (e.g. NICE head injury guideline)" value={mLabel} onChange={e => setMLabel(e.target.value)} />
            <div className="flex gap-1.5">
              <input className={inputCls} placeholder="https://…" value={mUrl} onChange={e => setMUrl(e.target.value)} />
              <button
                onClick={() => { if (!mUrl.trim()) return; onAddMaterial(session, { label: mLabel.trim() || mUrl.trim(), url: mUrl.trim() }); setMLabel(""); setMUrl(""); setAddLinkOpen(false); }}
                className="flex-none rounded px-3 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>Add</button>
            </div>
          </div>
        )}
      </div>

      {/* attendance */}
      <div className="mt-3 flex items-center justify-between gap-2 border-t border-outline-variant pt-3">
        <button onClick={() => setShowWho(w => !w)} className="flex items-center gap-1.5 font-mono text-label-caps uppercase text-clinical-gray">
          <UserCheck size={12} /> {attendance.length} attended
        </button>
        <button onClick={() => onToggleAttendance(session)}
          className={"flex flex-none items-center gap-1.5 rounded px-2.5 py-1.5 text-label-status " + (iAttended ? "text-white" : "border border-nhs-blue text-nhs-blue")}
          style={iAttended ? { backgroundColor: NHS } : {}}>
          <Check size={13} /> {iAttended ? "You attended" : "I attended"}
        </button>
      </div>
      {showWho && (
        <div className="mt-2 flex flex-wrap gap-1.5">
          {attendance.length === 0 && <span className="text-xs text-clinical-gray">Nobody has marked this yet.</span>}
          {attendance.map(un => (
            <span key={un} className="rounded-full bg-nhs-tint px-2 py-0.5 text-xs font-semibold text-on-nhs-tint">{nameFor(un)}</span>
          ))}
        </div>
      )}

      {isAdmin && (
        editing ? (
          <div className="mt-3 flex gap-1.5 border-t border-outline-variant pt-3">
            <input className={inputCls} placeholder="Teams link" value={link} onChange={e => setLink(e.target.value)} autoFocus />
            <button onClick={() => { onSaveLink(session.id, link); setEditing(false); }} className="flex-none rounded px-3 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>Save</button>
          </div>
        ) : (
          <div className="mt-2 flex justify-end gap-2 border-t border-outline-variant pt-2">
            {session.teamsLink && <button onClick={() => setEditing(true)} className="text-xs font-bold text-clinical-gray">Edit link</button>}
            <ConfirmBtn label="Remove" confirmLabel="Remove session?" onConfirm={() => onDelete(session.id)} />
          </div>
        )
      )}
    </Card>
  );
}

function AttendanceSummary({ sessions, me, directory, isAdmin }) {
  const [open, setOpen] = useState(false);
  const today = new Date(new Date().setHours(0, 0, 0, 0));
  const held = sessions.filter(s => s.dateIso && new Date(s.dateIso) < today);
  const mine = held.filter(s => (s.attendance || []).includes(me.username)).length;
  const pct = held.length ? Math.round((mine / held.length) * 100) : 0;
  const perPerson = directory
    .map(d => ({
      username: d.username,
      name: d.name,
      count: held.filter(s => (s.attendance || []).includes(d.username)).length
    }))
    .sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));

  return (
    <Card className="border-l-4 border-l-nhs-blue">
      <div className="font-mono text-label-caps uppercase text-clinical-gray">Your teaching record</div>
      <div className="mt-1 flex items-end justify-between gap-3">
        <div className="text-headline-lg-mobile text-on-surface">{mine} of {held.length}</div>
        <div className="pb-1 text-sm font-bold text-nhs-blue">{pct}%</div>
      </div>
      <div className="mt-2 h-1.5 w-full overflow-hidden rounded-full bg-surface-muted">
        <div className="h-full rounded-full" style={{ width: pct + "%", backgroundColor: NHS }}></div>
      </div>
      <div className="mt-2 text-xs text-clinical-gray">
        Sessions you've marked as attended, out of those already held. Mark each one on the session below.
      </div>
      {isAdmin && (
        <>
          <button onClick={() => setOpen(o => !o)} className="mt-3 flex w-full items-center justify-between border-t border-outline-variant pt-3 text-xs font-bold text-nhs-blue">
            Attendance by person
            <ChevronDown size={16} className={"transition-transform " + (open ? "rotate-180" : "")} />
          </button>
          {open && (
            <div className="mt-2 flex flex-col gap-1">
              {perPerson.length === 0 && <div className="text-xs text-clinical-gray">No team members yet.</div>}
              {perPerson.map(p => (
                <div key={p.username} className="flex items-center justify-between gap-3 text-sm">
                  <span className="min-w-0 truncate text-on-surface-variant">{p.name}</span>
                  <span className="flex-none font-mono text-label-caps text-on-surface">{p.count}/{held.length}</span>
                </div>
              ))}
            </div>
          )}
        </>
      )}
    </Card>
  );
}

function TeachingTab({ sessions, isAdmin, me, directory, onUpload, onSaveLink, onDelete, onToggleAttendance, onAddMaterial, onRemoveMaterial, onUploadFile, onOpenFile, onBack }) {
  const [busy, setBusy] = useState(false);
  const fileRef = useRef(null);
  const pick = () => fileRef.current && fileRef.current.click();
  const onFile = async (e) => {
    const f = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!f) return;
    setBusy(true);
    await onUpload(f);
    setBusy(false);
  };

  const sorted = [...sessions].sort((a, b) => {
    if (!a.dateIso) return 1;
    if (!b.dateIso) return -1;
    return new Date(a.dateIso) - new Date(b.dateIso);
  });
  const today = new Date(new Date().setHours(0, 0, 0, 0));
  const upcoming = sorted.filter(s => !s.dateIso || new Date(s.dateIso) >= today);
  const past = sorted.filter(s => s.dateIso && new Date(s.dateIso) < today);
  const rowProps = {
    isAdmin, me, directory, onSaveLink, onDelete, onToggleAttendance,
    onAddMaterial, onRemoveMaterial, onUploadFile, onOpenFile
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center gap-2">
        <button onClick={onBack} className="-ml-1 flex-none rounded p-1 text-clinical-gray"><ChevronLeft size={22} /></button>
        <div>
          <div className="text-headline-lg-mobile text-on-surface">DCT Teaching</div>
          <div className="text-xs text-clinical-gray">{upcoming.length} upcoming session{upcoming.length === 1 ? "" : "s"}</div>
        </div>
      </div>

      {sessions.length > 0 && <AttendanceSummary sessions={sessions} me={me} directory={directory} isAdmin={isAdmin} />}

      {isAdmin && (
        <Card>
          <div className="mb-2 text-sm font-bold text-on-surface">Upload the term's sheet</div>
          <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={onFile} className="hidden" />
          <button onClick={pick} disabled={busy} className="flex w-full items-center justify-center gap-2 rounded border-2 border-dashed border-outline py-3 text-sm font-bold text-on-surface-variant disabled:opacity-60">
            {busy ? <Loader2 size={16} className="animate-spin" /> : <Upload size={16} />}
            {busy ? "Reading the sheet…" : "Choose the Excel / CSV file"}
          </button>
          <p className="mt-1.5 text-xs text-clinical-gray">Needs columns headed Topic, Date, and (optionally) Speaker — any order.</p>
        </Card>
      )}

      {sessions.length === 0 && (
        <Card className="text-sm text-clinical-gray">
          {isAdmin ? "No sessions yet — upload the term's sheet above." : "No sessions listed yet — check back soon."}
        </Card>
      )}

      <div className="space-y-2">
        {upcoming.map(s => <TeachingSessionRow key={s.id} session={s} {...rowProps} />)}
      </div>

      {past.length > 0 && (
        <div>
          <div className="mb-2 font-mono text-label-caps uppercase text-clinical-gray">Past sessions</div>
          <div className="space-y-2">
            {past.slice().reverse().map(s => <TeachingSessionRow key={s.id} session={s} {...rowProps} />)}
          </div>
        </div>
      )}
    </div>
  );
}

/* ================= editor modal ================= */
async function compressImageFile(file, maxDim = 900, quality = 0.62) {
  const bitmap = await createImageBitmap(file);
  let { width, height } = bitmap;
  if (width > maxDim || height > maxDim) {
    if (width > height) { height = Math.round(height * (maxDim / width)); width = maxDim; }
    else { width = Math.round(width * (maxDim / height)); height = maxDim; }
  }
  const canvas = document.createElement("canvas");
  canvas.width = width; canvas.height = height;
  canvas.getContext("2d").drawImage(bitmap, 0, 0, width, height);
  return canvas.toDataURL("image/jpeg", quality);
}

function EditorModal({ kind, item, onSave, onClose, toast }) {
  const [title, setTitle] = useState(item ? item.title : "");
  const [body, setBody] = useState(item ? item.body : "");
  const [cat, setCat] = useState(item && item.cat ? item.cat : GUIDE_CATS[0]);
  const [pinned, setPinned] = useState(item ? !!item.pinned : false);
  const [photo, setPhoto] = useState(item && item.photo ? item.photo : null);
  const [links, setLinks] = useState(item && item.links ? item.links : []);
  const [busyPhoto, setBusyPhoto] = useState(false);
  const isNotice = kind === "notice";
  const fileRef = useRef(null);

  const pickPhoto = () => fileRef.current && fileRef.current.click();
  const onPhotoChosen = async (e) => {
    const f = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!f) return;
    setBusyPhoto(true);
    try {
      const dataUrl = await compressImageFile(f);
      if (dataUrl.length > 700000) {
        toast && toast("That photo's still large after compressing — try a simpler image");
      } else {
        setPhoto(dataUrl);
      }
    } catch (e) {
      toast && toast("Couldn't read that photo");
    }
    setBusyPhoto(false);
  };

  const addLink = () => setLinks(ls => [...ls, { label: "", url: "" }]);
  const updateLink = (i, field, val) => setLinks(ls => ls.map((l, j) => j === i ? { ...l, [field]: val } : l));
  const removeLink = (i) => setLinks(ls => ls.filter((_, j) => j !== i));

  return (
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black/40 backdrop-blur-sm sm:items-center">
      <div className="max-h-[90vh] w-full max-w-md overflow-y-auto rounded-t-lg bg-surface-container p-5 sm:rounded-lg">
        <div className="mb-3 flex items-center justify-between">
          <div className="text-base font-bold text-on-surface">
            {item ? "Edit " : "New "}{isNotice ? "notice" : "update"}
          </div>
          <button onClick={onClose} className="rounded p-1 text-clinical-gray"><X size={20} /></button>
        </div>
        <div className="space-y-3">
          {!isNotice && (
            <select className={inputCls} value={cat} onChange={e => setCat(e.target.value)}>
              {GUIDE_CATS.map(c => <option key={c}>{c}</option>)}
            </select>
          )}
          <input className={inputCls} placeholder="Title" value={title} onChange={e => setTitle(e.target.value)} />
          <textarea
            className={inputCls + " min-h-40"} rows={8}
            placeholder={isNotice ? "The notice (optional detail)…" : "Write or paste the full text here…"}
            value={body} onChange={e => setBody(e.target.value)}
          />

          {!isNotice && (
            <>
              <div>
                <input ref={fileRef} type="file" accept="image/*" onChange={onPhotoChosen} className="hidden" />
                {photo ? (
                  <div className="relative">
                    <img src={photo} alt="" className="max-h-48 w-full rounded border border-outline-variant object-contain" />
                    <button onClick={() => setPhoto(null)} className="absolute right-2 top-2 rounded-full bg-inverse-surface/70 p-1.5 text-white"><X size={14} /></button>
                  </div>
                ) : (
                  <button onClick={pickPhoto} disabled={busyPhoto}
                    className="flex w-full items-center justify-center gap-2 rounded border-2 border-dashed border-outline py-3 text-sm font-bold text-on-surface-variant disabled:opacity-60">
                    {busyPhoto ? <Loader2 size={16} className="animate-spin" /> : <Camera size={16} />}
                    {busyPhoto ? "Compressing…" : "Add a photo"}
                  </button>
                )}
                <p className="mt-1 text-xs text-clinical-gray">Photos are resized to keep things fast — fine for reference shots, not diagnostic-quality images.</p>
              </div>

              <div>
                <div className="mb-1.5 flex items-center justify-between">
                  <div className="text-xs font-bold text-clinical-gray">Links (Trust policies, PDFs on SharePoint, anywhere else)</div>
                  <button onClick={addLink} className="flex items-center gap-1 text-xs font-bold" style={{ color: NHS }}><Plus size={13} /> Add</button>
                </div>
                <div className="space-y-2">
                  {links.map((l, i) => (
                    <div key={i} className="flex gap-1.5">
                      <input className={inputCls} placeholder="Label (e.g. Sepsis policy PDF)" value={l.label} onChange={e => updateLink(i, "label", e.target.value)} />
                      <input className={inputCls} placeholder="https://…" value={l.url} onChange={e => updateLink(i, "url", e.target.value)} />
                      <button onClick={() => removeLink(i)} className="flex-none rounded px-2 text-clinical-gray"><X size={16} /></button>
                    </div>
                  ))}
                </div>
              </div>
            </>
          )}

          {isNotice && (
            <button onClick={() => setPinned(p => !p)} className="flex items-center gap-2 text-sm font-semibold text-on-surface-variant">
              <span className={"flex h-5 w-5 items-center justify-center rounded-md border " + (pinned ? "text-white border-transparent" : "border-outline bg-surface-container")}
                style={pinned ? { backgroundColor: NHS } : {}}>
                {pinned && <Check size={14} />}
              </span>
              Pin to the top of the board
            </button>
          )}
          <button
            onClick={() => onSave(isNotice ? { title, body, pinned } : { title, body, cat, photo: photo || null, links: links.filter(l => l.url.trim()) })}
            className={btnPrimary} style={{ backgroundColor: NHS }}>
            {item ? "Save changes" : (isNotice ? "Post notice" : "Add to Updates")}
          </button>
        </div>
      </div>
    </div>
  );
}
