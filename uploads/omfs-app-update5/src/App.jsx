import React, { useState, useEffect, useRef } from "react";
import {
  Home, BookOpen, ClipboardList, MessagesSquare, CalendarDays, ShieldCheck,
  LogOut, Search, ChevronDown, ChevronLeft, Plus, Trash2, Pencil, Pin, Send, Upload,
  Check, X, AlertTriangle, Siren, Loader2, Eye, EyeOff, RefreshCw, Users, Info,
  Link2, GraduationCap, ClipboardCheck, Video, Settings2, Stethoscope, Bell,
  BellOff, Image as ImageIcon, Camera
} from "lucide-react";
import * as XLSX from "xlsx";
import {
  doc, getDoc, setDoc, updateDoc, deleteDoc, addDoc, getDocs,
  collection, onSnapshot, query, orderBy, limit
} from "firebase/firestore";
import { db, authReady, isConfigured } from "./firebase.js";

/* ================= NHS-style palette ================= */
const NHS = "#005EB8";        // NHS blue
const NHS_DARK = "#003d78";
const NHS_TINT = "#E8F1FA";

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
const GUIDE_CATS = ["Guideline", "SOP", "Protocol", "Reminder", "Teaching", "Other"];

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

/* ================= small shared components ================= */
function Card({ children, className }) {
  return <div className={"rounded-2xl border border-gray-200 bg-white p-4 shadow-sm " + (className || "")}>{children}</div>;
}
function KV({ rows }) {
  return (
    <div className="divide-y divide-gray-100">
      {rows.map((r, i) => {
        const href = linkFor(r[1]);
        const blank = !r[1] || !String(r[1]).trim();
        return (
          <div key={i} className="flex items-start justify-between gap-3 py-2">
            <div className="text-sm text-gray-600">{r[0]}</div>
            {blank
              ? <div className="text-right text-sm font-semibold text-gray-400">to be added</div>
              : href
                ? <a href={href} className="max-w-full break-all text-right text-sm font-semibold underline decoration-2 underline-offset-2" style={{ color: NHS }}>{r[1]}</a>
                : <div className="text-right text-sm font-semibold text-gray-900">{r[1]}</div>}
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
        if (b.t === "p") return <p key={i} className="text-sm leading-relaxed text-gray-700">{b.x}</p>;
        if (b.t === "h") return <div key={i} className="pt-1 text-xs font-bold uppercase tracking-wider text-gray-500">{b.x}</div>;
        if (b.t === "ul") return (
          <ul key={i} className="space-y-1.5">
            {b.x.map((li, j) => (
              <li key={j} className="flex gap-2 text-sm leading-relaxed text-gray-700">
                <span className="mt-2 h-1.5 w-1.5 flex-none rounded-full" style={{ backgroundColor: NHS }}></span>
                <span>{li}</span>
              </li>
            ))}
          </ul>
        );
        if (b.t === "ol") return (
          <ol key={i} className="space-y-2">
            {b.x.map((li, j) => (
              <li key={j} className="flex gap-2.5 text-sm leading-relaxed text-gray-700">
                <span className="flex-none font-mono text-xs font-bold leading-5" style={{ color: NHS }}>{j + 1}</span>
                <span>{li}</span>
              </li>
            ))}
          </ol>
        );
        if (b.t === "warn") return (
          <div key={i} className="flex gap-2 rounded-xl border border-amber-200 bg-amber-50 p-3 text-sm leading-relaxed text-amber-900">
            <AlertTriangle size={16} className="mt-0.5 flex-none" /><span>{b.x}</span>
          </div>
        );
        if (b.t === "red") return (
          <div key={i} className="flex gap-2 rounded-xl border border-red-200 bg-red-50 p-3 text-sm font-medium leading-relaxed text-red-800">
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
      className={(armed ? "bg-red-600 text-white " : "text-red-600 ") + "flex items-center gap-1 rounded-lg px-2 py-1 text-xs font-semibold transition-colors " + (className || "")}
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
        className="w-full rounded-xl border border-gray-300 bg-white px-3 py-2.5 pr-10 text-sm outline-none focus:border-blue-600"
      />
      <button onClick={() => setShow(s => !s)} className="absolute right-2 top-2.5 text-gray-400">
        {show ? <EyeOff size={18} /> : <Eye size={18} />}
      </button>
    </div>
  );
}
const inputCls = "w-full rounded-xl border border-gray-300 bg-white px-3 py-2.5 text-sm outline-none focus:border-blue-600";
const btnPrimary = "w-full rounded-xl py-2.5 text-sm font-bold text-white disabled:opacity-60";

/* ================= main app ================= */
/* ================= main app ================= */
export default function OMFSApp() {
  const [phase, setPhase] = useState("loading"); // loading | notconfigured | authfailed | setup | auth | in
  const [me, setMe] = useState(null);
  const [tab, setTab] = useState("home");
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
  const [teaching, setTeaching] = useState([]);
  const [notifPermission, setNotifPermission] = useState(
    typeof Notification !== "undefined" ? Notification.permission : "unsupported"
  );
  const [teachingOpen, setTeachingOpen] = useState(false);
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
    // lightweight directory (name + username only, used for @mentions) — everyone can see who's in the team
    const unsubD = onSnapshot(
      collection(db, "users"),
      (snap) => setDirectory(snap.docs.map(d => ({ username: d.id, name: d.data().name }))),
      (err) => console.error("directory listener:", err)
    );
    return () => { unsubN(); unsubG(); unsubQ(); unsubD(); unsubE(); };
  }, [phase]);

  /* ---------- chat listener (only while Chat tab is open) ---------- */
  useEffect(() => {
    if (phase !== "in" || tab !== "chat") return;
    const unsub = onSnapshot(
      query(collection(db, "chat"), orderBy("at", "desc"), limit(200)),
      (snap) => setChat(snap.docs.map(d => ({ id: d.id, ...d.data() })).reverse()),
      (err) => console.error("chat listener:", err)
    );
    return () => unsub();
  }, [phase, tab]);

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
    if (phase !== "in" || !teachingOpen) return;
    const unsub = onSnapshot(collection(db, "teaching"), (snap) => {
      setTeaching(snap.docs.map(d => ({ id: d.id, ...d.data() })));
    }, (err) => console.error("teaching listener:", err));
    return () => unsub();
  }, [phase, teachingOpen]);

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
        row.forEach((v, c) => { if (v instanceof Date && !isNaN(v)) { map[c] = v.toISOString(); count++; } });
        if (count > bestCount) { bestCount = count; dateRowIndex = r; dateCols = map; }
      });

      await addDoc(collection(db, "rotas"), {
        label: label.trim() || ("Rota — " + new Date().toLocaleDateString("en-GB")),
        by: me.name, at: Date.now(),
        rowsJson: JSON.stringify(rows),
        dateRowIndex: bestCount > 0 ? dateRowIndex : null,
        dateColsJson: bestCount > 0 ? JSON.stringify(dateCols) : null,
        roleMapping: null
      });
      toast(bestCount > 0 ? "Rota uploaded — dates found automatically" : "Rota uploaded (couldn't spot a dates row — day view will show columns as-is)");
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
        const d = new Date(rawDate);
        if (rawDate && !isNaN(d)) iso = d.toISOString();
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
    <div className="flex min-h-screen items-center justify-center bg-gray-100">
      <div className="flex flex-col items-center gap-3">
        <Loader2 className="animate-spin" style={{ color: NHS }} size={28} />
        <div className="text-sm font-semibold text-gray-500">Opening the OMFS app…</div>
      </div>
    </div>
  );

  if (phase === "notconfigured") return (
    <div className="flex min-h-screen items-center justify-center bg-gray-100 p-6">
      <Card className="max-w-sm text-center">
        <Info className="mx-auto mb-2" style={{ color: NHS }} />
        <div className="mb-1 text-sm font-bold text-gray-900">Firebase isn't set up yet</div>
        <div className="text-sm text-gray-600">Open <code className="rounded bg-gray-100 px-1">src/firebase.js</code> and paste in your Firebase project's config (from Project settings → Your apps in the Firebase console), then redeploy.</div>
      </Card>
    </div>
  );

  if (phase === "authfailed") return (
    <div className="flex min-h-screen items-center justify-center bg-gray-100 p-6">
      <Card className="max-w-sm text-center">
        <AlertTriangle className="mx-auto mb-2 text-amber-500" />
        <div className="mb-1 text-sm font-bold text-gray-900">Couldn't connect to Firebase</div>
        <div className="text-sm text-gray-600">Two common causes: Firestore hasn't been created yet in the Firebase console, or Anonymous sign-in isn't enabled under Authentication → Sign-in method. Fix that, then reload this page.</div>
      </Card>
    </div>
  );

  if (phase === "setup") return <SetupScreen onSubmit={doSetup} />;
  if (phase === "auth") return <AuthScreen onLogin={doLogin} onRequest={doRequest} />;

  const pendingCount = pending.length;
  const tabs = [
    { id: "home", icon: Home, label: "Home" },
    { id: "handbook", icon: BookOpen, label: "Handbook" },
    { id: "guides", icon: ClipboardList, label: "Updates" },
    { id: "chat", icon: MessagesSquare, label: "Chat" },
    { id: "rota", icon: CalendarDays, label: "Rota" }
  ];

  return (
    <div className="min-h-screen bg-gray-100">
      <div className="mx-auto flex min-h-screen w-full max-w-md flex-col bg-gray-50 shadow-xl">

        {/* header */}
        <div style={{ backgroundColor: NHS }} className="px-4 pb-3 pt-4 text-white">
          <div className="flex items-center justify-between">
            <div>
              <div className="text-lg font-extrabold leading-tight tracking-tight">ELHT · OMFS</div>
              <div className="text-xs text-blue-100">On-call companion — RBH & BGH</div>
            </div>
            <div className="flex items-center gap-1">
              {notifPermission !== "unsupported" && notifPermission !== "granted" && (
                <button onClick={enableNotifications} className="rounded-xl p-2" title="Turn on chat alerts"><BellOff size={20} /></button>
              )}
              {me.isAdmin && (
                <button onClick={() => setTab("admin")} className="relative rounded-xl p-2" style={{ backgroundColor: tab === "admin" ? NHS_DARK : "transparent" }}>
                  <ShieldCheck size={20} />
                  {pendingCount > 0 && (
                    <span className="absolute -right-0.5 -top-0.5 flex h-4 w-4 items-center justify-center rounded-full bg-amber-400 text-xs font-bold text-gray-900">{pendingCount}</span>
                  )}
                </button>
              )}
              <button onClick={logout} className="rounded-xl p-2"><LogOut size={20} /></button>
            </div>
          </div>
        </div>

        {/* body */}
        <div className="flex-1 px-4 pb-6 pt-4">
          {teachingOpen ? (
            <TeachingTab
              sessions={teaching} isAdmin={me.isAdmin}
              onBack={() => setTeachingOpen(false)}
              onUpload={uploadTeaching} onSaveLink={saveTeachingLink} onDelete={deleteTeaching}
            />
          ) : (
            <>
              {tab === "home" && (
                <HomeTab
                  me={me} notices={notices} isAdmin={me.isAdmin}
                  latestRota={rotas.length ? rotas[0] : null} quickLinks={quickLinks}
                  emergencyShortcut={emergencyShortcut}
                  onAddNotice={() => setEditor({ kind: "notice", item: null })}
                  onEditNotice={(n) => setEditor({ kind: "notice", item: n })}
                  onDeleteNotice={deleteNotice}
                  onJump={(id) => { setJumpTo(id); setTab("handbook"); }}
                  onOpenTeaching={() => setTeachingOpen(true)}
                  onOpenMapping={(rota) => setMappingRota(rota)}
                  onSaveQuickLink={saveQuickLink} onDeleteQuickLink={deleteQuickLink}
                  onSaveEmergencyShortcut={saveEmergencyShortcut}
                />
              )}
              {tab === "handbook" && <HandbookTab jumpTo={jumpTo} clearJump={() => setJumpTo(null)} />}
              {tab === "guides" && (
                <GuidesTab
                  guides={guides} isAdmin={me.isAdmin}
                  onAdd={() => setEditor({ kind: "guide", item: null })}
                  onEdit={(g) => setEditor({ kind: "guide", item: g })}
                  onDelete={deleteGuide}
                />
              )}
              {tab === "chat" && <ChatTab chat={chat} me={me} directory={directory} onSend={sendChat} onDelete={deleteChatMsg} />}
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
          )}
        </div>

        {mappingRota && (
          <RoleMappingModal rota={mappingRota} onClose={() => setMappingRota(null)}
            onSave={(mapping) => { saveRoleMapping(mappingRota.id, mapping); setMappingRota(null); }} />
        )}

        {/* bottom nav */}
        {!teachingOpen && (
        <div className="sticky bottom-0 border-t border-gray-200 bg-white">
          <div className="flex">
            {tabs.map(t => {
              const active = tab === t.id;
              const Icon = t.icon;
              return (
                <button key={t.id} onClick={() => setTab(t.id)} className="flex flex-1 flex-col items-center gap-0.5 py-2.5">
                  <Icon size={20} style={{ color: active ? NHS : "#9ca3af" }} />
                  <span className="text-xs font-semibold" style={{ color: active ? NHS : "#9ca3af" }}>{t.label}</span>
                </button>
              );
            })}
          </div>
        </div>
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
          <div className="fixed bottom-20 left-1/2 z-50 -translate-x-1/2 rounded-xl bg-gray-900 px-4 py-2 text-sm font-medium text-white shadow-lg">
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
        <div className="mb-1 text-base font-extrabold text-gray-900">Create the founding admin</div>
        <p className="mb-4 text-sm text-gray-600">You're the first person here, so this account becomes the app's first admin. You can promote up to 4 more admins later.</p>
        <div className="space-y-3">
          <input className={inputCls} placeholder="Full name (e.g. Mr A Surgeon)" value={name} onChange={e => setName(e.target.value)} />
          <select className={inputCls} value={role} onChange={e => setRole(e.target.value)}>
            {ROLES.map(r => <option key={r}>{r}</option>)}
          </select>
          <input className={inputCls} placeholder="Choose a username" value={username} onChange={e => setUsername(e.target.value)} autoCapitalize="none" />
          <PasswordInput value={password} onChange={setPassword} placeholder="Choose a password (6+ characters)" />
          <p className="text-xs text-gray-500">Use a fresh password — not your NHS or Trust password.</p>
          {err && <div className="rounded-xl bg-red-50 p-2.5 text-sm text-red-700">{err}</div>}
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
          <div className="mb-4 flex rounded-xl bg-gray-100 p-1">
            {[["login", "Log in"], ["request", "Request an account"]].map(([m, l]) => (
              <button key={m} onClick={() => { setMode(m); setErr(null); }}
                className={"flex-1 rounded-lg py-2 text-sm font-bold " + (mode === m ? "bg-white text-gray-900 shadow-sm" : "text-gray-500")}>
                {l}
              </button>
            ))}
          </div>
        )}

        {mode === "login" && (
          <div className="space-y-3">
            <input className={inputCls} placeholder="Username" value={username} onChange={e => setUsername(e.target.value)} autoCapitalize="none" />
            <PasswordInput value={password} onChange={setPassword} placeholder="Password" />
            {err && <div className="rounded-xl bg-red-50 p-2.5 text-sm text-red-700">{err}</div>}
            <button onClick={login} disabled={busy} className={btnPrimary} style={{ backgroundColor: NHS }}>
              {busy ? "Checking…" : "Log in"}
            </button>
            <p className="text-xs text-gray-500">Forgotten your password? Ask an admin to remove your account, then request a new one.</p>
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
            <p className="text-xs text-gray-500">Use a fresh password — not your NHS or Trust password. An admin approves requests before you can log in.</p>
            {err && <div className="rounded-xl bg-red-50 p-2.5 text-sm text-red-700">{err}</div>}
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
            <div className="text-base font-extrabold text-gray-900">Request sent</div>
            <p className="text-sm text-gray-600">An admin will approve your account. Once approved, log in with the username and password you chose.</p>
            <button onClick={() => setMode("login")} className={btnPrimary} style={{ backgroundColor: NHS }}>Back to log in</button>
          </div>
        )}
      </Card>
      <p className="mt-4 text-center text-xs text-gray-400">Internal departmental tool · no patient-identifiable information</p>
    </AuthShell>
  );
}

function AuthShell({ children, subtitle }) {
  return (
    <div className="min-h-screen bg-gray-100">
      <div className="mx-auto flex min-h-screen w-full max-w-md flex-col bg-gray-50">
        <div style={{ backgroundColor: NHS }} className="px-6 pb-10 pt-12 text-white">
          <div className="text-2xl font-extrabold tracking-tight">ELHT · OMFS</div>
          <div className="mt-1 text-sm text-blue-100">{subtitle}</div>
        </div>
        <div className="-mt-5 flex-1 px-4 pb-8">{children}</div>
      </div>
    </div>
  );
}

/* ================= Home ================= */
const QUICK_LINK_ICONS = { ClipboardCheck, GraduationCap, Link2, BookOpen, CalendarDays, MessagesSquare, Bell };
function iconFor(name) { return QUICK_LINK_ICONS[name] || Link2; }

function OnCallBox({ rota, isAdmin, onOpenMapping }) {
  if (!rota) {
    return isAdmin ? (
      <Card className="border-dashed text-sm text-gray-500">Upload this week's rota to show today's on-call team here.</Card>
    ) : null;
  }
  if (!rota.roleMapping) {
    return isAdmin ? (
      <button onClick={onOpenMapping} className="flex w-full items-center gap-3 rounded-2xl border-2 border-dashed border-gray-300 p-3 text-left">
        <Settings2 className="flex-none text-gray-400" size={20} />
        <div>
          <div className="text-sm font-bold text-gray-700">Set up the on-call box</div>
          <div className="text-xs text-gray-500">One-time — tell it which rows are which role</div>
        </div>
      </button>
    ) : null;
  }
  const onCall = getOnCallToday(rota);
  if (!onCall) {
    return isAdmin ? (
      <Card className="text-sm text-gray-500">This rota doesn't cover today's date — upload the current week to populate this box.</Card>
    ) : null;
  }
  return (
    <Card className="border-l-4" style={{ borderLeftColor: NHS }}>
      <div className="flex items-center justify-between">
        <div className="flex items-center gap-2 text-xs font-bold uppercase tracking-wider text-gray-500">
          <Stethoscope size={14} /> Today's on-call team
        </div>
        {isAdmin && <button onClick={onOpenMapping} className="text-gray-400"><Settings2 size={16} /></button>}
      </div>
      <div className="mt-2 space-y-3">
        <div className="flex justify-between text-sm"><span className="text-gray-500">Consultant</span><span className="font-bold text-gray-900">{onCall.consultant}</span></div>

        <div>
          <div className="mb-1 text-xs font-bold text-gray-400">1st on-call (DCT/JCF/SHO)</div>
          <div className="flex justify-between text-sm"><span className="text-gray-500">Day (08:00–17:00)</span><span className="font-bold text-gray-900">{onCall.firstCallDay}</span></div>
          {onCall.firstCallEvening !== null && (
            <div className="flex justify-between text-sm"><span className="text-gray-500">Evening (17:00–22:00)</span><span className="font-bold text-gray-900">{onCall.firstCallEvening}</span></div>
          )}
        </div>

        <div>
          <div className="mb-1 text-xs font-bold text-gray-400">2nd on-call (Middle grade)</div>
          <div className="flex justify-between text-sm"><span className="text-gray-500">Day (08:00–17:00)</span><span className="font-bold text-gray-900">{onCall.secondCallDay}</span></div>
          {onCall.secondCallNight !== null && (
            <div className="flex justify-between text-sm"><span className="text-gray-500">Night (17:00–08:00)</span><span className="font-bold text-gray-900">{onCall.secondCallNight}</span></div>
          )}
        </div>
      </div>
    </Card>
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
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black bg-opacity-40 sm:items-center">
      <div className="max-h-[90vh] w-full max-w-md overflow-y-auto rounded-t-3xl bg-white p-5 sm:rounded-3xl">
        <div className="mb-1 flex items-center justify-between">
          <div className="text-base font-extrabold text-gray-900">On-call roles for "{rota.label}"</div>
          <button onClick={onClose} className="rounded-lg p-1 text-gray-400"><X size={20} /></button>
        </div>
        <p className="mb-3 text-sm text-gray-600">Pick which row in this rota is which — a one-off, and it'll read today's names automatically from now on.</p>
        <div className="space-y-3">
          {requiredFields.map(([label, val, setter], i) => (
            <div key={"req" + i}>
              <div className="mb-1 text-xs font-bold text-gray-500">{label}</div>
              <select className={inputCls} value={val} onChange={e => setter(Number(e.target.value))}>
                <option value="" disabled>Choose a row…</option>
                {options.map(o => <option key={o.i} value={o.i}>{o.label}</option>)}
              </select>
            </div>
          ))}
          <div className="border-t border-gray-100 pt-3">
            <div className="mb-2 text-xs font-bold uppercase tracking-wider text-gray-400">Optional — only if your rota splits these separately</div>
            <div className="space-y-3">
              {optionalFields.map(([label, val, setter], i) => (
                <div key={"opt" + i}>
                  <div className="mb-1 text-xs font-bold text-gray-500">{label}</div>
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

function QuickLinksGrid({ quickLinks, isAdmin, onOpenTeaching, onAdd, onEdit }) {
  const slotCount = Math.max(4, quickLinks.length);
  const slots = [...quickLinks, ...Array(slotCount - quickLinks.length).fill(null)].slice(0, Math.max(4, quickLinks.length));
  return (
    <div>
      <div className="mb-2 flex items-center justify-between">
        <div className="text-xs font-bold uppercase tracking-wider text-gray-500">Quick links</div>
        {isAdmin && (
          <button onClick={onAdd} className="flex items-center gap-1 rounded-lg px-2 py-1 text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>
            <Plus size={14} /> Add
          </button>
        )}
      </div>
      <div className="grid grid-cols-4 gap-2">
        {slots.map((q, i) => {
          if (!q) return (
            <div key={"empty" + i} className={"flex aspect-square flex-col items-center justify-center rounded-2xl border-2 border-dashed border-gray-200 " + (isAdmin ? "" : "opacity-0")}>
              {isAdmin && <Plus size={18} className="text-gray-300" />}
            </div>
          );
          const Icon = iconFor(q.icon);
          const action = q.type === "teaching" ? onOpenTeaching : undefined;
          const href = q.type === "external" ? q.url : undefined;
          const Wrapper = href ? "a" : "button";
          return (
            <div key={q.id} className="group relative">
              <Wrapper {...(href ? { href, target: "_blank", rel: "noreferrer" } : { onClick: action })}
                className="flex aspect-square w-full flex-col items-center justify-center gap-1.5 rounded-2xl p-2 text-center" style={{ backgroundColor: NHS_TINT }}>
                <Icon size={22} style={{ color: NHS }} />
                <span className="text-[11px] font-bold leading-tight text-gray-700">{q.label}</span>
              </Wrapper>
              {isAdmin && (
                <button onClick={() => onEdit(q)} className="absolute -right-1 -top-1 rounded-full bg-white p-1 text-gray-400 shadow"><Pencil size={11} /></button>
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
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black bg-opacity-40 sm:items-center">
      <div className="w-full max-w-md rounded-t-3xl bg-white p-5 sm:rounded-3xl">
        <div className="mb-3 flex items-center justify-between">
          <div className="text-base font-extrabold text-gray-900">{item ? "Edit" : "New"} quick link</div>
          <button onClick={onClose} className="rounded-lg p-1 text-gray-400"><X size={20} /></button>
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
            <ConfirmBtn label="Remove this quick link" confirmLabel="Really remove?" onConfirm={() => { onDelete(item.id); onClose(); }} className="w-full justify-center border border-red-200 py-2" />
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
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black bg-opacity-40 sm:items-center">
      <div className="w-full max-w-md rounded-t-3xl bg-white p-5 sm:rounded-3xl">
        <div className="mb-3 flex items-center justify-between">
          <div className="text-base font-extrabold text-gray-900">Edit the emergency shortcut</div>
          <button onClick={onClose} className="rounded-lg p-1 text-gray-400"><X size={20} /></button>
        </div>
        <p className="mb-3 text-sm text-gray-600">This is the red shortcut at the top of Home — change it to whichever emergency topic should be one tap away right now.</p>
        <div className="space-y-3">
          <input className={inputCls} placeholder="Title (e.g. Retrobulbar haemorrhage)" value={title} onChange={e => setTitle(e.target.value)} />
          <input className={inputCls} placeholder="Subtitle" value={subtitle} onChange={e => setSubtitle(e.target.value)} />
          <div>
            <div className="mb-1 text-xs font-bold text-gray-500">Opens this handbook section</div>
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

function HomeTab({ me, notices, isAdmin, latestRota, quickLinks, emergencyShortcut, onAddNotice, onEditNotice, onDeleteNotice, onJump, onOpenTeaching, onOpenMapping, onSaveQuickLink, onDeleteQuickLink, onSaveEmergencyShortcut }) {
  const [openQR, setOpenQR] = useState("numbers");
  const [linkEditor, setLinkEditor] = useState(null); // {item} or {item:null} for new
  const [shortcutEditorOpen, setShortcutEditorOpen] = useState(false);
  const hour = new Date().getHours();
  const greet = hour < 12 ? "Morning" : hour < 18 ? "Afternoon" : "Evening";
  const firstName = me.name.split(" ")[0];
  const sorted = [...notices].sort((a, b) => (b.pinned ? 1 : 0) - (a.pinned ? 1 : 0) || b.at - a.at);

  const qrCards = [
    { id: "numbers", title: "Key numbers", body: <KV rows={KEY_NUMBERS} /> },
    { id: "bleeps", title: "Bleep basics", body: (
      <ul className="space-y-1.5">{BLEEP_HOW.map((b, i) => (
        <li key={i} className="flex gap-2 text-sm leading-relaxed text-gray-700">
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
        <div className="text-xl font-extrabold text-gray-900">{greet}, {firstName}</div>
        <div className="text-sm text-gray-500">{new Date().toLocaleDateString("en-GB", { weekday: "long", day: "numeric", month: "long" })}</div>
      </div>

      <OnCallBox rota={latestRota} isAdmin={isAdmin} onOpenMapping={() => onOpenMapping(latestRota)} />

      <div className="group relative">
        <button onClick={() => onJump(emergencyShortcut.sectionId)} className="flex w-full items-center gap-3 rounded-2xl border border-red-200 bg-red-50 p-3 text-left">
          <Siren className="flex-none text-red-600" size={20} />
          <div>
            <div className="text-sm font-bold text-red-800">{emergencyShortcut.title}</div>
            <div className="text-xs text-red-700">{emergencyShortcut.subtitle}</div>
          </div>
        </button>
        {isAdmin && (
          <button onClick={() => setShortcutEditorOpen(true)} className="absolute -right-1 -top-1 rounded-full bg-white p-1 text-gray-400 shadow"><Pencil size={11} /></button>
        )}
      </div>

      {/* noticeboard */}
      <div>
        <div className="mb-2 flex items-center justify-between">
          <div className="text-xs font-bold uppercase tracking-wider text-gray-500">Noticeboard</div>
          {isAdmin && (
            <button onClick={onAddNotice} className="flex items-center gap-1 rounded-lg px-2 py-1 text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>
              <Plus size={14} /> Post a notice
            </button>
          )}
        </div>
        <div className="space-y-2">
          {sorted.length === 0 && <Card className="text-sm text-gray-500">Nothing on the board yet. Admins can post reminders, alerts and announcements here.</Card>}
          {sorted.map(n => (
            <Card key={n.id} className={n.pinned ? "border-amber-200 bg-amber-50" : ""}>
              <div className="flex items-start justify-between gap-2">
                <div className="flex items-center gap-1.5">
                  {n.pinned && <Pin size={14} className="text-amber-600" />}
                  <div className="text-sm font-bold text-gray-900">{n.title}</div>
                </div>
                {isAdmin && (
                  <div className="flex flex-none items-center gap-1">
                    <button onClick={() => onEditNotice(n)} className="rounded-lg p-1 text-gray-400"><Pencil size={14} /></button>
                    <ConfirmBtn icon={Trash2} confirmLabel="Delete?" onConfirm={() => onDeleteNotice(n.id)} />
                  </div>
                )}
              </div>
              {n.body && <div className="mt-1 whitespace-pre-wrap text-sm leading-relaxed text-gray-700">{n.body}</div>}
              <div className="mt-2 text-xs text-gray-400">{n.author} · {fmtWhen(n.at)}</div>
            </Card>
          ))}
        </div>
      </div>

      <QuickLinksGrid
        quickLinks={quickLinks} isAdmin={isAdmin} onOpenTeaching={onOpenTeaching}
        onAdd={() => setLinkEditor({ item: null })} onEdit={(q) => setLinkEditor({ item: q })}
      />

      {/* quick reference */}
      <div>
        <div className="mb-2 text-xs font-bold uppercase tracking-wider text-gray-500">Quick reference</div>
        <div className="space-y-2">
          {qrCards.map(c => (
            <Card key={c.id} className="p-0">
              <button onClick={() => setOpenQR(openQR === c.id ? null : c.id)} className="flex w-full items-center justify-between p-4">
                <div className="text-sm font-bold text-gray-900">{c.title}</div>
                <ChevronDown size={18} className={"text-gray-400 transition-transform " + (openQR === c.id ? "rotate-180" : "")} />
              </button>
              {openQR === c.id && <div className="border-t border-gray-100 p-4 pt-2">{c.body}</div>}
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
    </div>
  );
}

/* ================= Handbook ================= */
function HandbookTab({ jumpTo, clearJump }) {
  const [query, setQuery] = useState("");
  const [openIds, setOpenIds] = useState(() => new Set());
  const refs = useRef({});

  useEffect(() => {
    if (!jumpTo) return;
    setOpenIds(prev => { const n = new Set(prev); n.add(jumpTo); return n; });
    const t = setTimeout(() => {
      const el = refs.current[jumpTo];
      if (el && el.scrollIntoView) el.scrollIntoView({ behavior: "smooth", block: "start" });
      clearJump();
    }, 150);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [jumpTo]);

  const toggle = (id) => setOpenIds(prev => {
    const n = new Set(prev);
    if (n.has(id)) n.delete(id); else n.add(id);
    return n;
  });

  const q = query.trim().toLowerCase();
  const matches = (s) => !q || (s.n + " " + s.title + " " + JSON.stringify(s.blocks)).toLowerCase().includes(q);

  return (
    <div className="space-y-4">
      <div className="relative">
        <Search size={16} className="absolute left-3 top-3 text-gray-400" />
        <input
          className="w-full rounded-xl border border-gray-300 bg-white py-2.5 pl-9 pr-3 text-sm outline-none focus:border-blue-600"
          placeholder="Search the handbook (e.g. bleep, SAECU, mandible)…"
          value={query} onChange={e => setQuery(e.target.value)}
        />
      </div>

      {HANDBOOK.map(part => {
        const secs = part.sections.filter(matches);
        if (secs.length === 0) return null;
        return (
          <div key={part.part}>
            <div className="mb-2 flex items-baseline gap-2">
              <span className="font-mono text-xs font-bold" style={{ color: NHS }}>{part.part}</span>
              <span className="text-xs font-bold uppercase tracking-wider text-gray-500">{part.label}</span>
            </div>
            <div className="space-y-2">
              {secs.map(s => {
                const open = openIds.has(s.id) || (!!q && secs.length <= 3);
                return (
                  <Card key={s.id} className="scroll-mt-4 p-0" >
                    <div ref={el => { refs.current[s.id] = el; }}>
                      <button onClick={() => toggle(s.id)} className="flex w-full items-center gap-3 p-4 text-left">
                        <span className="flex-none rounded-lg px-1.5 py-0.5 font-mono text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>{s.n}</span>
                        <span className="flex-1 text-sm font-bold text-gray-900">{s.title}</span>
                        <ChevronDown size={18} className={"flex-none text-gray-400 transition-transform " + (open ? "rotate-180" : "")} />
                      </button>
                      {open && <div className="border-t border-gray-100 p-4"><Blocks blocks={s.blocks} /></div>}
                    </div>
                  </Card>
                );
              })}
            </div>
          </div>
        );
      })}

      <p className="pt-2 text-center text-xs text-gray-400">From the DCT Handbook 2026/27 · made by Dr Rida Azam, DCT (2024–2025)</p>
    </div>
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
      <div className="flex items-center justify-between">
        <div>
          <div className="text-lg font-extrabold text-gray-900">Updates</div>
          <div className="text-xs text-gray-500">Posted by the seniors — newest first</div>
        </div>
        {isAdmin && (
          <button onClick={onAdd} className="flex items-center gap-1 rounded-xl px-3 py-2 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>
            <Plus size={16} /> Add
          </button>
        )}
      </div>

      {cats.length > 1 && (
        <div className="flex flex-wrap gap-1.5">
          {cats.map(c => (
            <button key={c} onClick={() => setCat(c)}
              className={"rounded-full px-3 py-1 text-xs font-bold " + (cat === c ? "text-white" : "bg-white text-gray-600 border border-gray-200")}
              style={cat === c ? { backgroundColor: NHS } : {}}>
              {c}
            </button>
          ))}
        </div>
      )}

      {list.length === 0 && (
        <Card className="text-sm text-gray-500">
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
                <span className="flex-1 text-sm font-bold text-gray-900">{g.title}</span>
                <ChevronDown size={18} className={"flex-none text-gray-400 transition-transform " + (open ? "rotate-180" : "")} />
              </button>
              {open && (
                <div className="border-t border-gray-100 p-4">
                  <div className="whitespace-pre-wrap text-sm leading-relaxed text-gray-700">{g.body}</div>
                  {g.photo && (
                    <img src={g.photo} alt="" className="mt-3 max-h-64 w-full rounded-xl border border-gray-100 object-contain" />
                  )}
                  {g.links && g.links.length > 0 && (
                    <div className="mt-3 flex flex-wrap gap-1.5">
                      {g.links.map((l, i) => (
                        <a key={i} href={l.url} target="_blank" rel="noreferrer"
                          className="flex items-center gap-1 rounded-full border border-gray-200 px-2.5 py-1 text-xs font-semibold text-gray-600">
                          <Link2 size={12} /> {l.label || l.url}
                        </a>
                      ))}
                    </div>
                  )}
                  <div className="mt-3 flex items-center justify-between">
                    <div className="text-xs text-gray-400">{g.author} · {fmtWhen(g.at)}</div>
                    {isAdmin && (
                      <div className="flex items-center gap-1">
                        <button onClick={() => onEdit(g)} className="rounded-lg p-1 text-gray-400"><Pencil size={14} /></button>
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

/* ================= Chat ================= */
function renderWithMentions(text, directory) {
  const known = new Set(directory.map(d => d.username));
  const parts = text.split(/(@[a-zA-Z0-9._-]+)/g);
  return parts.map((p, i) => {
    if (p.startsWith("@") && known.has(p.slice(1).toLowerCase())) {
      return <span key={i} className="rounded bg-blue-50 px-0.5 font-bold" style={{ color: NHS }}>{p}</span>;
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
      <div className="flex gap-2 rounded-xl border border-amber-200 bg-amber-50 p-3 text-xs leading-relaxed text-amber-900">
        <AlertTriangle size={14} className="mt-0.5 flex-none" />
        <span>Team chat for the day-to-day. Type @ to tag a teammate. Never include patient-identifiable details — no names, RXR/MRN, DOB or addresses.</span>
      </div>

      <div className="space-y-2">
        {chat.length === 0 && <Card className="text-center text-sm text-gray-500">No messages yet — say hello to the team.</Card>}
        {chat.map(m => {
          const mine = m.un === me.username;
          return (
            <div key={m.id} className={"flex " + (mine ? "justify-end" : "justify-start")}>
              <div className={"max-w-xs rounded-2xl px-3 py-2 " + (mine ? "text-white" : "bg-white border border-gray-200")}
                style={mine ? { backgroundColor: NHS } : {}}>
                {!mine && <div className="text-xs font-bold" style={{ color: NHS }}>{m.name} <span className="font-normal text-gray-400">· {m.role}</span></div>}
                <div className={"whitespace-pre-wrap text-sm leading-relaxed " + (mine ? "" : "text-gray-800")}>
                  {mine ? m.text : renderWithMentions(m.text, directory)}
                </div>
                <div className={"mt-0.5 flex items-center justify-end gap-2 text-xs " + (mine ? "text-blue-100" : "text-gray-400")}>
                  {fmtWhen(m.at)}
                  {me.isAdmin && (
                    <button onClick={() => onDelete(m.id)} className={mine ? "text-blue-100" : "text-gray-400"}><Trash2 size={12} /></button>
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
          <div className="mb-1 overflow-hidden rounded-xl border border-gray-200 bg-white shadow-lg">
            {matches.map(d => (
              <button key={d.username} onClick={() => pickMention(d.username)} className="flex w-full items-center gap-2 px-3 py-2 text-left text-sm hover:bg-gray-50">
                <span className="font-bold" style={{ color: NHS }}>@{d.username}</span>
                <span className="text-gray-400">{d.name}</span>
              </button>
            ))}
          </div>
        )}
        <div className="flex gap-2">
          <input
            ref={inputRef}
            className="flex-1 rounded-xl border border-gray-300 bg-white px-3 py-2.5 text-sm outline-none focus:border-blue-600"
            placeholder="Message the team… try @"
            value={text}
            onChange={e => handleChange(e.target.value)}
            onKeyDown={e => { if (e.key === "Enter" && !mentionOpen) send(); }}
          />
          <button onClick={send} className="flex-none rounded-xl p-3 text-white" style={{ backgroundColor: NHS }}><Send size={16} /></button>
        </div>
      </div>
      <p className="text-center text-xs text-gray-400">Updates live · keeps the last 200 messages</p>
    </div>
  );
}

/* ================= Rota ================= */
function DaySection({ title, entries, defaultOpen }) {
  const [expanded, setExpanded] = useState(!!defaultOpen);
  const showCount = expanded ? entries.length : Math.min(8, entries.length);
  return (
    <Card>
      <div className="mb-1.5 text-xs font-bold uppercase tracking-wider text-gray-500">{title}</div>
      <div className="space-y-1">
        {entries.slice(0, showCount).map(([label, val], i) => (
          <div key={i} className="flex justify-between gap-3 text-sm">
            <span className="text-gray-500">{label}</span>
            <span className="text-right font-semibold text-gray-900">{val}</span>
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
  const [rotaId, setRotaId] = useState(rotas.length ? rotas[0].id : null);
  const [dayCol, setDayCol] = useState(null);
  const fileRef = useRef(null);

  useEffect(() => {
    if (rotas.length && !rotaId) setRotaId(rotas[0].id);
  }, [rotas, rotaId]);

  const rota = rotas.find(r => r.id === rotaId) || rotas[0] || null;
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
  const onCallSection = sections[0] && rota.roleMapping ? null : null; // on-call shown separately via OnCallBox pattern below

  return (
    <div className="space-y-3">
      <div>
        <div className="text-lg font-extrabold text-gray-900">Rota</div>
        <div className="text-xs text-gray-500">Pick a day to see who's where</div>
      </div>

      {isAdmin && (
        <Card>
          <div className="mb-2 text-sm font-bold text-gray-900">Upload this week's rota</div>
          <div className="space-y-2">
            <input className={inputCls} placeholder="Label — e.g. W/C 27 July" value={label} onChange={e => setLabel(e.target.value)} />
            <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={onFile} className="hidden" />
            <button onClick={pick} disabled={busy} className="flex w-full items-center justify-center gap-2 rounded-xl border-2 border-dashed border-gray-300 py-3 text-sm font-bold text-gray-600 disabled:opacity-60">
              {busy ? <Loader2 size={16} className="animate-spin" /> : <Upload size={16} />}
              {busy ? "Reading the sheet…" : "Choose the Excel / CSV file"}
            </button>
          </div>
        </Card>
      )}

      {rotas.length === 0 && (
        <Card className="text-sm text-gray-500">
          No rota uploaded yet. {isAdmin ? "Add this week's Excel sheet above." : "Admins upload the weekly Excel here — check back soon."}
        </Card>
      )}

      {rotas.length > 1 && (
        <div className="flex gap-1.5 overflow-x-auto pb-1">
          {rotas.map(r => (
            <button key={r.id} onClick={() => setRotaId(r.id)}
              className={"flex-none rounded-full px-3 py-1.5 text-xs font-bold " + (r.id === rotaId ? "text-white" : "border border-gray-200 bg-white text-gray-600")}
              style={r.id === rotaId ? { backgroundColor: NHS } : {}}>
              {r.label}
            </button>
          ))}
        </div>
      )}

      {rota && (
        <>
          <div className="flex items-center justify-between">
            <div className="text-xs text-gray-400">Uploaded by {rota.by} · {fmtWhen(rota.at)}</div>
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
                      className={"flex-none rounded-xl px-3 py-2 text-center " + (active ? "text-white" : "border border-gray-200 bg-white")}
                      style={active ? { backgroundColor: NHS } : {}}>
                      <div className="text-[10px] font-bold uppercase">{d.date.toLocaleDateString("en-GB", { weekday: "short" })}</div>
                      <div className="text-sm font-extrabold">{d.date.getDate()}</div>
                    </button>
                  );
                })}
              </div>

              {sections.length === 0 && <Card className="text-sm text-gray-500">Nothing found for this day.</Card>}
              {sections.map((sec, i) => (
                <DaySection key={i} title={i === 0 ? "On-call & key roles" : `Section ${i + 1}`} entries={sec} defaultOpen={i === 0} />
              ))}
            </>
          ) : (
            <div className="overflow-x-auto rounded-2xl border border-gray-200 bg-white p-2">
              <p className="px-2 pb-2 text-xs text-gray-500">Couldn't automatically spot a dates row in this sheet, so here it is as a plain table.</p>
              <table className="min-w-full text-left text-xs">
                <tbody>
                  {rota.rows.map((row, i) => (
                    <tr key={i} className={i === 0 ? "" : "border-t border-gray-100"}>
                      {row.map((cell, j) => (
                        i === 0
                          ? <th key={j} className="whitespace-nowrap px-2 py-1.5 font-bold text-white" style={{ backgroundColor: NHS }}>{cell}</th>
                          : <td key={j} className="whitespace-nowrap px-2 py-1.5 text-gray-700">{cell}</td>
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
          <div className="text-lg font-extrabold text-gray-900">Admin</div>
          <div className="text-xs text-gray-500">Admins: {adminCount} of 5</div>
        </div>
        <button onClick={onRefresh} className="rounded-xl border border-gray-200 bg-white p-2 text-gray-500"><RefreshCw size={16} /></button>
      </div>

      {/* pending requests */}
      <div>
        <div className="mb-2 text-xs font-bold uppercase tracking-wider text-gray-500">Account requests {pending.length > 0 ? "(" + pending.length + ")" : ""}</div>
        {pending.length === 0 && <Card className="text-sm text-gray-500">No requests waiting.</Card>}
        <div className="space-y-2">
          {pending.map(p => (
            <Card key={p.id}>
              <div className="flex items-center justify-between gap-2">
                <div>
                  <div className="text-sm font-bold text-gray-900">{p.name}</div>
                  <div className="text-xs text-gray-500">{p.role} · @{p.username} · {fmtWhen(p.at)}</div>
                </div>
                <div className="flex flex-none items-center gap-1.5">
                  <button onClick={() => onApprove(p)} className="flex items-center gap-1 rounded-lg px-2.5 py-1.5 text-xs font-bold text-white" style={{ backgroundColor: "#15803d" }}>
                    <Check size={14} /> Approve
                  </button>
                  <button onClick={() => onReject(p)} className="flex items-center gap-1 rounded-lg bg-gray-100 px-2.5 py-1.5 text-xs font-bold text-gray-600">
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
        <div className="mb-2 flex items-center gap-1 text-xs font-bold uppercase tracking-wider text-gray-500"><Users size={13} /> Team members ({users.length})</div>
        <div className="space-y-2">
          {users.map(u => (
            <Card key={u.id}>
              <div className="flex items-center justify-between gap-2">
                <div>
                  <div className="flex items-center gap-1.5 text-sm font-bold text-gray-900">
                    {u.name}
                    {u.isAdmin && <span className="rounded-full px-1.5 py-0.5 text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>Admin</span>}
                    {u.username === me.username && <span className="text-xs font-normal text-gray-400">(you)</span>}
                  </div>
                  <div className="text-xs text-gray-500">{u.role} · @{u.username}</div>
                </div>
                {u.username !== me.username && (
                  <div className="flex flex-none items-center gap-1.5">
                    {u.isAdmin
                      ? <button onClick={() => onDemote(u)} className="rounded-lg bg-gray-100 px-2 py-1 text-xs font-bold text-gray-600">Remove admin</button>
                      : <button onClick={() => onPromote(u)} className="rounded-lg px-2 py-1 text-xs font-bold" style={{ color: NHS, backgroundColor: NHS_TINT }}>Make admin</button>}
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
        <div className="mb-2 text-xs font-bold uppercase tracking-wider text-gray-500">Moderation</div>
        <Card>
          <div className="flex items-center justify-between gap-2">
            <div className="text-sm text-gray-700">Clear the entire team chat</div>
            <ConfirmBtn icon={Trash2} label="Clear chat" confirmLabel="Really clear?" onConfirm={onClearChat} className="border border-red-200" />
          </div>
          <p className="mt-2 text-xs text-gray-400">Individual messages can be deleted from within the Chat tab (bin icon on each message).</p>
        </Card>
      </div>

      {/* notes */}
      <Card>
        <div className="flex gap-2 text-xs leading-relaxed text-gray-500">
          <Info size={14} className="mt-0.5 flex-none" />
          <span>
            Notices are posted from the Home tab; guidelines, SOPs and protocols from the Updates tab; rotas from the Rota tab; teaching sessions from the Teaching page. Keep patient-identifiable information out of every part of this app.
          </span>
        </div>
      </Card>
    </div>
  );
}

/* ================= Teaching ================= */
function TeachingSessionRow({ session, isAdmin, onSaveLink, onDelete }) {
  const [editing, setEditing] = useState(false);
  const [link, setLink] = useState(session.teamsLink || "");
  const dateObj = session.dateIso ? new Date(session.dateIso) : null;
  const isPast = dateObj && dateObj < new Date(new Date().setHours(0, 0, 0, 0));

  return (
    <Card className={isPast ? "opacity-60" : ""}>
      <div className="flex items-start justify-between gap-3">
        <div className="min-w-0 flex-1">
          <div className="text-sm font-bold text-gray-900">{session.topic}</div>
          <div className="mt-0.5 text-xs text-gray-500">
            {dateObj
              ? dateObj.toLocaleDateString("en-GB", { weekday: "long", day: "numeric", month: "long" })
              : session.dateText}
            {session.speaker ? " · " + session.speaker : ""}
          </div>
        </div>
        {session.teamsLink ? (
          <a href={session.teamsLink} target="_blank" rel="noreferrer"
            className="flex flex-none flex-col items-center gap-1 rounded-xl p-2" style={{ backgroundColor: NHS_TINT }}>
            <Video size={18} style={{ color: NHS }} />
            <span className="text-[10px] font-bold" style={{ color: NHS }}>Join</span>
          </a>
        ) : isAdmin ? (
          <button onClick={() => setEditing(true)} className="flex flex-none flex-col items-center gap-1 rounded-xl bg-gray-100 p-2">
            <Video size={18} className="text-gray-400" />
            <span className="text-[10px] font-bold text-gray-500">Add link</span>
          </button>
        ) : (
          <div className="flex flex-none flex-col items-center gap-1 rounded-xl bg-gray-100 p-2">
            <Video size={18} className="text-gray-300" />
            <span className="text-[10px] font-bold text-gray-400">TBC</span>
          </div>
        )}
      </div>
      {isAdmin && (
        editing ? (
          <div className="mt-3 flex gap-1.5 border-t border-gray-100 pt-3">
            <input className={inputCls} placeholder="Teams link" value={link} onChange={e => setLink(e.target.value)} autoFocus />
            <button onClick={() => { onSaveLink(session.id, link); setEditing(false); }} className="flex-none rounded-xl px-3 text-sm font-bold text-white" style={{ backgroundColor: NHS }}>Save</button>
          </div>
        ) : (
          <div className="mt-2 flex justify-end gap-2 border-t border-gray-100 pt-2">
            {session.teamsLink && <button onClick={() => setEditing(true)} className="text-xs font-bold text-gray-400">Edit link</button>}
            <ConfirmBtn label="Remove" confirmLabel="Remove session?" onConfirm={() => onDelete(session.id)} />
          </div>
        )
      )}
    </Card>
  );
}

function TeachingTab({ sessions, isAdmin, onBack, onUpload, onSaveLink, onDelete }) {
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

  return (
    <div className="space-y-4">
      <div className="flex items-center gap-2">
        <button onClick={onBack} className="rounded-lg p-1 text-gray-500"><ChevronLeft size={22} /></button>
        <div>
          <div className="text-lg font-extrabold text-gray-900">DCT Teaching</div>
          <div className="text-xs text-gray-500">{upcoming.length} upcoming session{upcoming.length === 1 ? "" : "s"}</div>
        </div>
      </div>

      {isAdmin && (
        <Card>
          <div className="mb-2 flex items-center justify-between">
            <div className="text-sm font-bold text-gray-900">Upload the term's sheet</div>
          </div>
          <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={onFile} className="hidden" />
          <button onClick={pick} disabled={busy} className="flex w-full items-center justify-center gap-2 rounded-xl border-2 border-dashed border-gray-300 py-3 text-sm font-bold text-gray-600 disabled:opacity-60">
            {busy ? <Loader2 size={16} className="animate-spin" /> : <Upload size={16} />}
            {busy ? "Reading the sheet…" : "Choose the Excel / CSV file"}
          </button>
          <p className="mt-1.5 text-xs text-gray-400">Needs columns headed Topic, Date, and (optionally) Speaker — any order.</p>
        </Card>
      )}

      {sessions.length === 0 && (
        <Card className="text-sm text-gray-500">
          {isAdmin ? "No sessions yet — upload the term's sheet above." : "No sessions listed yet — check back soon."}
        </Card>
      )}

      <div className="space-y-2">
        {upcoming.map(s => (
          <TeachingSessionRow key={s.id} session={s} isAdmin={isAdmin} onSaveLink={onSaveLink} onDelete={onDelete} />
        ))}
      </div>

      {past.length > 0 && (
        <div>
          <div className="mb-2 text-xs font-bold uppercase tracking-wider text-gray-500">Past sessions</div>
          <div className="space-y-2">
            {past.slice(-6).reverse().map(s => (
              <TeachingSessionRow key={s.id} session={s} isAdmin={isAdmin} onSaveLink={onSaveLink} onDelete={onDelete} />
            ))}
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
    <div className="fixed inset-0 z-40 flex items-end justify-center bg-black bg-opacity-40 sm:items-center">
      <div className="max-h-[90vh] w-full max-w-md overflow-y-auto rounded-t-3xl bg-white p-5 sm:rounded-3xl">
        <div className="mb-3 flex items-center justify-between">
          <div className="text-base font-extrabold text-gray-900">
            {item ? "Edit " : "New "}{isNotice ? "notice" : "update"}
          </div>
          <button onClick={onClose} className="rounded-lg p-1 text-gray-400"><X size={20} /></button>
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
                    <img src={photo} alt="" className="max-h-48 w-full rounded-xl border border-gray-200 object-contain" />
                    <button onClick={() => setPhoto(null)} className="absolute right-2 top-2 rounded-full bg-gray-900 bg-opacity-70 p-1.5 text-white"><X size={14} /></button>
                  </div>
                ) : (
                  <button onClick={pickPhoto} disabled={busyPhoto}
                    className="flex w-full items-center justify-center gap-2 rounded-xl border-2 border-dashed border-gray-300 py-3 text-sm font-bold text-gray-600 disabled:opacity-60">
                    {busyPhoto ? <Loader2 size={16} className="animate-spin" /> : <Camera size={16} />}
                    {busyPhoto ? "Compressing…" : "Add a photo"}
                  </button>
                )}
                <p className="mt-1 text-xs text-gray-400">Photos are resized to keep things fast — fine for reference shots, not diagnostic-quality images.</p>
              </div>

              <div>
                <div className="mb-1.5 flex items-center justify-between">
                  <div className="text-xs font-bold text-gray-500">Links (Trust policies, PDFs on SharePoint, anywhere else)</div>
                  <button onClick={addLink} className="flex items-center gap-1 text-xs font-bold" style={{ color: NHS }}><Plus size={13} /> Add</button>
                </div>
                <div className="space-y-2">
                  {links.map((l, i) => (
                    <div key={i} className="flex gap-1.5">
                      <input className={inputCls} placeholder="Label (e.g. Sepsis policy PDF)" value={l.label} onChange={e => updateLink(i, "label", e.target.value)} />
                      <input className={inputCls} placeholder="https://…" value={l.url} onChange={e => updateLink(i, "url", e.target.value)} />
                      <button onClick={() => removeLink(i)} className="flex-none rounded-lg px-2 text-gray-400"><X size={16} /></button>
                    </div>
                  ))}
                </div>
              </div>
            </>
          )}

          {isNotice && (
            <button onClick={() => setPinned(p => !p)} className="flex items-center gap-2 text-sm font-semibold text-gray-700">
              <span className={"flex h-5 w-5 items-center justify-center rounded-md border " + (pinned ? "text-white border-transparent" : "border-gray-300 bg-white")}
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
