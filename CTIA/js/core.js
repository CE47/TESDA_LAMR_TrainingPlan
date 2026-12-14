/* Core logic: catalog, scheduling, parsing and LAMR DOCX generation.
 * Works in the browser (window.LAMR) and in Node (module.exports) for tests.
 * Dates are ISO strings "YYYY-MM-DD"; times are minutes since midnight. */
(function (root) {
  "use strict";

  const BREAK_THRESHOLD = 5 * 60;
  const BREAK_MINUTES = 60;
  const MAX_STUDENTS = 25;
  const MODES = ["F2F", "Online", "Blended", "Distance"];
  const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

  // ---------------------------------------------------------------- catalog
  function loadCatalog(json) {
    const competencies = [];
    for (const category of json.categories) {
      for (const comp of category.competencies) {
        const outcomes = comp.learning_outcomes.map((lo) => ({
          id: String(lo.id), title: lo.title, minutes: Math.round(Number(lo.hours) * 60), method: lo.method,
        }));
        if (!outcomes.length) throw new Error(`Competency "${comp.name}" has no learning outcomes.`);
        competencies.push({
          number: competencies.length + 1, category: category.name, name: comp.name, outcomes,
          minutes: outcomes.reduce((a, b) => a + b.minutes, 0),
        });
      }
    }
    const categories = [...new Set(competencies.map((c) => c.category))];
    return {
      programTitle: json.program_title, competencies, categories,
      totalMinutes: competencies.reduce((a, c) => a + c.minutes, 0),
    };
  }

  // ------------------------------------------------------------- date / time
  const pad = (n) => String(n).padStart(2, "0");
  const isoDate = (y, m, d) => `${y}-${pad(m)}-${pad(d)}`;
  function dateParts(iso) {
    const [y, m, d] = iso.split("-").map(Number);
    return { y, m, d, weekday: new Date(Date.UTC(y, m - 1, d)).getUTCDay() };
  }
  const longDate = (iso) => { const p = dateParts(iso); return `${MONTHS[p.m - 1]} ${p.d}, ${p.y}`; };
  const shortDate = (iso) => { const p = dateParts(iso); return `${MONTHS[p.m - 1].slice(0, 3)} ${p.d}, ${p.y}`; };
  const weekdayName = (iso) => DAYS[dateParts(iso).weekday];

  function parseDate(text) {
    const s = String(text || "").trim().replace(/\s+/g, " ");
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) return isoDate(+m[1], +m[2], +m[3]);
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) return isoDate(+m[3], +m[1], +m[2]);
    m = s.match(/^([A-Za-z]+)\.? (\d{1,2}),? (\d{4})$/);
    if (m) {
      const idx = MONTHS.findIndex((n) => n.slice(0, 3).toLowerCase() === m[1].slice(0, 3).toLowerCase());
      if (idx >= 0) return isoDate(+m[3], idx + 1, +m[2]);
    }
    throw new Error(`Cannot read date "${text}". Use a format such as Dec 16, 2026.`);
  }

  function parseTime(text) {
    let s = String(text || "").trim().replace(/\s+/g, " ").toUpperCase();
    if (/NN$/.test(s)) return 12 * 60;
    let m = s.match(/^(\d{1,2})(?::(\d{2}))?(?::\d{2})?\s?(AM|PM)$/);
    if (m) {
      let h = +m[1] % 12;
      if (m[3] === "PM") h += 12;
      return h * 60 + (m[2] ? +m[2] : 0);
    }
    m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
    if (m && +m[1] < 24) return +m[1] * 60 + +m[2];
    throw new Error(`Cannot read time "${text}". Use a format such as 6:00 PM.`);
  }

  function formatTime(minutes) {
    const h = Math.floor(minutes / 60), mm = minutes % 60;
    return `${h % 12 || 12}:${pad(mm)} ${h < 12 ? "AM" : "PM"}`;
  }
  function clock(minutes) { // "8:00am" as written in the Training Plan
    const h = Math.floor(minutes / 60), mm = minutes % 60;
    return `${h % 12 || 12}:${pad(mm)}${h < 12 ? "am" : "pm"}`;
  }

  function normalizeMode(value) {
    const s = String(value || "").trim().replace(/\s+/g, " ");
    return MODES.find((m) => m.toLowerCase() === s.toLowerCase()) || s;
  }

  function ordinal(n) {
    const suffix = n % 100 >= 10 && n % 100 <= 20 ? "th" : ({ 1: "st", 2: "nd", 3: "rd" }[n % 10] || "th");
    return `${n}${suffix}`;
  }

  function formatHours(minutes) {
    const h = minutes / 60;
    const text = String(Math.round(h * 100) / 100);
    return h === 1 ? `${text}hr` : `${text}hrs`;
  }

  /** Parse pasted lines like "Dec 16, 2026 - 6:00 PM - 10:00 PM - ONLINE". */
  function parseScheduleText(text) {
    const meetings = [];
    text.split(/\r?\n/).forEach((raw, i) => {
      const line = raw.trim().replace(/[\u2013\u2014]/g, "-");
      if (!line) return;
      const parts = line.split(/\s+-\s+/).map((p) => p.replace(/^"|"$/g, "").trim());
      if (parts.length < 4) throw new Error(`Line ${i + 1}: expected "Date - Start - End - Type".`);
      try {
        meetings.push({
          date: parseDate(parts[0]), start: parseTime(parts[1]), end: parseTime(parts[2]),
          mode: normalizeMode(parts[3]), hoursOverride: parts[4] ? Number(parts[4]) : null,
        });
      } catch (e) { throw new Error(`Line ${i + 1}: ${e.message}`); }
    });
    return meetings;
  }

  // -------------------------------------------------------------- scheduling
  function grossMinutes(m) { return m.end - m.start; }
  function netMinutes(m) {
    if (m.hoursOverride != null && m.hoursOverride !== "") return Math.round(Number(m.hoursOverride) * 60);
    const g = grossMinutes(m);
    return g > BREAK_THRESHOLD ? g - BREAK_MINUTES : g;
  }

  function validateMeetings(meetings) {
    if (!meetings.length) throw new Error("Add at least one meeting to the schedule.");
    const seen = new Set();
    meetings.forEach((m, i) => {
      const where = `Schedule row ${i + 1}`;
      if (!m.date || m.start == null || m.end == null || !m.mode) throw new Error(`${where}: Date, Start Time, End Time and Type are all required.`);
      if (m.end <= m.start) throw new Error(`${where}: End Time must be later than Start Time.`);
      if (m.hoursOverride != null && m.hoursOverride !== "" && !(Number(m.hoursOverride) > 0)) throw new Error(`${where}: Hours override must be greater than zero.`);
      if (seen.has(m.date)) throw new Error(`${where}: ${shortDate(m.date)} is listed twice. Use one row per day.`);
      seen.add(m.date);
    });
  }

  function buildSchedule(catalog, meetings) {
    const queue = [];
    for (const comp of catalog.competencies) for (const lo of comp.outcomes) queue.push({ comp, lo, left: lo.minutes });
    let pos = 0;
    const sessions = [], unused = [];
    const sorted = [...meetings].sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.start - b.start));
    for (const meeting of sorted) {
      if (pos >= queue.length) { unused.push(meeting); continue; }
      const session = { number: sessions.length + 1, meeting, slices: [] };
      let room = netMinutes(meeting);
      while (room > 0 && pos < queue.length) {
        const q = queue[pos];
        const take = Math.min(room, q.left);
        session.slices.push({ competency: q.comp, outcome: q.lo, minutes: take });
        room -= take; q.left -= take;
        if (q.left === 0) pos++;
      }
      session.minutes = session.slices.reduce((a, s) => a + s.minutes, 0);
      session.effectiveEnd = effectiveEnd(session);
      sessions.push(session);
    }
    return {
      sessions, unused,
      shortfall: queue.slice(pos).reduce((a, q) => a + q.left, 0),
      capacity: sorted.reduce((a, m) => a + netMinutes(m), 0),
    };
  }

  /** End time actually needed; a part-used long meeting stops after the morning block (12:00 NN). */
  function effectiveEnd(session) {
    const m = session.meeting;
    if (session.minutes >= netMinutes(m)) return m.end;
    let elapsed = session.minutes;
    if ((m.hoursOverride == null || m.hoursOverride === "") && grossMinutes(m) > BREAK_THRESHOLD && elapsed > 240) elapsed += BREAK_MINUTES;
    return m.start + elapsed;
  }

  function byCompetency(session) {
    const groups = [];
    for (const s of session.slices) {
      const last = groups[groups.length - 1];
      if (last && last.competency.number === s.competency.number) last.slices.push(s);
      else groups.push({ competency: s.competency, slices: [s] });
    }
    return groups;
  }

  function competencySlices(schedule, competency) {
    const out = [];
    for (const session of schedule.sessions) {
      const parts = session.slices.filter((s) => s.competency.number === competency.number);
      if (parts.length) out.push({ session, parts });
    }
    return out;
  }

  // -------------------------------------------------------------- LAMR DOCX
  const TABLE_WIDTH = 15390, COL_NO = 529, COL_NAME_A = 883, COL_NAME_B = 3119, COL_ASSESS = 1105;
  const LABEL_WIDTH = COL_NO + COL_NAME_A;
  const LO_AREA = TABLE_WIDTH - COL_NO - COL_NAME_A - COL_NAME_B - COL_ASSESS;
  const VALUE_WIDTH = TABLE_WIDTH - LABEL_WIDTH;
  const SIGN_TABS = [4320, 9360];
  const TITLE = "LEARNERS\u2019 ACHIEVEMENT MONITORING REPORT";
  const CERTIFICATION = "This is to certify that all entries in the above learners\u2019 achievement monitoring report are true and correct.";

  const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

  function rpr({ size = null, bold = false, italic = false, font = "Arial", lang = true } = {}) {
    let x = `<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/>`;
    if (bold) x += "<w:b/><w:bCs/>";
    if (italic) x += "<w:i/><w:iCs/>";
    if (size) x += `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>`;
    if (lang) x += '<w:lang w:val="en-US"/>';
    return `<w:rPr>${x}</w:rPr>`;
  }
  const run = (text, fmt) => `<w:r>${rpr(fmt)}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
  function para(runs = "", { jc = null, afterZero = false, tabs = [], mark = "" } = {}) {
    let ppr = "";
    if (tabs.length) ppr += "<w:tabs>" + tabs.map((t) => `<w:tab w:val="left" w:pos="${t}"/>`).join("") + "</w:tabs>";
    if (afterZero) ppr += '<w:spacing w:after="0"/>';
    if (jc) ppr += `<w:jc w:val="${jc}"/>`;
    return `<w:p><w:pPr>${ppr}${mark}</w:pPr>${runs}</w:p>`;
  }
  function cell(width, paragraphs, { span = 1, vmerge = null, valign = null } = {}) {
    let p = `<w:tcW w:w="${width}" w:type="dxa"/>`;
    if (span > 1) p += `<w:gridSpan w:val="${span}"/>`;
    if (vmerge === "restart") p += '<w:vMerge w:val="restart"/>';
    else if (vmerge === "continue") p += "<w:vMerge/>";
    if (valign) p += `<w:vAlign w:val="${valign}"/>`;
    return `<w:tc><w:tcPr>${p}</w:tcPr>${paragraphs}</w:tc>`;
  }
  const row = (cells) => `<w:tr>${cells}</w:tr>`;

  function loWidths(count) {
    const base = Math.floor(LO_AREA / count), extra = LO_AREA - base * count;
    return Array.from({ length: count }, (_, i) => base + (i >= count - extra ? 1 : 0));
  }
  const scheduleText = (session) => { const p = dateParts(session.meeting.date); return `${DAYS[p.weekday]} - ${MONTHS[p.m - 1]} ${p.d}, ${p.y}`; };
  const loHeading = (s) => `LO ${s.outcome.id} ${s.outcome.title} (${formatHours(s.minutes)})`;
  const batchLabel = (info) => `${ordinal(info.batchNumber)} Batch`;

  function pageXml(first, info, session, competencyName, slices, students) {
    const count = slices.length, widths = loWidths(count);
    const b8 = { size: 16, bold: true }, p8 = { size: 16 };
    const cb = (t) => para(run(t, b8), { jc: "center" });
    let out = para((first ? "" : `<w:r>${rpr({ size: 16, lang: false })}<w:br w:type="page"/></w:r>`) + run(TITLE, { bold: true }), { jc: "center" });

    const rows = [];
    [["Name of TVI: ", info.tvi], ["Program Title: ", info.programTitle], ["Batch/Section: ", batchLabel(info)],
      ["Module Title: ", competencyName], ["Schedule:", scheduleText(session)]].forEach(([label, value]) => {
      rows.push(row(cell(LABEL_WIDTH, para(run(label, b8)), { span: 2 }) + cell(VALUE_WIDTH, para(run(value, b8)), { span: count + 2 })));
    });
    rows.push(row(
      cell(COL_NO, cb("No."), { vmerge: "restart", valign: "center" }) +
      cell(COL_NAME_A + COL_NAME_B, cb("Name of Learners") + cb("(Lastname, Firstname, MI)"), { span: 2, vmerge: "restart", valign: "center" }) +
      slices.map((s, i) => cell(widths[i], para(run(loHeading(s), p8)))).join("") +
      cell(COL_ASSESS, cb("Institutional") + cb("Assessment"), { valign: "center" })));
    rows.push(row(
      cell(COL_NO, para("", { jc: "center" }), { vmerge: "continue", valign: "center" }) +
      cell(COL_NAME_A + COL_NAME_B, para("", { jc: "center" }), { span: 2, vmerge: "continue", valign: "center" }) +
      slices.map((s, i) => cell(widths[i], para(run(s.outcome.method, p8)), { valign: "center" })).join("") +
      cell(COL_ASSESS, para("", { jc: "center" }), { valign: "center" })));
    for (let i = 0; i < MAX_STUDENTS; i++) {
      const st = students[i];
      let c = cell(COL_NO, para(run(`${i + 1}.`, p8), { jc: "center" }), { valign: "center" });
      c += cell(COL_NAME_A + COL_NAME_B, para(st ? run(st.name, p8) : ""), { span: 2, valign: "center" });
      for (const w of widths) c += cell(w, para(st && st.competent ? run("\u2713", { size: 16, font: "Segoe UI Symbol" }) : "", { jc: "center" }), { valign: "center" });
      c += cell(COL_ASSESS, para(st ? run(st.competent ? "Competent" : "Not Competent", b8) : "", { jc: "center" }), { valign: "center" });
      rows.push(row(c));
    }
    const grid = [COL_NO, COL_NAME_A, COL_NAME_B, ...widths, COL_ASSESS];
    out += '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/>' +
      `<w:tblW w:w="${TABLE_WIDTH}" w:type="dxa"/>` +
      '<w:tblCellMar><w:left w:w="28" w:type="dxa"/><w:right w:w="28" w:type="dxa"/></w:tblCellMar>' +
      '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>' +
      "<w:tblGrid>" + grid.map((w) => `<w:gridCol w:w="${w}"/>`).join("") + "</w:tblGrid>" + rows.join("") + "</w:tbl>";
    out += para(run(CERTIFICATION, { size: 16, italic: true }), { afterZero: true });
    const spacer = para("", { afterZero: true, mark: rpr({ size: 10, lang: false }) });
    out += spacer;
    const f = { size: 16, lang: false };
    const tab = `<w:r>${rpr(f)}<w:tab/></w:r>`;
    const sign = (a, b, c) => para(run(a, f) + tab + run(b, f) + tab + run(c, f), { afterZero: true, tabs: SIGN_TABS });
    out += sign("Prepared by:", "Checked by:", "Approved by:") + spacer;
    out += sign(info.trainer.name, info.checkedBy.name, info.approvedBy.name);
    out += sign("Name of Trainer", info.checkedBy.position, info.approvedBy.position);
    return out;
  }

  /** Build the DOCX bytes for one meeting. `JSZip` and the template bytes are passed in. */
  async function renderSession(JSZip, templateBytes, session, info, students) {
    const zip = await JSZip.loadAsync(templateBytes);
    const templateXml = await zip.file("word/document.xml").async("string");
    const opening = templateXml.match(/<w:document\b[^>]*>/)[0];
    const sections = templateXml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g);
    const pages = byCompetency(session).map((g, i) => pageXml(i === 0, info, session, g.competency.name, g.slices, students));
    if (!pages.length) throw new Error(`Day ${session.number} has no learning outcomes.`);
    zip.file("word/document.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + opening + "<w:body>" + pages.join("") + sections[sections.length - 1] + "</w:body></w:document>");
    let core = await zip.file("docProps/core.xml").async("string");
    const stamp = new Date().toISOString().replace(/\.\d+Z$/, "Z");
    const t = esc(info.trainer.name);
    core = core.replace(/<dc:creator>[\s\S]*?<\/dc:creator>/, `<dc:creator>${t}</dc:creator>`)
      .replace(/<cp:lastModifiedBy>[\s\S]*?<\/cp:lastModifiedBy>/, `<cp:lastModifiedBy>${t}</cp:lastModifiedBy>`)
      .replace(/(<dcterms:created[^>]*>)[\s\S]*?(<\/dcterms:created>)/, `$1${stamp}$2`)
      .replace(/(<dcterms:modified[^>]*>)[\s\S]*?(<\/dcterms:modified>)/, `$1${stamp}$2`);
    zip.file("docProps/core.xml", core);
    return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  }

  function lamrFilename(info, session) {
    const p = dateParts(session.meeting.date);
    return `LAMR - Batch ${info.batchNumber} - Day ${session.number} - ${MONTHS[p.m - 1].slice(0, 3)} ${p.d} ${p.y}.docx`;
  }
  const trainingPlanFilename = (info) => `Training Plan - Batch ${info.batchNumber}.xlsx`;

  function validateInfo(info) {
    const missing = [];
    if (!info.tvi) missing.push("Name of TVI");
    if (!info.programTitle) missing.push("Qualification / Program Title");
    if (!info.rqmNo) missing.push("RQM No.");
    if (!Number.isInteger(info.batchNumber) || info.batchNumber < 1) missing.push("Batch Number");
    if (!info.trainer.name) missing.push("Name of Trainer");
    if (!info.checkedBy.name) missing.push("Checked by (LAMR)");
    if (!info.approvedBy.name) missing.push("Approved by (LAMR)");
    if (!info.planApprovedBy.name) missing.push("Approved by (Training Plan)");
    if (missing.length) throw new Error("Please fill in: " + missing.join(", ") + ".");
  }
  function validateStudents(students) {
    if (students.length < 1 || students.length > MAX_STUDENTS) throw new Error(`The roster must contain between 1 and ${MAX_STUDENTS} students; found ${students.length}.`);
    const names = students.map((s) => s.name.toLowerCase());
    if (new Set(names).size !== names.length) throw new Error("The student list contains duplicate names.");
  }

  const api = {
    MAX_STUDENTS, MODES, MONTHS, loadCatalog, parseDate, parseTime, formatTime, clock, normalizeMode, ordinal, formatHours,
    parseScheduleText, netMinutes, validateMeetings, buildSchedule, byCompetency, competencySlices, longDate, shortDate,
    weekdayName, isoDate, dateParts, renderSession, lamrFilename, trainingPlanFilename, validateInfo, validateStudents,
    batchLabel, loWidths, pageXml,
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.LAMR = api;
})(typeof window !== "undefined" ? window : globalThis);
