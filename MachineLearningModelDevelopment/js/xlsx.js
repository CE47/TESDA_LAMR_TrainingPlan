/* Excel I/O (ExcelJS): roster template, roster reader and the Training Plan workbook. */
(function (root) {
  "use strict";
  const L = typeof module !== "undefined" && module.exports ? require("./core.js") : root.LAMR;

  const SCHEDULE_ROWS = 60;
  const INFO_FIELDS = [
    ["tvi", "Name of TVI", null, "Appears in the LAMR and the Training Plan."],
    ["program", "Qualification / Program Title", null, "Appears in the LAMR and the Training Plan."],
    ["rqm", "RQM No.", null, "Training Plan header."],
    ["batch", "Batch Number", null, "Number only, for example 18. The LAMR shows it as 18th Batch."],
    ["trainer", "Name of Trainer", "Trainer", "LAMR 'Prepared by' and Training Plan 'Prepared by'."],
    ["checked", "Checked by (LAMR)", "School Registrar", "LAMR 'Checked by'."],
    ["approved", "Approved by (LAMR)", "School Administrator", "LAMR 'Approved by'."],
    ["plan_approved", "Approved by (Training Plan)", "Project Head", "Training Plan 'Approved by'."],
  ];
  const norm = (t) => String(t == null ? "" : t).toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
  const LOOKUP = { "rqm no": "rqm", rqm: "rqm", batch: "batch", tvi: "tvi", trainer: "trainer" };
  INFO_FIELDS.forEach(([key, label]) => (LOOKUP[norm(label)] = key));

  const utcDate = (iso) => { const p = L.dateParts(iso); return new Date(Date.UTC(p.y, p.m - 1, p.d)); };
  const utcTime = (min) => new Date(Date.UTC(1899, 11, 30, Math.floor(min / 60), min % 60));

  function plain(v) {
    if (v == null) return "";
    if (v instanceof Date) return v;
    if (typeof v === "object") {
      if (v.richText) return v.richText.map((r) => r.text).join("");
      if ("result" in v) return plain(v.result);
      if ("text" in v) return String(v.text);
    }
    return typeof v === "string" ? v.trim() : v;
  }
  const textOf = (v) => { const p = plain(v); return p instanceof Date ? "" : String(p).trim(); };

  function toDate(v, where) {
    const p = plain(v);
    if (p instanceof Date) return L.isoDate(p.getUTCFullYear(), p.getUTCMonth() + 1, p.getUTCDate());
    try { return L.parseDate(p); } catch (e) { throw new Error(`${where}: ${e.message}`); }
  }
  function toTime(v, where) {
    const p = plain(v);
    if (p instanceof Date) return p.getUTCHours() * 60 + p.getUTCMinutes();
    if (typeof p === "number" && p >= 0 && p < 1) return Math.round(p * 1440);
    try { return L.parseTime(p); } catch (e) { throw new Error(`${where}: ${e.message}`); }
  }

  // ------------------------------------------------------------ roster read
  async function readRoster(ExcelJS, data) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(data);
    const sheet = (name) => {
      const ws = wb.worksheets.find((w) => w.name.trim().toLowerCase() === name.toLowerCase());
      if (!ws) throw new Error(`The roster workbook has no '${name}' sheet. Download a fresh roster template.`);
      return ws;
    };
    return { info: readInfo(sheet("Info")), meetings: readSchedule(sheet("Schedule")), students: readStudents(sheet("Students")) };
  }

  function readInfo(ws) {
    const values = {};
    ws.eachRow({ includeEmpty: false }, (r, n) => {
      if (n < 2) return;
      const key = LOOKUP[norm(textOf(r.getCell(1).value))];
      if (key) values[key] = [textOf(r.getCell(2).value), textOf(r.getCell(3).value)];
    });
    const missing = INFO_FIELDS.filter(([k]) => !(values[k] && values[k][0])).map(([, label]) => label);
    if (missing.length) throw new Error("Info sheet: please fill in " + missing.join(", ") + ".");
    const batchNumber = parseInt(values.batch[0], 10);
    if (!Number.isFinite(batchNumber)) throw new Error(`Info sheet: Batch Number must be a number, found '${values.batch[0]}'.`);
    const defaults = Object.fromEntries(INFO_FIELDS.map(([k, , pos]) => [k, pos]));
    const person = (k) => ({ name: values[k][0], position: values[k][1] || defaults[k] || "" });
    return {
      tvi: values.tvi[0], programTitle: values.program[0], rqmNo: values.rqm[0], batchNumber,
      trainer: person("trainer"), checkedBy: person("checked"), approvedBy: person("approved"), planApprovedBy: person("plan_approved"),
    };
  }

  function readSchedule(ws) {
    const header = {};
    ws.getRow(1).eachCell((c, i) => (header[norm(textOf(c.value))] = i));
    const col = (...names) => {
      for (const n of names) if (header[n]) return header[n];
      throw new Error(`Schedule sheet needs a '${names[0]}' column in row 1.`);
    };
    const cDate = col("date"), cStart = col("start time", "start"), cEnd = col("end time", "end"), cType = col("type", "mode");
    const cHours = header["hours override optional"] || header["hours override"] || header["hours"] || null;
    const meetings = [];
    ws.eachRow({ includeEmpty: false }, (r, n) => {
      if (n < 2) return;
      const vals = [cDate, cStart, cEnd, cType].map((c) => plain(r.getCell(c).value));
      if (vals.every((v) => v === "")) return;
      const where = `Schedule row ${n}`;
      if (vals.some((v) => v === "")) throw new Error(`${where}: Date, Start Time, End Time and Type are all required.`);
      let override = null;
      if (cHours) {
        const h = textOf(r.getCell(cHours).value);
        if (h !== "") { override = Number(h); if (!(override > 0)) throw new Error(`${where}: Hours override must be a number greater than zero.`); }
      }
      meetings.push({ date: toDate(vals[0], where), start: toTime(vals[1], where), end: toTime(vals[2], where), mode: L.normalizeMode(textOf(vals[3])), hoursOverride: override });
    });
    return meetings;
  }

  function readStudents(ws) {
    const header = {};
    ws.getRow(1).eachCell((c, i) => (header[norm(textOf(c.value))] = i));
    const cName = header.student || header.name || header.learner, cStatus = header.status;
    if (!cName || !cStatus) throw new Error("Students sheet needs the headers Student and Status in row 1.");
    const students = [];
    ws.eachRow({ includeEmpty: false }, (r, n) => {
      if (n < 2) return;
      const name = textOf(r.getCell(cName).value).replace(/\s+/g, " "), status = textOf(r.getCell(cStatus).value).replace(/\s+/g, " ").toLowerCase();
      if (!name && !status) return;
      if (!name || !status) throw new Error(`Students row ${n}: Student and Status are both required.`);
      if (status !== "competent" && status !== "not competent") throw new Error(`Students row ${n}: Status must be Competent or Not Competent.`);
      students.push({ name, competent: status === "competent" });
    });
    return students;
  }

  // ------------------------------------------------------- roster template
  const HEAD_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
  const INPUT_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" } };
  const THIN = { style: "thin", color: { argb: "FFBFBFBF" } };
  const BOX = { left: THIN, right: THIN, top: THIN, bottom: THIN };

  function styleHeader(ws, columns) {
    for (let c = 1; c <= columns; c++) {
      const cell = ws.getCell(1, c);
      cell.font = { name: "Arial", bold: true, color: { argb: "FFFFFFFF" }, size: 10 };
      cell.fill = HEAD_FILL; cell.border = BOX;
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    }
    ws.getRow(1).height = 24;
  }

  async function writeRosterTemplate(ExcelJS, info, meetings, students, requiredHours) {
    const wb = new ExcelJS.Workbook();
    // Info
    let ws = wb.addWorksheet("Info");
    ws.addRow(["Field", "Value", "Position / Title", "Used in"]);
    styleHeader(ws, 4);
    const initial = {
      tvi: [info.tvi], program: [info.programTitle], rqm: [info.rqmNo], batch: [info.batchNumber],
      trainer: [info.trainer.name, info.trainer.position], checked: [info.checkedBy.name, info.checkedBy.position],
      approved: [info.approvedBy.name, info.approvedBy.position], plan_approved: [info.planApprovedBy.name, info.planApprovedBy.position],
    };
    INFO_FIELDS.forEach(([key, label, , hint], i) => {
      const [value, position] = initial[key];
      const r = ws.addRow([label, value, position == null ? null : position, hint]);
      r.eachCell({ includeEmpty: true }, (c) => { c.font = { name: "Arial", size: 10 }; c.border = BOX; c.alignment = { vertical: "middle", wrapText: true }; });
      r.getCell(1).font = { name: "Arial", size: 10, bold: true };
      r.getCell(2).fill = INPUT_FILL;
      if (position != null) r.getCell(3).fill = INPUT_FILL;
      r.getCell(4).font = { name: "Arial", size: 9, italic: true, color: { argb: "FF595959" } };
      if (key === "batch") r.getCell(2).alignment = { horizontal: "left", vertical: "middle" };
    });
    [32, 48, 24, 58].forEach((w, i) => (ws.getColumn(i + 1).width = w));
    ws.views = [{ state: "frozen", ySplit: 1 }];

    // Schedule
    ws = wb.addWorksheet("Schedule");
    ws.addRow(["Date", "Start Time", "End Time", "Type", "Hours Override (optional)", "Day #", "Weekday", "Training Hours (auto)"]);
    styleHeader(ws, 8);
    const last = SCHEDULE_ROWS + 1;
    for (let r = 2; r <= last; r++) {
      const m = meetings[r - 2];
      const row = ws.getRow(r);
      row.getCell(1).value = m ? utcDate(m.date) : null;
      row.getCell(2).value = m ? utcTime(m.start) : null;
      row.getCell(3).value = m ? utcTime(m.end) : null;
      row.getCell(4).value = m ? m.mode : null;
      row.getCell(5).value = m && m.hoursOverride != null ? m.hoursOverride : null;
      row.getCell(6).value = { formula: `IF(A${r}="","",COUNT($A$2:A${r}))` };
      row.getCell(7).value = { formula: `IF(A${r}="","",TEXT(A${r},"dddd"))` };
      row.getCell(8).value = { formula: `IF(OR(A${r}="",B${r}="",C${r}=""),"",IF(E${r}<>"",E${r},ROUND((C${r}-B${r})*24-IF((C${r}-B${r})*24>5,1,0),2)))` };
      for (let c = 1; c <= 8; c++) {
        const cell = row.getCell(c);
        cell.font = { name: "Arial", size: 10 }; cell.border = BOX; cell.alignment = { horizontal: "center", vertical: "middle" };
        if (c <= 5) cell.fill = INPUT_FILL;
      }
      row.getCell(1).numFmt = "mmm d, yyyy";
      row.getCell(2).numFmt = "h:mm AM/PM";
      row.getCell(3).numFmt = "h:mm AM/PM";
      row.getCell(4).dataValidation = { type: "list", allowBlank: true, formulae: ['"' + L.MODES.join(",") + '"'], showErrorMessage: true, errorTitle: "Type", error: "Choose F2F, Online, Blended or Distance." };
    }
    const bold = { name: "Arial", size: 10, bold: true };
    ws.getCell("I2").value = "Required training hours"; ws.getCell("J2").value = requiredHours;
    ws.getCell("I3").value = "Scheduled hours"; ws.getCell("J3").value = { formula: `SUM(H2:H${last})` };
    ws.getCell("I4").value = "Status";
    ws.getCell("J4").value = { formula: 'IF(J3>=J2,IF(J3=J2,"OK - exact fit","OK - "&(J3-J2)&" hr(s) will not be needed"),"SHORT by "&(J2-J3)&" hr(s)")' };
    ["I2", "J2", "I3", "J3", "I4", "J4"].forEach((a) => { ws.getCell(a).font = bold; });
    [
      "How to fill in this sheet",
      "One row per meeting day, one row per date.",
      "Date, Start Time, End Time and Type are required.",
      "Type: F2F, Online, Blended or Distance.",
      "Training hours = End - Start, minus 1 hour when the span is longer than 5 hours.",
      "Use 'Hours Override' only when a day's hours differ from that rule.",
      "Columns F to H and J2:J4 are calculated and are not read by the generator.",
    ].forEach((t, i) => { const c = ws.getCell(7 + i, 9); c.value = t; c.font = { name: "Arial", size: 9, bold: i === 0, italic: i > 0, color: { argb: "FF595959" } }; });
    [16, 13, 13, 12, 16, 8, 13, 14, 26, 34].forEach((w, i) => (ws.getColumn(i + 1).width = w));
    ws.views = [{ state: "frozen", ySplit: 1 }];

    // Students
    ws = wb.addWorksheet("Students");
    ws.addRow(["Student", "Status"]);
    styleHeader(ws, 2);
    for (let i = 0; i < L.MAX_STUDENTS; i++) {
      const s = students[i];
      const r = ws.getRow(i + 2);
      r.getCell(1).value = s ? s.name : null;
      r.getCell(2).value = s ? (s.competent ? "Competent" : "Not Competent") : null;
      for (const c of [1, 2]) { const cell = r.getCell(c); cell.font = { name: "Arial", size: 10 }; cell.border = BOX; cell.fill = INPUT_FILL; }
      r.getCell(2).dataValidation = { type: "list", allowBlank: true, formulae: ['"Competent,Not Competent"'], showErrorMessage: true, errorTitle: "Status", error: "Choose Competent or Not Competent." };
    }
    ws.getColumn(1).width = 52; ws.getColumn(2).width = 18;
    ws.getCell("D1").value = `Up to ${L.MAX_STUDENTS} students, in the order they should appear (Lastname, Firstname, MI).`;
    ws.getCell("D1").font = { name: "Arial", size: 9, italic: true, color: { argb: "FF595959" } };
    ws.views = [{ state: "frozen", ySplit: 1 }];
    return wb.xlsx.writeBuffer();
  }

  // ---------------------------------------------------------- training plan
  const HIGHLIGHT = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
  const T = { style: "thin" };
  const TBOX = { left: T, right: T, top: T, bottom: T };
  const colLetter = (n) => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const hoursValue = (min) => { const h = min / 60; return Number.isInteger(h) ? h : Math.round(h * 100) / 100; };

  async function writeTrainingPlan(ExcelJS, schedule, info, catalog) {
    const sessions = schedule.sessions;
    if (!sessions.length) throw new Error("There are no sessions to put in the training plan.");
    const wb = new ExcelJS.Workbook();
    wb.creator = info.trainer.name; wb.lastModifiedBy = info.trainer.name;
    const ws = wb.addWorksheet("Sheet1", { views: [{ zoomScale: 125 }] });
    ws.pageSetup = { orientation: "landscape", paperSize: 9, scale: 63, horizontalCentered: true, margins: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 } };

    const FIRST_GRID = 10, n = sessions.length, lastGrid = FIRST_GRID + n - 1, statusCol = lastGrid + 1;
    [5, 50.33, 12.66, 12, 11.33, 9.5, 9.5, 9.66, 18.5].forEach((w, i) => (ws.getColumn(i + 1).width = w));
    for (let c = FIRST_GRID; c <= lastGrid; c++) ws.getColumn(c).width = c === FIRST_GRID ? 5.66 : 5.83;
    ws.getColumn(statusCol).width = 14.5;

    const arial = (size = 10.5, bold = false) => ({ name: "Arial", size, bold });
    const set = (addr, value, font, alignment, border, numFmt) => {
      const c = ws.getCell(addr);
      c.value = value; c.font = font;
      if (alignment) c.alignment = alignment;
      if (border) c.border = border;
      if (numFmt) c.numFmt = numFmt;
      return c;
    };
    const sc = statusCol;

    ws.mergeCells(1, 1, 1, sc);
    set("A1", "TRAINING PLAN", arial(12, true), { horizontal: "center" });
    ws.getRow(1).height = 15;
    const duration = `${L.longDate(sessions[0].meeting.date)} - ${L.longDate(sessions[n - 1].meeting.date)}`;
    [["TVI:", info.tvi], ["QUALIFICATION:", info.programTitle], ["RQM NO:", info.rqmNo], ["TRAINING DURATION:", duration], ["NAME OF TRAINER:", info.trainer.name]]
      .forEach(([label, value], i) => {
        const r = 3 + i;
        set(`A${r}`, label, arial(10.5, true));
        ws.mergeCells(r, 3, r, 9);
        for (let c = 3; c <= 9; c++) ws.getCell(r, c).border = { bottom: T };
        set(`C${r}`, value, arial(), { horizontal: "center" }, { bottom: T });
        ws.getRow(r).height = 21;
      });
    ws.getRow(8).height = 7.5;

    // headers
    const head = { horizontal: "center", vertical: "middle", wrapText: true };
    const mergeHead = (r1, c1, r2, c2, text) => {
      ws.mergeCells(r1, c1, r2, c2);
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) ws.getCell(r, c).border = TBOX;
      set(`${colLetter(c1)}${r1}`, text, arial(10.5, true), head, TBOX);
    };
    mergeHead(9, 1, 10, 1, "NO");
    mergeHead(9, 2, 10, 2, "CURRICULUM OUTLINE");
    mergeHead(9, 3, 9, 5, "DATE");
    mergeHead(9, 6, 9, 8, "TIME");
    mergeHead(9, 9, 10, 9, "VENUE\n(area based on submitted absorbtive capacity)");
    if (n > 1) mergeHead(9, FIRST_GRID, 9, lastGrid, "DATE"); else set(`${colLetter(FIRST_GRID)}9`, "DATE", arial(10.5, true), head, TBOX);
    mergeHead(9, sc, 10, sc, "STATUS");
    ["Start", "Finished", "No. of Days", "From", "To", "No. of Hours"].forEach((t, i) => set(`${colLetter(3 + i)}10`, t, arial(10.5, true), head, TBOX));
    sessions.forEach((s, i) => set(`${colLetter(FIRST_GRID + i)}10`, utcDate(s.meeting.date), arial(10.5, true), { vertical: "middle", wrapText: true }, TBOX, "d-mmm"));
    ws.getRow(9).height = 15; ws.getRow(10).height = 54;

    const border = (r) => { for (let c = 1; c <= sc; c++) ws.getCell(r, c).border = TBOX; };
    const colOf = {}; sessions.forEach((s, i) => (colOf[s.number] = FIRST_GRID + i));
    let r = 11; const firstBody = r;
    let sumDays = 0, sumHours = 0;
    for (const category of catalog.categories) {
      border(r);
      set(`B${r}`, category, arial(9, true), { vertical: "middle" }, TBOX);
      ws.getRow(r).height = 18.75;
      r++;
      for (const comp of catalog.competencies.filter((c) => c.category === category)) {
        border(r);
        set(`A${r}`, comp.number, arial(), { horizontal: "center", vertical: "middle" }, TBOX);
        set(`B${r}`, comp.name, { name: "Arial Narrow", size: 9 }, { vertical: "middle", wrapText: true }, TBOX);
        if (comp.name.length > 60) ws.getRow(r).height = 26;
        const parts = L.competencySlices(schedule, comp);
        if (parts.length) {
          const dates = parts.map((p) => p.session.meeting.date).sort();
          const minutes = parts.reduce((a, p) => a + p.parts.reduce((x, s) => x + s.minutes, 0), 0);
          const modes = [...new Set(parts.map((p) => p.session.meeting.mode).filter(Boolean))];
          const mode = modes.length === 1 ? modes[0] : "Blended";
          const hours = hoursValue(minutes), days = Math.round((hours / 8) * 10) / 10;
          sumDays += days; sumHours += hours;
          const small = { name: "Arial Narrow", size: 10 }, mid = { horizontal: "center", vertical: "middle" };
          set(`C${r}`, utcDate(dates[0]), small, mid, TBOX, "mm-dd-yy");
          set(`D${r}`, utcDate(dates[dates.length - 1]), small, mid, TBOX, "mm-dd-yy");
          set(`E${r}`, { formula: `ROUND(H${r}/8,1)`, result: days }, small, { ...mid, wrapText: true }, TBOX);
          set(`F${r}`, L.clock(Math.min(...parts.map((p) => p.session.meeting.start))), small, mid, TBOX);
          set(`G${r}`, L.clock(Math.max(...parts.map((p) => p.session.effectiveEnd))), small, mid, TBOX);
          set(`H${r}`, hours, small, { ...mid, wrapText: true }, TBOX);
          set(`I${r}`, mode, small, mid, TBOX);
          for (const p of parts) ws.getCell(r, colOf[p.session.number]).fill = HIGHLIGHT;
        }
        r++;
      }
    }
    const lastBody = r - 1;
    border(r);
    set(`B${r}`, "TOTAL", arial(9, true), { vertical: "middle" }, TBOX);
    set(`E${r}`, { formula: `SUM(E${firstBody}:E${lastBody})`, result: Math.round(sumDays * 10) / 10 }, arial(10.5, true), { horizontal: "center", vertical: "middle" }, TBOX);
    set(`H${r}`, { formula: `SUM(H${firstBody}:H${lastBody})`, result: sumHours }, arial(10.5, true), { horizontal: "center", vertical: "middle" }, TBOX);
    ws.getRow(r).height = 30;

    const b = r + 1;
    set(`A${b}`, "*** Specify date in the date column/ Darken Specific cell corresponding to the training duration of each ", arial());
    set(`B${b + 1}`, "Prepared by:", arial()); set(`I${b + 1}`, "Approved by:", arial(), { horizontal: "left" });
    ws.getRow(b + 2).height = 23;
    ws.mergeCells(b + 3, 2, b + 3, 5); ws.mergeCells(b + 3, 9, b + 3, 12);
    for (let c = 2; c <= 5; c++) ws.getCell(b + 3, c).border = { bottom: T };
    for (let c = 9; c <= 12; c++) ws.getCell(b + 3, c).border = { bottom: T };
    set(`B${b + 3}`, info.trainer.name, arial(10, true), { horizontal: "left" }, { bottom: T });
    set(`I${b + 3}`, info.planApprovedBy.name, arial(), { horizontal: "left" }, { bottom: T });
    set(`B${b + 4}`, info.trainer.position || "Trainer", arial());
    set(`I${b + 4}`, info.planApprovedBy.position, arial(), { horizontal: "left" });
    set(`B${b + 5}`, "Date:", arial()); set(`I${b + 5}`, "Date:", arial(), { horizontal: "left" });
    return wb.xlsx.writeBuffer();
  }

  const api = { readRoster, writeRosterTemplate, writeTrainingPlan, INFO_FIELDS };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.LAMR_XLSX = api;
})(typeof window !== "undefined" ? window : globalThis);
