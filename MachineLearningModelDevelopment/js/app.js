(function () {
  "use strict";
  const L = window.LAMR, X = window.LAMR_XLSX;
  const catalog = L.loadCatalog(window.LAMR_CATALOG);
  const templateBytes = Uint8Array.from(atob(window.LAMR_TEMPLATE_B64), (c) => c.charCodeAt(0));
  const $ = (id) => document.getElementById(id);
  const STORE = "lamr-generator-ml-model-dev-v1"; // separate from the other generator on the same github.io domain

  const defaults = {
    info: {
      tvi: "AMA Computer University, Inc.", program: catalog.programTitle, rqm: "", batch: 18,
      trainer: "Dr. Gerard Nathaniel C. Ngo", trainerPos: "Trainer", checked: "Dr. Buena Gracia Canzana", checkedPos: "School Registrar",
      approved: "Jesus B Alberto", approvedPos: "School Administrator", planApproved: "Darwin V. Dominguez", planApprovedPos: "Project Head",
    },
    meetings: L.parseScheduleText([
      "Nov 30, 2026 - 8:00 AM - 5:00 PM - F2F",
      "Dec 1, 2026 - 8:00 AM - 5:00 PM - Blended",
      "Dec 2, 2026 - 8:00 AM - 5:00 PM - Blended",
      "Dec 3, 2026 - 8:00 AM - 5:00 PM - Blended",
      "Dec 4, 2026 - 8:00 AM - 5:00 PM - Blended",
      "Dec 7, 2026 - 8:00 AM - 5:00 PM - Blended",
      "Dec 8, 2026 - 8:00 AM - 5:00 PM - Blended",
      "Dec 9, 2026 - 8:00 AM - 5:00 PM - F2F",
      "Dec 10, 2026 - 8:00 AM - 5:00 PM - F2F",
      "Dec 11, 2026 - 8:00 AM - 5:00 PM - F2F",
      "Dec 14, 2026 - 8:00 AM - 5:00 PM - F2F",
      "Dec 15, 2026 - 8:00 AM - 5:00 PM - F2F",
      "Dec 16, 2026 - 8:00 AM - 5:00 PM - F2F",
      "Dec 17, 2026 - 8:00 AM - 5:00 PM - F2F",
      "Dec 18, 2026 - 8:00 AM - 10:00 AM - F2F",
    ].join("\n")),
    students: [],
  };
  let state = load();
  let last = null; // last generated result

  function load() {
    try { const s = JSON.parse(localStorage.getItem(STORE)); if (s && s.info) return { ...defaults, ...s, info: { ...defaults.info, ...s.info } }; } catch (e) { /* ignore */ }
    return JSON.parse(JSON.stringify(defaults));
  }
  const save = () => { try { localStorage.setItem(STORE, JSON.stringify(state)); } catch (e) { /* ignore */ } };

  // ------------------------------------------------------------------ info
  const infoIds = Object.keys(defaults.info);
  infoIds.forEach((id) => {
    $(id).value = state.info[id];
    $(id).addEventListener("input", () => { state.info[id] = $(id).value; save(); });
  });
  function readInfo() {
    const v = (id) => String(state.info[id] == null ? "" : state.info[id]).trim();
    const person = (n, p) => ({ name: v(n), position: v(p) });
    return {
      tvi: v("tvi"), programTitle: v("program"), rqmNo: v("rqm"), batchNumber: parseInt(v("batch"), 10),
      trainer: person("trainer", "trainerPos"), checkedBy: person("checked", "checkedPos"),
      approvedBy: person("approved", "approvedPos"), planApprovedBy: person("planApproved", "planApprovedPos"),
    };
  }
  function fillInfo(info) {
    const map = {
      tvi: info.tvi, program: info.programTitle, rqm: info.rqmNo, batch: info.batchNumber,
      trainer: info.trainer.name, trainerPos: info.trainer.position, checked: info.checkedBy.name, checkedPos: info.checkedBy.position,
      approved: info.approvedBy.name, approvedPos: info.approvedBy.position, planApproved: info.planApprovedBy.name, planApprovedPos: info.planApprovedBy.position,
    };
    for (const [id, value] of Object.entries(map)) { state.info[id] = value; $(id).value = value; }
  }

  // -------------------------------------------------------------- schedule
  const timeValue = (m) => (m == null ? "" : `${String(Math.floor(m / 60)).padStart(2, "0")}:${String(m % 60).padStart(2, "0")}`);
  const timeMinutes = (s) => (s ? Number(s.slice(0, 2)) * 60 + Number(s.slice(3, 5)) : null);

  function renderSchedule() {
    const body = $("schedule").tBodies[0];
    body.innerHTML = "";
    state.meetings.forEach((m, i) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `<td class="num">${i + 1}</td>
        <td><input type="date" value="${m.date || ""}"></td>
        <td><input type="time" value="${timeValue(m.start)}"></td>
        <td><input type="time" value="${timeValue(m.end)}"></td>
        <td><select>${L.MODES.map((x) => `<option${x === m.mode ? " selected" : ""}>${x}</option>`).join("")}</select></td>
        <td><input type="number" min="0" step="0.5" value="${m.hoursOverride == null ? "" : m.hoursOverride}" placeholder="auto"></td>
        <td class="hrs"></td>
        <td><button type="button" class="icon" title="Remove">&times;</button></td>`;
      const [date, start, end] = tr.querySelectorAll("input");
      const mode = tr.querySelector("select"), over = tr.querySelectorAll("input")[3];
      const update = () => {
        m.date = date.value || null; m.start = timeMinutes(start.value); m.end = timeMinutes(end.value);
        m.mode = mode.value; m.hoursOverride = over.value === "" ? null : Number(over.value);
        tr.querySelector(".hrs").textContent = hoursText(m);
        save(); updateSummary();
      };
      [date, start, end, mode, over].forEach((el) => el.addEventListener("input", update));
      tr.querySelector("button").addEventListener("click", () => { state.meetings.splice(i, 1); save(); renderSchedule(); });
      tr.querySelector(".hrs").textContent = hoursText(m);
      body.appendChild(tr);
    });
    updateSummary();
  }
  function hoursText(m) {
    if (m.start == null || m.end == null || m.end <= m.start) return "";
    return L.formatHours(L.netMinutes(m)).replace(/hrs?$/, "");
  }
  function updateSummary() {
    const valid = state.meetings.filter((m) => m.start != null && m.end != null && m.end > m.start);
    const minutes = valid.reduce((a, m) => a + L.netMinutes(m), 0);
    const need = catalog.totalMinutes, el = $("hoursSummary");
    const f = (x) => L.formatHours(x);
    if (!valid.length) { el.textContent = `Required: ${f(need)}. No meetings yet.`; el.className = "summary"; return; }
    if (minutes < need) { el.textContent = `Scheduled ${f(minutes)} of ${f(need)} required. Short by ${f(need - minutes)}.`; el.className = "summary warn"; }
    else if (minutes === need) { el.textContent = `Scheduled ${f(minutes)}. Exact fit.`; el.className = "summary ok"; }
    else { el.textContent = `Scheduled ${f(minutes)} of ${f(need)} required. Meetings beyond the needed hours will not get a LAMR.`; el.className = "summary ok"; }
  }
  $("addMeeting").addEventListener("click", () => {
    const prev = state.meetings[state.meetings.length - 1];
    let date = null;
    if (prev && prev.date) { const d = L.dateParts(prev.date); const n = new Date(Date.UTC(d.y, d.m - 1, d.d + 1)); date = L.isoDate(n.getUTCFullYear(), n.getUTCMonth() + 1, n.getUTCDate()); }
    state.meetings.push({ date, start: prev ? prev.start : 480, end: prev ? prev.end : 1020, mode: prev ? prev.mode : "F2F", hoursOverride: null });
    save(); renderSchedule();
  });
  $("clearMeetings").addEventListener("click", () => { state.meetings = []; save(); renderSchedule(); });
  $("applySchedule").addEventListener("click", () => {
    try { state.meetings = L.parseScheduleText($("pasteSchedule").value); save(); renderSchedule(); message("Schedule replaced.", "ok"); }
    catch (e) { message(e.message, "err"); }
  });

  // -------------------------------------------------------------- students
  function renderStudents() {
    const body = $("students").tBodies[0];
    body.innerHTML = "";
    state.students.forEach((s, i) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `<td class="num">${i + 1}</td><td><input></td>
        <td><select><option>Competent</option><option>Not Competent</option></select></td>
        <td><button type="button" class="icon" title="Remove">&times;</button></td>`;
      const input = tr.querySelector("input"), select = tr.querySelector("select");
      input.value = s.name; select.value = s.competent ? "Competent" : "Not Competent";
      input.addEventListener("input", () => { s.name = input.value; save(); });
      select.addEventListener("input", () => { s.competent = select.value === "Competent"; save(); });
      tr.querySelector("button").addEventListener("click", () => { state.students.splice(i, 1); save(); renderStudents(); });
      body.appendChild(tr);
    });
  }
  $("addStudent").addEventListener("click", () => {
    if (state.students.length >= L.MAX_STUDENTS) return message(`The LAMR table holds at most ${L.MAX_STUDENTS} students.`, "err");
    state.students.push({ name: "", competent: true }); save(); renderStudents();
  });
  $("clearStudents").addEventListener("click", () => { state.students = []; save(); renderStudents(); });
  $("applyStudents").addEventListener("click", () => {
    const list = [];
    for (const raw of $("pasteStudents").value.split(/\r?\n/)) {
      const line = raw.trim();
      if (!line) continue;
      const m = line.match(/^(.*?)\s*[|\t]\s*(competent|not competent)\s*$/i);
      list.push(m ? { name: m[1].trim(), competent: m[2].toLowerCase() === "competent" } : { name: line.replace(/\s+/g, " "), competent: true });
    }
    if (list.length > L.MAX_STUDENTS) return message(`Found ${list.length} names; the LAMR table holds at most ${L.MAX_STUDENTS}.`, "err");
    state.students = list; save(); renderStudents(); message("Students replaced.", "ok");
  });

  // ------------------------------------------------------------ roster I/O
  function download(name, data, type) {
    const url = URL.createObjectURL(new Blob([data], { type }));
    const a = document.createElement("a");
    a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }
  const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

  $("downloadRoster").addEventListener("click", async () => {
    try {
      const info = readInfo();
      if (!Number.isInteger(info.batchNumber)) info.batchNumber = 1;
      const meetings = state.meetings.filter((m) => m.date && m.start != null && m.end != null);
      const buf = await X.writeRosterTemplate(ExcelJS, info, meetings, state.students.filter((s) => s.name.trim()), catalog.totalMinutes / 60);
      download("roster.xlsx", buf, XLSX_TYPE);
    } catch (e) { message(e.message, "err"); }
  });
  $("loadRoster").addEventListener("change", async (ev) => {
    const file = ev.target.files[0];
    if (!file) return;
    try {
      const roster = await X.readRoster(ExcelJS, await file.arrayBuffer());
      fillInfo(roster.info); state.meetings = roster.meetings; state.students = roster.students;
      save(); renderSchedule(); renderStudents(); message(`Loaded ${file.name}: ${roster.meetings.length} meetings, ${roster.students.length} students.`, "ok");
    } catch (e) { message(e.message, "err"); }
    ev.target.value = "";
  });

  // -------------------------------------------------------------- generate
  function message(text, kind) { const el = $("message"); el.textContent = text; el.className = kind || ""; }

  $("generate").addEventListener("click", () => {
    $("result").hidden = true; last = null;
    try {
      const info = readInfo();
      L.validateInfo(info);
      const students = state.students.map((s) => ({ name: s.name.trim().replace(/\s+/g, " "), competent: s.competent })).filter((s) => s.name);
      L.validateStudents(students);
      L.validateMeetings(state.meetings);
      const schedule = L.buildSchedule(catalog, state.meetings);
      last = { info, students, schedule };
      showPreview(schedule);
      let text = `${schedule.sessions.length} LAMR files and the Training Plan are ready.`;
      let kind = "ok";
      for (const m of schedule.unused) text += `\nNote: ${L.shortDate(m.date)} is not needed. The curriculum is complete before it, so it has no LAMR and is not in the plan.`;
      if (schedule.shortfall) { text += `\nWARNING: the schedule offers ${L.formatHours(schedule.capacity)} but the curriculum needs ${L.formatHours(catalog.totalMinutes)}. ${L.formatHours(schedule.shortfall)} of the last unit(s) is not covered.`; kind = "warn"; }
      message(text, kind);
      $("result").hidden = false;
    } catch (e) { message(e.message, "err"); }
  });

  function showPreview(schedule) {
    let html = "<table><thead><tr><th>Day</th><th>Date</th><th>Time</th><th>Type</th><th>Hours</th><th>Units of competency and learning outcomes</th></tr></thead><tbody>";
    for (const s of schedule.sessions) {
      const m = s.meeting;
      const detail = L.byCompetency(s).map((g) => `<b>${g.competency.number}.</b> ${esc(g.competency.name)}: LO ${g.slices.map((x) => `${x.outcome.id} (${L.formatHours(x.minutes)})`).join(", ")}`).join("<br>");
      html += `<tr><td>${s.number}</td><td>${L.weekdayName(m.date).slice(0, 3)} ${L.shortDate(m.date)}</td><td>${L.formatTime(m.start)} - ${L.formatTime(m.end)}</td><td>${esc(m.mode)}</td><td>${L.formatHours(s.minutes)}</td><td>${detail}</td></tr>`;
    }
    $("preview").innerHTML = html + "</tbody></table>";
  }
  const esc = (t) => String(t).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

  $("downloadPlan").addEventListener("click", async () => {
    if (!last) return;
    try { download(L.trainingPlanFilename(last.info), await X.writeTrainingPlan(ExcelJS, last.schedule, last.info, catalog), XLSX_TYPE); }
    catch (e) { message(e.message, "err"); }
  });
  $("downloadZip").addEventListener("click", async () => {
    if (!last) return;
    const button = $("downloadZip");
    button.disabled = true; button.textContent = "Building...";
    try {
      const zip = new JSZip();
      for (const s of last.schedule.sessions) zip.file(L.lamrFilename(last.info, s), await L.renderSession(JSZip, templateBytes, s, last.info, last.students));
      zip.file(L.trainingPlanFilename(last.info), await X.writeTrainingPlan(ExcelJS, last.schedule, last.info, catalog));
      download(`Batch ${last.info.batchNumber} - LAMR and Training Plan.zip`, await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }), "application/zip");
    } catch (e) { message(e.message, "err"); }
    button.disabled = false; button.textContent = "Download all (ZIP)";
  });

  renderSchedule();
  renderStudents();
})();
