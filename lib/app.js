(function () {
  "use strict";
  const C = window.LocoCore;
  const $ = (id) => document.getElementById(id);
  const state = { p1: [], p2: [], outputs: [], running: false };

  const logEl = $("log");
  function log(msg, cls) {
    const line = document.createElement("div");
    if (cls) line.className = cls;
    line.textContent = msg;
    logEl.appendChild(line);
    logEl.scrollTop = logEl.scrollHeight;
  }
  const tick = () => new Promise((r) => setTimeout(r, 0));

  function pick(inputId, key, labelId) {
    $(inputId).addEventListener("change", (e) => {
      const files = Array.from(e.target.files || []);
      state[key] = files.map((f) => ({ path: f.webkitRelativePath || f.name, file: f }));
      const top = files.length && files[0].webkitRelativePath ? files[0].webkitRelativePath.split("/")[0] : "";
      const excel = files.filter((f) => C.isExcel(f.name)).length;
      $(labelId).textContent = files.length ? `${top} \u2014 ${files.length} files, ${excel} Excel` : "No folder selected";
      updateButton();
    });
  }
  function updateButton() { $("start").disabled = state.running || !state.p1.length || !state.p2.length; }
  pick("p1", "p1", "p1label");
  pick("p2", "p2", "p2label");

  // ---- reading workbooks with SheetJS (handles .xls, .xlsx, .xlsm) ----
  const EPOCH = Date.UTC(1899, 11, 30);
  const looksLikeDateFormat = (z) => {
    if (!z || z === "General") return false;
    try { if (XLSX.SSF && XLSX.SSF.is_date) return !!XLSX.SSF.is_date(z); } catch (e) { /* fall through */ }
    return /[dmyhs]/i.test(String(z).replace(/"[^"]*"|\[[^\]]*\]|\\./g, ""));
  };
  function sheetToRows(ws, date1904) {
    if (!ws || !ws["!ref"]) return [];
    const ref = XLSX.utils.decode_range(ws["!ref"]);
    const rows = [];
    for (let r = 0; r <= ref.e.r; r++) {
      const arr = [];
      for (let c = 0; c <= ref.e.c; c++) {
        const cell = ws[XLSX.utils.encode_cell({ r, c })];
        if (!cell || cell.v === undefined || cell.v === null || cell.v === "") { arr.push(null); continue; }
        if (cell.t === "n" && looksLikeDateFormat(cell.z)) {
          // Date/time-formatted number -> Date whose UTC fields are the Excel clock values.
          arr.push(new Date(Math.round(EPOCH + (cell.v + (date1904 ? 1462 : 0)) * 86400000)));
        } else if (cell.t === "d" && cell.v instanceof Date) arr.push(cell.v);
        else if (cell.t === "e") arr.push(cell.w || null);
        else arr.push(cell.v);
      }
      rows.push(arr);
    }
    return rows;
  }
  async function loadSheets(file) {
    const wb = XLSX.read(new Uint8Array(await file.arrayBuffer()), { type: "array", cellNF: true, cellDates: false });
    const date1904 = !!(wb.Workbook && wb.Workbook.WBProps && wb.Workbook.WBProps.date1904);
    return wb.SheetNames.map((name) => ({ title: name, rows: sheetToRows(wb.Sheets[name], date1904) }));
  }

  // ---- writing workbooks ----
  const FILL = (argb) => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
  const GREEN = FILL("FFE2F0D9"), RED = FILL("FFFCE4D6"), YELLOW = FILL("FFFFF2CC"), HEAD = FILL("FF1F4E78");

  async function buildWorkbook(plan) {
    const { loco, direction, trails: ordered, records, description, rollover } = plan;
    const wb = new ExcelJS.Workbook();
    const data = wb.addWorksheet("Merged Data");
    const { headers, mappings } = C.headerLayout(ordered);
    const nOrig = headers.length;
    const total = nOrig + C.METADATA_HEADERS.length;
    data.addRow(headers.concat(C.METADATA_HEADERS));
    const layout = new Map();
    ordered.forEach((t, i) => t.records.forEach((r) => layout.set(r, mappings[i])));
    for (const rec of records) {
      const row = new Array(nOrig).fill(null);
      (layout.get(rec) || []).forEach((dest, src) => { if (src < rec.values.length) row[dest] = rec.values[src]; });
      data.addRow(row.concat([rec.parent, rec.source, rec.folderId, rec.verifiedId, rec.matchStatus, rec.matchId,
        rec.matchedTime, rec.timeDifference, rec.directionVerified, rec.verificationStatus]));
    }
    data.views = [{ state: "frozen", ySplit: 1 }];
    data.autoFilter = { from: { row: 1, column: 1 }, to: { row: data.rowCount, column: total } };
    const timeCols = new Set();
    ordered.forEach((t, i) => { if (t.width >= 2) timeCols.add(mappings[i][1] + 1); });
    for (let c = 1; c <= total; c++) {
      const cell = data.getRow(1).getCell(c);
      cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
      cell.fill = HEAD;
      cell.alignment = { wrapText: true, vertical: "middle" };
    }
    for (let r = 2; r <= data.rowCount; r++) {
      const row = data.getRow(r);
      const fill = row.getCell(nOrig + 5).value === "MATCH" ? GREEN : RED;
      for (let c = 1; c <= total; c++) {
        const cell = row.getCell(c);
        cell.fill = fill;
        if (timeCols.has(c)) cell.numFmt = "hh:mm:ss";
      }
      const diff = row.getCell(nOrig + 8);
      diff.fill = YELLOW; diff.numFmt = "0.000";
    }
    for (let c = 1; c <= total; c++) {
      let max = 10;
      for (let r = 1; r <= Math.min(data.rowCount, 500); r++) {
        const v = data.getRow(r).getCell(c).value;
        const len = v === null || v === undefined ? 0 : (v instanceof Date ? 10 : String(v).length);
        if (len + 2 > max) max = len + 2;
      }
      data.getColumn(c).width = Math.min(max, 40);
    }

    const sum = wb.addWorksheet("Summary");
    const p1 = ordered.filter((t) => t.parent === "Parent 1"), p2 = ordered.filter((t) => t.parent === "Parent 2");
    const r1 = records.filter((r) => r.parent === "Parent 1"), r2 = records.filter((r) => r.parent === "Parent 2");
    const matched = r1.filter((r) => r.matchStatus === "MATCH").length;
    const diffs = r1.filter((r) => r.timeDifference !== "" && r.timeDifference !== null).map((r) => Number(r.timeDifference));
    const ids = [...new Set(records.map((r) => r.verifiedId).filter(Boolean))].sort();
    const minStart = (ts) => { const s = ts.filter((t) => t.start !== null).map((t) => t.start); return s.length ? new Date(Math.min(...s)) : null; };
    const rows = [
      ["Folder Loco ID", loco], ["Verified Loco ID", ids.join(", ") || "Unavailable"], ["Direction", direction],
      ["Parent 1 source filename(s)", p1.map((t) => t.fileName).join(", ") || "\u2014"],
      ["Parent 2 source filename(s)", p2.map((t) => t.fileName).join(", ") || "\u2014"],
      ["Parent 1 trail start time", minStart(p1)], ["Parent 2 trail start time", minStart(p2)],
      ["Chronological order used", description],
      ["Total Parent 1 records", r1.length], ["Total Parent 2 records", r2.length],
      ["Total matched record pairs", matched],
      ["Unmatched Parent 1 records", r1.filter((r) => r.matchStatus === "UNMATCHED_PARENT1").length],
      ["Unmatched Parent 2 records", r2.filter((r) => r.matchStatus === "UNMATCHED_PARENT2").length],
      ["Matching percentage (of smaller source)", r1.length && r2.length ? matched / Math.min(r1.length, r2.length) : 0],
      ["Maximum time difference (seconds)", diffs.length ? Math.max(...diffs) : "\u2014"],
      ["Average time difference (seconds)", diffs.length ? diffs.reduce((a, b) => a + b, 0) / diffs.length : "\u2014"],
      ["Overnight rollover detected", rollover ? "Yes" : "No"],
    ];
    sum.addRow(["Metric", "Value"]);
    rows.forEach((r) => sum.addRow(r));
    [1, 2].forEach((c) => { const cell = sum.getRow(1).getCell(c); cell.font = { bold: true, color: { argb: "FFFFFFFF" } }; cell.fill = HEAD; });
    [7, 8].forEach((r) => (sum.getRow(r).getCell(2).numFmt = "yyyy-mm-dd hh:mm:ss"));
    sum.getRow(15).getCell(2).numFmt = "0.0%";
    sum.getColumn(1).width = 42; sum.getColumn(2).width = 70;
    sum.views = [{ state: "frozen", ySplit: 1 }];
    return wb.xlsx.writeBuffer();
  }

  // ---- main run ----
  async function run() {
    state.running = true; updateButton();
    state.outputs = [];
    $("results").innerHTML = ""; $("downloads").hidden = true; logEl.textContent = "";
    $("stats").textContent = "";
    const setStatus = (t) => ($("status").textContent = t);
    try {
      let tol = parseFloat($("tol").value);
      if (!isFinite(tol) || tol < 0) throw new Error("Time tolerance must be a non-negative number.");
      if ($("unit").value === "minutes") tol *= 60;

      const map1 = C.scanParent(state.p1), map2 = C.scanParent(state.p2);
      const ids1 = new Set(map1.keys()), ids2 = new Set(map2.keys());
      const common = [...ids1].filter((x) => ids2.has(x));
      const oneSided = [...ids1, ...ids2].filter((x) => !(ids1.has(x) && ids2.has(x))).length;
      const folderCount = (m) => [...m.values()].reduce((n, a) => n + a.length, 0);
      const totalFolders = folderCount(map1) + folderCount(map2);
      log(`Scanned ${totalFolders} folders. Matching IDs: ${common.length}; one-sided IDs: ${oneSided}.`);
      const allIds = [...new Set([...ids1, ...ids2])].sort();
      let filesProcessed = 0, matchedTotal = 0, unmatchedTotal = 0;
      const usedNames = new Set();
      let n = 0;

      for (const folderId of allIds) {
        n++; setStatus(`Processing folder ID ${folderId} (${n}/${allIds.length})\u2026`); await tick();
        const trails = { "Parent 1": [], "Parent 2": [] };
        for (const [label, map] of [["Parent 1", map1], ["Parent 2", map2]]) {
          for (const folder of map.get(folderId) || []) {
            for (const f of folder.files) {
              filesProcessed++;
              try {
                const sheets = await loadSheets(f.file);
                const loaded = C.readSheets(sheets, f.name, label, folderId);
                trails[label].push(...loaded);
                loaded.forEach((t) => t.errors.forEach((e) => log(`WARNING: ${f.name}: ${e}`, "warn")));
                log(`Read ${f.path} (${loaded.reduce((s, t) => s + t.records.length, 0)} records).`);
              } catch (err) {
                log(`ERROR: Failed to read ${f.path}: ${err.message || err}`, "err");
              }
              await tick();
            }
          }
        }
        const t1 = trails["Parent 1"], t2 = trails["Parent 2"];
        if (!t1.length && !t2.length) { log(`No usable Excel records for folder ID ${folderId}.`); continue; }
        const rec1 = t1.flatMap((t) => t.records), rec2 = t2.flatMap((t) => t.records);
        matchedTotal += C.matchRecords(rec1, rec2, tol);
        unmatchedTotal += rec1.concat(rec2).filter((r) => r.matchStatus.startsWith("UNMATCHED")).length;
        const [ordered, description, rollover] = C.orderTrails(t1, t2);
        for (const plan of C.planOutputs(folderId, ordered, rec1, rec2, description, rollover)) {
          try {
            const buf = await buildWorkbook(plan);
            const name = C.uniqueName(usedNames, plan.loco, plan.direction);
            const pairs = plan.records.filter((r) => r.matchStatus === "MATCH").length / 2;
            state.outputs.push({ name, buf, records: plan.records.length, pairs });
            log(`Created ${name}: ${plan.records.length} records, ${pairs} pairs matched.`);
          } catch (err) {
            log(`ERROR: Failed to write ${plan.loco}_${plan.direction}.xlsx: ${err.message || err}`, "err");
          }
          await tick();
        }
      }
      $("stats").textContent =
        `Folders scanned: ${totalFolders} | Matching folder IDs: ${common.length} | Unmatched folder IDs: ${oneSided}\n` +
        `Excel files processed: ${filesProcessed} | Matched records: ${matchedTotal * 2} | Unmatched records: ${unmatchedTotal}`;
      showResults();
      setStatus(`Finished. Created ${state.outputs.length} Excel output file(s).`);
    } catch (err) {
      log(`FATAL: ${err.message || err}`, "err");
      setStatus(`Comparison stopped: ${err.message || err}`);
    } finally {
      state.running = false; updateButton();
    }
  }

  const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  function download(blob, name) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  }
  function showResults() {
    const box = $("results"); box.innerHTML = "";
    if (!state.outputs.length) return;
    for (const o of state.outputs) {
      const row = document.createElement("div"); row.className = "result";
      const info = document.createElement("span"); info.textContent = `${o.name} \u2014 ${o.records} records, ${o.pairs} pairs matched`;
      const btn = document.createElement("button"); btn.className = "small"; btn.textContent = "Download";
      btn.onclick = () => download(new Blob([o.buf], { type: XLSX_MIME }), o.name);
      row.append(info, btn); box.appendChild(row);
    }
    $("downloads").hidden = false;
  }
  $("zipAll").addEventListener("click", async () => {
    const zip = new JSZip();
    state.outputs.forEach((o) => zip.file(o.name, o.buf));
    download(await zip.generateAsync({ type: "blob", compression: "DEFLATE" }), "Loco_Trail_Comparator_Results.zip");
  });
  $("saveLog").addEventListener("click", () => download(new Blob([logEl.innerText], { type: "text/plain" }), "LocoTrailComparator.log"));
  $("start").addEventListener("click", run);
  updateButton();
})();
