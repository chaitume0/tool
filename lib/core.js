/* Loco Trail Comparator - core logic (port of the Python engine).
   Works in the browser (global LocoCore) and in Node (module.exports). */
(function (root) {
  "use strict";
  const DAY = 86400000;
  const TIME_COL = 2, LOCO_COL = 11, DIR_COL = 19;
  const METADATA_HEADERS = ["Source Parent", "Source Filename", "Folder Loco ID", "Verified Loco ID",
    "Match Status", "Match ID", "Matched Time", "Time Difference (Seconds)",
    "Direction Verified", "Verification Status"];

  // ---- datetime helpers: naive datetimes stored as epoch-ms using UTC fields ----
  const mk = (y, mo, d, h = 0, mi = 0, s = 0, ms = 0) => Date.UTC(y, mo - 1, d, h, mi, s, ms);
  const PLACEHOLDER_DAY = mk(2000, 1, 1);
  const isPlaceholder = (t) => t >= PLACEHOLDER_DAY && t < PLACEHOLDER_DAY + DAY;
  const timeOfDay = (t) => ((t % DAY) + DAY) % DAY;
  const pad = (n, w = 2) => String(n).padStart(w, "0");
  function fmtDateTime(t) {
    const d = new Date(t);
    return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`;
  }
  const validDate = (y, mo, d) => {
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return false;
    const x = new Date(Date.UTC(y, mo - 1, d));
    return x.getUTCMonth() === mo - 1 && x.getUTCDate() === d;
  };
  const validTime = (h, mi, s) => h <= 23 && mi <= 59 && s <= 59;

  // [regex, builder(match) -> ms | null]
  const T = "(\\d{1,2}):(\\d{2})(?::(\\d{2}))?";
  const mkParsers = () => {
    const out = [];
    const add = (re, order, hasTime) => out.push([new RegExp("^" + re + "$"), order, hasTime]);
    // order maps groups -> [y, mo, d]
    add("(\\d{4})-(\\d{1,2})-(\\d{1,2})[ T]" + T, [1, 2, 3], true);
    add("(\\d{1,2})-(\\d{1,2})-(\\d{4})[ T]" + T, [3, 2, 1], true);
    add("(\\d{4})/(\\d{1,2})/(\\d{1,2})[ T]" + T, [1, 2, 3], true);
    add("(\\d{1,2})/(\\d{1,2})/(\\d{4})[ T]" + T, [3, 1, 2], true);   // m/d/Y first, like the Python app
    add("(\\d{1,2})/(\\d{1,2})/(\\d{4})[ T]" + T, [3, 2, 1], true);   // then d/m/Y
    add("(\\d{4})-(\\d{1,2})-(\\d{1,2})", [1, 2, 3], false);
    add("(\\d{1,2})-(\\d{1,2})-(\\d{4})", [3, 2, 1], false);
    add("(\\d{1,2})/(\\d{1,2})/(\\d{4})", [3, 1, 2], false);
    add("(\\d{1,2})/(\\d{1,2})/(\\d{4})", [3, 2, 1], false);
    return out;
  };
  const PARSERS = mkParsers();

  function parseDateTime(value) {
    if (value === null || value === undefined || value === "") return null;
    if (value instanceof Date) {
      const t = value.getTime();
      if (isNaN(t)) return null;
      const d = new Date(t);
      // Excel time-only cells come back as 1899-12-30 (or 1900-01-0x): treat as a time with placeholder date.
      if ((d.getUTCFullYear() === 1899 && d.getUTCMonth() === 11 && d.getUTCDate() === 30) ||
          (d.getUTCFullYear() === 1900 && d.getUTCMonth() === 0 && d.getUTCDate() <= 1)) {
        return PLACEHOLDER_DAY + timeOfDay(t);
      }
      return t;
    }
    if (typeof value === "number") {
      if (!isFinite(value)) return null;
      const base = Date.UTC(1899, 11, 30);
      const t = Math.round(base + value * DAY);
      if (value >= 0 && value < 1) return PLACEHOLDER_DAY + timeOfDay(t);
      return t;
    }
    const text = String(value).trim();
    if (!text) return null;
    // time only
    let m = text.match(/^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?$/);
    if (m) {
      const h = +m[1], mi = +m[2], s = +(m[3] || 0);
      if (!validTime(h, mi, s)) return null;
      const ms = m[4] ? Math.round(parseFloat("0." + m[4]) * 1000) : 0;
      return PLACEHOLDER_DAY + ((h * 60 + mi) * 60 + s) * 1000 + ms;
    }
    for (const [re, order, hasTime] of PARSERS) {
      m = text.match(re);
      if (!m) continue;
      const y = +m[order[0]], mo = +m[order[1]], d = +m[order[2]];
      if (!validDate(y, mo, d)) continue;
      const h = hasTime ? +m[4] : 0, mi = hasTime ? +m[5] : 0, s = hasTime ? +(m[6] || 0) : 0;
      if (!validTime(h, mi, s)) continue;
      return mk(y, mo, d, h, mi, s);
    }
    // ISO fallback (T separator, optional fraction, optional timezone suffix -> ignored)
    m = text.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:Z|[+-]\d{2}:?\d{2})?$/);
    if (m) {
      const y = +m[1], mo = +m[2], d = +m[3], h = +m[4], mi = +m[5], s = +(m[6] || 0);
      if (validDate(y, mo, d) && validTime(h, mi, s)) return mk(y, mo, d, h, mi, s);
    }
    return null;
  }

  function alignTimes(values, dateValues) {
    const result = [];
    let rollover = false, previous = null, dayOffset = 0;
    for (let index = 0; index < values.length; index++) {
      const parsed = parseDateTime(values[index]);
      if (parsed === null) { result.push(null); continue; }
      const explicit = dateValues && index < dateValues.length ? parseDateTime(dateValues[index]) : null;
      const hasDate = explicit !== null && !isPlaceholder(explicit);
      const parsedPlaceholder = isPlaceholder(parsed);
      let stamp;
      if (hasDate) {
        stamp = parsedPlaceholder ? explicit - timeOfDay(explicit) + timeOfDay(parsed) : parsed;
      } else if (!parsedPlaceholder) {
        stamp = parsed + dayOffset * DAY;
      } else {
        stamp = PLACEHOLDER_DAY + dayOffset * DAY + timeOfDay(parsed);
      }
      if (previous !== null && stamp < previous && (previous - stamp) > 12 * 3600000) {
        dayOffset += 1; rollover = true;
        if (!hasDate && parsedPlaceholder) stamp += DAY;
      }
      if (previous !== null && stamp < previous && !hasDate && parsedPlaceholder) stamp = previous;
      result.push(stamp);
      previous = stamp;
    }
    return [result, rollover];
  }

  function closestDayShift(first, second) {
    if (first === null || second === null) return 0;
    let best = 0, bestVal = Infinity;
    for (const n of [-1, 0, 1]) {
      const v = Math.abs(second + n * DAY - first);
      if (v < bestVal) { bestVal = v; best = n; }
    }
    return best;
  }

  // ---- folder scanning ----
  function extractLocoId(name) {
    let g = name.match(/(?<!\d)\d{4,6}(?!\d)/);
    if (g) return g[0];
    g = name.match(/\d+/);
    return g ? g[0] : null;
  }
  const cf = (s) => s.toLowerCase();
  const cmp = (a, b) => (cf(a) < cf(b) ? -1 : cf(a) > cf(b) ? 1 : 0);
  const isExcel = (n) => /\.(xls|xlsx|xlsm)$/i.test(n) && !n.startsWith("~$");

  /** items: [{ path: "Parent/Loco 37248/sub/file.xlsx", file }]. Returns Map(id -> [{name, files:[{name,path,file}]}]) */
  function scanParent(items) {
    const folders = new Map(); // child folder name -> files
    for (const it of items) {
      const parts = it.path.split("/");
      if (parts.length < 3) continue;          // files directly in the parent are ignored
      const child = parts[1];
      const name = parts[parts.length - 1];
      if (!isExcel(name)) continue;
      if (!folders.has(child)) folders.set(child, []);
      folders.get(child).push({ name, path: parts.slice(1).join("/"), file: it.file });
    }
    // folders without any Excel file still count as scanned folders
    for (const it of items) {
      const parts = it.path.split("/");
      if (parts.length >= 3 && !folders.has(parts[1])) folders.set(parts[1], []);
    }
    const result = new Map();
    for (const childName of [...folders.keys()].sort(cmp)) {
      const id = extractLocoId(childName);
      if (!id) continue;
      if (!result.has(id)) result.set(id, []);
      result.get(id).push({ name: childName, files: folders.get(childName).sort((a, b) => cmp(a.path, b.path)) });
    }
    return result;
  }

  // ---- reading ----
  const norm = (v) => (v === null || v === undefined ? "" : String(v).trim().toUpperCase().replace(/ /g, ""));

  /** sheets: [{ title, rows: [[cell,...],...] }] (rows[0] is the header row). */
  function readSheets(sheets, fileName, parent, folderId) {
    const trails = [];
    for (const sheet of sheets) {
      const rows = sheet.rows;
      if (!rows || !rows.length) continue;
      const width = rows.reduce((m, r) => Math.max(m, r.length), 0);
      const headers = rows[0].slice();
      while (headers.length < width) headers.push(null);
      const missing = [];
      if (width < TIME_COL) missing.push("B (Time)");
      if (width < LOCO_COL) missing.push("K (Loco ID)");
      if (width < DIR_COL) missing.push("S (Direction)");
      const errors = missing.length ? [`${sheet.title}: missing required column(s) ${missing.join(", ")}`] : [];
      let dateCol = null;
      for (let i = 0; i < headers.length; i++) {
        if (norm(headers[i]).includes("DATE") && i !== TIME_COL - 1) { dateCol = i; break; }
      }
      const body = rows.slice(1);
      const times = body.map((r) => (r.length >= TIME_COL ? r[TIME_COL - 1] : null));
      const dates = dateCol !== null ? body.map((r) => (r.length > dateCol ? r[dateCol] : null)) : null;
      const [stamps, rollover] = alignTimes(times, dates);
      const records = [];
      body.forEach((row, idx) => {
        const rowNum = idx + 2;
        const values = row.slice();
        while (values.length < width) values.push(null);
        const loco = width >= LOCO_COL ? norm(values[LOCO_COL - 1]) : "";
        const direction = (width >= DIR_COL ? norm(values[DIR_COL - 1]) : "") || "UNKNOWN_DIRECTION";
        if (!values.some((v) => v !== null && v !== undefined)) return;
        if (stamps[idx] === null) errors.push(`${sheet.title} row ${rowNum}: invalid or blank time`);
        const verified = loco || folderId;
        const verification = loco && loco === norm(folderId) ? "VERIFIED"
          : (loco ? "LOCO_MISMATCH" : "FOLDER_ID_USED; BLANK_COLUMN_K");
        records.push({
          values, source: fileName, parent, folderId, verifiedId: verified, direction, sourceRow: rowNum,
          timestamp: stamps[idx], matchStatus: "", matchId: "", matchedTime: "", timeDifference: "",
          directionVerified: direction !== "UNKNOWN_DIRECTION" ? "YES" : "NO", verificationStatus: verification,
        });
      });
      const valid = records.map((r) => r.timestamp).filter((t) => t !== null);
      trails.push({
        fileName, parent, folderId, headers, records, width,
        start: valid.length ? Math.min(...valid) : null,
        end: valid.length ? Math.max(...valid) : null,
        rollover, errors,
      });
    }
    return trails;
  }

  // ---- matching ----
  const keyOf = (r) => r.verifiedId.trim().toUpperCase() + "\u0000" + r.direction.trim().toUpperCase();

  function matchRecords(parent1, parent2, toleranceSeconds, nextMatchId = 1) {
    const by2 = new Map();
    for (const r of parent2) { const k = keyOf(r); if (!by2.has(k)) by2.set(k, []); by2.get(k).push(r); }
    const candidates = [];
    for (const a of parent1) {
      if (a.timestamp === null) continue;
      for (const b of by2.get(keyOf(a)) || []) {
        if (b.timestamp === null || a.direction === "UNKNOWN_DIRECTION" || a.verifiedId !== b.verifiedId) continue;
        let delta = Math.abs(b.timestamp - a.timestamp) / 1000;
        if (delta > 12 * 3600) delta = Math.min(Math.abs(delta - 86400), delta);
        if (delta <= toleranceSeconds) candidates.push([delta, a.sourceRow, b.sourceRow, a, b]);
      }
    }
    candidates.sort((x, y) => x[0] - y[0] || x[1] - y[1] || x[2] - y[2]);
    const usedA = new Set(), usedB = new Set();
    let count = 0;
    for (const [delta, , , a, b] of candidates) {
      if (usedA.has(a) || usedB.has(b)) continue;
      const id = "M" + String(nextMatchId++).padStart(6, "0");
      usedA.add(a); usedB.add(b); count++;
      a.matchStatus = b.matchStatus = "MATCH";
      a.matchId = b.matchId = id;
      a.matchedTime = b.matchedTime = fmtDateTime(b.timestamp);
      a.timeDifference = b.timeDifference = Math.round(delta * 1000) / 1000;
    }
    for (const r of parent1) if (!r.matchStatus) r.matchStatus = "UNMATCHED_PARENT1";
    for (const r of parent2) if (!r.matchStatus) r.matchStatus = "UNMATCHED_PARENT2";
    return count;
  }

  // ---- chronological ordering ----
  function orderTrails(parent1, parent2) {
    const all = parent1.concat(parent2);
    if (!all.length) return [[], "No source trails", false];
    const starts1 = parent1.filter((t) => t.start !== null).map((t) => t.start);
    const starts2 = parent2.filter((t) => t.start !== null).map((t) => t.start);
    let rollover = all.some((t) => t.rollover);
    if (starts1.length && starts2.length) {
      const anchor = Math.min(...starts1);
      const decorated = all.map((trail, i) => {
        let stamp = trail.start;
        if (stamp !== null && trail.parent === "Parent 2" && new Date(stamp).getUTCFullYear() === 2000) {
          const shift = closestDayShift(anchor, stamp);
          stamp += shift * DAY;
          rollover = rollover || shift !== 0;
        }
        return { stamp: stamp === null ? Infinity : stamp, i, trail };
      });
      decorated.sort((a, b) => (a.stamp === b.stamp ? a.i - b.i : a.stamp < b.stamp ? -1 : 1));
      const ordered = decorated.map((d) => d.trail);
      const seen = [];
      for (const t of ordered) if (!seen.includes(t.parent)) seen.push(t.parent);
      return [ordered, seen.join(" \u2192 ") + " (whole trails ordered by start time)", rollover];
    }
    if (starts1.length) return [parent1.concat(parent2), "Parent 1 first (Parent 2 start time unavailable)", rollover];
    if (starts2.length) return [parent2.concat(parent1), "Parent 2 first (Parent 1 start time unavailable)", rollover];
    return [parent1.concat(parent2), "Parent 1 first (trail start times unavailable)", rollover];
  }

  // ---- output planning: one workbook per verified loco + direction ----
  function planOutputs(folderId, ordered, rec1, rec2, description, rollover) {
    const outputs = [];
    const all = rec1.concat(rec2);
    const directions = [...new Set(all.map((r) => r.direction))].sort();
    if (!directions.length) directions.push("UNKNOWN_DIRECTION");
    for (const direction of directions) {
      const dirTrails = ordered.filter((t) => t.records.some((r) => r.direction === direction));
      const dirRecords = dirTrails.flatMap((t) => t.records.filter((r) => r.direction === direction));
      if (!dirRecords.length) continue;
      const locos = [...new Set(dirRecords.map((r) => r.verifiedId || folderId))].sort();
      for (const loco of locos) {
        const these = new Set(dirRecords.filter((r) => (r.verifiedId || folderId) === loco));
        const selected = dirTrails.filter((t) => t.records.some((r) => these.has(r)));
        const records = selected.flatMap((t) => t.records.filter((r) => these.has(r)));
        outputs.push({ loco, direction, trails: selected, records, description, rollover });
      }
    }
    return outputs;
  }

  // ---- header layout shared by writer ----
  function headerLayout(trails) {
    const keys = [], labels = new Map(), index = new Map(), mappings = [];
    const colLetter = (n) => { let s = ""; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; };
    for (const trail of trails) {
      const occ = new Map(), mapping = [];
      for (let i = 0; i < trail.width; i++) {
        const value = i < trail.headers.length ? trail.headers[i] : null;
        let key;
        if (value !== null && value !== undefined && value !== "") {
          const name = String(value).trim().toLowerCase().split(/\s+/).join(" ");
          const suffix = occ.get(name) || 0; occ.set(name, suffix + 1);
          key = "n|" + name + "|" + suffix;
        } else key = "b|" + i;
        if (!index.has(key)) {
          index.set(key, keys.length); keys.push(key);
          labels.set(key, value !== null && value !== undefined && value !== "" ? value : "Column " + colLetter(i + 1));
        }
        mapping.push(index.get(key));
      }
      mappings.push(mapping);
    }
    return { headers: keys.map((k) => labels.get(k)), mappings };
  }

  function uniqueName(used, loco, direction) {
    const base = `${loco}_${direction}`.replace(/[\/\\:]/g, "_");
    let name = base + ".xlsx", n = 2;
    while (used.has(name)) name = `${base}_${n++}.xlsx`;
    used.add(name);
    return name;
  }

  const api = {
    DAY, METADATA_HEADERS, parseDateTime, alignTimes, closestDayShift, extractLocoId, scanParent,
    readSheets, matchRecords, orderTrails, planOutputs, headerLayout, uniqueName, fmtDateTime, isExcel, mk,
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.LocoCore = api;
})(typeof self !== "undefined" ? self : this);
