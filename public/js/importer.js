/* Excel 导入解析 —— 与原版 Cylinder Monitor 逻辑一致，输出 state 数组 */
(function (global) {
  'use strict';

  function toDateStr(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date && !isNaN(v)) {
      const p = n => String(n).padStart(2, '0');
      return `${v.getFullYear()}-${p(v.getMonth() + 1)}-${p(v.getDate())}`;
    }
    if (typeof v === 'number') {
      try { const d = XLSX.SSF.parse_date_code(v); if (d) return `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`; } catch (_) {}
      return '';
    }
    const s = String(v); return s.length >= 10 ? s.slice(0, 10) : s;
  }
  function cleanVal(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return v;
    const s = String(v).trim(); if (s === '') return null;
    const n = Number(s); return (s === 'NA' || isNaN(n)) ? s : n;
  }
  function normName(s) { return String(s || '').trim().replace(/LLock$/, 'Lock'); }
  function fillUnits(ws, aoa) {
    const merged = {};
    (ws['!merges'] || []).forEach(m => {
      if (m.s.c === 1) {
        const val = aoa[m.s.r] && aoa[m.s.r][1];
        for (let r = m.s.r; r <= m.e.r; r++) merged[r] = val == null ? '' : String(val).trim();
      }
    });
    const res = []; let fill = '';
    for (let r = 0; r < aoa.length; r++) {
      if (merged[r] !== undefined) { fill = merged[r]; res.push(fill); continue; }
      const v = aoa[r][1];
      if (v != null && String(v).trim()) fill = String(v).trim();
      res.push(fill);
    }
    return res;
  }
  function parseFlat(aoa) {
    const out = [];
    aoa.forEach((row, i) => {
      if (i === 0) return;
      if (!row[2]) return;
      out.push({
        line: String(row[0] || '').trim(), unit: String(row[1] || '').trim(), comp: normName(row[2]),
        records: [{ date: String(row[3] || '').trim(), status: String(row[4] || '').trim(), value: cleanVal(row[5]) }]
      });
    });
    return out;
  }
  function parseWide(sheetName, ws, aoa) {
    if (!aoa.length) return [];
    const h = aoa[0] || [];
    const date1 = toDateStr(h[3]), date2 = toDateStr(h[5]);
    const units = fillUnits(ws, aoa);
    const out = []; let curLine = sheetName;
    for (let i = 1; i < aoa.length; i++) {
      const row = aoa[i]; if (!row || !row[2]) continue;
      const line = String(row[0] || '').trim() || curLine; curLine = line;
      const unit = units[i] || '';
      const comp = normName(row[2]);
      const recs = [];
      const s1 = String(row[3] || '').trim(), v1 = row[4];
      const s2 = String(row[5] || '').trim(), v2 = row[6];
      if (s1 || v1 != null) recs.push({ date: date1, status: s1, value: cleanVal(v1) });
      if (s2 || v2 != null) recs.push({ date: date2, status: s2, value: cleanVal(v2) });
      out.push({ line, unit, comp, records: recs });
    }
    return out;
  }
  function parseWorkbook(wb) {
    let wide = null; const all = [];
    wb.SheetNames.forEach(name => {
      const ws = wb.Sheets[name];
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });
      if (!aoa.length || !aoa[0]) return;
      const h = aoa[0].map(x => String(x == null ? '' : x).trim());
      const flat = (h[0] === 'Line' && h[3] === 'Date') || /date/i.test(h[3] || '');
      if (wide === null) wide = !flat;
      if (wide) all.push(...parseWide(name, ws, aoa)); else all.push(...parseFlat(aoa));
    });
    return all;
  }
  function aggregate(records, baseState) {
    const state = Array.isArray(baseState) ? baseState : [];
    const byLine = {}; const lineOrder = [];
    records.forEach(rec => {
      if (!rec.comp) return;
      if (!byLine[rec.line]) { byLine[rec.line] = []; lineOrder.push(rec.line); }
      byLine[rec.line].push(rec);
    });
    const updated = {};
    lineOrder.forEach(line => {
      const oldLn = state.find(l => l.name === line);
      const oldSlots = [];
      (oldLn ? oldLn.groups : []).forEach(g => g.components.forEach(c => oldSlots.push({ group: g, comp: c })));
      const groupsMap = {}; const groupOrder = [];
      (oldLn ? oldLn.groups : []).forEach(g => { groupsMap[g.station] = g; groupOrder.push(g.station); });
      const items = byLine[line];
      const used = new Set();
      const putToGroup = (station, comp) => {
        if (!station) station = '—';
        if (!groupsMap[station]) { groupsMap[station] = { station, components: [] }; groupOrder.push(station); }
        groupsMap[station].components.push(comp);
      };
      const toRecs = rec => rec.records.map(r => ({ date: r.date || '', status: r.status || '', value: r.value == null ? null : r.value }));
      if (oldSlots.length === items.length) {
        items.forEach((rec, i) => { const slot = oldSlots[i]; slot.comp.name = rec.comp; slot.comp.records = toRecs(rec); used.add(slot.comp); });
      } else {
        items.forEach(rec => {
          let slot = oldSlots.find(o => !used.has(o.comp) && normName(o.comp.name) === rec.comp);
          if (slot) { slot.comp.records = toRecs(rec); used.add(slot.comp); }
          else putToGroup(rec.unit, { name: rec.comp, records: toRecs(rec) });
        });
      }
      updated[line] = { name: line, groups: groupOrder.map(s => groupsMap[s]).filter(g => g.components.length) };
    });
    const merged = [];
    state.forEach(oldLn => { merged.push(updated[oldLn.name] || oldLn); });
    lineOrder.forEach(line => { if (!state.find(l => l.name === line)) merged.push(updated[line]); });
    return merged;
  }

  global.CMImporter = {
    parseWorkbook, aggregate,
    buildState: function (wb) { return aggregate(parseWorkbook(wb), []); }
  };
})(window);
