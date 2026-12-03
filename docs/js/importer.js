/* Excel 智能导入解析 v2 —— 自适应识别任意常见布局，输出统一的 state 结构
 *
 * 自动识别的布局（无需用户选择）：
 *  1. 宽表式：产线|工位|组件 + N 轮「日期|状态|数值」列组（原版 Cylinder Monitor 格式）
 *  2. 扁平式：产线|工位|组件|日期|状态|数值（一行一条记录）
 *  3. 横向日期表：组件列 + 多个日期列（列头=日期，单元格=数值或状态词）
 *  4. 组件清单：只有组件列、没有数据列（导入后为待录入状态）
 *  5. 极简表：组件 + 数值/状态
 * 表头识别：中英文、大小写、空格/下划线差异、常见同义词均可；
 * 无表头时按数据特征启发式识别（状态词列/数值列/日期列）。
 * 产线/工位列支持合并单元格与向下填充（空单元格沿用上一行值）。
 */
(function (global) {
  'use strict';

  /* ---------- 基础工具 ---------- */
  function toDateStr(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date && !isNaN(v)) {
      const p = n => String(n).padStart(2, '0');
      return `${v.getFullYear()}-${p(v.getMonth() + 1)}-${p(v.getDate())}`;
    }
    if (typeof v === 'number') {
      if (v > 40000 && v < 80000) {
        try { const d = XLSX.SSF.parse_date_code(v); if (d && d.y > 1990) return `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`; } catch (_) {}
      }
      return '';
    }
    const s = String(v).trim();
    const m = s.match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})/);
    if (m) return `${m[1]}-${String(m[2]).padStart(2, '0')}-${String(m[3]).padStart(2, '0')}`;
    return s.length >= 10 ? s.slice(0, 10) : s;
  }
  function isDateLike(v) {
    if (v == null || v === '') return false;
    if (v instanceof Date && !isNaN(v)) return true;
    if (typeof v === 'number') return v > 40000 && v < 80000;
    return !!toDateStr(v).match(/^\d{4}-\d{2}-\d{2}$/);
  }
  function cleanVal(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return v;
    const s = String(v).trim(); if (s === '') return null;
    const n = Number(s); return (s === 'NA' || s === 'N/A' || s === 'n/a' || isNaN(n)) ? s : n;
  }
  function normName(s) { return String(s || '').trim().replace(/LLock$/, 'Lock'); }
  function normHeader(s) { return String(s == null ? '' : s).toLowerCase().replace(/[\s_\-.、（）()：:：,，]+/g, ''); }

  /* ---------- 表头同义词典 ---------- */
  const HEAD_DICT = [
    ['line',   ['line','linename','productionline','prodline','assemblyline','lineno','产线','线体','生产线','车间','产线名称','产线名']],
    ['unit',   ['unit','station','stationname','unitname','area','cell','工位','单元','工段','工序','位置','区域','工位名称','单元名称','工区']],
    ['comp',   ['component','comp','part','item','name','componentname','partname','itemname','checkitem','部件','组件','名称','项目','点位','元件','检查项','检测项','零部件','零件','测试项','测量项']],
    ['date',   ['date','datetime','日期','时间','测量日期','检查日期','测试日期','检测日期','记录日期']],
    ['status', ['status','state','result','结果','状态','判定','结论','testresult','结果1','状态1']],
    ['value',  ['value','val','percent','percentage','数值','数值1','测量值','测量结果','值','百分比','数值结果','结果值','score','得分','读数']],
    ['note',   ['note','remark','备注','注释','说明','描述']],
  ];
  function classifyHeader(text) {
    const n = normHeader(text);
    if (!n) return null;
    for (const [type, words] of HEAD_DICT) {
      for (const w of words) {
        const wn = normHeader(w);
        if (n === wn) return type;
        if (wn.length >= 3 && n.length > wn.length && (n.startsWith(wn) || n.endsWith(wn))) return type;
      }
    }
    let m = n.match(/^(status|状态|result|结果)(\d+)$/); if (m) return 'status';
    m = n.match(/^(value|数值|val)(\d+)$/); if (m) return 'value';
    m = n.match(/^(date|日期)(\d+)$/); if (m) return 'date';
    return null;
  }

  const STATUS_WORDS = new Set(['finished','failed','pending','inprogress','na','n/a','ok','ng','pass','fail','done','完成','已检','未检','待检','合格','不合格','超差','正常','异常','进行中','已处理']);

  /* ---------- 数据特征启发式 ---------- */
  function colSamples(aoa, col, fromRow) {
    const out = [];
    for (let r = fromRow; r < aoa.length && out.length < 40; r++) {
      const v = aoa[r] ? aoa[r][col] : null;
      if (v != null && String(v).trim() !== '') out.push(v);
    }
    return out;
  }
  const ratio = (samples, fn) => samples.length ? samples.filter(fn).length / samples.length : 0;

  /* ---------- 逐 Sheet 分析 ---------- */
  function analyzeSheet(name, ws, aoa) {
    const rep = { sheet: name, layout: null, mapping: {}, lines: 0, components: 0, records: 0, warnings: [] };
    if (!aoa.length || !aoa.some(r => r && r.some(v => v != null && String(v).trim() !== ''))) {
      rep.warnings.push('空工作表，已跳过'); return { recs: [], rep };
    }

    // ---- 1. 检测表头行：前 5 行里词典命中最多的行 ----
    let headRow = -1, bestKnown = 0, bestStr = 0;
    for (let r = 0; r < Math.min(5, aoa.length); r++) {
      const row = aoa[r] || [];
      let known = 0, strCells = 0, filled = 0;
      row.forEach(v => {
        if (v == null || String(v).trim() === '') return;
        filled++;
        if (classifyHeader(v)) known++;
        if (typeof v === 'string') strCells++;
      });
      if (known > bestKnown || (known === bestKnown && strCells > bestStr)) { bestKnown = known; bestStr = strCells; headRow = r; }
    }
    const hasHeader = headRow >= 0 && bestKnown >= 2;
    const bodyStart = hasHeader ? headRow + 1 : 0;

    // ---- 2. 横向日期表：表头含 ≥2 个日期列，且日期列下方直接是数值/状态（宽表则日期列旁必有状态列） ----
    if (hasHeader) {
      const h = aoa[headRow] || [];
      const dateHeadCols = [];
      h.forEach((v, c) => { if (v != null && isDateLike(v)) dateHeadCols.push(c); });
      if (dateHeadCols.length >= 2) {
        let wideTrait = 0;
        dateHeadCols.forEach(c => {
          // 宽表特征：日期表头所在的列（或其右一列）的正文几乎全是状态词
          const self = ratio(colSamples(aoa, c, headRow + 1), v => STATUS_WORDS.has(String(v).trim().toLowerCase()));
          const next = ratio(colSamples(aoa, c + 1, headRow + 1), v => STATUS_WORDS.has(String(v).trim().toLowerCase()));
          if (self > 0.8 || next > 0.8) wideTrait++;
        });
        if (wideTrait === 0) return parseHorizontalDates(name, aoa, headRow, rep);
      }
    }

    // ---- 3. 词表头列分类 ----
    const mapping = {};
    if (hasHeader) {
      (aoa[headRow] || []).forEach((v, c) => { const t = classifyHeader(v); if (t && mapping[c] === undefined) mapping[c] = t; });
    }

    const maxCol = Math.max(...aoa.map(r => (r || []).length), 0);
    const hasType = t => Object.values(mapping).includes(t);

    // ---- 4. 日期分组扩展（宽表多轮：表头中日期列的右侧两列为该轮状态/数值） ----
    if (hasHeader) {
      const h = aoa[headRow] || [];
      for (let c = 0; c < h.length - 2; c++) {
        if (mapping[c] === undefined && isDateLike(h[c])) {
          const stS = colSamples(aoa, c + 1, bodyStart), vS = colSamples(aoa, c + 2, bodyStart);
          if (ratio(stS, v => STATUS_WORDS.has(String(v).trim().toLowerCase())) > 0.3 &&
              ratio(vS, v => typeof v === 'number' || String(v).trim().toUpperCase() === 'NA') > 0.3) {
            if (mapping[c + 1] === undefined) mapping[c + 1] = 'status';
            if (mapping[c + 2] === undefined) mapping[c + 2] = 'value';
          }
        }
      }
    }

    // ---- 5. 启发式补齐 ----
    // 无表头时先统一判定文本列的角色，避免“先到先得”误判
    if (!hasHeader) {
      const textCols = [];
      for (let c = 0; c < maxCol; c++) {
        const samples = colSamples(aoa, c, bodyStart);
        if (!samples.length) continue;
        const txP = ratio(samples, v => typeof v === 'string' && String(v).trim() !== '');
        if (txP > 0.6) textCols.push(c);
      }
      const scored = textCols.map(c => {
        const samples = colSamples(aoa, c, bodyStart);
        const uniq = new Set(samples.map(String)).size;
        return { c, uniqP: uniq / samples.length, sample: samples };
      });
      // 组件列 = 内容变化最大（几乎每行不同）的最靠前文本列
      const uniqSorted = scored.slice().sort((a, b) => b.uniqP - a.uniqP);
      const compCol = uniqSorted.find(s => s.uniqP > 0.6);
      if (compCol) mapping[compCol.c] = 'comp';
      // 其余重复率高的靠前文本列按位置分配为 产线/工位
      scored.filter(s => s.c !== (compCol && compCol.c)).sort((a, b) => a.c - b.c).forEach(s => {
        if (mapping[s.c] !== undefined) return;
        if (!hasType('line')) mapping[s.c] = 'line';
        else if (!hasType('unit')) mapping[s.c] = 'unit';
      });
    }
    for (let c = 0; c < maxCol; c++) {
      if (mapping[c] !== undefined) continue;
      const samples = colSamples(aoa, c, bodyStart);
      if (!samples.length) continue;
      const stP = ratio(samples, v => STATUS_WORDS.has(String(v).trim().toLowerCase()));
      const dtP = ratio(samples, isDateLike);
      const vP = ratio(samples, v => typeof v === 'number' || (String(v).trim() !== 'NA' && String(v).trim() !== '' && !isNaN(Number(v))));
      if (dtP > 0.6 && !hasType('date')) { mapping[c] = 'date'; continue; }
      if (stP > 0.6) { mapping[c] = 'status'; continue; }
      if (vP > 0.6) { mapping[c] = 'value'; }
    }

    const colsOf = t => Object.keys(mapping).filter(c => mapping[c] === t).map(Number).sort((a, b) => a - b);
    const compCols = colsOf('comp'), dateCols = colsOf('date'),
          statusCols = colsOf('status'), valueCols = colsOf('value');

    let recs = [];
    if (compCols.length >= 1) {
      if ((statusCols.length || valueCols.length) && dateCols.length >= 1 && statusCols.length <= 1 && valueCols.length <= 1) {
        recs = parseFlatRecord(name, aoa, bodyStart, mapping, rep);
      } else if (statusCols.length || valueCols.length) {
        recs = parseWidePairs(name, aoa, bodyStart, mapping, rep);
      } else {
        recs = parseCompList(name, aoa, bodyStart, mapping, rep);
      }
    } else {
      rep.warnings.push('未能识别出组件列：请确保表中有一列是组件/部件名称（表头含“组件/Component/部件”等字样，或该列各行内容基本不同）');
      rep.layout = '未识别';
    }
    rep.mapping = mapping;
    rep.lines = new Set(recs.map(r => r.line)).size;
    rep.components = new Set(recs.map(r => r.line + '|' + r.comp)).size;
    rep.records = recs.reduce((a, r) => a + r.records.length, 0);
    return { recs, rep };
  }

  /* ---------- 行取值辅助：line/unit 支持向下填充 ---------- */
  function makeRowReader(aoa, mapping, rep) {
    const colOf = {};
    Object.keys(mapping).forEach(k => { if (colOf[mapping[k]] === undefined) colOf[mapping[k]] = +k; });
    let lastLine = '', lastUnit = '';
    return function readRow(r) {
      const row = aoa[r] || [];
      const comp = normName(colOf.comp !== undefined ? row[colOf.comp] : null);
      let line = colOf.line !== undefined ? String(row[colOf.line] == null ? '' : row[colOf.line]).trim() : '';
      if (line) { if (lastLine && line !== lastLine) rep.multiLine = true; lastLine = line; } else line = lastLine;
      let unit = colOf.unit !== undefined ? String(row[colOf.unit] == null ? '' : row[colOf.unit]).trim() : '';
      if (unit) lastUnit = unit; else unit = lastUnit;
      return { comp, line, unit, row };
    };
  }

  /* ---------- 解析器 A：扁平记录式（每行 = 一条记录） ---------- */
  function parseFlatRecord(name, aoa, bodyStart, mapping, rep) {
    const read = makeRowReader(aoa, mapping, rep);
    const out = [];
    for (let r = bodyStart; r < aoa.length; r++) {
      const { comp, line, unit, row } = read(r);
      if (!comp) continue;
      const cDate = Object.keys(mapping).find(k => mapping[k] === 'date');
      const cStatus = Object.keys(mapping).find(k => mapping[k] === 'status');
      const cValue = Object.keys(mapping).find(k => mapping[k] === 'value');
      const cNote = Object.keys(mapping).find(k => mapping[k] === 'note');
      const date = cDate !== undefined ? toDateStr(row[+cDate]) : '';
      const status = cStatus !== undefined ? String(row[+cStatus] == null ? '' : row[+cStatus]).trim() : '';
      const value = cValue !== undefined ? cleanVal(row[+cValue]) : null;
      const note = cNote !== undefined && row[+cNote] != null ? String(row[+cNote]).trim() : '';
      if (!status && value == null) continue;
      out.push({ line: line || name, unit, comp, records: [{ date, status, value, note }] });
    }
    rep.layout = '扁平记录式（一行一条记录）';
    return out;
  }

  /* ---------- 解析器 B：宽表式（一行组件，N 对 状态+数值） ---------- */
  function parseWidePairs(name, aoa, bodyStart, mapping, rep) {
    const read = makeRowReader(aoa, mapping, rep);
    const sCols = [], vCols = [];
    Object.keys(mapping).forEach(k => { const c = +k; if (mapping[k] === 'status') sCols.push(c); if (mapping[k] === 'value') vCols.push(c); });
    sCols.sort((a, b) => a - b); vCols.sort((a, b) => a - b);
    const pairs = sCols.map((sc, i) => ({ sc, vc: vCols[i] != null ? vCols[i] : null }));
    // 没有 status 列的 value 列自成一组（极简表：仅组件+数值）
    const usedV = new Set(pairs.map(p => p.vc));
    vCols.filter(vc => !usedV.has(vc)).forEach(vc => pairs.push({ sc: null, vc }));
    pairs.sort((a, b) => (a.sc == null ? a.vc : a.sc) - (b.sc == null ? b.vc : b.sc));
    const headRow = bodyStart - 1;
    const out = [];
    for (let r = bodyStart; r < aoa.length; r++) {
      const { comp, line, unit, row } = read(r);
      if (!comp) continue;
      const recs = [];
      pairs.forEach(({ sc, vc }) => {
        const status = sc != null ? String(row[sc] == null ? '' : row[sc]).trim() : '';
        const value = vc != null ? cleanVal(row[vc]) : null;
        let date = '';
        if (headRow >= 0) {
          // 状态列左侧表头是日期 → 该轮日期；否则看数值列左侧
          const hL = sc != null && aoa[headRow] ? aoa[headRow][sc - 1] : null;
          if (hL != null && isDateLike(hL)) date = toDateStr(hL);
          else if (vc != null && aoa[headRow]) {
            const hV = aoa[headRow][vc - 1];
            if (hV != null && isDateLike(hV)) date = toDateStr(hV);
          }
        }
        if (status || value != null) recs.push({ date, status, value, note: '' });
      });
      out.push({ line: line || name, unit, comp, records: recs });
    }
    rep.layout = '宽表式（一行组件 + 多轮状态/数值）';
    return out;
  }

  /* ---------- 解析器 C：横向日期表（列头=日期，单元格=数值/状态） ---------- */
  function parseHorizontalDates(name, aoa, headRow, rep) {
    const h = aoa[headRow] || [];
    rep.layout = '横向日期表（列头=日期）';
    const dateCols = [];
    h.forEach((v, c) => { if (v != null && isDateLike(v)) dateCols.push({ c, date: toDateStr(v) }); });
    const out = [];
    for (let r = headRow + 1; r < aoa.length; r++) {
      const row = aoa[r] || [];
      const texts = [];
      for (let c = 0; c < h.length; c++) {
        const v = row[c];
        if (v != null && typeof v !== 'number' && String(v).trim() !== '' && !STATUS_WORDS.has(String(v).trim().toLowerCase()) && !isDateLike(v)) texts.push(String(v).trim());
      }
      if (!texts.length) continue;
      const comp = normName(texts[texts.length - 1]);
      const unit = texts.length >= 2 ? texts[0] : '';
      if (!comp) continue;
      const recs = [];
      dateCols.forEach(({ c, date }) => {
        const v = row[c];
        if (v == null || String(v).trim() === '') return;
        const s = String(v).trim().toLowerCase();
        if ((s === 'na' || s === 'n/a') || (STATUS_WORDS.has(s) && ['failed','ng','fail','不合格','异常'].includes(s))) {
          recs.push({ date, status: 'failed', value: s === 'na' || s === 'n/a' ? 'NA' : null, note: '' });
        }
        else if (STATUS_WORDS.has(s) && isNaN(Number(s))) recs.push({ date, status: s, value: null, note: '' });
        else { const val = cleanVal(v); if (val != null) recs.push({ date, status: typeof val === 'number' ? 'finished' : 'failed', value: val, note: '' }); }
      });
      if (recs.length) out.push({ line: name, unit, comp, records: recs });
    }
    if (!out.length) rep.warnings.push('横向日期表未能解析出有效记录');
    return { recs: out, rep };
  }

  /* ---------- 解析器 D：组件清单（只有组件列，无数据列） ---------- */
  function parseCompList(name, aoa, bodyStart, mapping, rep) {
    const read = makeRowReader(aoa, mapping, rep);
    const out = [];
    for (let r = bodyStart; r < aoa.length; r++) {
      const { comp, line, unit } = read(r);
      if (!comp) continue;
      out.push({ line: line || name, unit, comp, records: [] });
    }
    rep.layout = '组件清单（仅组件名称，导入后为待录入状态）';
    return out;
  }

  /* ---------- 主入口 ---------- */
  function parseWorkbook(wb) {
    const reports = [];
    const all = [];
    (wb.SheetNames || []).forEach(name => {
      const ws = wb.Sheets[name];
      if (!ws) return;
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });
      const { recs, rep } = analyzeSheet(name, ws, aoa);
      reports.push(rep);
      all.push(...recs);
    });
    parseWorkbook.lastReport = {
      sheets: reports,
      totals: {
        sheets: reports.length,
        lines: new Set(all.map(r => r.line)).size,
        components: new Set(all.map(r => r.line + '|' + r.comp)).size,
        records: all.reduce((a, r) => a + r.records.length, 0),
        warnings: reports.reduce((a, s) => a.concat(s.warnings.map(w => s.sheet + ': ' + w)), []),
        layouts: reports.map(s => s.sheet + ' → ' + (s.layout || '未识别')),
      }
    };
    return all;
  }

  /* ---------- 与现有 state 合并 ---------- */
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
    buildState: function (wb) { return aggregate(parseWorkbook(wb), []); },
    lastReport: null,
  };
})(window);
