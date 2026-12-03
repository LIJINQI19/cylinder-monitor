/* Cylinder Monitor — GitHub Pages 静态版适配层
 * 前端直连 Supabase（cm_kv 表，key=main 存全部文档，key=revs 存轻量版本号用于轮询）。
 * 与服务端版共用同一份数据，两边互通。
 */
const CM = (function(){
  const SB_URL = 'https://nunrxhcxwebjhiauryir.supabase.co';
  const SB_KEY = 'sb_publishable_TEhgvixx7e_DChP0DFWuxA_i-C28Amz';

  function headers(extra){
    return Object.assign({
      'apikey': SB_KEY,
      'Authorization': 'Bearer ' + SB_KEY,
      'Content-Type': 'application/json'
    }, extra || {});
  }
  async function sbGet(key){
    const res = await fetch(SB_URL + '/rest/v1/cm_kv?key=eq.' + encodeURIComponent(key) + '&select=value', { headers: headers() });
    if (!res.ok) throw new Error('Supabase 读取失败 HTTP ' + res.status);
    const rows = await res.json();
    return rows && rows[0] ? rows[0].value : null;
  }
  async function sbPut(key, value){
    const res = await fetch(SB_URL + '/rest/v1/cm_kv', {
      method: 'POST',
      headers: headers({ 'Prefer': 'resolution=merge-duplicates,return=minimal' }),
      body: JSON.stringify({ key: key, value: value })
    });
    if (!res.ok) throw new Error('Supabase 写入失败 HTTP ' + res.status);
  }

  function normalize(s){
    if (!s || typeof s !== 'object' || !s.docs) return { docs: {}, order: [] };
    if (!Array.isArray(s.order)) s.order = Object.keys(s.docs);
    return s;
  }
  function buildRevs(store){
    const r = {};
    store.order.forEach(id => { if (store.docs[id]) r[id] = store.docs[id].rev || 0; });
    return r;
  }
  function counts(data){
    let l = 0, g = 0, c = 0;
    (data || []).forEach(ln => {
      l++;
      (ln.groups || []).forEach(gr => {
        g++;
        (gr.components || []).forEach(() => c++);
      });
    });
    return { lines: l, groups: g, components: c };
  }
  function docMeta(d){
    return { id: d.id, name: d.name, mode: d.mode || 'edit', rev: d.rev || 0, updatedAt: d.updatedAt || 0, counts: counts(d.data) };
  }
  function clone(x){ return JSON.parse(JSON.stringify(x)); }

  /* 写操作串行化：避免同一页面的多个写请求并发导致互相覆盖 */
  let writeChain = Promise.resolve();
  function serialized(fn){
    const p = writeChain.then(fn);
    writeChain = p.catch(function(){});
    return p;
  }
  async function putStore(store){
    await sbPut('main', store);
    await sbPut('revs', buildRevs(store));
  }

  return {
    /* 文档列表 */
    listDocs: async function(){
      const s = normalize(await sbGet('main'));
      return s.order.filter(id => s.docs[id]).map(id => docMeta(s.docs[id]));
    },
    /* 单个文档（含数据） */
    getDoc: async function(id){
      const s = normalize(await sbGet('main'));
      const d = s.docs[id];
      return d ? clone(d) : null;
    },
    /* 新建文档 */
    createDoc: function(name, data){
      return serialized(async function(){
        const s = normalize(await sbGet('main'));
        const id = 'doc_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 6);
        s.docs[id] = { id: id, name: String(name || '未命名'), mode: 'edit', rev: 1, updatedAt: Date.now(), data: clone(data || []) };
        s.order.push(id);
        await putStore(s);
        return clone(s.docs[id]);
      });
    },
    /* 重命名 / 切换只读模式 */
    patchDoc: function(id, patch){
      return serialized(async function(){
        const s = normalize(await sbGet('main'));
        const d = s.docs[id];
        if (!d) return null;
        if (patch.name != null) d.name = String(patch.name);
        if (patch.mode) d.mode = patch.mode;
        d.updatedAt = Date.now();
        await putStore(s);
        return clone(d);
      });
    },
    /* 删除文档 */
    deleteDoc: function(id){
      return serialized(async function(){
        const s = normalize(await sbGet('main'));
        delete s.docs[id];
        s.order = s.order.filter(x => x !== id);
        await putStore(s);
        return true;
      });
    },
    /* 整体替换文档内容（名称/模式天然保留，只动 data） */
    replaceDoc: function(id, data){
      return serialized(async function(){
        const s = normalize(await sbGet('main'));
        const d = s.docs[id];
        if (!d) return { ok: false, reason: '文档不存在' };
        d.data = clone(data);
        d.rev = (d.rev || 0) + 1;
        d.updatedAt = Date.now();
        await putStore(s);
        return { ok: true, rev: d.rev };
      });
    },
    /* 编辑器保存：baseRev 为本地基线版本；云端版本不一致且未强制则返回冲突 */
    saveDocData: function(id, state, baseRev, force){
      return serialized(async function(){
        const s = normalize(await sbGet('main'));
        const d = s.docs[id];
        if (!d) return { ok: false, reason: '文档不存在' };
        if (!force && baseRev != null && (d.rev || 0) !== baseRev){
          return { conflict: true, remoteRev: d.rev || 0 };
        }
        d.data = clone(state);
        d.rev = (d.rev || 0) + 1;
        d.updatedAt = Date.now();
        await putStore(s);
        return { ok: true, rev: d.rev };
      });
    },
    /* 轻量轮询：先只读 revs 行（几百字节），版本变化才拉全量 */
    pollDoc: async function(id, sinceRev){
      let revs;
      try { revs = await sbGet('revs'); } catch(e) { return { unchanged: true }; }
      const r = revs ? revs[id] : null;
      if (r == null || r <= sinceRev) return { unchanged: true, rev: r == null ? sinceRev : r };
      const s = normalize(await sbGet('main'));
      const d = s.docs[id];
      if (!d) return { deleted: true };
      return { rev: d.rev || r, name: d.name, mode: d.mode || 'edit', data: clone(d.data) };
    }
  };
})();
