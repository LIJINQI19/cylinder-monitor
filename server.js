'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const PORT = process.env.PORT || 3000;
const ROOT = __dirname;
const PUBLIC_DIR = path.join(ROOT, 'public');
const DATA_DIR = path.join(ROOT, 'data');
const STORE_PATH = path.join(DATA_DIR, 'store.json');
const MAX_LOG = 2000;

if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });

/* ---------- 可插拔存储：本地文件（默认） / Supabase 云数据库（配置环境变量后启用） ---------- */
// 部署到 Render 等无持久磁盘的平台时，配置下面三个环境变量即可把数据存到云端，休眠/重启不丢失：
//   DATA_BACKEND=supabase
//   SUPABASE_URL=https://<项目>.supabase.co
//   SUPABASE_KEY=<anon key>
const CLOUD = (process.env.DATA_BACKEND === 'supabase' && process.env.SUPABASE_URL && process.env.SUPABASE_KEY)
  ? { url: process.env.SUPABASE_URL.replace(/\/$/, ''), key: process.env.SUPABASE_KEY }
  : null;
const KV_KEY = 'main';

function cloudHeaders(extra) {
  return Object.assign({
    'apikey': CLOUD.key,
    'Authorization': 'Bearer ' + CLOUD.key,
    'Content-Type': 'application/json'
  }, extra || {});
}
async function cloudLoad() {
  const res = await fetch(`${CLOUD.url}/rest/v1/cm_kv?key=eq.${KV_KEY}&select=value`, { headers: cloudHeaders() });
  if (!res.ok) throw new Error('cloud load HTTP ' + res.status);
  const rows = await res.json();
  return rows && rows[0] ? rows[0].value : null;
}
async function cloudSave(snapshot) {
  const res = await fetch(`${CLOUD.url}/rest/v1/cm_kv`, {
    method: 'POST',
    headers: cloudHeaders({ 'Prefer': 'resolution=merge-duplicates,return=minimal' }),
    body: JSON.stringify({ key: KV_KEY, value: snapshot })
  });
  if (!res.ok) throw new Error('cloud save HTTP ' + res.status + ' ' + (await res.text()).slice(0, 120));
}

function loadLocal() {
  try {
    const raw = fs.readFileSync(STORE_PATH, 'utf-8');
    const s = JSON.parse(raw);
    if (!s || typeof s !== 'object' || !s.docs) throw new Error('bad store');
    if (!Array.isArray(s.order)) s.order = Object.keys(s.docs);
    return s;
  } catch (e) {
    return { docs: {}, order: [] };
  }
}

let store = loadLocal();
function normalizeStore(s) {
  if (!s || typeof s !== 'object' || !s.docs) return { docs: {}, order: [] };
  if (!Array.isArray(s.order)) s.order = Object.keys(s.docs);
  return s;
}

function writeLocal(snapshot) {
  try {
    const tmp = STORE_PATH + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(snapshot, null, 2), 'utf-8');
    fs.renameSync(tmp, STORE_PATH);
  } catch (e) { console.error('writeLocal error:', e.message); }
}

let writeTimer = null;
function persist() {
  const snapshot = JSON.parse(JSON.stringify(store));
  writeLocal(snapshot);
  if (CLOUD) cloudSave(snapshot).catch(e => console.error('cloudSave error:', e.message));
}
function saveStore() {
  clearTimeout(writeTimer);
  writeTimer = setTimeout(persist, 120);
}
function saveStoreNow() {
  clearTimeout(writeTimer);
  persist();
}

function loadSeed() {
  // 部署到云端时的初始数据快照（随代码一起发布），用于首次初始化空数据库
  try {
    const p = path.join(ROOT, 'initial-data.json');
    if (fs.existsSync(p)) {
      const s = JSON.parse(fs.readFileSync(p, 'utf-8'));
      if (s && s.docs && typeof s.docs === 'object') return normalizeStore(s);
    }
  } catch (e) { console.error('读取初始快照失败:', e.message); }
  return null;
}

async function bootstrap() {
  if (CLOUD) {
    try {
      const remote = await cloudLoad();
      if (remote) { store = normalizeStore(remote); console.log('已从云数据库加载数据'); }
      else {
        // 云端为空：用随代码发布的快照初始化，确保新链接直接带上现有文档
        const seed = loadSeed();
        if (seed) store = seed;
        console.log(seed ? '云端为空，已用随代码发布的初始快照填充' : '云端暂无数据，使用本地初始数据并同步');
        cloudSave(JSON.parse(JSON.stringify(store))).catch(e => console.error('云端初始化写入失败:', e.message));
      }
    } catch (e) {
      console.error('云端加载失败，回退本地数据:', e.message);
    }
  }
  server.listen(PORT, '0.0.0.0', () => {
    console.log(`Cylinder Monitor Online listening on 0.0.0.0:${PORT}` + (CLOUD ? ' [云端存储已启用]' : ' [本地存储]'));
  });
}

function newId() {
  return 'doc_' + Date.now().toString(36) + '_' + crypto.randomBytes(3).toString('hex');
}

/* ---------- 在线协作者（内存态，不持久化） ----------
   每个打开文档的人定时上报心跳，服务端记录谁在线、在查看还是修改。
   超过 PRESENCE_TTL 未上报视为离线。服务重启后在线列表自然清空。 */
const presence = new Map(); // docId -> Map<clientId, user>
const PRESENCE_TTL = 15000;
function touchPresence(docId, info) {
  if (!presence.has(docId)) presence.set(docId, new Map());
  const m = presence.get(docId);
  m.set(String(info.clientId), {
    clientId: String(info.clientId),
    name: String(info.name || '访客').slice(0, 20),
    color: /^#[0-9a-fA-F]{6}$/.test(info.color || '') ? info.color : '#5b8def',
    view: info.view === 'edit' ? 'edit' : 'view',
    loc: String(info.loc || '').slice(0, 60),
    lastSeen: Date.now()
  });
}
function dropPresence(docId, clientId) {
  const m = presence.get(docId);
  if (m) m.delete(String(clientId));
}
function listPresence(docId) {
  const m = presence.get(docId);
  if (!m) return [];
  const now = Date.now(), out = [];
  for (const [id, u] of m) {
    if (now - u.lastSeen > PRESENCE_TTL) { m.delete(id); continue; }
    out.push({ clientId: u.clientId, name: u.name, color: u.color, view: u.view, loc: u.loc });
  }
  return out;
}

/* ---------- 操作应用（带边界检查，越界返回 false） ---------- */
function applyOp(data, op) {
  if (!op || typeof op !== 'object') return false;
  const p = op.p || [];
  const get = (arr, i) => (Array.isArray(arr) && i >= 0 && i < arr.length) ? arr[i] : null;
  switch (op.k) {
    case 'set': {
      // p:[li,gi,ci,ri,f]   f: component|date|status|value
      const ln = get(data, p[0]); if (!ln) return false;
      const g = get(ln.groups, p[1]); if (!g) return false;
      const c = get(g.components, p[2]); if (!c) return false;
      const field = p[4];
      if (p[3] === -1 || p[3] == null) { // 组件本身改名
        if (field !== 'component') return false;
        c.name = String(op.v == null ? '' : op.v);
        return true;
      }
      const r = get(c.records, p[3]); if (!r) return false;
      if (field === 'date') r.date = String(op.v == null ? '' : op.v);
      else if (field === 'status') r.status = String(op.v == null ? '' : op.v);
      else if (field === 'value') r.value = (op.v === '' || op.v == null) ? null : Number(op.v);
      else if (field === 'component') c.name = String(op.v == null ? '' : op.v);
      else return false;
      return true;
    }
    case 'addRec': {
      // p:[li,gi,ci]  pos: up|down|end
      const ln = get(data, p[0]); if (!ln) return false;
      const g = get(ln.groups, p[1]); if (!g) return false;
      const c = get(g.components, p[2]); if (!c) return false;
      if (!Array.isArray(c.records)) c.records = [];
      const rec = normalizeRecord(op.v);
      const pos = op.pos;
      if (pos === 'up') c.records.unshift(rec);
      else if (pos === 'down' && Number.isInteger(op.idx)) c.records.splice(Math.max(0, op.idx), 0, rec);
      else c.records.push(rec);
      return true;
    }
    case 'delRec': {
      // p:[li,gi,ci,ri]
      const ln = get(data, p[0]); if (!ln) return false;
      const g = get(ln.groups, p[1]); if (!g) return false;
      const c = get(g.components, p[2]); if (!c) return false;
      if (!(p[3] >= 0 && p[3] < c.records.length)) return false;
      c.records.splice(p[3], 1);
      if (c.records.length === 0) {
        g.components.splice(p[2], 1);
        if (g.components.length === 0) ln.groups.splice(p[1], 1);
      }
      return true;
    }
    case 'addComp': {
      // p:[li,gi]  新建组件（含一条空记录）
      const ln = get(data, p[0]); if (!ln) return false;
      let g = get(ln.groups, p[1]);
      if (!g) { g = { station: op.station || '—', components: [] }; ln.groups.push(g); }
      if (!Array.isArray(g.components)) g.components = [];
      g.components.push({ name: op.v || 'New_Component', records: [normalizeRecord(op.rec)] });
      return true;
    }
    case 'addGroup': {
      const ln = get(data, p[0]); if (!ln) return false;
      if (!Array.isArray(ln.groups)) ln.groups = [];
      ln.groups.push({ station: op.v || '—', components: [] });
      return true;
    }
    case 'setLine': {
      const ln = get(data, p[0]); if (!ln) return false;
      // 可选旧名校验：协作时若索引已被他人改动，拒绝误改名
      if (op.oldName != null && String(ln.name) !== String(op.oldName)) return false;
      ln.name = String(op.v == null ? '' : op.v);
      return true;
    }
    case 'addLine': {
      // 新增产线，追加到末尾；新产线为空，后续可加记录或导入 Excel
      if (!Array.isArray(data)) return false;
      const name = String(op.v == null ? '' : op.v).trim();
      if (!name) return false;
      data.push({ name: name.slice(0, 80), groups: [] });
      return true;
    }
    case 'delLine': {
      // 删除产线；传 name 时校验，避免协作索引漂移导致误删
      const li = p[0];
      if (!(Number.isInteger(li) && li >= 0 && li < data.length)) return false;
      if (op.name != null && String(data[li].name) !== String(op.name)) return false;
      data.splice(li, 1);
      return true;
    }
    case 'setStation': {
      const ln = get(data, p[0]); if (!ln) return false;
      const g = get(ln.groups, p[1]); if (!g) return false;
      g.station = String(op.v == null ? '' : op.v);
      return true;
    }
    case 'replace': {
      if (!Array.isArray(op.v)) return false;
      data.length = 0;
      op.v.forEach(l => data.push(l));
      return true;
    }
    case 'renameDoc': return false; // 元数据操作，由 /api/docs/:id PATCH 处理
    default: return false;
  }
}

function normalizeRecord(r) {
  r = r || {};
  return { date: r.date == null ? '' : String(r.date), status: r.status == null ? '' : String(r.status), value: (r.value === '' || r.value == null) ? null : Number(r.value) };
}

function countsOf(data) {
  let lines = data.length, groups = 0, components = 0;
  data.forEach(l => { groups += (l.groups || []).length; (l.groups || []).forEach(g => components += (g.components || []).length); });
  return { lines, groups, components };
}

function publicDoc(d) {
  return {
    id: d.id, name: d.name, mode: d.mode || 'edit',
    createdAt: d.createdAt, updatedAt: d.updatedAt, rev: d.rev,
    counts: countsOf(d.data)
  };
}

/* ---------- HTTP 工具 ---------- */
const MIME = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml', '.png': 'image/png', '.ico': 'image/x-icon'
};
function send(res, code, body, type) {
  res.writeHead(code, {
    'Content-Type': type || 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Access-Control-Allow-Methods': 'GET,POST,PUT,PATCH,DELETE,OPTIONS'
  });
  res.end(body);
}
function json(res, code, obj) { send(res, code, JSON.stringify(obj)); }
function readBody(req) {
  return new Promise((resolve, reject) => {
    let buf = '';
    req.on('data', c => { buf += c; if (buf.length > 20 * 1024 * 1024) { reject(new Error('payload too large')); req.destroy(); } });
    req.on('end', () => {
      try { resolve(buf ? JSON.parse(buf) : {}); } catch (e) { reject(new Error('invalid JSON')); }
    });
    req.on('error', reject);
  });
}

function serveStatic(res, urlPath) {
  let rel = decodeURIComponent(urlPath.split('?')[0]);
  if (rel === '/' || rel === '') rel = '/index.html';
  if (rel === '/original') rel = '/original.html';
  if (rel === '/editor' || rel.startsWith('/e/')) rel = '/editor.html';
  const file = path.normalize(path.join(PUBLIC_DIR, rel));
  if (!file.startsWith(PUBLIC_DIR)) { send(res, 403, 'Forbidden', 'text/plain; charset=utf-8'); return; }
  fs.readFile(file, (err, data) => {
    if (err) { send(res, 404, 'Not Found', 'text/plain; charset=utf-8'); return; }
    send(res, 200, data, MIME[path.extname(file)] || 'application/octet-stream');
  });
}

/* ---------- 路由 ---------- */
const server = http.createServer(async (req, res) => {
  const url = req.url || '/';
  const urlPath = url.split('?')[0];
  const method = req.method || 'GET';
  if (method === 'OPTIONS') { send(res, 204, ''); return; }

  try {
    if (urlPath === '/api/health') { json(res, 200, { ok: true, ts: Date.now() }); return; }

    if (urlPath === '/api/docs' && method === 'GET') {
      const docs = store.order.map(id => store.docs[id]).filter(Boolean).map(publicDoc);
      docs.sort((a, b) => b.updatedAt - a.updatedAt);
      json(res, 200, { docs }); return;
    }

    if (urlPath === '/api/docs' && method === 'POST') {
      const b = await readBody(req);
      if (!Array.isArray(b.data)) { json(res, 400, { error: 'data 必须是数组' }); return; }
      const id = newId();
      const now = Date.now();
      const doc = {
        id, name: String(b.name || '未命名文档').slice(0, 80),
        mode: b.mode === 'readonly' ? 'readonly' : 'edit',
        createdAt: now, updatedAt: now, rev: 1, data: b.data, log: []
      };
      store.docs[id] = doc; store.order.push(id);
      saveStore(); json(res, 200, { doc: publicDoc(doc) }); return;
    }

    let m;
    if ((m = urlPath.match(/^\/api\/docs\/([^/?]+)\/ops$/)) && method === 'GET') {
      const d = store.docs[m[1]];
      if (!d) { json(res, 404, { error: '文档不存在' }); return; }
      const since = Number(new URL(req.url, 'http://x').searchParams.get('since') || 0) || 0;
      const ops = (d.log || []).filter(o => o.rev > since);
      json(res, 200, { rev: d.rev, ops }); return;
    }

    if ((m = urlPath.match(/^\/api\/docs\/([^/?]+)\/presence$/)) && method === 'GET') {
      json(res, 200, { users: listPresence(m[1]) }); return;
    }

    if ((m = urlPath.match(/^\/api\/docs\/([^/?]+)\/presence$/)) && method === 'POST') {
      const b = await readBody(req);
      if (!b.clientId) { json(res, 400, { error: '缺少 clientId' }); return; }
      if (b._leave) dropPresence(m[1], b.clientId);
      else touchPresence(m[1], b);
      json(res, 200, { ok: true, users: listPresence(m[1]) }); return;
    }

    if ((m = urlPath.match(/^\/api\/docs\/([^/?]+)\/presence$/)) && method === 'DELETE') {
      const b = await readBody(req).catch(() => ({}));
      if (b.clientId) dropPresence(m[1], b.clientId);
      json(res, 200, { ok: true }); return;
    }

    if ((m = urlPath.match(/^\/api\/docs\/([^/?]+)\/op$/)) && method === 'POST') {
      const d = store.docs[m[1]];
      if (!d) { json(res, 404, { error: '文档不存在' }); return; }
      const b = await readBody(req);
      // 硬保护：内容操作（含 replace 示例内容）不得改变文档名称，名称只能通过 PATCH 修改
      const nameBefore = d.name;
      const ok = applyOp(d.data, b.op);
      if (!ok) { json(res, 200, { ok: false, rev: d.rev, reason: '操作无法应用（可能已被其他修改改变结构）' }); return; }
      d.name = nameBefore;
      d.rev += 1; d.updatedAt = Date.now();
      d.log = d.log || [];
      d.log.push({ rev: d.rev, clientId: b.clientId || '', uid: b.uid || '', op: b.op });
      if (d.log.length > MAX_LOG) d.log.splice(0, d.log.length - MAX_LOG);
      saveStore();
      json(res, 200, { ok: true, rev: d.rev }); return;
    }

    if ((m = urlPath.match(/^\/api\/docs\/([^/?]+)$/)) && method === 'GET') {
      const d = store.docs[m[1]];
      if (!d) { json(res, 404, { error: '文档不存在' }); return; }
      json(res, 200, { doc: { id: d.id, name: d.name, mode: d.mode || 'edit', rev: d.rev, updatedAt: d.updatedAt, data: d.data } }); return;
    }

    if ((m = urlPath.match(/^\/api\/docs\/([^/?]+)$/)) && method === 'PATCH') {
      const d = store.docs[m[1]];
      if (!d) { json(res, 404, { error: '文档不存在' }); return; }
      const b = await readBody(req);
      if (b.name != null) d.name = String(b.name).slice(0, 80);
      if (b.mode === 'readonly' || b.mode === 'edit') d.mode = b.mode;
      d.updatedAt = Date.now(); saveStore();
      json(res, 200, { doc: publicDoc(d) }); return;
    }

    if ((m = urlPath.match(/^\/api\/docs\/([^/?]+)$/)) && method === 'DELETE') {
      const d = store.docs[m[1]];
      if (!d) { json(res, 404, { error: '文档不存在' }); return; }
      delete store.docs[m[1]];
      store.order = store.order.filter(x => x !== m[1]);
      saveStore(); json(res, 200, { ok: true }); return;
    }

    if (urlPath.startsWith('/api/')) { json(res, 404, { error: '未知接口' }); return; }
    serveStatic(res, url);
  } catch (e) {
    console.error('request error:', e);
    if (!res.headersSent) json(res, 400, { error: e.message || '请求错误' });
  }
});

bootstrap();
process.on('SIGTERM', () => { saveStoreNow(); server.close(() => process.exit(0)); });
process.on('SIGINT', () => { saveStoreNow(); server.close(() => process.exit(0)); });
