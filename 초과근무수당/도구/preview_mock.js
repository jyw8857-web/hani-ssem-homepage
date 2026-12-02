// 미리보기 전용: claude.ai 저장소를 로컬 '7_암호화 결과' 파일로 흉내 (쓰기는 메모리에만)
(() => {
  const mem = {}, listeners = [];
  const snapDoc = (id, d) => ({ id, exists: d != null, data: () => d ?? undefined, metadata: { fromCache: false, hasPendingWrites: false } });
  const split = path => { const i = path.lastIndexOf('/'); return [path.slice(0, i), path.slice(i + 1)]; };
  async function list(col){
    let docs = [];
    if (!col.startsWith('data/')) docs = await (await fetch('/db/list/' + col)).json();
    const map = new Map(docs.map(d => [d.id, d.data]));
    for (const [p, d] of Object.entries(mem)){ const [c, id] = split(p); if (c === col){ if (d == null) map.delete(id); else map.set(id, d); } }
    return [...map].map(([id, d]) => snapDoc(id, d));
  }
  const notify = col => listeners.filter(l => l.col === col).forEach(l => l.run());
  function query(col, filters){
    const q = {
      where: (f, op, v) => query(col, filters.concat([[f, v]])),
      orderBy: () => q, limit: () => q,
      get: async () => { const docs = (await list(col)).filter(d => filters.every(([f, v]) => d.data()?.[f] === v)); return { docs, size: docs.length, empty: !docs.length, docChanges: () => [], metadata: {} }; },
      onSnapshot(next){ const l = { col, run: () => q.get().then(next) }; listeners.push(l); setTimeout(l.run, 0); return () => {}; },
      doc: id => docRef(col + '/' + id),
    };
    return q;
  }
  function docRef(path){
    const [col, id] = split(path);
    return {
      id, path,
      get: async () => { if (path in mem) return snapDoc(id, mem[path]); if (col.startsWith('data/')) return snapDoc(id, null);
        const r = await fetch('/db/doc/' + col + '/' + id); return snapDoc(id, r.ok ? await r.json() : null); },
      set: async d => { mem[path] = JSON.parse(JSON.stringify(d)); notify(col); },
      update: async d => { mem[path] = { ...(mem[path] || {}), ...d }; notify(col); },
      delete: async () => { mem[path] = null; notify(col); },
      onSnapshot(next){ this.get().then(next); return () => {}; },
    };
  }
  const db = { doc: docRef, collection: col => query(col, []) };
  const user = { canEdit: async () => true, isOwner: async () => true, id: async () => 'u_preview', can: async () => true, me: async () => ({ id: 'u_preview', name: '', isOwner: true, canEdit: true }) };
  window.claude = { use: async n => n === 'db' ? db : n === 'user' ? user : n === 'downloads' ? { save: async () => ({ status: 'saved' }) } : null };
  try { localStorage.clear(); } catch (e) {}
})();
