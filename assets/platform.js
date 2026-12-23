/* 저장소 연결: Google 스프레드시트(팀 공용) 또는 이 브라우저(API_URL이 비었을 때) */
(() => {
  const cfg = window.LIBRARY_CONFIG || {};
  const API = (cfg.API_URL || '').trim();
  const LS = 'manyo-library:';
  const get = k => { try { return localStorage.getItem(LS + k) || ''; } catch { return ''; } };
  const put = (k, v) => { try { localStorage.setItem(LS + k, v); return true; } catch { return false; } };

  let docs = {}, raw = '{}', loaded = false, key = get('key'), name = get('name'), writing = 0, gen = 0, sheetUrl = '';
  const subs = new Set();
  const emit = () => { subs.forEach(f => f()); drawBar(); };
  const accept = d => { const s = JSON.stringify(d); if (loaded && s === raw) return; raw = s; docs = d; loaded = true; emit(); };

  async function call(body) {
    let r;
    try {
      // text/plain으로 보내야 Apps Script가 사전 요청(CORS preflight) 없이 받습니다.
      const res = await fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ key, ...body }) });
      r = await res.json();
    } catch { throw { code: 'unavailable' }; }
    if (r.error === 'auth') { askLogin('팀 암호가 맞지 않습니다.'); throw { code: 'unavailable' }; }
    if (r.error) throw { code: r.error, message: r.message };
    return r;
  }

  async function pull() {
    if (!API) return;
    const g = gen, r = await call({ action: 'list' });
    sheetUrl = r.sheetUrl || '';
    for (const p in r.docs) if (p.startsWith('briefs/')) { delete r.docs[p].perf; const v = r.perf?.[p.slice(7)]; if (v) r.docs[p].perf = v; }
    if (g === gen && !writing) accept(r.docs); // 저장 중에 받은 이전 목록은 버립니다.
  }

  async function write(ops) {
    let saved = {};
    if (API) {
      writing++;
      try { saved = (await call({ action: 'write', user: name, ops })).saved || {}; } finally { writing--; gen++; }
    }
    const next = { ...docs };
    for (const o of ops) {
      if (o.op === 'delete') delete next[o.path];
      else if (o.op === 'update') { if (!next[o.path]) throw { code: 'invalid_argument' }; next[o.path] = { ...next[o.path], ...o.data }; }
      else next[o.path] = o.data;
      if (saved[o.path]) next[o.path] = { ...saved[o.path], ...(docs[o.path]?.perf ? { perf: docs[o.path].perf } : {}) };
    }
    if (!API && !put('docs', JSON.stringify(next))) throw { code: 'quota_exceeded' };
    accept(JSON.parse(JSON.stringify(next)));
  }

  /* ── 화면이 쓰는 저장소 인터페이스 ── */
  const snap = (id, v) => ({ id, exists: !!v, data: () => v, metadata: { fromCache: false, hasPendingWrites: false } });
  const sub = f => { const g = () => loaded && f(); subs.add(g); g(); return () => subs.delete(g); };
  const db = {
    doc: path => ({
      set: data => write([{ op: 'set', path, data }]),
      update: data => write([{ op: 'update', path, data }]),
      delete: () => write([{ op: 'delete', path }]),
      onSnapshot: next => sub(() => next(snap(path.split('/')[1], docs[path])))
    }),
    collection: c => ({
      onSnapshot: next => sub(() => next({
        docs: Object.keys(docs).filter(p => p.startsWith(c + '/')).sort().map(p => snap(p.split('/')[1], docs[p])),
        metadata: { fromCache: false }
      }))
    })
  };

  const people = () => [...new Set(Object.values(docs).flatMap(d => [d.own, d.by]).filter(x => x && x !== 'me'))];
  const user = {
    id: async () => API ? name : 'me',
    can: async () => true,
    profiles: async ids => Object.fromEntries(ids.map(i => [i, { id: i, name: i === 'me' ? '' : i }])),
    search: async q => {
      const all = people().map(n => ({ id: n, name: n }));
      if (!q) return all;
      const hit = all.filter(p => p.name.includes(q));
      return hit.some(p => p.name === q) ? hit : [...hit, { id: q, name: q }];
    }
  };

  const parse = t => {
    const a = t.search(/[[{]/), b = Math.max(t.lastIndexOf(']'), t.lastIndexOf('}'));
    if (a < 0 || b < a) throw { code: 'unavailable' };
    return JSON.parse(t.slice(a, b + 1));
  };
  /* ── AI: 각자 넣은 키로 Anthropic에 직접 요청합니다. 키는 스프레드시트로 보내지 않습니다. ── */
  const tab = { get: () => { try { return sessionStorage.getItem(LS + 'ai') || ''; } catch { return ''; } }, set: v => { try { sessionStorage.setItem(LS + 'ai', v); } catch {} } };
  let aiKey = get('ai') || tab.get(), kbox, done;
  const setKey = (v, keep) => { aiKey = v; put('ai', keep ? v : ''); tab.set(keep ? '' : v); drawBar(); };
  function askKey(msg) {
    if (!kbox) {
      kbox = document.createElement('dialog');
      kbox.innerHTML = '<form style="padding:24px;display:grid;gap:14px"><h2>내 AI 키</h2><p id="k-msg"></p><label class="f">Anthropic API 키<input id="k-key" type="password" autocomplete="off" placeholder="sk-ant-..." required></label><label class="ck"><input type="checkbox" id="k-keep"><span>이 브라우저에 기억하기 <span class="mut">공용 컴퓨터에서는 선택하지 마세요. 선택하지 않으면 탭을 닫을 때 지워집니다.</span></span></label><p class="sm mut">AI를 쓸 때마다 이 키의 계정으로 요금이 나옵니다. 키는 팀 스프레드시트에 저장되지 않고 다른 팀원에게 보이지 않습니다.</p><p class="sm"><button type="button" id="k-help" style="background:none;border:0;padding:0;color:var(--vt);text-decoration:underline;min-height:28px">키 발급 방법 보기</button></p><div class="row"><button class="b p">저장</button><button type="button" class="b" id="k-no">취소</button><button type="button" class="b d" id="k-del">키 지우기</button></div></form>';
      document.body.append(kbox);
      const f = s => kbox.querySelector(s), end = ok => { f('#k-key').value = ''; kbox.close(); const d = done; done = null; d?.(ok); };
      kbox.querySelector('form').addEventListener('submit', e => { e.preventDefault(); const v = f('#k-key').value.trim(); if (!v) return; setKey(v, f('#k-keep').checked); end(true); });
      f('#k-help').onclick = () => { end(false); location.hash = 'ai-setup'; };
      f('#k-no').onclick = () => end(false);
      f('#k-del').onclick = () => { setKey('', false); end(false); };
      kbox.addEventListener('cancel', e => { e.preventDefault(); end(false); });
    }
    kbox.querySelector('#k-msg').textContent = msg || 'AI 제안을 쓰려면 본인의 API 키를 입력하세요.';
    kbox.querySelector('#k-keep').checked = !!get('ai');
    kbox.querySelector('#k-del').hidden = !aiKey;
    done?.(false);
    return new Promise(r => { done = r; if (!kbox.open) kbox.showModal(); });
  }
  const aiErr = message => ({ code: 'ai', message });
  async function askClaude(prompt) {
    let res, body;
    try {
      res = await fetch('https://api.anthropic.com/v1/messages', {
        method: 'POST',
        headers: { 'content-type': 'application/json', 'x-api-key': aiKey, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' },
        body: JSON.stringify({ model: cfg.AI_MODEL || 'claude-sonnet-5-6', max_tokens: 8000, messages: [{ role: 'user', content: prompt }] })
      });
      body = await res.json();
    } catch { throw aiErr('Anthropic에 연결하지 못했습니다. 회사 네트워크 차단 여부를 확인하세요'); }
    if (res.ok) return body.content.filter(c => c.type === 'text').map(c => c.text).join('');
    const why = body?.error?.message || '';
    if (res.status === 401) { if (await askKey('키가 맞지 않습니다. 다시 확인해 주세요.')) return askClaude(prompt); throw aiErr('API 키를 확인해야 AI 제안을 쓸 수 있습니다'); }
    if (res.status === 429) throw { code: 'rate_limited' };
    if (/credit|billing/i.test(why)) throw aiErr('API 계정의 크레딧이 부족합니다');
    if (res.status === 403 || res.status === 404) throw aiErr('이 키로는 설정된 모델을 쓸 수 없습니다. config.js의 AI_MODEL을 확인하세요');
    throw aiErr('AI 제안을 받지 못했습니다. 잠시 후 다시 시도하세요');
  }
  const sample = { json: async prompt => {
    if (!aiKey && !(await askKey())) throw aiErr('API 키를 넣으면 AI 제안을 쓸 수 있습니다');
    return parse(await askClaude(prompt));
  } };

  const save = (filename, data) => {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([data], { type: 'text/plain;charset=utf-8' }));
    a.download = filename; document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  };

  /* ── 팀 암호 입력 ── */
  let box, enter;
  const ready = new Promise(r => enter = r);
  function askLogin(msg) {
    if (!box) {
      box = document.createElement('dialog');
      box.innerHTML = '<form style="padding:24px;display:grid;gap:14px"><h2>콘텐츠 라이브러리</h2><p class="mut" id="lg-msg"></p><label class="f">이름<input id="lg-name" autocomplete="name" required></label><label class="f">팀 암호<input id="lg-key" type="password" autocomplete="current-password" required></label><button class="b p" id="lg-go">들어가기</button></form>';
      document.body.append(box);
      box.addEventListener('cancel', e => e.preventDefault());
      box.querySelector('form').addEventListener('submit', async e => {
        e.preventDefault();
        const go = box.querySelector('#lg-go');
        name = box.querySelector('#lg-name').value.trim(); key = box.querySelector('#lg-key').value;
        go.disabled = true; box.querySelector('#lg-msg').textContent = '확인하고 있습니다';
        try { await pull(); put('name', name); put('key', key); box.close(); enter(); }
        catch (err) { if (err.code === 'unavailable' && !box.dataset.auth) box.querySelector('#lg-msg').textContent = '저장소에 연결하지 못했습니다. 잠시 후 다시 시도하세요.'; }
        delete box.dataset.auth; go.disabled = false;
      });
    }
    if (msg) box.dataset.auth = 1;
    box.querySelector('#lg-msg').textContent = msg || '담당자 표시에 쓸 이름과 팀 암호를 입력하세요.';
    box.querySelector('#lg-name').value = name;
    if (!box.open) { delete box.dataset.auth; box.showModal(); }
  }

  /* ── 하단 관리 줄 ── */
  const bar = document.createElement('footer');
  bar.className = 'w row sp sm'; bar.style.cssText = 'padding-block:16px 32px;border-top:1px solid var(--ln)';
  bar.innerHTML = '<span class="mut" id="pf-s"></span><span class="row"><button class="b" id="pf-seed" hidden>가이드 예시 넣기</button><button class="b" id="pf-out">백업 내려받기</button><button class="b" id="pf-in">백업 불러오기</button><button class="b" id="pf-ai"></button><button class="b" id="pf-me">이름·암호 변경</button><input type="file" id="pf-file" accept=".json" hidden></span>';
  document.body.append(bar);
  const q = s => bar.querySelector(s), say = t => q('#pf-s').textContent = t;
  function drawBar() {
    say(API ? `팀 공용 스프레드시트에 저장 중${name ? ' · ' + name : ''}` : '이 브라우저에만 저장 중입니다. 팀과 함께 쓰려면 config.js를 설정하세요.');
    q('#pf-seed').hidden = !loaded || Object.keys(docs).length > 0; q('#pf-me').hidden = !API; q('#pf-ai').textContent = aiKey ? '내 AI 키 변경' : '내 AI 키 넣기';
  }
  async function load(obj) {
    const ok = Object.entries(obj || {}).filter(([p, d]) => /^(products|briefs|hooks|settings)\/[\w-]+$/.test(p) && d && typeof d === 'object');
    if (!ok.length) { say('불러올 데이터가 없는 파일입니다.'); return; }
    const add = ok.filter(([p]) => !docs[p]); // 이미 있는 항목은 덮어쓰지 않습니다.
    for (let i = 0; i < add.length; i += 100) await write(add.slice(i, i + 100).map(([path, data]) => ({ op: 'set', path, data })));
    say(`${add.length}건을 불러왔습니다. 이미 있던 ${ok.length - add.length}건은 그대로 두었습니다.`);
  }
  const fail = () => say('처리하지 못했습니다. 파일과 연결 상태를 확인하세요.');
  q('#pf-seed').onclick = async () => { try { await load(await (await fetch('data/initial-data.json')).json()); } catch { fail(); } };
  q('#pf-out').onclick = () => save('content-library-backup.json', JSON.stringify(docs, null, 1));
  q('#pf-in').onclick = () => q('#pf-file').click();
  q('#pf-file').onchange = async e => { try { await load(JSON.parse(await e.target.files[0].text())); } catch { fail(); } e.target.value = ''; };
  q('#pf-ai').onclick = () => askKey('AI 제안에 쓸 본인의 API 키를 입력하세요.');
  q('#pf-me').onclick = () => { put('key', ''); location.reload(); };

  /* ── 시작 ── */
  if (API) {
    if (key && name) pull().then(enter, e => { if (!box?.open) { say('저장소에 연결하지 못했습니다. 다시 시도하고 있습니다.'); } });
    else askLogin();
    const again = () => { if (!document.hidden && key && !box?.open) pull().then(enter, () => {}); };
    setInterval(again, Math.max(10, cfg.REFRESH_SECONDS || 20) * 1000);
    document.addEventListener('visibilitychange', again);
  } else {
    try { accept(JSON.parse(get('docs') || '{}')); } catch { accept({}); }
    enter();
  }
  drawBar();

  window.LIBRARY = { remote: !!API, sheetUrl: () => sheetUrl, askKey: () => askKey(), stats: force => call({ action: 'stats', force: !!force }) };
  window.claude = { use: async n => {
    await ready;
    return { db, user, sample, downloads: { save: async f => save(f.filename, f.data) } }[n] ?? null;
  } };
})();
