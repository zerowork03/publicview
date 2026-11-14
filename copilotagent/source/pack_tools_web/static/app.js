'use strict';
// file_pack Web 版の画面。フレームワークなし。表示はすべて textContent で入れる。

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const sleep = ms => new Promise(r => setTimeout(r, ms));
const S = { state: null, classes: [], pk: null };

const api = async (path, body = {}) => {
  const r = await fetch(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  const j = await r.json().catch(() => ({ error: r.statusText }));
  if (!r.ok) throw new Error(j.error || r.statusText);
  return j;
};

const h = (tag, attrs = {}, ...kids) => {
  const e = document.createElement(tag);
  Object.entries(attrs).forEach(([k, v]) => k === 'on' ? Object.entries(v).forEach(([ev, f]) => e.addEventListener(ev, f)) : e.setAttribute(k, v));
  e.append(...kids.flat().filter(x => x != null));
  return e;
};

const dirname = p => p.replace(/[\\/][^\\/]*$/, '');
const byName = (a, b) => a.toLowerCase() < b.toLowerCase() ? -1 : a.toLowerCase() > b.toLowerCase() ? 1 : 0;
const uniq = a => [...new Set(a)];
const fmtSize = n => n < 1024 ? n + ' B' : (n / 1024).toFixed(1) + ' KB';

// ---------- パス入力欄 ----------
const field = key => $(`.pf[data-key="${key}"]`);
const getVal = el => el.dataset.kind === 'dir' ? $('input', el).value.trim() : $('textarea', el).value.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
const setVal = (el, v) => { (el.dataset.kind === 'dir' ? $('input', el) : $('textarea', el)).value = Array.isArray(v) ? v.join('\n') : v; };

const buildField = el => {
  const single = el.dataset.kind === 'dir';
  const input = single ? h('input', { type: 'text', placeholder: 'パスを入力、または「参照」' }) : h('textarea', { placeholder: '1 行に 1 パス。「参照」で追加できます' });
  const bar = h('div', { class: 'pf-bar' }, h('button', { on: { click: () => openPicker(el) } }, '参照…'),
    single ? null : h('button', { on: { click: () => setVal(el, []) } }, 'クリア'));
  el.append(input, bar);
};

// ---------- パスピッカー ----------
const dlg = () => $('#picker');
const pkExts = () => $('#pk-exts').value.split(',').map(s => s.trim()).filter(Boolean).map(s => s.startsWith('.') ? s : '.' + s);

const openPicker = async el => {
  const kind = el.dataset.kind;
  const first = [].concat(getVal(el))[0] || '';
  const start = S.state.settings.last[el.dataset.key] || (first ? dirname(first) : '');
  S.pk = { el, kind, cur: '' };
  $('#pk-exts').value = el.dataset.exts || '';
  $('#pk-drive').replaceChildren(h('option', { value: '' }, '移動先…'), ...S.state.roots.map(r => h('option', { value: r.path }, r.name)));
  $('#pk-files').style.display = kind === 'dir' ? 'none' : '';
  $('#pk-choose').textContent = kind === 'dir' ? 'このフォルダを選ぶ' : 'このフォルダを追加';
  $('#pk-choose').style.display = kind === 'files' ? 'none' : '';
  ['#pk-all', '#pk-recurse', '#pk-add'].forEach(s => { $(s).style.display = kind === 'dir' ? 'none' : ''; });
  dlg().showModal();
  await loadDir(start);
};

const loadDir = async path => {
  try {
    const d = await api('/api/fs/list', { path, exts: pkExts() });
    Object.assign(S.pk, { cur: d.path, parent: d.parent });
    $('#pk-path').value = d.path;
    $('#pk-msg').textContent = d.truncated ? '件数が多いため一部だけ表示しています' : '';
    $('#pk-dirs').replaceChildren(...d.dirs.map(n => h('li', { on: { click: () => loadDir(join(d.path, n)) } }, '📁 ' + n)));
    $('#pk-files').replaceChildren(...d.files.map(f => h('li', {}, h('label', {}, h('input', { type: 'checkbox', value: join(d.path, f.name) }), ' ' + f.name + '  (' + fmtSize(f.size) + ')'))));
  } catch (e) { $('#pk-msg').textContent = e.message; }
};

const join = (dir, name) => dir.replace(/[\\/]+$/, '') + (S.state.sep || '/') + name;

const applyPick = async paths => {
  const { el } = S.pk;
  if (el.dataset.kind === 'dir') setVal(el, paths[0] || '');
  else {
    const cur = getVal(el);
    // 並べる指定のときは既存の順を保ち、新しい分だけ名前順で末尾に足す
    setVal(el, el.dataset.sort ? [...cur, ...uniq(paths).filter(p => !cur.includes(p)).sort(byName)] : uniq([...cur, ...paths]));
  }
  const last = { [el.dataset.key]: S.pk.cur };
  S.state.settings.last = { ...S.state.settings.last, ...last };
  api('/api/settings', { last }).catch(() => {});
};

const checked = () => $$('#pk-files input:checked').map(i => i.value);

const initPicker = () => {
  $('#pk-up').onclick = () => loadDir(S.pk.parent || '');
  $('#pk-go').onclick = () => loadDir($('#pk-path').value);
  $('#pk-path').onkeydown = e => { if (e.key === 'Enter') loadDir($('#pk-path').value); };
  $('#pk-exts').onchange = () => loadDir(S.pk.cur);
  $('#pk-drive').onchange = e => { if (e.target.value) loadDir(e.target.value); };
  $('#pk-close').onclick = () => dlg().close();
  $('#pk-choose').onclick = async () => { await applyPick([S.pk.cur]); dlg().close(); };
  $('#pk-all').onclick = () => $$('#pk-files input').forEach(i => { i.checked = true; });
  $('#pk-add').onclick = async () => { await applyPick(checked()); dlg().close(); };
  $('#pk-recurse').onclick = async () => {
    try { const r = await api('/api/fs/expand', { path: S.pk.cur, exts: pkExts() }); await applyPick(r.files); $('#pk-msg').textContent = r.total + ' 件を追加しました' + (r.truncated ? '（上限のため一部）' : ''); }
    catch (e) { $('#pk-msg').textContent = e.message; }
  };
};

// ---------- 結果パネルとジョブ ----------
const panel = el => {
  const status = h('div', { class: 'status' }), sum = h('ul'), files = h('ul'), actions = h('div', { class: 'actions' }), log = h('pre');
  el.replaceChildren(status, sum, files, actions, log);
  el.hidden = true;
  return {
    actions, status,
    reset() { el.hidden = false; status.className = 'status'; status.textContent = '実行中…'; sum.replaceChildren(); files.replaceChildren(); actions.replaceChildren(); log.textContent = ''; },
    log(lines) { if (lines.length) { log.textContent += lines.join('\n') + '\n'; log.scrollTop = log.scrollHeight; } },
    finish(j) {
      status.className = 'status ' + j.status;
      status.textContent = j.status === 'done' ? '完了' : 'エラー: ' + j.error;
      const r = j.result;
      if (!r) return;
      sum.replaceChildren(...r.summary.map(s => h('li', {}, s)));
      files.replaceChildren(...r.files.map(f => h('li', {}, h('a', { href: f.url, download: f.name.split('/').pop() }, f.name), '  (' + fmtSize(f.size) + ')')));
      actions.append(h('button', { on: { click: () => api('/api/open_output', { job: j.id }).then(o => { if (!o.opened) alert('出力フォルダ: ' + r.dir); }) } }, '出力フォルダを開く'));
    },
    fail(msg) { el.hidden = false; status.className = 'status error'; status.textContent = 'エラー: ' + msg; },
  };
};

const runJob = async (startPath, body, p, btn) => {
  p.reset();
  if (btn) btn.disabled = true;
  try {
    const { job } = await api(startPath, body);
    let since = 0;
    for (;;) {
      const j = await api('/api/job/' + job, { since });
      since = j.total;
      p.log(j.log);
      if (j.status !== 'running') { p.finish(j); return j; }
      await sleep(400);
    }
  } catch (e) { p.fail(e.message); return null; }
  finally { if (btn) btn.disabled = false; }
};

// ---------- タブ ----------
const showTab = name => {
  $$('.tabs button').forEach(b => b.classList.toggle('on', b.dataset.tab === name));
  $$('.tab').forEach(t => t.classList.toggle('on', t.id === 'tab-' + name));
};

// ---------- 各タブ ----------
const init = async () => {
  $$('.pf').forEach(buildField);
  initPicker();
  $$('.tabs button').forEach(b => { b.onclick = () => showTab(b.dataset.tab); });
  const P = { list: panel($('#res-list')), pack: panel($('#res-pack')), dec: panel($('#res-dec')), trace: panel($('#res-trace')), classes: panel($('#res-classes')) };

  const loadState = async () => {
    S.state = await api('/api/state');
    $('#jdk').value = S.state.settings.jdk_path;
    $('#jdk-info').textContent = (S.state.settings.jdk_path ? '' : 'JDK_DIR: ' + (S.state.jdk_default || '未指定') + ' / ') + 'java: ' + (S.state.java || '見つかりません') + ' / javap: ' + (S.state.javap || '見つかりません');
  };
  await loadState();
  $('#jdk-save').onclick = async () => { await api('/api/settings', { jdk_path: $('#jdk').value }); await loadState(); };

  const packBody = extra => ({ max_kb: Number($('#pack-kb').value) || 0, ...extra });

  $('#list-run').onclick = e => runJob('/api/list/start', { root: getVal(field('list.root')), include_test: $('#list-test').checked }, P.list, e.target);
  $('#pack-run').onclick = e => runJob('/api/pack/start', packBody({ files: getVal(field('pack.files')), root: getVal(field('pack.root')) }), P.pack, e.target);

  $('#dec-run').onclick = async e => {
    const j = await runJob('/api/decompile/start', { targets: getVal(field('dec.targets')) }, P.dec, e.target);
    if (!j || !j.result || !j.result.extra.java_files.length) return;
    const { java_files, out_dir } = j.result.extra;
    P.dec.actions.append(
      h('button', { on: { click: () => { setVal(field('pack.files'), java_files); setVal(field('pack.root'), out_dir); showTab('pack'); } } }, '戻した .java をまとめるタブへ渡す'),
      h('button', { on: { click: () => { showTab('pack'); runJob('/api/pack/start', packBody({ files: java_files, root: out_dir }), P.pack); } } }, '戻した .java をそのまま .md にまとめる'));
  };

  const showClasses = () => {
    const f = $('#trace-filter').value.trim().toLowerCase();
    const hits = S.classes.filter(n => !f || n.toLowerCase().includes(f));
    $('#trace-list').replaceChildren(...hits.slice(0, 3000).map(n => h('option', { value: n }, n)));
    $('#trace-count').textContent = S.classes.length ? hits.length + ' / ' + S.classes.length + ' 件' + (hits.length > 3000 ? '（先頭 3000 件を表示）' : '') : '';
  };
  $('#trace-filter').oninput = showClasses;
  $('#trace-list').onchange = e => { if (e.target.value) $('#trace-start').value = e.target.value; };
  $('#trace-classes').onclick = async e => {
    const j = await runJob('/api/trace/classes', { build: getVal(field('trace.build')) }, P.classes, e.target);
    if (j && j.result) { S.classes = j.result.extra.classes; showClasses(); }
  };
  $('#trace-run').onclick = async e => {
    const j = await runJob('/api/trace/start', {
      build: getVal(field('trace.build')), src: getVal(field('trace.src')), start: $('#trace-start').value,
      depth: $('#trace-depth').value, prefix: $('#trace-prefix').value }, P.trace, e.target);
    if (!j || !j.result || !j.result.extra.found) return;
    P.trace.actions.append(h('button', { on: { click: () => { showTab('pack'); runJob('/api/pack/start', packBody({ into_job: j.dir, root: j.result.extra.src }), P.pack); } } }, '見つかった .java を .md にまとめる'));
  };
};

init().catch(e => { document.body.prepend(h('pre', { class: 'err' }, '起動に失敗しました: ' + e.message)); });
