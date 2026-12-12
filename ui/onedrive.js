'use strict';

const $ = id => document.getElementById(id);
const call = (cmd, args) => window.__TAURI_INTERNALS__.invoke(cmd, args);
const saveName = new URLSearchParams(location.search).get('save'); // set when used as "Save As"
let trail = [{ id: undefined, name: 'My files' }];

const say = text => { $('message').textContent = text || ''; };
const run = fn => async () => {
  say('');
  try { await fn(); } catch (e) { say(e.message); }
};

async function list() {
  const here = trail[trail.length - 1];
  say('Loading…');
  const items = await call('od_list', { folderId: here.id });
  say(items.length ? '' : 'Nothing here yet.');
  $('trail').replaceChildren(...trail.map((t, i) => {
    const a = document.createElement('button');
    a.textContent = t.name;
    a.onclick = run(async () => { trail = trail.slice(0, i + 1); await list(); });
    return a;
  }));
  $('list').replaceChildren(...items.filter(item => item.folder || !saveName).map(item => {
    const li = document.createElement('li');
    li.textContent = `${item.folder ? '📁' : '📄'} ${item.name}`;
    li.onclick = run(async () => {
      if (item.folder) { trail.push(item); await list(); return; }
      say(`Opening ${item.name}…`);
      await call('od_open', { id: item.id });
      say('');
    });
    return li;
  }));
}

async function refresh() {
  const status = await call('od_status');
  $('signin').hidden = status.signedIn;
  $('files').hidden = !status.signedIn;
  if (!status.signedIn) { $('client').value = localStorage.clientId || ''; return; }
  $('user').textContent = `Signed in as ${status.user}`;
  if (saveName) { $('savebar').hidden = false; $('name').value = saveName; }
  await list();
}

$('go').onclick = run(async () => {
  localStorage.clientId = $('client').value.trim();
  say('Finish signing in in your web browser…');
  await call('od_signin', { clientId: $('client').value });
  say('');
  await refresh();
});
$('out').onclick = run(async () => { await call('od_signout'); trail = trail.slice(0, 1); await refresh(); });
$('save').onclick = run(async () => {
  const ext = saveName.slice(saveName.lastIndexOf('.'));
  let name = $('name').value.replace(/[\\/:*?"<>|]/g, '').trim();
  if (name.toLowerCase().endsWith(ext.toLowerCase())) name = name.slice(0, -ext.length);
  if (!name) return say('Type a file name.');
  await call('od_picked', { target: { folderId: trail[trail.length - 1].id, name: name + ext } });
});
$('cancel').onclick = run(() => call('od_picked', { target: null }));

run(refresh)();
