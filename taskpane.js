// Khung "The Thuc" trong Word: goi loi C# (WebAssembly) tren chinh van ban dang mo.
// Van ban xu ly hoan toan trong may, khong gui di dau.
import { isFormatGroup, locate, wordSearchText, normText, pickChange } from './locate.js?v=0.10.4-1796544028';

const $ = (id) => document.getElementById(id);
let engine = null;          // ham [JSExport] cua loi C#
let report = null;          // ket qua Kiem tra gan nhat
const choice = new Map();   // id cho sua -> co ap dung khong (nguoi dung chon)
const rowById = new Map();  // id cho sua -> dong trong khung
const markById = new Map(); // id ghi chu Word -> id cho sua
let paraTexts = [];         // chu cac doan luc tim vi tri cho sua
let working = false;        // dang sua: bo qua su kien bam trong van ban

// ------------------------------------------------------------------ trang thai

function status(msg, kind = '') {
  const s = $('status');
  s.textContent = msg;
  s.className = 'status' + (kind ? ' ' + kind : '');
  s.hidden = !msg;
}

function busy(on) {
  for (const id of ['btnFormat', 'btnSpell', 'btnCheck', 'btnMark', 'btnUnmark']) $(id).disabled = on || !engine;
}

const OPT_KEY = 'thethuc-addin-options';
function loadOptions() {
  try {
    const o = JSON.parse(localStorage.getItem(OPT_KEY) || '{}');
    for (const k of ['optTrack', 'optSpell', 'optPages', 'optTone', 'optMarks']) if (k in o) $(k).checked = !!o[k];
    if ('optStandard' in o) $('optStandard').value = String(o.optStandard);
  } catch { /* khong luu duoc thi dung mac dinh */ }
}
function saveOptions() {
  try {
    const o = {};
    for (const k of ['optTrack', 'optSpell', 'optPages', 'optTone', 'optMarks']) o[k] = $(k).checked;
    o.optStandard = $('optStandard').value;
    localStorage.setItem(OPT_KEY, JSON.stringify(o));
  } catch { /* bo qua */ }
}
function opts() {
  return {
    standard: parseInt($('optStandard').value, 10),
    track: $('optTrack').checked,
    spell: $('optSpell').checked,
    pages: $('optPages').checked,
    tone: $('optTone').checked,
  };
}

// ------------------------------------------------------------------ nap loi C#

async function loadEngine() {
  // Them ?v=<phien ban> vao moi file cua bo sua: Word khong lay nham file cu trong bo nho dem
  const v = new URL(import.meta.url).searchParams.get('v');
  const tag = (u) => (v ? u + (u.includes('?') ? '&' : '?') + 'v=' + v : u);
  const { dotnet } = await import(tag('./engine/dotnet.js'));
  const rt = await dotnet
    .withResourceLoader((type, name, defaultUri) => tag(defaultUri))
    .create();
  const exp = await rt.getAssemblyExports(rt.getConfig().mainAssemblyName);
  engine = exp.TheThuc.WordAddin.Engine;
  const sel = $('optStandard');
  JSON.parse(engine.StandardsJson()).forEach((s, i) => {
    const o = document.createElement('option');
    o.value = String(i);
    o.textContent = s.name;
    o.title = s.description;
    sel.appendChild(o);
  });
}

// ------------------------------------------------------------------ doc van ban dang mo

/** Toan bo van ban dang mo (ca phan chua luu) dang .docx. */
function getDocBytes() {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4 * 1024 * 1024 }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(res.error.message));
      const file = res.value;
      const parts = new Array(file.sliceCount);
      let got = 0;
      const done = (err) => file.closeAsync(() => (err ? reject(err) : resolve(concat(parts))));
      for (let i = 0; i < file.sliceCount; i++) {
        file.getSliceAsync(i, (r) => {
          if (r.status !== Office.AsyncResultStatus.Succeeded) return done(new Error(r.error.message));
          parts[r.value.index] = new Uint8Array(r.value.data);
          if (++got === file.sliceCount) done();
        });
      }
    });
  });
}

function concat(parts) {
  const total = parts.reduce((n, p) => n + p.length, 0);
  const out = new Uint8Array(total);
  let pos = 0;
  for (const p of parts) { out.set(p, pos); pos += p.length; }
  return out;
}

function toBase64(bytes) {
  let s = '';
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
}

function runEngine(bytes, save, decisions) {
  const o = opts();
  const json = engine.Run(bytes, o.standard, save, decisions ? JSON.stringify(decisions) : '', o.spell, o.track, o.pages, o.tone);
  const r = JSON.parse(json);
  if (r.error) throw new Error(r.error);
  return r;
}

// ------------------------------------------------------------------ kiem tra (xem truoc)

async function check() {
  status('Đang kiểm tra văn bản…');
  await removeMarks().catch(() => 0); // kiem tra tren van ban khong co ghi chu cu
  const bytes = await getDocBytes();
  report = runEngine(bytes, false, null);
  choice.clear();
  for (const c of report.changes) choice.set(c.id, c.defaultOn);
  render();
  await mapChanges().catch(() => {});
  return bytes;
}

/** Tim vi tri tung cho sua trong van ban (de bam vao van ban thi khung chi ra dung cho sua). */
async function mapChanges() {
  if (!report) return;
  await Word.run(async (context) => {
    const ps = context.document.body.paragraphs;
    ps.load('items/text');
    await context.sync();
    paraTexts = ps.items.map((p) => normText(p.text));
  });
  for (const x of report.changes) {
    const hit = x._done ? null : locate(paraTexts, x);
    x._para = hit ? hit.para : null;
    x._off = hit ? hit.offset : 0;
  }
}

// ------------------------------------------------------------------ bam trong van ban -> chi ra cho sua trong khung

let selTimer = null;
function onSelectionChanged() {
  clearTimeout(selTimer);
  selTimer = setTimeout(() => followSelection().catch(() => {}), 250);
}

async function followSelection() {
  if (!report || working) return;
  let text = null, cursor = null;
  await Word.run(async (context) => {
    const sel = context.document.getSelection();
    const para = sel.paragraphs.getFirst();
    para.load('text');
    let pre = null;
    if (Office.context.requirements.isSetSupported('WordApi', '1.3')) {
      pre = para.getRange('Start').expandTo(sel.getRange('Start'));
      pre.load('text');
    }
    await context.sync();
    text = normText(para.text);
    status('DBG sel: [' + text.slice(0, 60) + ']');
    if (pre) cursor = normText(pre.text).length;
  });
  const paras = [];
  paraTexts.forEach((t, i) => { if (t === text) paras.push(i); });
  const locs = report.changes.filter((x) => !x._done).map((x) => ({ id: x.id, para: x._para, offset: x._off, len: x.before.length }));
  highlight(pickChange(locs, paras, cursor));
}

function highlight(id) {
  for (const r of document.querySelectorAll('.change.active')) r.classList.remove('active');
  const row = id == null ? null : rowById.get(id);
  if (!row) return;
  row.classList.add('active');
  row.scrollIntoView({ block: 'center', behavior: 'smooth' });
}

function el(tag, cls, text) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text != null) e.textContent = text;
  return e;
}

function render() {
  $('result').hidden = false;
  $('docInfo').textContent = report.info.summary + (report.info.standard ? ' · ' + report.info.standard : '');

  const f = $('findings');
  f.replaceChildren();
  const errors = report.findings.filter((x) => x.level === 'error');
  const warns = report.findings.filter((x) => x.level === 'warning');
  const section = (title, list, cls) => {
    if (!list.length) return;
    const h = el('h2', null, title);
    h.appendChild(el('span', 'count', String(list.length)));
    f.appendChild(h);
    for (const x of list) {
      const d = el('div', 'finding ' + cls);
      d.appendChild(el('span', 'area', x.area + ': '));
      d.appendChild(document.createTextNode(x.message));
      f.appendChild(d);
    }
  };
  section('Phải sửa tay trong Word', errors, 'error');
  section('Nên xem lại', warns, 'warning');

  const c = $('changes');
  c.replaceChildren();
  rowById.clear();
  const spell = report.changes.filter((x) => !isFormatGroup(x.group));
  const fmt = report.changes.filter((x) => isFormatGroup(x.group));
  renderChanges(c, 'Chính tả, câu chữ', spell);
  renderChanges(c, 'Thể thức (số ký hiệu, ngày, trích yếu, dấu câu…)', fmt);
  if (!report.changes.length) c.appendChild(el('p', 'hint', 'Không có chữ nào cần sửa. Bấm "Sửa thể thức" để chuẩn hóa lề, phông, tiêu đề, chữ ký.'));
}

function renderChanges(host, title, list) {
  if (!list.length) return;
  const h = el('h2', null, title);
  const right = el('span');
  right.appendChild(el('span', 'count', list.length + ' chỗ '));
  const all = el('button', 'small', 'Chọn hết');
  all.onclick = () => { list.forEach((x) => choice.set(x.id, true)); render(); };
  const none = el('button', 'small', 'Bỏ chọn');
  none.onclick = () => { list.forEach((x) => choice.set(x.id, false)); render(); };
  right.append(all, ' ', none);
  h.appendChild(right);
  host.appendChild(h);

  let group = null;
  for (const x of list) {
    if (x.group !== group) {
      group = x.group;
      host.appendChild(el('div', 'group', group));
    }
    const row = el('div', 'change' + (x.defaultOn ? '' : ' unsure') + (x._done ? ' done' : '') + (x._miss ? ' miss' : ''));
    const cb = el('input');
    cb.type = 'checkbox';
    cb.checked = !!choice.get(x.id);
    cb.disabled = !!x._done;
    cb.onchange = () => choice.set(x.id, cb.checked);
    cb.title = 'Bỏ chọn = giữ nguyên chữ cũ';
    const txt = el('div', 'txt');
    txt.title = 'Bấm để xem chỗ này trong văn bản';
    txt.append(el('span', 'ctx', x.contextBefore), el('del', null, x.before), el('ins', null, x.after), el('span', 'ctx', x.contextAfter));
    txt.onclick = () => showInDoc(x).catch(() => {});
    row.append(cb, txt);
    rowById.set(x.id, row);
    host.appendChild(row);
  }
}

// ------------------------------------------------------------------ chon cho sua trong van ban

async function findRange(context, paragraphs, x) {
  const hit = locate(paragraphs.items.map((p) => p.text), x);
  if (!hit || x.before.length > 255) return null;
  const ranges = paragraphs.items[hit.para].search(wordSearchText(x.before), { matchCase: true });
  ranges.load('items');
  await context.sync();
  const r = ranges.items[hit.occ];
  return r ? { range: r, hit } : null;
}

async function showInDoc(x) {
  await Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items/text');
    await context.sync();
    const f = await findRange(context, paragraphs, x);
    if (f) {
      f.range.select();
      await context.sync();
    }
  });
}

// ------------------------------------------------------------------ chi cho sua ngay trong van ban (ghi chu o le)

// Ghi chu cua add-in bat dau bang ky tu an (khong hien) de nhan ra khi xoa; ban cu bat dau bang "Thể Thức: "
const MARK = '\u200B';
const OLD_MARK = 'Thể Thức: ';
const isMark = (t) => (t || '').startsWith(MARK) || (t || '').startsWith(OLD_MARK);
const INTRO = MARK + 'ⓘ THỂ THỨC – chỉ là ghi chú, KHÔNG thay đổi văn bản.\n' +
  'Mỗi ghi chú bên dưới chỉ một chỗ sẽ sửa (chữ cũ → chữ mới). ' +
  'Bấm "Sửa thể thức" / "Sửa chính tả" hoặc "Bỏ chỉ" thì các ghi chú này tự xóa.';
const canComment = () => Office.context.requirements.isSetSupported('WordApi', '1.4');

/** Them ghi chu (comment) o le phai, co duong noi toi tung cho se sua. */
async function markChanges() {
  if (!canComment()) throw new Error('Word bản này chưa hỗ trợ ghi chú từ add-in. Hãy cập nhật Word.');
  if (!report) await check();
  await removeMarks();
  const todo = report.changes.filter((x) => !x._done && choice.get(x.id));
  let ok = 0;
  await Word.run(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items/text');
    await context.sync();
    const texts = paragraphs.items.map((p) => normText(p.text));
    const plan = [];
    for (const x of todo) {
      const hit = x.before.length <= 255 ? locate(texts, x) : null;
      if (!hit) continue;
      const ranges = paragraphs.items[hit.para].search(wordSearchText(x.before), { matchCase: true });
      ranges.load('items');
      plan.push({ x, hit, ranges });
    }
    // Ghi chu dau tien (tren cung le phai) gan vao chu dau van ban: giai thich day chi la ghi chu
    const first = paragraphs.items.find((p) => p.text.trim()) || paragraphs.items[0];
    const words = first.getTextRanges([' '], true);
    words.load('items');
    await context.sync();
    if (plan.length) (words.items[0] || first.getRange()).insertComment(INTRO);
    const made = [];
    for (const { x, hit, ranges } of plan) {
      const r = ranges.items[hit.occ];
      if (!r) continue;
      const c = r.insertComment(`${MARK}${x.before.trim() || '(trống)'} → ${x.after.trim() || '(bỏ)'}\n${x.group}`);
      c.load('id');
      made.push({ c, x });
      ok++;
    }
    await context.sync();
    markById.clear();
    for (const { c, x } of made) markById.set(c.id, x.id);
  });
  status(`Đã chỉ ${ok} chỗ sửa bằng ghi chú ở lề phải văn bản.` +
    (ok < todo.length ? ` ${todo.length - ok} chỗ không tìm thấy vị trí.` : '') +
    '\nBấm "Bỏ chỉ" để xóa ghi chú. Khi bấm Sửa, ghi chú tự xóa.', 'ok');
}

/** Bam vao mot ghi chu (mui ten) trong van ban: khung chi ra dong sua tuong ung. */
async function onCommentSelected(ev) {
  status('DBG comment ' + JSON.stringify(ev && ev.commentDetails));
  if (!report || working) return;
  const id = ev && ev.commentDetails && ev.commentDetails[0] && ev.commentDetails[0].id;
  if (!id) return;
  let changeId = markById.get(id);
  if (changeId == null) {
    // Khung vua mo lai (mat bang id): doi chieu theo noi dung ghi chu "chu cu → chu moi"
    let text = '';
    await Word.run(async (context) => {
      const c = context.document.getCommentById ? context.document.getCommentById(id) : null;
      if (!c) return;
      c.load('content');
      await context.sync();
      text = c.content || '';
    });
    const head = text.replace(MARK, '').split('\n')[0];
    const x = report.changes.find((y) => head === `${y.before.trim() || '(trống)'} → ${y.after.trim() || '(bỏ)'}`);
    changeId = x ? x.id : null;
  }
  highlight(changeId);
}

async function watchComments() {
  if (!canComment()) return;
  await Word.run(async (context) => {
    context.document.body.onCommentSelected.add(onCommentSelected);
    await context.sync();
  });
}

/** Tu chi cho sua sau khi kiem tra (tuy chon, mac dinh bat). Giu nguyen thong bao kiem tra. */
async function autoMark() {
  if (!$('optMarks').checked || !canComment() || !report || !report.changes.length) return;
  const msg = $('status').textContent;
  await markChanges().catch(() => {});
  status(msg + (msg ? '\n' : '') + 'Các chỗ sửa đã được chỉ bằng ghi chú ở lề phải văn bản.');
}

/** Xoa cac ghi chu do add-in them (danh dau bang MARK). Tra ve so ghi chu da xoa. */
async function removeMarks() {
  if (!canComment()) return 0;
  let n = 0;
  await Word.run(async (context) => {
    const cs = context.document.body.getComments();
    cs.load('items/content');
    await context.sync();
    for (const c of cs.items) if (isMark(c.content)) { c.delete(); n++; }
    await context.sync();
  });
  return n;
}

// ------------------------------------------------------------------ sua chinh ta ngay trong van ban

async function fixSpelling() {
  if (!report) await check();
  const todo = report.changes.filter((x) => !isFormatGroup(x.group) && choice.get(x.id) && !x._done);
  if (!todo.length) {
    status('Không có chỗ chính tả nào được chọn để sửa.', 'ok');
    return;
  }
  status(`Đang sửa ${todo.length} chỗ chính tả…`);
  await removeMarks().catch(() => {});
  let ok = 0, miss = 0;
  await Word.run(async (context) => {
    const doc = context.document;
    let oldMode = null;
    if (opts().track && Office.context.requirements.isSetSupported('WordApi', '1.4')) {
      doc.load('changeTrackingMode');
      await context.sync();
      oldMode = doc.changeTrackingMode;
      doc.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
      await context.sync();
    }
    const paragraphs = doc.body.paragraphs;
    paragraphs.load('items/text');
    await context.sync();
    // 1) Tim vi tri moi cho sua tren chu goc (khong sua gi) – mot lan gui cho Word
    const texts = paragraphs.items.map((p) => normText(p.text));
    const plan = [];
    const taken = texts.map(() => []);   // khoang [dau, cuoi) da co cho sua trong moi doan
    for (const x of todo) {
      const hit = x.before.length <= 255 ? locate(texts, x) : null;
      const end = hit ? hit.offset + x.before.length : 0;
      if (!hit || taken[hit.para].some(([a, b]) => hit.offset < b && end > a)) {
        x._miss = true; miss++;
        continue;
      }
      taken[hit.para].push([hit.offset, end]);
      const ranges = paragraphs.items[hit.para].search(wordSearchText(x.before), { matchCase: true });
      ranges.load('items');
      plan.push({ x, hit, ranges });
    }
    await context.sync();
    // 2) Thay chu tat ca cung luc: Word ghi thanh MOT buoc Hoan tac
    for (const { x, hit, ranges } of plan) {
      const r = ranges.items[hit.occ];
      if (r) { r.insertText(x.after, 'Replace'); x._done = true; ok++; } else { x._miss = true; miss++; }
    }
    await context.sync();
    if (oldMode !== null) {
      doc.changeTrackingMode = oldMode;
      await context.sync();
    }
  });
  render();
  await mapChanges().catch(() => {});
  status(`Đã sửa ${ok} chỗ chính tả ngay trong văn bản` +
    (opts().track ? ' (có đánh dấu Track Changes)' : '') + '.' +
    (miss ? `\n${miss} chỗ không tìm thấy (đánh dấu đỏ bên dưới) – dùng "Sửa thể thức" để sửa đủ.` : '') +
    '\nKhông ưng thì bấm Hoàn tác (Ctrl+Z / Cmd+Z) trong Word.', miss ? '' : 'ok');
}

// ------------------------------------------------------------------ sua the thuc (giong app)

async function fixFormat() {
  await removeMarks().catch(() => 0); // bo ghi chu truoc, de ban sua khong mang ghi chu
  const bytes = report ? await getDocBytes() : await check();
  status('Đang sửa thể thức…');
  const decisions = {};
  for (const [id, on] of choice) decisions[id] = on;
  const r = runEngine(bytes, true, decisions);
  const out = engine.TakeOutput();
  if (!out || !out.length) throw new Error('Không tạo được bản đã sửa.');
  const b64 = toBase64(out);
  const applied = r.changes.filter((x) => x.applied).length;
  // Thay toan bo noi dung van ban dang mo bang ban da sua (giong het file _da-sua cua app).
  // Khong tao file moi; khong ung thi Hoan tac (Ctrl+Z / Cmd+Z) trong Word.
  await Word.run(async (context) => {
    if (Office.context.requirements.isSetSupported('WordApi', '1.5')) {
      // Ca le, kho giay, dau trang / chan trang, kieu chu (styles)
      context.document.insertFileFromBase64(b64, Word.InsertLocation.replace, {
        importTheme: true,
        importStyles: true,
        importParagraphSpacing: true,
        importPageColor: true,
        importDifferentOddEvenPages: true,
        importCustomProperties: false,
        importCustomXmlParts: false,
        importChangeTrackingMode: false,
      });
    } else {
      // Word doi cu (vd Mac macOS 10.15): chi thay phan than van ban
      context.document.body.insertFileFromBase64(b64, Word.InsertLocation.replace);
    }
    await context.sync();
  });
  report = null;
  $('result').hidden = true;
  status(`Đã sửa thể thức ngay trên văn bản đang mở (${applied} chỗ sửa chữ` +
    (opts().track ? ', có đánh dấu Track Changes' : '') + ').\n' +
    'Không ưng thì bấm Hoàn tác (Ctrl+Z / Cmd+Z) trong Word. Nhớ bấm Lưu khi xong.', 'ok');
}

// ------------------------------------------------------------------ khoi dong

function guard(fn) {
  return async () => {
    busy(true);
    working = true;
    try {
      await fn();
    } catch (e) {
      status('Có lỗi: ' + (e && e.message ? e.message : e) + '\nLiên hệ hỗ trợ kỹ thuật: 0365955359.', 'err');
    } finally {
      working = false;
      busy(false);
    }
  };
}

Office.onReady(async (info) => {
  loadOptions();
  for (const id of ['optTrack', 'optSpell', 'optPages', 'optTone', 'optMarks', 'optStandard']) {
    $(id).addEventListener('change', () => { saveOptions(); report = null; });
  }
  $('optMarks').addEventListener('change', () => { if (!$('optMarks').checked) removeMarks().catch(() => {}); });
  $('btnFormat').onclick = guard(fixFormat);
  $('btnSpell').onclick = guard(fixSpelling);
  $('btnMark').onclick = guard(markChanges);
  $('btnUnmark').onclick = guard(async () => { const n = await removeMarks(); status(n ? `Đã xóa ${n} ghi chú Thể Thức.` : 'Không có ghi chú Thể Thức nào trong văn bản.', 'ok'); });
  $('btnCheck').onclick = guard(async () => { await check(); status(''); await autoMark(); });

  if (info.host && info.host !== Office.HostType.Word) {
    status('Add-in này chỉ dùng trong Microsoft Word.', 'err');
    return;
  }
  try {
    await loadEngine();
    loadOptions(); // chon lai chuan da luu sau khi co danh sach
  } catch (e) {
    status('Không nạp được bộ sửa: ' + (e && e.message ? e.message : e) +
      '\nKiểm tra kết nối mạng rồi mở lại add-in.', 'err');
    return;
  }
  busy(false);
  // Bam vao cho nao trong van ban: khung chi ra cho sua o do
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onSelectionChanged);
  // Bam vao ghi chu (mui ten) o le phai: khung chi ra dong sua do
  watchComments().then(() => { window._dbg = 'reg ok'; }).catch((e) => { window._dbg = 'reg loi: ' + (e && e.message); });
  // Mo tu nut Thể Thức tren ribbon: kiem tra ngay de xem truoc
  await guard(async () => {
    await check();
    const n = report.changes.length;
    const nSpell = report.changes.filter((x) => !isFormatGroup(x.group)).length;
    const nErr = report.findings.filter((x) => x.level === 'error').length;
    status(`Đã kiểm tra: ${n} chỗ sửa chữ (${nSpell} chỗ chính tả, câu chữ), ${nErr} lỗi phải sửa tay. ` +
      'Xem bên dưới rồi bấm "Sửa thể thức" (sửa toàn bộ) hoặc "Sửa chính tả" (chỉ sửa chữ).');
    await autoMark();
    setTimeout(() => status('DBG ' + window._dbg + ' 1.4=' + Office.context.requirements.isSetSupported('WordApi', '1.4') + ' 1.5=' + Office.context.requirements.isSetSupported('WordApi', '1.5')), 2000);
  })();
});
