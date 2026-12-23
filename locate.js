// Tim vi tri mot cho sua (ChangeItem cua loi C#) trong cac doan cua van ban Word.
// Thuan JavaScript, khong goi Office.js – kiem thu duoc bang Node (tests/locate.test.mjs).

/** Nhom sua thuoc the thuc (do DocFormatter de xuat); con lai la "chinh ta, cau chu" (TextRules, Spelling). */
const FORMAT_GROUP_RE = /^(Số, ký hiệu văn bản|Cơ quan ban hành|Ngày ban hành|Trích yếu|Dấu \.\/\. kết thúc|Dấu cuối|Quốc hiệu|Điều khoản)/;

export function isFormatGroup(group) {
  return FORMAT_GROUP_RE.test(group || '');
}

/** Ky tu xuong dong, tab… trong Word doi thanh dau cach (giu nguyen do dai de vi tri khop). */
export function normText(s) {
  return (s || '').replace(/[\t\n\r\u000b\u000c\u0007]/g, ' ');
}

function stripEllipsis(s) {
  return (s || '').replace(/^…/, '').replace(/…$/, '');
}

function commonSuffix(a, b) {
  let n = 0;
  while (n < a.length && n < b.length && a[a.length - 1 - n] === b[b.length - 1 - n]) n++;
  return n;
}

function commonPrefix(a, b) {
  let n = 0;
  while (n < a.length && n < b.length && a[n] === b[n]) n++;
  return n;
}

/** Cac vi tri xuat hien (khong chong nhau, tu trai sang) cua needle trong text – giong cach Word tim. */
export function occurrences(text, needle) {
  const res = [];
  if (!needle) return res;
  let i = text.indexOf(needle);
  while (i >= 0) {
    res.push(i);
    i = text.indexOf(needle, i + needle.length);
  }
  return res;
}

/** Dau kieu cu -> kieu moi, giu nguyen do dai ("Uỷ" -> "Ủy", "hoá" -> "hóa"): loi C# doi truoc khi bao cho sua. */
const TONE = { o: ['òóỏõọ', { a: 'àáảãạ', e: 'èéẻẽẹ' }], u: ['ùúủũụ', { y: 'ỳýỷỹỵ' }] };
const TONE_MAP = new Map();
for (const [v, [marked, tails]] of Object.entries(TONE)) {
  for (const [t, olds] of Object.entries(tails)) {
    for (let i = 0; i < 5; i++) {
      for (const up of [false, true]) {
        for (const up2 of [false, true]) {
          const c = (s, u) => (u ? s.toUpperCase() : s);
          TONE_MAP.set(c(v, up) + c(olds[i], up2), c(marked[i], up) + c(t, up2));
        }
      }
    }
  }
}
const newTone = (s) => s.replace(/[ou][àáảãạèéẻẽẹỳýỷỹỵ]/gi, (m) => TONE_MAP.get(m) || m);

/**
 * Chu de so ngu canh: khong phan biet hoa thuong, bo het khoang trang
 * (ngu canh cua loi co the da qua lan sua truoc: "Đảng ủy" / "đảng ủy", "Số - BC" / "Số -BC").
 */
const fold = (s) => newTone(normText(s)).normalize('NFC').toLowerCase().replace(/[\s\u00a0]+/g, '');
/** So ky tu ngu canh toi thieu phai khop thi moi coi la dung cho. */
const MIN_SCORE = 5;

/**
 * Cac doan chu trong text khop needle nhung khac khoang trang, kieu dat dau, bo ma dau ("Nghị  Quyết", "xã, ,", "Uỷ ban", Unicode to hop): loi C# don
 * cac thu do truoc roi moi bao cho sua, nen chu cu bao ra co the khong con dau cach thua nhu trong van ban.
 */
function looseMatches(text, needle) {
  // Unicode to hop (chu + dau roi): gop lai thanh chu dung san, at[i] = vi tri trong van ban goc
  let flat = '';
  const at = [];
  for (const m of text.matchAll(/\P{M}\p{M}*|\p{M}+/gsu)) {
    const c = m[0].normalize('NFC');
    for (let i = 0; i < c.length; i++) at.push(m.index);
    flat += c;
  }
  at.push(text.length);
  const esc = (c) => c.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
  let re = '', prev = '';
  for (const c of newTone(needle.normalize('NFC'))) {
    if (/\s/.test(c)) { if (!/\s/.test(prev)) re += '[ \\u00a0]+'; }
    else re += (re && !/\s/.test(prev) && /[,.;:]/.test(c) ? '[ \\u00a0]*' : '') + esc(c);
    prev = c;
  }
  return [...newTone(flat).matchAll(new RegExp(re, 'gu'))]
    .map((m) => ({ off: at[m.index], found: text.slice(at[m.index], at[m.index + m[0].length]) }));
}

/** Moi cho xuat hien cua change.before kem diem hop ngu canh; loose: bo qua khac biet khoang trang. */
function candidates(texts, change, loose) {
  const cb = fold(stripEllipsis(change.contextBefore));
  const ca = fold(stripEllipsis(change.contextAfter));
  const list = [];
  texts.forEach((text, p) => {
    const at = loose ? looseMatches(text, change.before) : occurrences(text, change.before).map((off) => ({ off, found: change.before }));
    at.forEach(({ off, found }) => {
      const occ = occurrences(text, found).indexOf(off);
      if (occ < 0 || found.length > 255) return;
      const left = fold(text.slice(Math.max(0, off - cb.length - 30), off));
      const right = fold(text.slice(off + found.length, off + found.length + ca.length + 30));
      list.push({ para: p, occ, offset: off, text: found, score: commonSuffix(left, cb) + commonPrefix(right, ca) });
    });
  });
  return { list, ctxLen: cb.length + ca.length };
}

/**
 * Chon doan va lan xuat hien hop nhat voi ngu canh cua tung cho sua.
 * paragraphs: mang chuoi (text cac doan hien tai); changes: MOI cho sua chua lam, theo thu tu cua loi C#.
 * Hai cho sua giong het nhau (cung chu, cung ngu canh, vd hai doan lap lai) nhan hai vi tri khac nhau, tu tren xuong.
 * Tra ve mang cung thu tu: {para, occ, offset, text, score} (text = chu dung nhu trong van ban) hoac null.
 */
export function locateAll(paragraphs, changes) {
  const texts = paragraphs.map(normText);
  const used = new Set();
  return changes.map((x) => {
    if (!x.before || !x.before.trim() || x.before.length > 255) return null;
    const pick = (loose) => {
      const { list, ctxLen } = candidates(texts, x, loose);
      let best = null;
      for (const c of list) {
        if (used.has(`${c.para}|${c.offset}|${x.before}`)) continue;
        if (!best || c.score > best.score) best = c;
      }
      // Ngu canh gan nhu khong khop (vd chu nam trong khung chu, dau trang): khong doan bua
      return best && best.score >= Math.min(ctxLen, MIN_SCORE) ? best : null;
    };
    const best = pick(false) || pick(true);
    if (!best) return null;
    used.add(`${best.para}|${best.offset}|${x.before}`);
    return best;
  });
}

/**
 * Cho sua chi la dau cach ('“ Giảm' -> '“Giảm'): Word khong tim dau cach le loi duoc,
 * keo them mot ky tu ben canh (dau ngoac) vao ca chu cu va chu moi.
 */
export function widen(x) {
  if (!x.before || x.before.trim()) return x;
  const l = (x.contextBefore || '').slice(-1);
  const r = (x.contextAfter || '').slice(0, 1);
  const quote = /["'“”‘’«»()]/;
  if (r && r !== '…' && r.trim() && (quote.test(r) || !quote.test(l))) {
    return { ...x, before: x.before + r, after: x.after + r, contextAfter: x.contextAfter.slice(1) };
  }
  if (l && l !== '…' && l.trim()) {
    return { ...x, before: l + x.before, after: l + x.after, contextBefore: x.contextBefore.slice(0, -1) };
  }
  return x;
}

/** Vi tri cua mot cho sua rieng le. */
export function locate(paragraphs, change) {
  return locateAll(paragraphs, [change])[0];
}

/** Ap dung mot cho sua vao chuoi doan (de cac cho sua sau tim theo chu da sua). */
export function applyToText(text, offset, before, after) {
  return text.slice(0, offset) + after + text.slice(offset + before.length);
}

/** Chuoi tim kiem cua Word: "^" la ky tu dac biet. */
export function wordSearchText(s) {
  return s.replace(/\^/g, '^^');
}

/**
 * Cho sua ung voi vi tri con tro trong van ban.
 * locs: [{id, para, offset, len}] (vi tri cac cho sua da tim duoc); paras: cac chi so doan co the la doan dang bam;
 * cursor: vi tri con tro trong doan (null = khong biet). Tra ve id cho sua gan nhat, hoac null.
 */
export function pickChange(locs, paras, cursor) {
  let best = null, bestDist = Infinity;
  for (const l of locs) {
    if (l.para == null || !paras.includes(l.para)) continue;
    const end = l.offset + l.len;
    const dist = cursor == null ? l.offset : cursor < l.offset ? l.offset - cursor : cursor > end ? cursor - end : 0;
    if (dist < bestDist) { best = l.id; bestDist = dist; }
  }
  return best;
}

/**
 * Gop mot cho sua nam chong len cho sua khac (cung doan chu goc).
 * pBefore: chu goc cua cho sua truoc; pText: chu se thay cho no (da sua);
 * xBefore/xAfter: cho sua chong len; rel: vi tri xBefore trong pBefore.
 * Tra ve chu moi (pText da sua them xBefore → xAfter) hoac null neu khong gop duoc.
 */
export function mergeInto(pBefore, pText, xBefore, xAfter, rel) {
  if (!xBefore || rel < 0 || rel + xBefore.length > pBefore.length) return null;
  const want = pBefore.length ? rel * pText.length / pBefore.length : 0;
  let best = -1;
  for (let i = pText.indexOf(xBefore); i >= 0; i = pText.indexOf(xBefore, i + 1)) {
    if (best < 0 || Math.abs(i - want) < Math.abs(best - want)) best = i;
  }
  if (best < 0) return null;
  return pText.slice(0, best) + xAfter + pText.slice(best + xBefore.length);
}
