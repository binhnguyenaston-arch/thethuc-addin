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

/**
 * Chon doan va lan xuat hien hop nhat voi ngu canh cua cho sua.
 * paragraphs: mang chuoi (text cac doan hien tai). Tra ve {para, occ, offset, score} hoac null.
 */
export function locate(paragraphs, change) {
  const before = change.before;
  if (!before || !before.trim()) return null;
  const cb = normText(stripEllipsis(change.contextBefore)).replace(/\s+$/, '');
  const ca = normText(stripEllipsis(change.contextAfter)).replace(/^\s+/, '');
  let best = null;
  let candidates = 0;
  paragraphs.forEach((raw, p) => {
    const text = normText(raw);
    occurrences(text, before).forEach((off, occ) => {
      candidates++;
      const left = text.slice(0, off).replace(/\s+$/, '');
      const right = text.slice(off + before.length).replace(/^\s+/, '');
      const score = commonSuffix(left, cb) + commonPrefix(right, ca);
      if (!best || score > best.score) best = { para: p, occ, offset: off, score };
    });
  });
  if (!best) return null;
  // Nhieu cho trung chu ma ngu canh khong khop gi: khong doan bua
  const ctxLen = cb.length + ca.length;
  if (candidates > 1 && ctxLen > 0 && best.score === 0) return null;
  return best;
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
