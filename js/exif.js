// JPEG の EXIF から撮影日時を読む（新しい依存を足さずに、必要な項目だけを読む）
// - DateTimeOriginal（撮影日時）を使い、なければ DateTime（ファイルの更新日時）を使う
// - OffsetTimeOriginal・OffsetTime（「+09:00」など）があればその時差で、なければこの端末の時刻として読む
// - JPEG でない・EXIF がない・値が壊れている・ありえない日時のときは null

const TAG_DATETIME = 0x0132;
const TAG_EXIF_IFD = 0x8769;
const TAG_DATETIME_ORIGINAL = 0x9003;
const TAG_OFFSET_TIME = 0x9010;
const TAG_OFFSET_TIME_ORIGINAL = 0x9011;
const TYPE_ASCII = 2;
const TYPE_LONG = 4;
// APP1（EXIF）は JPEG の先頭近くにあり、最大 64KB。先頭だけを読めば足りる
const HEAD_BYTES = 128 * 1024;
const MIN_TIME = Date.UTC(1990, 0, 1);

/** @returns {Promise<number|null>} 撮影日時（ミリ秒）。読めないときは null */
export async function readExifDate(file) {
  try {
    const buf = await file.slice(0, HEAD_BYTES).arrayBuffer();
    return exifDateFromBuffer(buf);
  } catch (e) {
    console.warn('EXIF を読めませんでした', e);
    return null;
  }
}

export function exifDateFromBuffer(buf) {
  const v = new DataView(buf);
  if (v.byteLength < 4 || v.getUint16(0) !== 0xffd8) return null; // JPEG でない
  let p = 2;
  while (p + 4 <= v.byteLength) {
    if (v.getUint8(p) !== 0xff) return null;
    const marker = v.getUint8(p + 1);
    if (marker === 0xff) { p += 1; continue; } // 詰め物
    if (marker === 0xda || marker === 0xd9) return null; // 画像の本体に入った（EXIF はなかった）
    const len = v.getUint16(p + 2);
    if (len < 2) return null;
    if (marker === 0xe1 && p + 10 <= v.byteLength && v.getUint32(p + 4) === 0x45786966 && v.getUint16(p + 8) === 0) { // "Exif\0\0"
      const end = Math.min(p + 2 + len, v.byteLength);
      return fromTiff(new DataView(buf, p + 10, end - (p + 10)));
    }
    p += 2 + len;
  }
  return null;
}

function fromTiff(v) {
  if (v.byteLength < 8) return null;
  const order = v.getUint16(0);
  if (order !== 0x4949 && order !== 0x4d4d) return null;
  const le = order === 0x4949;
  if (v.getUint16(2, le) !== 42) return null;
  const ifd0 = readIfd(v, v.getUint32(4, le), le);
  if (!ifd0) return null;
  const exifAt = ifd0.get(TAG_EXIF_IFD);
  const exif = exifAt && exifAt.type === TYPE_LONG ? readIfd(v, v.getUint32(exifAt.at, le), le) : null;
  const str = (ifd, tag) => {
    const e = ifd && ifd.get(tag);
    return e && e.type === TYPE_ASCII ? ascii(v, e, le) : null;
  };
  return parseExifTime(str(exif, TAG_DATETIME_ORIGINAL), str(exif, TAG_OFFSET_TIME_ORIGINAL))
    ?? parseExifTime(str(ifd0, TAG_DATETIME), str(exif, TAG_OFFSET_TIME));
}

/** IFD の項目を tag → { type, count, at（値の位置。4 バイト以下なら項目の中） } にする */
function readIfd(v, off, le) {
  if (!off || off + 2 > v.byteLength) return null;
  const n = v.getUint16(off, le);
  const map = new Map();
  for (let i = 0; i < n; i++) {
    const e = off + 2 + i * 12;
    if (e + 12 > v.byteLength) break;
    map.set(v.getUint16(e, le), { type: v.getUint16(e + 2, le), count: v.getUint32(e + 4, le), at: e + 8 });
  }
  return map;
}

function ascii(v, e, le) {
  const at = e.count <= 4 ? e.at : v.getUint32(e.at, le);
  if (at + e.count > v.byteLength) return null;
  let s = '';
  for (let i = 0; i < e.count; i++) {
    const c = v.getUint8(at + i);
    if (c === 0) break;
    s += String.fromCharCode(c);
  }
  return s.trim();
}

/** "2026:12:10 14:03:21" と時差 "+09:00"（なくてよい）から時刻を作る。ありえない値は null */
export function parseExifTime(s, offset) {
  const m = s && /^(\d{4}):(\d{2}):(\d{2})[ T](\d{2}):(\d{2}):(\d{2})/.exec(s);
  if (!m) return null;
  const [y, mo, d, hh, mi, ss] = m.slice(1).map(Number);
  if (mo < 1 || mo > 12 || d < 1 || d > 31 || hh > 23 || mi > 59 || ss > 59) return null;
  let t;
  const o = offset && /^([+-])(\d{2}):(\d{2})$/.exec(offset);
  if (o) {
    t = Date.UTC(y, mo - 1, d, hh, mi, ss) - (o[1] === '-' ? -1 : 1) * (Number(o[2]) * 60 + Number(o[3])) * 60000;
  } else {
    const date = new Date(y, mo - 1, d, hh, mi, ss);
    if (date.getDate() !== d) return null; // 2 月 30 日など
    t = date.getTime();
  }
  // 時計の合っていないカメラの「0000:00:00」や未来の日時は使わない（1 日の余裕は時差のずれの分）
  if (!(t >= MIN_TIME) || t > Date.now() + 86400000) return null;
  return t;
}
