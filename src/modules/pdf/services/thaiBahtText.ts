/**
 * จำนวนเงินเป็นตัวอักษรภาษาไทย (BAHTTEXT) — รับเป็นสตางค์ (จำนวนเต็ม) เพื่อไม่ให้ปัดเศษเพี้ยน
 * 21400.00 → "สองหมื่นหนึ่งพันสี่ร้อยบาทถ้วน", 101.25 → "หนึ่งร้อยเอ็ดบาทยี่สิบห้าสตางค์"
 */
const DIGIT = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
const POS = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];

/** อ่านเลข 0–999,999 (hasHigher = มีหลักล้านขึ้นไปนำหน้า → หน่วย 1 อ่าน "เอ็ด") */
function readChunk(n: number, hasHigher: boolean): string {
  if (n === 0) return '';
  const ds = String(n).split('').map(Number);
  let out = '';
  ds.forEach((d, i) => {
    const pos = ds.length - 1 - i;
    if (d === 0) return;
    if (pos === 0) out += d === 1 && (n > 1 || hasHigher) ? 'เอ็ด' : DIGIT[d];
    else if (pos === 1) out += (d === 1 ? '' : d === 2 ? 'ยี่' : DIGIT[d]) + 'สิบ';
    else out += DIGIT[d] + POS[pos];
  });
  return out;
}

/** อ่านจำนวนเต็มบวกใด ๆ (แบ่งทีละ 6 หลัก ต่อด้วย "ล้าน") */
function readInt(n: number): string {
  if (n === 0) return 'ศูนย์';
  const chunks: number[] = [];
  let x = n;
  while (x > 0) { chunks.unshift(x % 1_000_000); x = Math.floor(x / 1_000_000); }
  return chunks.map((c, i) => {
    const words = readChunk(c, i > 0);
    return words + (i < chunks.length - 1 ? 'ล้าน' : '');
  }).join('');
}

export function thaiBahtText(satang: number): string {
  const s = Math.round(Math.abs(satang));
  const baht = Math.floor(s / 100);
  const st = s % 100;
  const sign = satang < 0 ? 'ลบ' : '';
  if (st === 0) return `${sign}${readInt(baht)}บาทถ้วน`;
  return `${sign}${baht ? `${readInt(baht)}บาท` : ''}${readInt(st)}สตางค์`;
}
