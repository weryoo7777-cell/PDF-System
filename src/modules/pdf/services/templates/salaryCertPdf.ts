/**
 * แม่แบบ "หนังสือรับรองเงินเดือน" (A4) — แบบฟอร์มเปล่าตามรูปที่ผู้ใช้ส่งมา มีเส้นจุดให้เขียนกรอก
 * บริษัท … จำกัด ขอรับรองว่า … → ตำแหน่ง/แผนก → ฝ่าย/รหัสประจำตัวพนักงาน → ช่วงวันที่ปฏิบัติงาน
 * → อัตราเงินเดือน → (จำนวนเงินตัวอักษร) → เอกสารนี้ใช้เพื่อ … เท่านั้น → ออกให้เมื่อวันที่ → ลงชื่อ ( … ) ตำแหน่ง
 */
import { A4, createFormKit, dots, nameInParens, row, text, widthOf } from './formKit';

export async function generateSalaryCertPdf(opts: { fontBytes?: Uint8Array | ArrayBuffer } = {}): Promise<Uint8Array> {
  const k = await createFormKit({ title: 'หนังสือรับรองเงินเดือน', size: 11, gap: 23, margin: 80, fontBytes: opts.fontBytes });
  const G = k.gap;

  // หัวเรื่อง
  let y = A4.h - 110;
  text(k, 'หนังสือรับรองเงินเดือน', A4.w / 2, y, { size: 13, bold: true, align: 'center' });

  // ผู้รับรอง / พนักงาน
  y -= 44;
  row(k, y, [{ t: 'บริษัท' }, { flex: 1 }, { t: 'จำกัด ขอรับรองว่า' }, { flex: 1 }]); y -= G;
  row(k, y, [{ t: 'ปฏิบัติงานในตำแหน่ง' }, { flex: 1 }, { t: 'แผนก' }, { flex: 1 }]); y -= G;
  row(k, y, [{ t: 'ฝ่าย' }, { flex: 1 }, { t: 'รหัสประจำตัวพนักงาน' }, { flex: 1 }]); y -= G;

  // ช่วงเวลาที่ปฏิบัติงาน
  y -= G * 0.35;
  row(k, y, [{ t: 'ปฏิบัติงานตั้งแต่วันที่' }, { dots: 55 }, { t: 'เดือน' }, { flex: 1 }, { t: 'พ.ศ.' }, { dots: 85 }]); y -= G;
  row(k, y, [{ t: 'ถึงวันที่' }, { dots: 55 }, { t: 'เดือน' }, { flex: 1 }, { t: 'พ.ศ.' }, { dots: 85 }]); y -= G;

  // อัตราเงินเดือน
  y -= G * 0.5;
  row(k, y, [{ t: 'มีอัตราเงินเดือนประจำ เดือนละ' }, { flex: 1 }, { t: 'บาท' }], k.ml, k.mr - 50); y -= G;

  // (จำนวนเงินเป็นตัวอักษร) ซึ่งอัตรานี้ไม่รวม / ค่าตอบแทนและเงินพิเศษอื่น ๆ
  y -= G * 0.5;
  {
    const tail = 'ซึ่งอัตรานี้ไม่รวม';
    const tailW = widthOf(k, tail);
    nameInParens(k, k.ml, y, k.mr - k.ml - tailW - 6);
    text(k, tail, k.mr - tailW, y);
    y -= G;
    text(k, 'ค่าตอบแทนและเงินพิเศษอื่น ๆ', k.ml, y);
    y -= G;
  }

  // วัตถุประสงค์ / วันที่ออก
  row(k, y, [{ t: 'เอกสารนี้ใช้เพื่อ' }, { dots: 200 }, { t: 'เท่านั้น' }]); y -= G;
  row(k, y, [{ t: 'ออกให้เมื่อ วันที่' }, { dots: 170 }]); y -= G;

  // ลงชื่อ ( … ) ตำแหน่ง — ชิดขวา เส้นสิ้นสุดที่ขอบขวาเดียวกัน
  y -= G * 1.3;
  const lineEnd = k.mr;
  const lineW = 150;
  const signW = widthOf(k, 'ลงชื่อ');
  text(k, 'ลงชื่อ', lineEnd - lineW - signW - 4, y);
  dots(k, lineEnd - lineW, lineEnd, y);
  y -= G * 1.4;
  nameInParens(k, lineEnd - lineW - 6, y, lineW + 6);
  y -= G * 1.4;
  const posW = widthOf(k, 'ตำแหน่ง');
  text(k, 'ตำแหน่ง', lineEnd - lineW - posW - 4, y);
  dots(k, lineEnd - lineW, lineEnd, y);

  return await k.doc.save();
}
