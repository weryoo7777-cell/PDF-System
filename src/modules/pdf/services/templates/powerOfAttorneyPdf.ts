/**
 * แม่แบบ "หนังสือมอบอำนาจ" (A4) — แบบฟอร์มเปล่าตามรูปที่ผู้ใช้ส่งมา มีเส้นจุดให้เขียนกรอก
 * เขียนที่ / วันที่ → ผู้มอบอำนาจ → ผู้รับมอบอำนาจ → เป็นผู้มีอำนาจ … แทนข้าพเจ้า
 * → ข้อความรับรอง → ลงชื่อ ผู้มอบอำนาจ / ผู้รับมอบอำนาจ / พยาน / พยาน
 */
import { A4, createFormKit, dots, nameInParens, paragraph, row, text, widthOf, type FormKit, type Seg } from './formKit';

/** ช่องลงชื่อ: "ลงชื่อ ……… <ตำแหน่ง>" แล้วใต้เส้นเป็น "( ……… )" */
function signature(k: FormKit, y: number, role: string) {
  const x1 = 262;
  const lineW = 140;
  const labelW = widthOf(k, 'ลงชื่อ');
  text(k, 'ลงชื่อ', x1, y);
  dots(k, x1 + labelW + 3, x1 + labelW + 3 + lineW, y);
  text(k, role, x1 + labelW + 6 + lineW, y);
  nameInParens(k, x1 + labelW + 8, y - 22, lineW - 16 + widthOf(k, '(') + widthOf(k, ')') + 6);
}

export async function generatePowerOfAttorneyPdf(opts: { fontBytes?: Uint8Array | ArrayBuffer } = {}): Promise<Uint8Array> {
  const k = await createFormKit({ title: 'หนังสือมอบอำนาจ', size: 11, gap: 24, margin: 72, fontBytes: opts.fontBytes });
  const G = k.gap;

  // หัวเรื่อง
  let y = A4.h - 92;
  text(k, 'หนังสือมอบอำนาจ', A4.w / 2, y, { size: 15, bold: true, align: 'center' });

  // เขียนที่ / วันที่ (ชิดขวา)
  y -= 36;
  row(k, y, [{ t: 'เขียนที่' }, { flex: 1 }], 330, k.mr);
  y -= G;
  row(k, y, [{ t: 'วันที่' }, { dots: 38 }, { t: 'เดือน' }, { flex: 1 }, { t: 'พ.ศ.' }, { dots: 50 }], 262, k.mr);

  // ผู้มอบอำนาจ
  y -= G * 1.4;
  /** ข้อมูลบุคคล 4 บรรทัด — บรรทัดแรกเริ่มที่ firstX (ผู้มอบอำนาจเยื้องเข้าแบบย่อหน้า) */
  const person = (first: Seg[], firstX = k.ml) => {
    row(k, y, first, firstX); y -= G;
    row(k, y, [{ t: 'เชื้อชาติ' }, { dots: 50 }, { t: 'สัญชาติ' }, { dots: 50 }, { t: 'อยู่บ้านเลขที่' }, { dots: 38 }, { t: 'หมู่ที่' }, { dots: 34 }, { t: 'ตรอก/ ซอย' }, { flex: 1 }]); y -= G;
    row(k, y, [{ t: 'ถนน' }, { flex: 1 }, { t: 'ตำบล/แขวง' }, { flex: 1 }, { t: 'อำเภอ/เขต' }, { flex: 1 }]); y -= G;
    row(k, y, [{ t: 'จังหวัด' }, { dots: 110 }, { t: 'หมายเลขโทรศัพท์' }, { dots: 110 }]); y -= G;
  };
  person([{ t: 'โดยหนังสือฉบับนี้ ข้าพเจ้า' }, { flex: 1 }, { t: 'อายุ' }, { dots: 55 }, { t: 'ปี' }], k.ml + 36);
  row(k, y, [{ t: 'ปัจจุบันอาศัยอยู่ที่' }, { flex: 1 }]); y -= G;

  // ผู้รับมอบอำนาจ
  person([{ t: 'ได้มอบอำนาจให้' }, { flex: 1 }, { t: 'อายุ' }, { dots: 55 }, { t: 'ปี' }]);
  row(k, y, [{ t: 'เป็นผู้มีอำนาจ' }, { flex: 1 }]); y -= G;
  row(k, y, [{ flex: 1 }, { t: 'แทนข้าพเจ้า' }]); y -= G;

  // ข้อความรับรอง
  y -= G * 0.6;
  y = paragraph(k,
    'ข้าพเจ้าขอรับรองว่าการกระทำที่ผู้รับมอบอำนาจได้กระทำไปนั้น ให้ถือเสมือนหนึ่งเป็นการกระทำของข้าพเจ้า และเพื่อเป็นหลักฐานรับรองหนังสือฉบับนี้ ผู้มอบอำนาจ และผู้รับมอบอำนาจต่างได้ลงลายมือชื่อไว้เป็นสำคัญต่อหน้าพยาน',
    y, 36);

  // ลงชื่อ 4 ช่อง (ปรับระยะห่างให้ช่องที่ 4 อยู่เหนือขอบล่าง 72pt พอดี)
  y -= G * 1.3;
  for (const role of ['ผู้มอบอำนาจ', 'ผู้รับมอบอำนาจ', 'พยาน', 'พยาน']) {
    signature(k, y, role);
    y -= 54;
  }

  return await k.doc.save();
}
