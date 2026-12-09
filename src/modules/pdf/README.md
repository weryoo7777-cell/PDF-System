# QS Platform — PDF Enterprise Module

โมดูลจัดการและประมวลผลไฟล์ PDF แบบครบวงจร (PDF Processing & Assembly Subsystem) ออกแบบตามหลัก **Defensive Clean Architecture** และ **Feature-Sliced Design** ให้สามารถนำไปพัฒนา ทดสอบ และปรับปรุงแยกเป็นอิสระจากส่วนอื่นๆ ของระบบได้โดยสมบูรณ์

---

## 📁 โครงสร้างโฟลเดอร์โมดูล (Module Structure)

```
src/modules/pdf/
├── index.ts                      # Barrel Export: จุดเชื่อมต่อ API สาธารณะของโมดูล
├── README.md                     # เอกสารอธิบายโมดูลและการพัฒนาเฉพาะส่วนนี้
│
├── pages/                        # ส่วนหน้าจอหลัก (Workspaces & Studios)
│   └── PdfToolsPage.tsx          # แดชบอร์ดคลัง 19 เครื่องมือ PDF + Dedicated Organize Studio
│
├── components/                   # UI Components เฉพาะของงาน PDF
│   ├── InsertPageModal.tsx       # ป๊อปอัปแทรกหน้า/แทนที่หน้า PDF และรูปภาพ
│   ├── PdfFormFillerEditor.tsx   # เครื่องมือกรอกฟอร์ม PDF, พิมพ์ข้อความ, เซ็นชื่อ, ติ๊กถูก
│   ├── BankStatementToolView.tsx # เครื่องมือแปลง Statement ธนาคารไทย (KBANK, SCB, BBL, etc.)
│   └── SignaturePad.tsx          # กระดานวาดลายเซ็นดิจิทัลพร้อมส่งออกภาพโปร่งใส
│
├── services/                     # Business Logic & Core Processing Engines
│   ├── pdfAssemblyCore.ts        # เอนจินประกอบร่าง PDF (Immutable Reducers, Undo/Redo, Multi-source)
│   ├── pdfDocumentRegistry.ts    # ระบบจัดการหน่วยความจำและวงจรชีวิตของไฟล์ Blob (Reference Counting)
│   ├── pdfToolsCore.ts           # ฟังก์ชันประมวลผล 19 เครื่องมือ (Merge, Split, Burst, Watermark, Compress, ฯลฯ)
│   ├── pdfCoordinateEngine.ts    # ระบบคำนวณพิกัดและอัตราส่วนเรขาคณิต (Normalized Coordinates)
│   ├── pdfFormFillerCore.ts      # ตรรกะ AcroForm และการประทับข้อมูลลงบน PDF
│   ├── fileRepairCore.ts         # ระบบวิเคราะห์และกู้คืนไฟล์ PDF เสียหาย (Deep Scan & Carve)
│   └── pdfApi.ts                 # ตัวเชื่อมต่อ API Backend สำหรับการประมวลผล PDF
│
└── store/                        # State Management
    └── usePdfStore.ts            # Zustand Store สำหรับบันทึกสถานะการทำงานของ PDF
```

---

## 🛠️ รายการ 19 เครื่องมือภายในโมดูล (Tool Directory)

| หมวดหมู่ | เครื่องมือ | ฟังก์ชันหลัก |
| :--- | :--- | :--- |
| **ยอดนิยม & จัดการหน้า** | **จัดเรียงหน้า PDF (Organize)** | ลากสลับตำแหน่งหน้าแบบ True Drag-to-Move, แทรกหน้า, แทนที่, หมุน, ลบ, Undo/Redo |
| | **รวมไฟล์ PDF (Merge)** | รวมเอกสารหลายไฟล์เข้าด้วยกันพร้อมระบบจัดลำดับ |
| | **แยกไฟล์ PDF (Split)** | ดึงเฉพาะช่วงหน้าที่ต้องการออกมาเป็นไฟล์ใหม่ |
| | **แตกไฟล์รายหน้า (Burst)** | แยกทุกหน้าของ PDF ออกเป็น 1 ไฟล์ต่อ 1 หน้า แล้วบีบอัดเป็น .ZIP |
| | **ลบหน้า PDF (Delete)** | เลือกตัดหน้าที่ไม่ต้องการออก |
| | **หมุนหน้า PDF (Rotate)** | ปรับองศาการแสดงผล 90°, 180°, 270° |
| **ฟอร์ม & ลายมือชื่อ** | **กรอกแบบฟอร์ม (Form Filler)** | พิมพ์ข้อความ, ติ๊กถูก, ลงวันที่บนฟอร์ม PDF ใดๆ |
| | **เซ็นชื่อ & ลายมือชื่อ (E-Sign)**| วาดลายเซ็นสดและประทับตรายางลงบนเอกสาร |
| | **คาดดำปิดข้อความ (Redact)** | เซ็นเซอร์ข้อมูลลับหรือข้อมูล PDPA ป้องกันการแกะรอย |
| **แปลงไฟล์ & ย่อขนาด** | **แปลงรูปเป็น PDF (Images to PDF)** | นำภาพ PNG, JPG มารวมเป็นเอกสารชุดเดียว |
| | **แปลง PDF เป็นรูปภาพ** | แปลงทุกหน้าของเอกสารออกมาเป็นไฟล์รูปภาพ |
| | **บีบอัดไฟล์ PDF (Compress)** | ลดขนาดไฟล์สำหรับการส่งอีเมลหรืออัปโหลด |
| **ความปลอดภัย & ซ่อมแซม** | **ใส่ลายน้ำ (Watermark)** | ปั๊มข้อความ เช่น 'สำเนาถูกต้อง' พร้อมรองรับฟอนต์ Sarabun |
| | **ลบลายน้ำ (Remove Watermark)**| ตรวจจับและลบชั้นลายน้ำ/แสตมป์เดิมออก |
| | **ล็อกรหัสผ่าน (Protect)** | เข้ารหัสเอกสาร PDF ป้องกันการเปิดอ่าน |
| | **ปลดล็อกรหัสผ่าน (Unlock)** | ถอดรหัสผ่านเพื่อแก้ไขหรือพิมพ์เอกสาร |
| | **กู้ไฟล์เสีย & ซ่อมแซม (Repair)** | สแกนหาวัตถุ PDF ภายในไฟล์ที่เปิดไม่ได้เพื่อกู้ข้อมูลคืน |
| | **ใส่เลขหน้า (Page Numbers)** | ระบุตำแหน่งและรูปแบบเลขหน้าอัตโนมัติ |
| | **สเตทเมนต์เป็น Excel (Bank Statement)** | ดึงตารางธุรกรรมธนาคารแปลงเป็นตารางข้อมูล |

---

## 💻 วิธีนำโมดูลนี้ไปพัฒนาต่อ (How to Develop & Test)

1. **การแก้ไข UI / Studio:** ปรับปรุงไฟล์ในโฟลเดอร์ `pages/` หรือ `components/`
2. **การแก้ไขตรรกะการคำนวณ:** ปรับปรุงไฟล์ในโฟลเดอร์ `services/`
3. **การทดสอบอัตโนมัติ:** รันชุดทดสอบ Headless Puppeteer ในโฟลเดอร์ทดสอบเพื่อยืนยันว่าการทำงานของทุกปุ่มและ Animation ผ่าน 100%
