# Prompt และ Code Blueprint สำหรับสร้าง PDF ใบสรุปนำเสนอ (ปนน.)

ไฟล์อ้างอิงที่ต้องใช้:

- Excel template: `C:\Users\yutta\Downloads\แบบฟอร์มใบสรุปนำเสนอ (ปรับปรุงหลังประชุม 5-2-68) แก้ไข 2 (28-2-68).xlsx`
- PDF reference: `C:\Users\yutta\Downloads\แบบฟอร์มใบสรุปนำเสนอ (ปรับปรุงหลังประชุม 5-2-68) แก้ไข 2 (28-2-68).pdf`
- Sheet เป้าหมาย: `ใบสรุปนำเสนอ(ปนน.)`

## สิ่งที่ตรวจพบจาก Excel และ PDF

- PDF reference มี 3 หน้า ขนาด A4 portrait `595.32 x 841.92 pt`
- Sheet `ใบสรุปนำเสนอ(ปนน.)` ใช้ print area `A1:W105`, page scale `85%`, paper size `9`, margin ซ้าย/ขวา `0`
- Sheet มี form controls/checkboxes และ EMF picture objects ฝังอยู่ ถ้าใช้ `openpyxl`, `exceljs`, หรือสร้าง PDF จาก HTML ใหม่ มีโอกาส layout ไม่ตรงและรูป/checkbox หาย
- วิธีที่เป๊ะสุดคือ copy template `.xlsx` เดิม, ใช้ Excel COM หรือ LibreOffice เปิด workbook, กรอก cell/checkbox/table, copy ตารางประกอบเป็น picture มาทับ object เดิม แล้วสั่ง export เฉพาะ sheet เป็น PDF
- ห้ามยึด React `window.print()` เป็น PDF สุดท้าย เพราะจะไม่ตรงกับ Excel/PDF ที่แนบ

## Prompt สำหรับสั่ง Codex

```text
คุณคือ Codex ที่ต้องแก้ระบบ React/Vite ใน workspace นี้ให้เมื่อผู้ใช้กดปุ่ม "ยืนยันการสร้างใบสรุปนำเสนอ" แล้วระบบสร้าง PDF จาก Excel template ที่แนบอย่างแม่นยำ

ไฟล์อ้างอิง:
- Excel: C:\Users\yutta\Downloads\แบบฟอร์มใบสรุปนำเสนอ (ปรับปรุงหลังประชุม 5-2-68) แก้ไข 2 (28-2-68).xlsx
- PDF: C:\Users\yutta\Downloads\แบบฟอร์มใบสรุปนำเสนอ (ปรับปรุงหลังประชุม 5-2-68) แก้ไข 2 (28-2-68).pdf
- ใช้ sheet เป้าหมายชื่อ "ใบสรุปนำเสนอ(ปนน.)"

ข้อบังคับสำคัญ:
1. อ่านทั้ง Excel และ PDF ก่อน implement ห้ามเดา layout จาก HTML preview
2. ห้าม generate PDF จาก HTML/window.print เป็นผลลัพธ์จริง ให้ใช้ Excel template เดิมเป็น source of truth
3. ต้อง preserve print area A1:W105, A4 portrait, scale 85%, margin ตาม template
4. ต้อง preserve checkbox/form controls และ EMF pictures ใน workbook ห้ามใช้ library ที่ save แล้วทำรูปหรือ control หาย
5. วิธีแนะนำบน Windows: ใช้ backend Node เรียก PowerShell Excel COM เพื่อเปิด workbook, กรอกข้อมูล, export PDF
6. ถ้าใช้ pure JS library ให้ใช้ได้เฉพาะอ่าน/เตรียมข้อมูล ห้ามใช้เป็นตัว save workbook สุดท้ายถ้ามัน drop drawing/EMF/control
7. เปลี่ยนการ collect form data ใน React จาก query DOM เฉพาะ step ปัจจุบันเป็น centralized state เพราะตอนนี้ input ของ step ก่อนหน้า unmount แล้วอาจหายตอนกดยืนยัน
8. เมื่อกดยืนยัน ให้สร้าง payload JSON รวม debtor + form sections + tables ทั้งหมด แล้ว POST ไป backend endpoint เช่น /api/presentation-summary/pdf
9. backend ต้อง copy template เป็น temp workbook ก่อนเสมอ ห้ามแก้ไฟล์ template ต้นฉบับ
10. หลัง export ต้อง verify อย่างน้อย: PDF มี 3 หน้า, ขนาดหน้า A4, มีหัว "ใบสรุปนำเสนอ", ไม่มี dummy เช่น 999999-00 ถ้ามีข้อมูลจริงส่งมา

Mapping หลักที่ต้องใช้:
- Sheet target: "ใบสรุปนำเสนอ(ปนน.)"
- Header/main cells:
  - B7 = "  ลูกหนี้กลุ่ม / ราย {debtorName}"
  - N7 = "Port {portfolio}"
  - R7 = "Client {clientCode}"
  - U7 = "วันรับโอน {transferDate}"
  - B8 = "  วัตถุประสงค์ {objective}"
  - E10 = "{department}"
  - O10 = "{team}"
- Checkboxes by top-left cell:
  - B4 คณะกรรมการบริษัท
  - H4 คณะกรรมการบริหาร
  - B5 คณะกรรมการพัฒนาสินทรัพย์
  - H5 คณะอนุกรรมการพัฒนาสินทรัพย์
  - O5 อื่นๆ
  - Q2 เพื่อทราบ
  - S2 เพื่อสัตยาบัน
  - U2 เพื่อพิจารณา
  - B22 ยังไม่มีการดำเนินคดี
  - B24 คดีแพ่ง
  - G26 ศาลอนุญาตให้สวมสิทธิแล้ว
  - O26 ศาลยังไม่อนุญาตให้สวมสิทธิ
  - B27 คดีบุริมสิทธิ
  - N27 ยังไม่ยื่นบุริมสิทธิ
  - R27 ยื่นบุริมสิทธิแล้ว
  - G28 ศาลมีคำสั่งให้ได้รับชำระหนี้บุริมสิทธิแล้ว
  - O28 ยังไม่มีคำสั่งให้ได้รับชำระหนี้บุริมสิทธิ
  - B30 คดีล้มละลาย
  - N30 ไม่พบคดีล้มละลาย
  - P30 พบคดีล้มละลาย
  - E48 ไม่พบทรัพย์
  - I48 พบทรัพย์
  - M48 อื่นๆ ผลสืบทรัพย์
  - P50 ไม่พบภาระหนี้อื่น
  - R50 พบภาระหนี้อื่น
  - R51 ลงนามครบถ้วน
  - T51 ลงนามไม่ครบถ้วนและนำเสนอครั้งนี้
- Cells ที่มีหลายข้อมูลใน cell เดียว ต้องเขียนเป็น sentence เต็ม:
  - E31 อายุ/อาชีพ/รายได้/รายจ่ายลูกหนี้
  - E32 อายุ/อาชีพ/รายได้/รายจ่ายผู้ค้ำ
  - B33 การเจรจา
  - B36/B37/B38 การอนุมัติที่ผ่านมาและเหตุผิดนัด
  - B49 ข้อมูลทรัพย์สินอื่น
  - B50 วันที่แบบยืนยันภาระหนี้เกณฑ์สิทธิ์
  - B53 ประมาณการค่าใช้จ่ายทั้งหมด/ในระบบ/อนาคต
  - B57 รับชำระหนี้จำนวน/เงินต้น/ดอกเบี้ย/เดือน
  - C58 อัตราดอกเบี้ยและวันที่เริ่มนับ
  - B65-B76 เงื่อนไขข้อ 2.2-2.6 ตามข้อมูลจริง
  - B80 หรือพื้นที่แถว 80-81 ความเห็นผู้นำเสนอ
  - B82 เหตุผลเพิ่มเติม
- ตารางผ่อนชำระในหน้า target:
  - header คงไว้ที่ C60:E60, F60:J60, K60:R60
  - row 1: C61:E61 งวดที่, F61:J61 ระยะเวลา, K61:R61 จำนวนเงิน
  - row 2: C62:E62, F62:J62, K62:R62
  - row 3: C63:E63, F63:J63, K63:R63
  - ถ้ามากกว่า 3 งวด ให้ทำเอกสารแนบหรือขยาย row โดยต้องรักษา page break
- ตารางประกอบที่เป็น picture/object:
  - Picture 1 ที่ A15:W20 ต้องแทนด้วยรูปจาก sheet "1.1 ภาระหนี้-หลักประกัน"
    - กรณีเคยประนอมหนี้แล้ว: copy range B3:O11
    - กรณีประนอมหนี้ครั้งแรก: copy range B14:O23
    - กรณีประนอมหนี้ส่วนที่เหลือจากขายทอดตลาด: copy range B26:O36
  - Picture 9 ที่ A40:W47 ต้องแทนด้วยรูปจาก sheet "1.4 อนุมัติเดิม - ผลชำระหนี้" range G9:P20
  - Picture 4 ที่ B83:V101 ต้องแทนด้วยรูปจาก sheet "3.1 ภาพรวมบริหารหนี้" range A1:I23

Implementation ที่ต้องทำ:
1. เพิ่ม backend script/service สำหรับรับ JSON payload และ export PDF
2. เพิ่ม PowerShell Excel COM script สำหรับเปิด template และกรอกข้อมูล
3. ปรับปุ่ม "ยืนยันการสร้างใบสรุปนำเสนอ" ให้ POST payload ไป backend แล้วเปิด/download PDF
4. เก็บ localStorage draft ได้เหมือนเดิม แต่ PDF ต้องมาจาก backend Excel export
5. เพิ่ม validation: ถ้าข้อมูลจำเป็นว่าง ให้แจ้งก่อน export
6. ทดสอบด้วยข้อมูลตัวอย่าง และเทียบ output PDF กับ reference PDF
```

## Payload ที่ควรส่งจากปุ่มยืนยัน

```js
const payload = {
  debtorName: debtor?.debtorName,
  portfolio: debtor?.portfolio,
  clientCode: debtor?.customerId,
  transferDate: "2026-05-15",
  department: debtor?.department,
  team: debtor?.team,
  purposeFor: ["พิจารณา"],
  recipients: ["คณะกรรมการบริหาร", "คณะอนุกรรมการพัฒนาสินทรัพย์", "อื่นๆ"],
  otherRecipientText: "CEO",
  objective: form.objective,

  case: {
    noCase: false,
    loanContractNo: "",
    loanContractDate: "",
    civil: true,
    civilBlackNo: "ผบ.123/2568",
    filingDate: "2025-12-01",
    civilRedNo: "ผบ.456/2569",
    judgmentDate: "2026-02-15",
    rightSubrogationStatus: "ศาลยังไม่อนุญาตให้สวมสิทธิ",
    preferential: true,
    preferentialRedNo: "บ.789/2569",
    plaintiff: "BAM",
    preferentialStatus: "ยื่นบุริมสิทธิแล้ว",
    preferentialOrderStatus: "ยังไม่มีคำสั่งให้ได้รับชำระหนี้บุริมสิทธิ",
    bankruptcy: false,
    bankruptcyCheckDate: "",
    bankruptcyFound: false,
    bankruptcyDetail: "",
  },

  debtorInfo: {
    debtorAge: 45,
    debtorOccupation: "ค้าขาย",
    debtorIncome: 50000,
    debtorExpense: 25000,
    guarantorAge: 50,
    guarantorOccupation: "พนักงานบริษัท",
    guarantorIncome: 60000,
    guarantorExpense: 30000,
    negotiation: "ลูกหนี้เสนอชำระตามเงื่อนไข...",
  },

  debtTemplate: "เคยประนอมหนี้แล้ว",
  debtRows: [
    {
      accountNo: "999999-00",
      debtBasis: "พิพากษา",
      interestRate: "10.50%",
      principal: 1000000,
      interest: 200000,
      totalDebt: 1200000,
      dayOne: 800000,
      dayOneYield: 900000,
      collateral: "1. ฉ.1234 ต.ลำลูกกา อ.ลำลูกกา จ.ปทุมธานี\nกรรมสิทธิ์ นาง...",
      bamAppraisal: 1500000,
      enforcementStatus: "ยึด / คดี...",
      note: "การโอนสิทธิจำนองแล้ว",
    },
  ],

  approvalHistory: [
    { approval: "คพส.ครั้งที่ ... วันที่ ...", progress: "ชำระแล้วบางส่วน" },
  ],
  paymentSummary: {
    restructureDebt: { principal: 0, interest: 0, fee: 0, total: 0, expense: 0, dayOne: 0, yield: 0, costFee: 0, costTotal: 0 },
    compromiseAmount: {},
    paidAmount: {},
    beforeCancel: {},
    afterCancelToPresent: {},
    clause4InterestToPresent: {},
    currentOffer: {},
  },

  assetSearch: {
    status: "ไม่พบทรัพย์",
    otherAssetCount: 0,
    otherAssetAppraisal: 0,
    note: "",
  },
  otherDebtCheck: {
    date: "2024-12-25",
    status: "ไม่พบ",
    accountCount: 0,
  },
  amloAndSigning: {
    status: "ไม่ครบถ้วน และนำเสนอครั้งนี้",
    note: "ผู้เกี่ยวข้องบางรายยังไม่ลงนาม",
  },
  futureExpense: {
    total: 100000,
    system: 50000,
    future: 50000,
  },
  proposal: {
    amount: 1200000,
    principal: 1000000,
    oldInterest: 200000,
    withinMonth: "มิถุนายน 2569",
    interestRate: "5",
    interestStartDate: "2026-06-01",
    installments: [
      { period: "1", duration: "มิ.ย. 2569", amount: 100000 },
      { period: "2", duration: "ก.ค. 2569", amount: 100000 },
    ],
    condition221: "ไถ่ถอนจำนอง...",
    condition222: "ถอนคำขอเฉลี่ยทรัพย์...",
    condition223: "ถือเป็นการชำระหนี้เสร็จสิ้น...",
    exemptionText: "ผู้เกี่ยวข้องบางรายไม่ลงนาม",
    enforcementEndDate: "2026-12-31",
  },
  presenterOpinion: {
    opinion: "เห็นควรอนุมัติ...",
    reason: "เป็นข้อเสนอที่เหมาะสม...",
  },
  managementOverview: {
    paid: 0,
    auctionReceived: 0,
    collateralEstimate: 0,
    thirdPartyAuction: 0,
    npaEstimate: 0,
    currentOffer: 1200000,
    currentOfferPercent: "75%",
    dayOne: 800000,
    systemExpense: 50000,
    futureExpense: 50000,
    commonFee: 0,
    nplTransferExpense: 0,
    npaTransferExpense: 0,
    purchaseFee: 0,
    purchaseFeePercent: "",
    surplus: 300000,
    surplusPercentText: "คิดเป็น 20% ของต้นทุนรับโอนรวมค่าใช้จ่าย",
  },
  signers: {
    presenterPosition: "เจ้าหน้าที่ผู้นำเสนอ",
    managerGroup: "ผู้จัดการกลุ่มพัฒนาสินทรัพย์ ...",
    directorDepartment: "ผู้อำนวยการฝ่ายพัฒนาสินทรัพย์",
  },
};
```

## Node backend wrapper

```js
// server/generatePresentationPdf.js
import { randomUUID } from "node:crypto";
import { spawn } from "node:child_process";
import fs from "node:fs/promises";
import path from "node:path";

const TEMPLATE_XLSX =
  "C:\\Users\\yutta\\Downloads\\แบบฟอร์มใบสรุปนำเสนอ (ปรับปรุงหลังประชุม 5-2-68) แก้ไข 2 (28-2-68).xlsx";

export async function generatePresentationPdf(payload) {
  const jobId = randomUUID();
  const workDir = path.resolve("outputs", "presentation-summary", jobId);
  await fs.mkdir(workDir, { recursive: true });

  const payloadPath = path.join(workDir, "payload.json");
  const outputPdfPath = path.join(workDir, `ใบสรุปนำเสนอ-${jobId}.pdf`);
  const scriptPath = path.resolve("server", "export-pnn-summary.ps1");

  await fs.writeFile(payloadPath, JSON.stringify(payload, null, 2), "utf8");

  await runPowerShell(scriptPath, {
    TemplatePath: TEMPLATE_XLSX,
    PayloadPath: payloadPath,
    OutputPdfPath: outputPdfPath,
  });

  return outputPdfPath;
}

function runPowerShell(scriptPath, args) {
  const psArgs = [
    "-NoProfile",
    "-ExecutionPolicy",
    "Bypass",
    "-File",
    scriptPath,
    "-TemplatePath",
    args.TemplatePath,
    "-PayloadPath",
    args.PayloadPath,
    "-OutputPdfPath",
    args.OutputPdfPath,
  ];

  return new Promise((resolve, reject) => {
    const child = spawn("powershell.exe", psArgs, { windowsHide: true });
    let stderr = "";
    child.stderr.on("data", (chunk) => {
      stderr += chunk.toString();
    });
    child.on("exit", (code) => {
      if (code === 0) resolve();
      else reject(new Error(stderr || `PowerShell exited with code ${code}`));
    });
  });
}
```

## PowerShell Excel COM export script

```powershell
# server/export-pnn-summary.ps1
param(
  [Parameter(Mandatory = $true)][string]$TemplatePath,
  [Parameter(Mandatory = $true)][string]$PayloadPath,
  [Parameter(Mandatory = $true)][string]$OutputPdfPath
)

$ErrorActionPreference = "Stop"
$culture = [System.Globalization.CultureInfo]::GetCultureInfo("th-TH")

function TextOrDots($value, $dots = "........................") {
  if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) { return $dots }
  return [string]$value
}

function Money($value, $dots = ".....................") {
  if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) { return $dots }
  try { return ([decimal]$value).ToString("#,##0.00", $culture) } catch { return [string]$value }
}

function DateText($value, $dots = "................") {
  if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) { return $dots }
  try { return ([datetime]$value).ToString("dd/MM/yyyy", $culture) } catch { return [string]$value }
}

function HasChoice($value, $needle) {
  if ($null -eq $value) { return $false }
  if (@($value) -contains $needle) { return $true }
  return ([string]$value).Contains($needle)
}

function SetCell($sheet, $address, $value) {
  $sheet.Range($address).Value2 = $value
}

function SetCheckAt($sheet, $topLeftCell, [bool]$checked) {
  $xlOn = 1
  $xlOff = -4146
  foreach ($shape in @($sheet.Shapes)) {
    try {
      if ($shape.TopLeftCell.Address($false, $false) -eq $topLeftCell) {
        $shape.ControlFormat.Value = $(if ($checked) { $xlOn } else { $xlOff })
      }
    } catch {
      # Not a form control.
    }
  }
}

function ReplacePictureFromRange($excel, $targetSheet, $pictureName, $sourceRange) {
  $shape = $null
  foreach ($item in @($targetSheet.Shapes)) {
    if ($item.Name -eq $pictureName) {
      $shape = $item
      break
    }
  }
  if ($null -eq $shape) { throw "Picture not found: $pictureName" }

  $left = $shape.Left
  $top = $shape.Top
  $width = $shape.Width
  $height = $shape.Height
  $shape.Delete()

  $xlScreen = 1
  $xlPicture = -4147
  $sourceRange.CopyPicture($xlScreen, $xlPicture)
  $targetSheet.Paste() | Out-Null
  $newShape = $excel.Selection.ShapeRange.Item(1)
  $newShape.Left = $left
  $newShape.Top = $top
  $newShape.Width = $width
  $newShape.Height = $height
  $newShape.Name = $pictureName
}

function FillDebtRows($sheet, $startRow, $rows) {
  $maxRows = [Math]::Min(3, @($rows).Count)
  for ($i = 0; $i -lt $maxRows; $i++) {
    $r = $startRow + $i
    $row = @($rows)[$i]
    SetCell $sheet "B$r" (TextOrDots $row.accountNo "")
    SetCell $sheet "C$r" (TextOrDots $row.debtBasis "")
    SetCell $sheet "D$r" (TextOrDots $row.interestRate "")
    SetCell $sheet "E$r" (Money $row.principal "")
    SetCell $sheet "F$r" (Money $row.interest "")
    SetCell $sheet "G$r" (Money $row.totalDebt "")
    SetCell $sheet "H$r" (Money $row.dayOne "")
    SetCell $sheet "I$r" (Money $row.dayOneYield "")
    SetCell $sheet "J$r" (TextOrDots $row.collateral "")
    SetCell $sheet "M$r" (Money $row.bamAppraisal "")
    SetCell $sheet "N$r" (TextOrDots $row.enforcementStatus "")
    SetCell $sheet "O$r" (TextOrDots $row.note "")
  }
}

function FillPaymentLine($sheet, $rowNo, $line) {
  SetCell $sheet "H$rowNo" (Money $line.principal "")
  SetCell $sheet "I$rowNo" (Money $line.interest "")
  SetCell $sheet "J$rowNo" (Money $line.fee "")
  SetCell $sheet "K$rowNo" (Money $line.total "")
  SetCell $sheet "L$rowNo" (Money $line.expense "")
  SetCell $sheet "M$rowNo" (Money $line.dayOne "")
  SetCell $sheet "N$rowNo" (Money $line.yield "")
  SetCell $sheet "O$rowNo" (Money $line.costFee "")
  SetCell $sheet "P$rowNo" (Money $line.costTotal "")
}

$payload = Get-Content -Raw -LiteralPath $PayloadPath | ConvertFrom-Json
$workbookPath = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($OutputPdfPath), "workbook.xlsx")
Copy-Item -LiteralPath $TemplatePath -Destination $workbookPath -Force

$excel = $null
$workbook = $null
try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $excel.ScreenUpdating = $false

  $workbook = $excel.Workbooks.Open($workbookPath)
  $ws = $workbook.Worksheets.Item("ใบสรุปนำเสนอ(ปนน.)")
  $s11 = $workbook.Worksheets.Item("1.1 ภาระหนี้-หลักประกัน")
  $s14 = $workbook.Worksheets.Item("1.4 อนุมัติเดิม - ผลชำระหนี้")
  $s31 = $workbook.Worksheets.Item("3.1 ภาพรวมบริหารหนี้")

  # Header
  SetCell $ws "B7" ("  ลูกหนี้กลุ่ม / ราย " + (TextOrDots $payload.debtorName ""))
  SetCell $ws "N7" ("Port " + (TextOrDots $payload.portfolio ""))
  SetCell $ws "R7" ("Client " + (TextOrDots $payload.clientCode ""))
  SetCell $ws "U7" ("วันรับโอน " + (DateText $payload.transferDate ""))
  SetCell $ws "B8" ("  วัตถุประสงค์ " + (TextOrDots $payload.objective ""))
  SetCell $ws "E10" (TextOrDots $payload.department "พัฒนาสินทรัพย์ ......")
  SetCell $ws "O10" (TextOrDots $payload.team "พัฒนาสินทรัพย์ ......")

  # Header checkboxes
  SetCheckAt $ws "B4" (HasChoice $payload.recipients "คณะกรรมการบริษัท")
  SetCheckAt $ws "H4" (HasChoice $payload.recipients "คณะกรรมการบริหาร")
  SetCheckAt $ws "B5" (HasChoice $payload.recipients "คณะกรรมการพัฒนาสินทรัพย์")
  SetCheckAt $ws "H5" (HasChoice $payload.recipients "คณะอนุกรรมการพัฒนาสินทรัพย์")
  SetCheckAt $ws "O5" (HasChoice $payload.recipients "อื่นๆ")
  if (HasChoice $payload.recipients "อื่นๆ") {
    SetCell $ws "P5" ("อื่นๆ " + (TextOrDots $payload.otherRecipientText ""))
  }
  SetCheckAt $ws "Q2" (HasChoice $payload.purposeFor "ทราบ")
  SetCheckAt $ws "S2" (HasChoice $payload.purposeFor "สัตยาบัน")
  SetCheckAt $ws "U2" (HasChoice $payload.purposeFor "พิจารณา")

  # 1.1 table source sheet + replace picture on target.
  switch -Wildcard ($payload.debtTemplate) {
    "*ครั้งแรก*" {
      FillDebtRows $s11 19 $payload.debtRows
      $debtRange = $s11.Range("B14:O23")
    }
    "*ส่วนที่เหลือ*" {
      FillDebtRows $s11 30 $payload.debtRows
      $debtRange = $s11.Range("B26:O36")
    }
    default {
      FillDebtRows $s11 7 $payload.debtRows
      $debtRange = $s11.Range("B3:O11")
    }
  }
  ReplacePictureFromRange $excel $ws "Picture 1" $debtRange

  # 1.2 case progress
  SetCheckAt $ws "B22" ([bool]$payload.case.noCase)
  SetCell $ws "G22" ("สัญญากู้" + (TextOrDots $payload.case.loanContractNo ".......................") + " วันที่" + (DateText $payload.case.loanContractDate))
  SetCheckAt $ws "B24" ([bool]$payload.case.civil)
  SetCell $ws "G24" ("คดีหมายเลขดำที่" + (TextOrDots $payload.case.civilBlackNo "........................."))
  SetCell $ws "M24" ("วันที่ฟ้อง" + (DateText $payload.case.filingDate))
  SetCell $ws "G25" ("คดีหมายเลขแดงที่" + (TextOrDots $payload.case.civilRedNo "........................."))
  SetCell $ws "M25" ("วันที่พิพากษา" + (DateText $payload.case.judgmentDate))
  SetCheckAt $ws "G26" (HasChoice $payload.case.rightSubrogationStatus "ศาลอนุญาต")
  SetCheckAt $ws "O26" (HasChoice $payload.case.rightSubrogationStatus "ยังไม่อนุญาต")
  SetCheckAt $ws "B27" ([bool]$payload.case.preferential)
  SetCell $ws "F27" ("คดีหมายเลขแดงที่" + (TextOrDots $payload.case.preferentialRedNo "........................."))
  SetCell $ws "L27" ("โจทก์" + (TextOrDots $payload.case.plaintiff "............."))
  SetCheckAt $ws "N27" (HasChoice $payload.case.preferentialStatus "ยังไม่ยื่น")
  SetCheckAt $ws "R27" (HasChoice $payload.case.preferentialStatus "ยื่น")
  SetCheckAt $ws "G28" (HasChoice $payload.case.preferentialOrderStatus "มีคำสั่ง")
  SetCheckAt $ws "O28" (HasChoice $payload.case.preferentialOrderStatus "ยังไม่มี")
  SetCheckAt $ws "B30" ([bool]$payload.case.bankruptcy)
  SetCell $ws "F30" ("(ตรวจสอบข้อมูล ณ วันที่" + (DateText $payload.case.bankruptcyCheckDate) + ")")
  SetCheckAt $ws "N30" (-not [bool]$payload.case.bankruptcyFound)
  SetCheckAt $ws "P30" ([bool]$payload.case.bankruptcyFound)
  SetCell $ws "R30" ("(รายละเอียดตามเอกสารแนบ " + (TextOrDots $payload.case.bankruptcyDetail "") + ")")

  # 1.3 debtor/guarantor, same-cell sentences
  SetCell $ws "E31" ("อายุ" + (TextOrDots $payload.debtorInfo.debtorAge) + "อาชีพ" + (TextOrDots $payload.debtorInfo.debtorOccupation) + " รายได้" + (Money $payload.debtorInfo.debtorIncome) + "บาท/เดือน    รายจ่าย" + (Money $payload.debtorInfo.debtorExpense) + "บาท/เดือน")
  SetCell $ws "E32" ("อายุ" + (TextOrDots $payload.debtorInfo.guarantorAge) + "อาชีพ" + (TextOrDots $payload.debtorInfo.guarantorOccupation) + " รายได้" + (Money $payload.debtorInfo.guarantorIncome) + "บาท/เดือน    รายจ่าย" + (Money $payload.debtorInfo.guarantorExpense) + "บาท/เดือน")
  SetCell $ws "B33" (" - การเจรจา :  " + (TextOrDots $payload.debtorInfo.negotiation ""))

  # 1.4 approval history and payment summary source sheet
  if (@($payload.approvalHistory).Count -gt 0) {
    $firstApproval = @($payload.approvalHistory)[0]
    SetCell $s14 "B4" (" 1. " + (TextOrDots $firstApproval.approval "คพส.ครั้งที่ ....... วันที่ ..............................."))
    SetCell $s14 "D4" (TextOrDots $firstApproval.progress "")
    SetCell $ws "B37" (" - สรุปคำอนุมัติเดิม " + (TextOrDots $firstApproval.approval ""))
  }
  FillPaymentLine $s14 13 $payload.paymentSummary.restructureDebt
  FillPaymentLine $s14 14 $payload.paymentSummary.compromiseAmount
  FillPaymentLine $s14 15 $payload.paymentSummary.paidAmount
  FillPaymentLine $s14 16 $payload.paymentSummary.beforeCancel
  FillPaymentLine $s14 17 $payload.paymentSummary.afterCancelToPresent
  FillPaymentLine $s14 18 $payload.paymentSummary.clause4InterestToPresent
  FillPaymentLine $s14 19 $payload.paymentSummary.currentOffer
  ReplacePictureFromRange $excel $ws "Picture 9" $s14.Range("G9:P20")

  # 1.5 / 1.6 / 1.8 / 1.9
  SetCheckAt $ws "E48" (HasChoice $payload.assetSearch.status "ไม่พบ")
  SetCheckAt $ws "I48" (HasChoice $payload.assetSearch.status "พบ")
  SetCheckAt $ws "M48" (HasChoice $payload.assetSearch.status "อื่น")
  SetCell $ws "B49" ("ข้อมูลทรัพย์สินอื่น: จำนวน  " + (TextOrDots $payload.assetSearch.otherAssetCount ".....") + "   แปลง ราคาประเมินรวม " + (Money $payload.assetSearch.otherAssetAppraisal ".................................") + " บาท")
  SetCell $ws "B50" ("ผลการตรวจสอบข้อมูลภาระหนี้อื่น ตามแบบยืนยันภาระหนี้เกณฑ์สิทธิ์ ลว. " + (DateText $payload.otherDebtCheck.date ".........................") + "  ")
  SetCheckAt $ws "P50" (HasChoice $payload.otherDebtCheck.status "ไม่พบ")
  SetCheckAt $ws "R50" (HasChoice $payload.otherDebtCheck.status "พบ")
  SetCell $ws "S50" ("พบ รวม " + (TextOrDots $payload.otherDebtCheck.accountCount "....") + " บัญชี")
  SetCheckAt $ws "R51" (HasChoice $payload.amloAndSigning.status "ครบถ้วน")
  SetCheckAt $ws "T51" (HasChoice $payload.amloAndSigning.status "ไม่ครบถ้วน")
  SetCell $ws "B53" ("ประมาณการค่าใช้จ่ายทั้งหมด" + (Money $payload.futureExpense.total) + " บาท    แบ่งเป็นค่าใช้จ่ายในระบบ" + (Money $payload.futureExpense.system) + "บาท   และ  ค่าใช้จ่ายในอนาคตรวม" + (Money $payload.futureExpense.future) + "บาท")

  # 2.1 proposal and installments
  SetCell $ws "B57" ("ขออนุมัติรับชำระหนี้จำนวน" + (Money $payload.proposal.amount) + " บาท (เงินต้น" + (Money $payload.proposal.principal) + "บาท ,ดอกเบี้ยค้างเดิม" + (Money $payload.proposal.oldInterest) + "บาท) ภายในเดือน" + (TextOrDots $payload.proposal.withinMonth) + "ดังนี้")
  SetCell $ws "C58" ("คิดดอกเบี้ย" + (TextOrDots $payload.proposal.interestRate ".......") + "% ต่อปี   นับตั้งแต่วันที่" + (DateText $payload.proposal.interestStartDate))

  $installRows = @($payload.proposal.installments)
  for ($i = 0; $i -lt [Math]::Min(3, $installRows.Count); $i++) {
    $targetRow = 61 + $i
    $row = $installRows[$i]
    SetCell $ws "C$targetRow" (TextOrDots $row.period "")
    SetCell $ws "F$targetRow" (TextOrDots $row.duration "")
    SetCell $ws "K$targetRow" (Money $row.amount "")
  }

  SetCell $ws "B69" ("   2.2.1  " + (TextOrDots $payload.proposal.condition221 "ถอนการยึด/ ไถ่ถอนจำนอง.......................................คืนให้แก่ลูกหนี้  โดยลูกหนี้เป็นผู้รับผิดชอบค่าใช้จ่ายในการถอนยึด / ไถ่ถอน ทั้งหมด"))
  SetCell $ws "B70" ("   2.2.2 " + (TextOrDots $payload.proposal.condition222 "ถอนคำขอเฉลี่ยทรัพย์สืบพบ คดีหมายเลขแดงที่............/ถอนคำรับชำระหนี้คดีล้มละลายหมายเลขแดงที่ ................ (ถ้ามี)"))
  SetCell $ws "B71" ("   2.2.3 " + (TextOrDots $payload.proposal.condition223 "ถือเป็นการชำระหนี้เสร็จสิ้น ตามสัญญากู้...........ฉบับลงวันที่.......... หรือ คำพิพากษาคดีหมายเลขแดงที่............../คดีล้มละลายหมายเลขแดงที่............ (แล้วแต่กรณี)"))
  SetCell $ws "B75" ("ขออนุมัติยกเว้นการลงนาม" + (TextOrDots $payload.proposal.exemptionText "............................"))
  SetCell $ws "B76" ("รายงานเพื่อทราบวันครบระยะเวลาบังคับคดีวันที่" + (DateText $payload.proposal.enforcementEndDate "...................."))

  # 3.1 / 3.2 / 3.3
  SetCell $ws "B80" (TextOrDots $payload.presenterOpinion.opinion "")
  SetCell $ws "B82" ("เหตุผลเพิ่มเติม (ถ้ามี) " + (TextOrDots $payload.presenterOpinion.reason ""))

  SetCell $s31 "G6" (Money $payload.managementOverview.paid "")
  SetCell $s31 "G7" (Money $payload.managementOverview.auctionReceived "")
  SetCell $s31 "G8" (Money $payload.managementOverview.collateralEstimate "")
  SetCell $s31 "G10" (Money $payload.managementOverview.thirdPartyAuction "")
  SetCell $s31 "G12" (Money $payload.managementOverview.npaEstimate "")
  SetCell $s31 "G13" (Money $payload.managementOverview.currentOffer "")
  SetCell $s31 "H13" (TextOrDots $payload.managementOverview.currentOfferPercent "")
  SetCell $s31 "G15" (Money $payload.managementOverview.dayOne "")
  SetCell $s31 "G16" (Money $payload.managementOverview.systemExpense "")
  SetCell $s31 "G17" (Money $payload.managementOverview.futureExpense "")
  SetCell $s31 "G18" (Money $payload.managementOverview.commonFee "")
  SetCell $s31 "G19" (Money $payload.managementOverview.nplTransferExpense "")
  SetCell $s31 "G20" (Money $payload.managementOverview.npaTransferExpense "")
  SetCell $s31 "G21" (Money $payload.managementOverview.purchaseFee "")
  SetCell $s31 "H21" (TextOrDots $payload.managementOverview.purchaseFeePercent "")
  SetCell $s31 "H23" (Money $payload.managementOverview.surplus "")
  SetCell $s31 "I23" (TextOrDots $payload.managementOverview.surplusPercentText "")
  ReplacePictureFromRange $excel $ws "Picture 4" $s31.Range("A1:I23")

  # Signers
  SetCell $ws "C105" (TextOrDots $payload.signers.presenterPosition "ตำแหน่ง..........................")
  SetCell $ws "K105" (TextOrDots $payload.signers.managerGroup "ผู้จัดการกลุ่มพัฒนาสินทรัพย์ ....")
  SetCell $ws "S105" (TextOrDots $payload.signers.directorDepartment "ผู้อำนวยการฝ่ายพัฒนาสินทรัพย์")

  # Preserve print setup.
  $ws.PageSetup.PrintArea = '$A$1:$W$105'
  $ws.PageSetup.Orientation = 1
  $ws.PageSetup.PaperSize = 9
  $ws.PageSetup.Zoom = 85

  $workbook.Save()
  $xlTypePDF = 0
  $xlQualityStandard = 0
  $ws.ExportAsFixedFormat($xlTypePDF, $OutputPdfPath, $xlQualityStandard, $true, $false)
}
finally {
  if ($null -ne $workbook) { $workbook.Close($false) | Out-Null }
  if ($null -ne $excel) {
    $excel.Quit() | Out-Null
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
  }
}
```

## React handler แนวทาง

```jsx
async function confirmCreateSummary() {
  const payload = buildPresentationSummaryPayload({ debtor, formState });
  const approved = window.confirm("ยืนยันการสร้างใบสรุปนำเสนอและสร้าง PDF หรือไม่?");
  if (!approved) return;

  const response = await fetch("/api/presentation-summary/pdf", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });

  if (!response.ok) {
    const errorText = await response.text();
    alert(`สร้าง PDF ไม่สำเร็จ: ${errorText}`);
    return;
  }

  const blob = await response.blob();
  const url = URL.createObjectURL(blob);
  window.open(url, "_blank", "noopener,noreferrer");

  localStorage.setItem(
    "bam-summary-draft",
    JSON.stringify({
      id: `draft-${Date.now()}`,
      createdAt: new Date().toISOString(),
      debtor,
      payload,
    }),
  );
}
```

## Verification script idea

```js
import { readFileSync } from "node:fs";
import { PdfReader } from "pdfreader";

// อย่างน้อยให้ตรวจ:
// 1. มี 3 หน้า
// 2. หน้าเป็น A4
// 3. มีข้อความ "ใบสรุปนำเสนอ"
// 4. ถ้ามี payload จริงแล้ว ไม่ควรมี dummy เช่น 999999-00 ใน PDF
```

## หมายเหตุสำคัญ

- โค้ด PowerShell COM ต้องรันบน Windows ที่ติดตั้ง Microsoft Excel
- ถ้าจะรันบน server Linux ให้ใช้ LibreOffice headless ได้ แต่ต้องทดสอบ EMF/form controls อย่างหนัก เพราะอาจ render ไม่เหมือน Excel
- ถ้าต้องใช้ ExcelJS/openpyxl ให้ใช้สำหรับเตรียมข้อมูลเท่านั้น หลีกเลี่ยงการ save workbook สุดท้าย เพราะ template นี้มี EMF และ form controls
- ถ้าจำนวนแถว table มากกว่าพื้นที่ในหน้า target ให้สร้างเอกสารแนบตาม sheet ย่อย หรือขยาย row พร้อมปรับ page break ห้ามปล่อยให้ทับ footer/signature
