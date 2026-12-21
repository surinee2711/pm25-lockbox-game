/**
 * Apps Script สำหรับรับผลจากเกม "ถอดรหัสป้องกันฝุ่น PM 2.5"
 * วิธีใช้: เปิด Google Sheet ที่ต้องการเก็บผล > ส่วนขยาย > Apps Script
 * วางโค้ดนี้ทั้งหมดแทนของเดิม > บันทึก > ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่
 * ประเภท: เว็บแอป | เรียกใช้ในฐานะ: ฉัน | ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน
 * แล้วคัดลอก URL ที่ลงท้ายด้วย /exec ไปใส่ในโหมดผู้วิจัยของเกม
 * ผลจะถูกเขียนลงแท็บชื่อ "ผลเกมถอดรหัส" (สร้างให้อัตโนมัติ)
 */
const SHEET_NAME = "ผลเกมถอดรหัส";
const HEADERS = [
  "received_at", "timestamp", "participant_code", "total_score", "total_time_sec",
  "ans_1", "ans_2", "ans_3", "ans_4",
  "mode",
  "timeout_1", "timeout_2", "timeout_3", "timeout_4",
  "time_1", "time_2", "time_3", "time_4",
  "branched_1", "branched_2", "branched_3", "branched_4",
  "exposure_pct"
];

function pick_(arr, i) {
  return Array.isArray(arr) && arr[i] !== undefined && arr[i] !== null ? arr[i] : "";
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
    const row = [new Date(), d.timestamp || "", d.participant_code || "", d.total_score ?? "", d.total_time_sec ?? ""];
    for (let i = 0; i < 4; i++) row.push(pick_(d.answers, i));
    row.push(d.mode || "");
    for (let i = 0; i < 4; i++) row.push(pick_(d.timeouts, i));
    for (let i = 0; i < 4; i++) row.push(pick_(d.scene_time_sec, i));
    for (let i = 0; i < 4; i++) row.push(pick_(d.branched, i));
    row.push(d.exposure_pct ?? "");
    sh.appendRow(row);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// เปิด URL /exec ในเบราว์เซอร์แล้วเห็นคำว่า ok แปลว่า deploy สำเร็จ
function doGet() {
  return ContentService.createTextOutput("ok");
}
