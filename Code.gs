const THAI_MO = {
  "ม.ค.":"01","มกราคม":"01","ก.พ.":"02","กุมภาพันธ์":"02","มี.ค.":"03","มีนาคม":"03",
  "เม.ย.":"04","เมษายน":"04","พ.ค.":"05","พฤษภาคม":"05","มิ.ย.":"06","มิถุนายน":"06",
  "ก.ค.":"07","กรกฎาคม":"07","ส.ค.":"08","สิงหาคม":"08","ก.ย.":"09","กันยายน":"09",
  "ต.ค.":"10","ตุลาคม":"10","พ.ย.":"11","พฤศจิกายน":"11","ธ.ค.":"12","ธันวาคม":"12"
};

const BANK_STOP_RE = /^(ธนาคาร|กรุงไทย|กสิกรไทย|ไทยพาณิชย์|กรุงเทพ|กรุงศรี|ทีทีบี|ออมสิน|ธ\.ก\.ส\.|ธอส\.|เกียรตินาคิน|ซีไอเอ็มบี|ยูโอบี|ทิสโก้|แลนด์ แอนด์ เฮ้าส์|อิสลาม|พร้อมเพย์|ทรูมันนี่|krungthai|ktb|kbank|k\s*plus|scb|bbl|bay|ttb|gsb|baac|ghb|uob|cimb|kkp|tisco|promptpay|truemoney|biller\s*id|ref\s*\d|รหัส|เลขที่|จำนวนเงิน|ค่าธรรมเนียม|วันที่|บันทึกช่วยจำ|หมายเหตุ|หมายเลข)/i;

const MASKED_ACCT_RE = /(?:[xX\*]{2,}[\-\s]?[xX\*\d]{1,}|\d{3}\-\d\-\d{5}\-\d|xxx)/i;

function getStateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let st = ss.getSheetByName("APP_STATE");
  if (!st) st = ss.insertSheet("APP_STATE");
  return st;
}

function nowThaiTimestamp() {
  return Utilities.formatDate(new Date(), "Asia/Bangkok", "yyyy-MM-dd HH:mm:ss");
}

function formatToThaiTimeHHMM(rawVal) {
  if (!rawVal) return "";
  if (rawVal instanceof Date) {
    return Utilities.formatDate(rawVal, "Asia/Bangkok", "HH:mm");
  }
  const s = String(rawVal).trim();
  // กรณีเป็น ISO UTC เดิม เช่น 2026-12-01T11:03:58.229Z -> แปลงเป็นเวลาไทย (UTC+7)
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(s) && s.endsWith("Z")) {
    const d = new Date(s);
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, "Asia/Bangkok", "HH:mm");
  }
  // กรณีเป็นเวลาไทยอยู่แล้ว เช่น 2026-12-01 18:03:41 หรือ 18:03
  const m = s.match(/(\d{2}:\d{2})/);
  return m ? m[1] : "";
}

function isNoiseLine(line) {
  if (!line) return true;
  const s = line.trim();
  if (s.length < 2) return true;
  if (/^[\-\–\—\•\|\/\\><↓→vV\.\,\:\;]+$/.test(s)) return true;
  if (/^[0-9\-\s\.\,\:]+$/.test(s)) return true;
  if (MASKED_ACCT_RE.test(s)) return true;
  if (BANK_STOP_RE.test(s)) return true;
  if (/^(โอนเงินสำเร็จ|จ่ายบิลสำเร็จ|ชำระเงินสำเร็จ|เติมเงินสำเร็จ|จาก|ไปยัง|ไปที่|ถึง|to|from)$/i.test(s)) return true;
  return false;
}

function extractRecipientName(rawText) {
  const lines = String(rawText || "")
    .split(/\r?\n/)
    .map(l => l.replace(/\s+/g, " ").trim())
    .filter(Boolean);

  let recipient = "";

  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(/^(?:ไปยังบัญชี|ไปยังผู้ให้บริการ|ไปยังพร้อมเพย์|ไปยัง|ไปที่|ถึง|to)\s*[:\-]?\s*(.*)$/i);
    if (m) {
      const inlineVal = (m[1] || "").trim();
      if (inlineVal && !isNoiseLine(inlineVal)) {
        recipient = inlineVal;
        break;
      }
      const parts = [];
      for (let j = i + 1; j < Math.min(i + 4, lines.length); j++) {
        const nextLine = lines[j];
        if (BANK_STOP_RE.test(nextLine) || MASKED_ACCT_RE.test(nextLine)) break;
        if (!isNoiseLine(nextLine)) {
          parts.push(nextLine);
          if (parts.length >= 2) break;
        }
      }
      if (parts.length > 0) {
        recipient = parts.join(" ");
        break;
      }
    }
  }

  if (!recipient) {
    let firstMaskedIdx = -1;
    for (let i = 0; i < lines.length; i++) {
      if (MASKED_ACCT_RE.test(lines[i])) {
        firstMaskedIdx = i;
        break;
      }
    }
    if (firstMaskedIdx >= 0) {
      const parts = [];
      for (let j = firstMaskedIdx + 1; j < Math.min(firstMaskedIdx + 5, lines.length); j++) {
        const nextLine = lines[j];
        if (/^(จำนวนเงิน|ค่าธรรมเนียม|วันที่ทำรายการ|รหัสอ้างอิง|หมายเลขอ้างอิง)/i.test(nextLine)) break;
        if (parts.length > 0 && (BANK_STOP_RE.test(nextLine) || MASKED_ACCT_RE.test(nextLine))) break;
        if (!isNoiseLine(nextLine)) {
          parts.push(nextLine);
          if (parts.length >= 2) break;
        }
      }
      if (parts.length > 0) recipient = parts.join(" ");
    }
  }

  let memo = "";
  for (let i = 0; i < lines.length; i++) {
    const mm = lines[i].match(/^(?:บันทึกช่วยจำ|หมายเหตุ|memo)\s*[:\-]?\s*(.*)$/i);
    if (mm) {
      const val = (mm[1] || "").trim() || (lines[i + 1] && !isNoiseLine(lines[i + 1]) ? lines[i + 1] : "");
      if (val && val !== "-") {
        memo = val;
        break;
      }
    }
  }

  recipient = recipient
    .replace(/^(?:ไปยังบัญชี|ไปยังผู้ให้บริการ|ไปยังพร้อมเพย์|ไปยัง|ไปที่|ถึง)\s*[:\-]?\s*/i, "")
    .replace(/\s+/g, " ")
    .trim();

  if (recipient && memo && !recipient.includes(memo)) {
    return `${recipient} (${memo})`;
  }
  return recipient || memo || "";
}

// ดึงเวลาโอนจริงจากข้อความสลิป/เมล เช่น "18:03:41" หรือ "18:03 น."
function extractTxTime(text) {
  const s = String(text || "");
  const mFull = s.match(/(\d{1,2}):(\d{2}):(\d{2})/);
  if (mFull) {
    return `${("0" + mFull[1]).slice(-2)}:${mFull[2]}:${mFull[3]}`;
  }
  const mShort = s.match(/(?:[\-\s]|เวลา\s*)(\d{1,2}):(\d{2})(?:\s*น\.?)?/);
  if (mShort) {
    return `${("0" + mShort[1]).slice(-2)}:${mShort[2]}:00`;
  }
  return "";
}

// อ่านอีเมล Krungthai NEXT (ดึงวันที่ + เวลาโอนจริงเป๊ะๆ)
function parseKrungthaiEmail(bodyText) {
  const text = String(bodyText || "");

  const refMatch = text.match(/(?:หมายเลขอ้างอิง|รหัสอ้างอิง)\s*[:\-]?\s*([A-Za-z0-9]+)/);
  if (!refMatch) return null;
  const ref = refMatch[1].trim();

  const amtMatch = text.match(/จำนวนเงิน(?:ที่ชำระ|ที่โอน)?\s*[:\-]?\s*([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{1,2})?)\s*บาท/);
  const amount = amtMatch ? parseFloat(amtMatch[1].replace(/,/g, "")) : 0;
  if (!amount || amount <= 0) return null;

  let isoDate = "";
  const slashDate = text.match(/วันที่ทำรายการ\s*[:\-]?\s*(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (slashDate) {
    const dd = ("0" + slashDate[1]).slice(-2);
    const mm = ("0" + slashDate[2]).slice(-2);
    let yy = parseInt(slashDate[3], 10);
    if (yy > 2400) yy -= 543;
    isoDate = `${yy}-${mm}-${dd}`;
  } else {
    const dMatch = text.match(/(\d{1,2})\s*(ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.|มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม)\s*(\d{4})/);
    if (dMatch) {
      const dd = ("0" + dMatch[1]).slice(-2);
      const mm = THAI_MO[dMatch[2]] || "01";
      let yy = parseInt(dMatch[3], 10);
      if (yy > 2400) yy -= 543;
      isoDate = `${yy}-${mm}-${dd}`;
    }
  }

  const txTime = extractTxTime(text); // เช่น "18:03:41"
  const destMatch = text.match(/(?:ไปยังบัญชี|ไปยังผู้ให้บริการ|ไปยังพร้อมเพย์|ไปยังผู้รับ|ไปยัง)\s*[:\-]?\s*([^\r\n]+)/);
  const memoMatch = text.match(/(?:บันทึกช่วยจำ|หมายเหตุ)\s*[:\-]?\s*([^\r\n]+)/);

  let recipient = destMatch ? destMatch[1].trim() : "";
  const memo = memoMatch && memoMatch[1].trim() !== "-" ? memoMatch[1].trim() : "";

  if (recipient && memo && !recipient.includes(memo)) {
    recipient = `${recipient} (${memo})`;
  }

  const note = recipient || (text.includes("พร้อมเพย์") ? "โอนพร้อมเพย์ (KTB)" : "โอนออก (KTB)");
  return { ref, isoDate, txTime, amount, note };
}

// กดรันฟังก์ชันนี้ 1 ครั้ง เพื่อแก้เวลาคอลัมน์ E ของข้อมูลเก่าทั้งหมดใน Sheet ให้เป็นเวลาไทย (UTC+7)
function fixOldTimestampsToThaiTime() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const lastRow = sheet.getLastRow();
  if (lastRow <= 0) return { fixed: 0 };

  const range = sheet.getRange(1, 5, lastRow, 1);
  const vals = range.getValues();
  let fixed = 0;

  for (let i = 0; i < vals.length; i++) {
    const v = vals[i][0];
    if (!v) continue;
    if (v instanceof Date) {
      vals[i][0] = Utilities.formatDate(v, "Asia/Bangkok", "yyyy-MM-dd HH:mm:ss");
      fixed++;
    } else {
      const s = String(v).trim();
      if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(s) && s.endsWith("Z")) {
        const d = new Date(s);
        if (!isNaN(d.getTime())) {
          vals[i][0] = Utilities.formatDate(d, "Asia/Bangkok", "yyyy-MM-dd HH:mm:ss");
          fixed++;
        }
      }
    }
  }

  range.setNumberFormat("@");
  range.setValues(vals);
  return { status: "fixed_timestamps", fixed };
}

function syncFromGmail() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0];
  const lastRow = sheet.getLastRow();
  const existingRefs = new Set();

  if (lastRow > 0) {
    sheet.getRange(1, 1, lastRow, 1).getValues().flat().forEach(r => {
      if (r) existingRefs.add(String(r).trim());
    });
  }

  const threads = GmailApp.search('from:noreply@krungthai.com newer_than:2d in:anywhere', 0, 40);
  let addedCount = 0;

  threads.forEach(thread => {
    thread.getMessages().forEach(msg => {
      const subject = msg.getSubject() || "";
      if (!subject.includes("สำเร็จ")) return;

      const parsed = parseKrungthaiEmail(msg.getPlainBody());
      if (!parsed || !parsed.ref || existingRefs.has(parsed.ref)) return;

      const finalDate = parsed.isoDate || Utilities.formatDate(msg.getDate(), "Asia/Bangkok", "yyyy-MM-dd");
      const finalTimestamp = parsed.txTime
        ? `${finalDate} ${parsed.txTime}`
        : Utilities.formatDate(msg.getDate(), "Asia/Bangkok", "yyyy-MM-dd HH:mm:ss");

      sheet.appendRow([parsed.ref, finalDate, parsed.amount, parsed.note, finalTimestamp]);
      existingRefs.add(parsed.ref);
      addedCount++;
    });
  });

  return { status: "gmail_synced", added: addedCount };
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || "{}");

    if (body.action === "save_state" && body.state) {
      const st = getStateSheet();
      const raw = JSON.stringify(body.state);
      st.clearContents();
      const chunks = raw.match(/.{1,40000}/g) || ["{}"];
      chunks.forEach((c, idx) => st.getRange(idx + 1, 1).setValue(c));
      st.getRange(1, 2).setValue(nowThaiTimestamp());
      return jsonOut({ status: "state_saved" });
    }

    const rawText = String(body.text || "");
    const clean = rawText.replace(/\s+/g, " ").trim();
    const isKTB =
      clean.toLowerCase().includes("krungthai") ||
      clean.includes("กรุงไทย") ||
      clean.includes("โอนเงินสำเร็จ") ||
      clean.includes("จ่ายบิลสำเร็จ") ||
      clean.includes("ชำระเงินสำเร็จ") ||
      clean.includes("เติมเงินสำเร็จ");
    if (!isKTB) return jsonOut({ status: "ignored", reason: "not_ktb" });

    const amtMatch =
      clean.match(/จำนวนเงิน[^0-9]*([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{1,2})?)/) ||
      clean.match(/([0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2})\s*บาท/);
    const amount = amtMatch ? parseFloat(amtMatch[1].replace(/,/g, "")) : 0;
    if (!amount || amount <= 0) return jsonOut({ status: "ignored", reason: "no_amount" });

    const refMatch = clean.match(/(?:รหัสอ้างอิง|หมายเลขอ้างอิง|Ref\.?)\s*[:\-]?\s*([A-Za-z0-9]+)/i);
    const ref = refMatch ? refMatch[1] : ("NO_REF_" + Date.now());

    let isoDate = Utilities.formatDate(new Date(), "Asia/Bangkok", "yyyy-MM-dd");
    const dMatch = clean.match(/(\d{1,2})\s*(ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.|มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม)\s*(\d{4})/);
    if (dMatch) {
      const dd = ("0" + dMatch[1]).slice(-2);
      const mm = THAI_MO[dMatch[2]] || "01";
      let yy = parseInt(dMatch[3], 10);
      if (yy > 2400) yy -= 543;
      isoDate = `${yy}-${mm}-${dd}`;
    }

    const txTime = extractTxTime(rawText);
    const thaiTimestamp = txTime ? `${isoDate} ${txTime}` : nowThaiTimestamp();

    const recipient = extractRecipientName(rawText);
    const fallbackNote = clean.includes("พร้อมเพย์") ? "โอนพร้อมเพย์ (KTB)" : "โอนออก (KTB)";
    const note = recipient || fallbackNote;

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    const lastRow = sheet.getLastRow();
    if (lastRow > 0) {
      const refs = sheet.getRange(1, 1, lastRow, 1).getValues().flat();
      if (refs.includes(ref)) return jsonOut({ status: "duplicate", ref });
    }

    sheet.appendRow([ref, isoDate, amount, note, thaiTimestamp]);
    return jsonOut({ status: "ok", ref, amount, date: isoDate, time: formatToThaiTimeHHMM(thaiTimestamp), note });
  } catch (err) {
    return jsonOut({ status: "error", message: String(err) });
  }
}

function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0];
  const lastRow = sheet.getLastRow();
  let items = [];

  if (lastRow > 0) {
    const rows = sheet.getRange(1, 1, lastRow, 5).getValues();
    items = rows
      .filter(r => r[0] && Number(r[2]) > 0)
      .map(r => ({
        ref: String(r[0]),
        date: typeof r[1] === "string" ? r[1] : Utilities.formatDate(new Date(r[1]), "Asia/Bangkok", "yyyy-MM-dd"),
        amount: Number(r[2]),
        note: String(r[3] || "โอนออก (KTB)"),
        time: formatToThaiTimeHHMM(r[4])
      }));
  }

  let state = null;
  const st = ss.getSheetByName("APP_STATE");
  if (st && st.getLastRow() > 0) {
    try {
      const chunks = st.getRange(1, 1, st.getLastRow(), 1).getValues().flat().join("");
      if (chunks) state = JSON.parse(chunks);
    } catch (e) {}
  }

  return jsonOut({ items, state });
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
