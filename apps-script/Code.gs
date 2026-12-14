/**
 * MOD ตรวจโต๊ะ — Google Apps Script backend
 * รับข้อมูลจากหน้าเว็บ แล้วบันทึก/อัปเดตลงชีท "บันทึก MOD" (1 แถว = 1 การตรวจโต๊ะ)
 *
 * วิธีติดตั้ง (ทำครั้งเดียว):
 * 1. เปิด Google Sheet ที่จะใช้เก็บข้อมูล > ส่วนขยาย > Apps Script
 * 2. วางโค้ดนี้แทนของเดิม แล้วกด บันทึก
 * 3. เลือกฟังก์ชัน setup แล้วกด เรียกใช้ (อนุญาตสิทธิ์ครั้งแรก)
 * 4. ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > ประเภท: เว็บแอป
 *    ดำเนินการในฐานะ: ฉัน · ผู้มีสิทธิ์เข้าถึง: ทุกคน
 * 5. คัดลอกลิงก์ที่ลงท้าย /exec ไปใส่ใน config.js หรือหน้า ตั้งค่า ของแอป
 */

const SHEET = 'บันทึก MOD';
const SUMMARY = 'สรุปรายวัน';
const STD = { drink: 5, first: 10, last: 25 };
const ADMIN_PIN = '0000';           // รหัสเข้าหลังบ้าน AM
const CLOSE_SHEET = 'ปิดการขาย';
const CLOSE_COLS = [
  ['date', 'วันที่'], ['branch', 'สาขา'], ['mod', 'MOD'], ['closedAt', 'เวลาปิด'],
  ['total', 'โต๊ะที่ตรวจ'], ['done', 'ปิดโต๊ะแล้ว'], ['open', 'ยังรอ'], ['pass', 'ผ่าน'], ['fail', 'ไม่ผ่าน'],
  ['passPct', '% ผ่าน'], ['drinkPct', 'เครื่องดื่มผ่าน %'], ['firstPct', 'จานแรกผ่าน %'], ['lastPct', 'จานสุดท้ายผ่าน %'],
  ['drinkAvg', 'เฉลี่ยเครื่องดื่ม'], ['firstAvg', 'เฉลี่ยจานแรก'], ['lastAvg', 'เฉลี่ยจานสุดท้าย'],
  ['issues', 'ปัญหาที่พบ'], ['raw', 'raw (ห้ามแก้)']
];

const COLS = [
  ['id', 'รหัส'],
  ['date', 'วันที่'],
  ['branch', 'สาขา'],
  ['mod', 'MOD'],
  ['table', 'โต๊ะ'],
  ['orderTime', 'เวลาสั่ง (บิล)'],
  ['drinkTime', 'เครื่องดื่มมา'],
  ['drinkMin', 'เครื่องดื่ม (นาที)'],
  ['drinkResult', 'เครื่องดื่ม ≤5'],
  ['firstDish', 'จานแรก'],
  ['firstTime', 'จานแรกมา'],
  ['firstMin', 'จานแรก (นาที)'],
  ['firstResult', 'จานแรก ≤10'],
  ['completeText', 'อาหารครบ'],
  ['pendingText', 'ลูกค้ารอ'],
  ['checkTime', 'เวลาเช็กที่ยังไม่ครบ'],
  ['lastTime', 'จานสุดท้ายมา'],
  ['lastMin', 'จานสุดท้าย (นาที)'],
  ['lastResult', 'จานสุดท้าย ≤25'],
  ['overall', 'ผลรวม'],
  ['note', 'หมายเหตุ'],
  ['createdAt', 'สร้างเมื่อ'],
  ['updatedAt', 'แก้ไขล่าสุด'],
  ['raw', 'raw (ห้ามแก้)']
];

/** สร้างหัวตาราง รูปแบบ และชีทสรุป (รันครั้งเดียว หรือรันซ้ำได้) */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET, 0);
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map(c => c[1])])
    .setFontWeight('bold').setBackground('#2F4FC9').setFontColor('#FFFFFF').setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  sh.setFrozenColumns(5);
  sh.setRowHeight(1, 40);
  sh.getRange('A:Z').setNumberFormat('@'); // เก็บเป็นข้อความ กันเวลาเพี้ยน
  ['H', 'L', 'R'].forEach(c => sh.getRange(c + '2:' + c).setNumberFormat('0'));
  sh.hideColumns(1);
  sh.hideColumns(COLS.length);

  // สีผ่าน/ไม่ผ่าน
  const rng = sh.getRange(2, 1, sh.getMaxRows() - 1, COLS.length);
  const green = SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('ผ่าน').setBackground('#DDF2E4').setFontColor('#1E7A46').setRanges([rng]).build();
  const red = SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('ไม่ผ่าน').setBackground('#FBE1E1').setFontColor('#B42323').setRanges([rng]).build();
  const wait = SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('รอ').setBackground('#FCEFD2').setFontColor('#8A5A00').setRanges([rng]).build();
  sh.setConditionalFormatRules([green, red, wait]);

  // ชีทสรุปรายวัน × สาขา
  const sm = ss.getSheetByName(SUMMARY) || ss.insertSheet(SUMMARY);
  sm.clear();
  const q = "'" + SHEET + "'";
  const num = c => 'ARRAYFORMULA(IF(' + q + '!' + c + '2:' + c + '="",,VALUE(' + q + '!' + c + '2:' + c + ')))';
  sm.getRange('A1').setFormula(
    '=QUERY({' + q + '!B2:C, ' + num('H') + ', ' + num('L') + ', ' + num('R') + ', ' +
    'ARRAYFORMULA(IF(' + q + '!T2:T="ผ่าน",1,0)), ARRAYFORMULA(IF(' + q + '!T2:T="ไม่ผ่าน",1,0)), ARRAYFORMULA(IF(' + q + '!T2:T="รอ",1,0))},' +
    '"select Col1, Col2, count(Col1), sum(Col6), sum(Col7), sum(Col8), avg(Col3), avg(Col4), avg(Col5) where Col1 is not null group by Col1, Col2 order by Col1 desc, Col2 ' +
    'label Col1 \'วันที่\', Col2 \'สาขา\', count(Col1) \'โต๊ะที่ตรวจ\', sum(Col6) \'ผ่าน\', sum(Col7) \'ไม่ผ่าน\', sum(Col8) \'ยังรอ\', avg(Col3) \'เฉลี่ยเครื่องดื่ม (นาที)\', avg(Col4) \'เฉลี่ยจานแรก (นาที)\', avg(Col5) \'เฉลี่ยจานสุดท้าย (นาที)\' ' +
    'format avg(Col3) \'0.0\', avg(Col4) \'0.0\', avg(Col5) \'0.0\'", 0)'
  );
  sm.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#2F4FC9').setFontColor('#FFFFFF');
  sm.setFrozenRows(1);
  closeSheet_();
  return 'ok';
}

function getSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { setup(); sh = ss.getSheetByName(SHEET); }
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

const resultText_ = (min, lim) => (min === null || min === undefined || min === '') ? '' : (Number(min) <= lim ? 'ผ่าน' : 'ไม่ผ่าน');

function toRow_(r) {
  const v = Object.assign({}, r);
  v.drinkResult = v.noDrink ? 'ไม่ได้สั่ง' : resultText_(v.drinkMin, STD.drink);
  v.firstResult = resultText_(v.firstMin, STD.first);
  v.lastResult = resultText_(v.lastMin, STD.last);
  v.completeText = v.lastTime ? 'ครบ' : 'ยังไม่ครบ';
  v.pendingText = ((v.waited && v.waited.length) ? v.waited : (v.pending || [])).join(', ');
  v.raw = JSON.stringify(r);
  return COLS.map(([k]) => (v[k] === null || v[k] === undefined) ? '' : v[k]);
}

/** อ่าน record ทั้งหมดจากคอลัมน์ raw (JSON) — ชีทอาจแปลงวันที่เป็นชนิด Date จึงไม่อ่านจากคอลัมน์อื่น */
function readAll_(sheet, ncol) {
  const n = sheet.getLastRow() - 1;
  if (n < 1) return [];
  const raws = sheet.getRange(2, ncol, n, 1).getValues();
  const out = [];
  raws.forEach(v => { if (v[0]) { try { out.push(JSON.parse(v[0])); } catch (_) {} } });
  return out;
}

function closeSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CLOSE_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CLOSE_SHEET);
    sh.getRange(1, 1, 1, CLOSE_COLS.length).setValues([CLOSE_COLS.map(c => c[1])])
      .setFontWeight('bold').setBackground('#2F4FC9').setFontColor('#FFFFFF').setWrap(true);
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@');
    sh.hideColumns(CLOSE_COLS.length);
  }
  return sh;
}

/**
 * POST {action:'upsert', record}   เพิ่ม/อัปเดตการตรวจโต๊ะ (โต๊ะที่ปิดแล้วจะถูกล็อก แก้ไม่ได้)
 * POST {action:'closeDay', report} บันทึกสรุปปิดการขายของสาขา
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse(e.postData.contents);

    if (body.action === 'closeDay' && body.report) {
      const r = body.report;
      const sh = closeSheet_();
      const v = Object.assign({}, r, { raw: JSON.stringify(r) });
      const row = CLOSE_COLS.map(([k]) => (v[k] === null || v[k] === undefined) ? '' : v[k]);
      // ปิดซ้ำวันเดิม สาขาเดิม = อัปเดตแถวเดิม
      const all = readAll_(sh, CLOSE_COLS.length);
      const idx = all.findIndex(x => x.date === r.date && x.branch === r.branch);
      if (idx >= 0) sh.getRange(idx + 2, 1, 1, row.length).setValues([row]);
      else sh.appendRow(row);
      return json_({ ok: true });
    }

    if (body.action !== 'upsert' || !body.record || !body.record.id) return json_({ ok: false, error: 'bad request' });
    const r = body.record;
    const sh = getSheet_();
    const found = sh.getRange('A:A').createTextFinder(r.id).matchEntireCell(true).findNext();
    if (found) {
      // ล็อก: โต๊ะที่ปิดแล้ว (มีเวลาจานสุดท้าย) ห้ามแก้ไขทุกกรณี
      try {
        const prev = JSON.parse(sh.getRange(found.getRow(), COLS.length).getValue());
        if (prev && prev.lastTime) return json_({ ok: false, locked: true, record: prev });
      } catch (_) {}
      sh.getRange(found.getRow(), 1, 1, COLS.length).setValues([toRow_(r)]);
    } else {
      sh.appendRow(toRow_(r));
    }
    return json_({ ok: true, id: r.id, updated: !!found });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * GET ?action=list&branch=&date=          รายการของสาขาในวันนั้น
 * GET ?action=range&pin=&from=&to=        ข้อมูลทุกสาขาในช่วงวันที่ (หลังบ้าน AM ต้องใช้รหัส)
 */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'list') {
    const recs = readAll_(getSheet_(), COLS.length).filter(r => r.date === p.date && r.branch === p.branch);
    const close = readAll_(closeSheet_(), CLOSE_COLS.length).find(c => c.date === p.date && c.branch === p.branch) || null;
    return json_({ ok: true, records: recs, close: close });
  }
  if (p.action === 'range') {
    if (String(p.pin) !== ADMIN_PIN) return json_({ ok: false, error: 'pin' });
    const inRange = d => d >= p.from && d <= p.to;
    return json_({
      ok: true,
      records: readAll_(getSheet_(), COLS.length).filter(r => inRange(r.date)),
      closes: readAll_(closeSheet_(), CLOSE_COLS.length).filter(c => inRange(c.date))
    });
  }
  return json_({ ok: true, app: 'MOD ตรวจโต๊ะ' });
}
