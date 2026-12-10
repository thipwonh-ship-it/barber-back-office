/** Office.gs — API ของแอป Dashboard (ทิพย์/ปิ๊ก) · a = {uid,name,role} จาก token เครื่อง · p = พารามิเตอร์ */
function officeApi(a, p) {
  const owner = a.role === 'owner';
  switch (p.api) {
    case 'init': return { ok: true, today: p.withToday ? todayData(p.date) : null, me: a, shops: shops().map(s => s.name), barbers: barbers(false).map(b => ({ name: b.name, shop: b.shop, daily: b.daily, min: b.min })), rules: shops().reduce((o, s) => (o[s.name] = { method: s.method, rate: s.rate }, o), {}), types: expenseTypes(), months: monthList(), closed: list('CLOSED_MONTHS'), paid: list('PAID_MONTHS') };
    case 'today': return todayData(p.date, p.lite);
    case 'alert_review': return alertReview(a, p);
    case 'alert_reopen': if (!owner) return deny(); return alertReopen(p);
    case 'month': return monthData(p.ym, a);
    case 'daily_get': return dailyGet(p.date, p.shop);
    case 'daily_save': { const pv = prodCheck(p); if (!pv.ok) return pv; let cv = null; if ('count' in p) { cv = countValidate(p, pv.items); if (!cv.ok) return cv; } // เงินสดนับได้: บังคับกรอก · ไม่ตรงต้องมีเหตุผล (ตรวจก่อนบันทึก ไม่ให้ค้างครึ่งทาง)
      const r = dailySave(a, p); if (r.ok && pv.items) { const pn = prodSave(a, ymd(parseYmd(p.date)), clean(p.shop, 20), pv.items); if (pn) r.msg += ' · ขายผลิตภัณฑ์ ' + pn + ' รายการ'; r.data = dailyGet(p.date, clean(p.shop, 20)); } if (r.ok && cv && cv.amount != null) { const c = countSave(a, p.date, clean(p.shop, 20), cv.amount, cv.diff, cv.diff ? clean(p.reason, 200) : ''); if (!c.ok) r.msg += ' · ' + c.msg; clearMemo(); r.data = dailyGet(p.date, clean(p.shop, 20)); if (cv.diff) r.msg += ' · เงินสด' + (cv.diff < 0 ? 'ขาด ' : 'เกิน ') + money(Math.abs(cv.diff)) + ' — ขึ้นในกล่อง "ต้องดู" ให้ owner รับทราบ'; } // ไม่ส่งไลน์หา owner (owner สั่ง 24 พ.ย. — เข้าไปดูเอง)
      return r; }
    case 'count_ack': if (!owner) return deny(); { const c = countRows().find(x => x.row === num(p.row)); if (!c) return { ok: false, msg: 'ไม่พบรายการ' }; countSheet().getRange(c.row, 9).setValue(a.name + ' ' + nowText()); clearMemo(); return { ok: true, msg: 'รับทราบแล้ว', data: dailyGet(c.d, c.shop) }; }
    case 'expense_add': return expenseAdd(a, p);
    case 'expense_list': return { ok: true, rows: byDateDesc(expenseRows(p.ym)).slice(0, 200) };
    case 'cash_list': return { ok: true, rows: byDateDesc(cashRows(p.ym)), balance: cashBalance(), confirmFrom: CASH_CONFIRM_FROM };
    case 'cash_recv': if (!owner) return deny(); return cashRecv(a, p);
    case 'cash_reset': return cashReset(a, p);
    case 'pond': return pondData();
    case 'pond_paid': return pondPaid(a, p);
    case 'pond_unpay': return pondUnpay(a, p);
    case 'slip_fix': { const s = ss().getSheetByName(SH_SLIP); const row = num(p.row); if (!s || row < 2) return { ok: false, msg: 'ไม่พบสลิป' }; s.getRange(row, 5).setValue(p.amount === '' ? '' : num(p.amount)); s.getRange(row, 10).setValue('แก้โดย ' + a.name + ' ' + nowText()); return { ok: true, msg: 'แก้ยอดสลิปแล้ว', data: dailyGet(p.date, p.shop) }; }
    case 'slip_payok': { const s = ss().getSheetByName(SH_SLIP); const row = num(p.row); if (!s || row < 2) return { ok: false, msg: 'ไม่พบสลิป' }; s.getRange(row, 13).setValue('ok (ตรวจโดย ' + a.name + ' ' + nowText() + ')'); clearMemo(); return { ok: true, msg: 'บันทึกแล้ว: ผู้รับถูกต้อง', data: dailyGet(p.date, p.shop) }; }
    case 'cash_ok': { const r = cashRows().find(x => x.row === num(p.row)); if (!r) return { ok: false, msg: 'ไม่พบรายการ' }; sh(SH_CASH).getRange(r.row, C_CHK).setValue('ok (ตรวจโดย ' + a.name + ' ' + nowText() + ')'); clearMemo(); return { ok: true, msg: 'บันทึกแล้ว: ตรวจใบฝากแล้ว' }; }
    case 'payroll': return payrollData(p.ym);
    case 'target_set': { if (!owner) return deny(); if (!(num(p.val) > 0)) return { ok: false, msg: 'ใส่จำนวนหัวเป็นตัวเลข' }; const ok = setTarget(p.ym, p.shop, p.val); return ok ? { ok: true, msg: 'ตั้งเป้า ' + p.shop + ' ' + p.ym + ' = ' + num(p.val) + ' หัว' } : { ok: false, msg: 'ไม่พบเดือน ' + p.ym + ' หรือร้าน ' + p.shop + ' ในแผ่น ตั้งค่า (A33:D57)' }; }
    case 'close_month': if (!owner) return deny(); return closeMonth(p.ym);
    case 'paid': if (!owner) return deny(); return confirmPaid(p.ym, p.slips || {});
    case 'barber_save': if (!owner) return deny(); return barberSave(p);
    // บัญชีผู้จัดการ: manager ลง (โทรขออนุญาต owner แล้ว) · owner ดู + ตั้งยอดยกมา
    case 'bank': return bankData();
    case 'bank_out': return bankOut(a, p);
    case 'bank_cancel': return bankCancel(a, p);
    case 'bank_check': return bankCheck(a, p);
    case 'bank_open': if (!owner) return deny(); return bankOpen(p);
    // วงเงินสำรอง: owner ตั้งวงเงิน / เติม / กรอกเงินเข้าบัญชีจริง / สลับ ให้↔เบิก
    case 'bank_float': if (!owner) return deny(); return bankFloat(p);
    case 'bank_topup': if (!owner) return deny(); return bankTopup(a, p);
    case 'bank_actual': if (!owner) return deny(); return bankActual(a, p);
    case 'bank_retype': if (!owner) return deny(); return bankRetype(p);
    // ร้านช่างปิ๊ก: manager บันทึกหัว/วัน · owner ดู
    case 'home': return homeData();
    case 'home_save': return homeSave(a, p);
    // ระบบคิว + ลาหยุด (Queue.gs) · อนุมัติลา = ผู้จัดการ (ปิ๊ก) เท่านั้น · Owner ดูอย่างเดียว
    case 'q_save': case 'q_status': case 'lv_save': case 'lv_cancel': case 'lv_approve': case 'mv_save': case 'mv_cancel': a = Object.assign({}, a, { name: owner ? 'ทิพย์' : 'ปิ๊ก' }); break;
    default: break;
  }
  switch (p.api) {
    case 'q_day': return Object.assign(qDay(p.date, p.shop || shops()[0].name), { leaves: leaveList(), moves: moveList(), canLeave: !owner });
    case 'q_check': return qCheck(p, p.id || '');
    case 'q_save': return qSave(a.name, p);
    case 'q_status': return qSetStatus(a.name, p.id, p.status);
    case 'q_cust': return qCust(p.phone);
    case 'lv_save': if (owner) return { ok: false, msg: 'ลาหยุดให้ปิ๊กเป็นคนลง/อนุมัติ' }; return leaveSave(a.name, p);
    case 'lv_cancel': if (owner) return { ok: false, msg: 'ลาหยุดให้ปิ๊กเป็นคนลง/อนุมัติ' }; return leaveCancel(a.name, p.id);
    case 'lv_approve': if (owner) return { ok: false, msg: 'อนุมัติลาได้เฉพาะผู้จัดการ (ปิ๊ก)' }; return leaveApprove(a.name, p.id, !!p.ok, p.why, !!p.force);
    case 'mv_save': if (owner) return { ok: false, msg: 'ย้ายร้านให้ปิ๊กเป็นคนจัด' }; return moveSave(a.name, p);
    case 'mv_cancel': if (owner) return { ok: false, msg: 'ย้ายร้านให้ปิ๊กเป็นคนจัด' }; return moveCancel(a.name, p.id);
    default: return { ok: false, msg: 'unknown api ' + p.api };
  }
}
/** เรียงตามวันที่ (ใหม่ → เก่า) ถ้าวันเดียวกันใช้ลำดับแถว */
function byDateDesc(a) { return a.sort((x, y) => x.d < y.d ? 1 : x.d > y.d ? -1 : (y.row || 0) - (x.row || 0)); }
function deny() { return { ok: false, msg: 'เฉพาะแอดมินเท่านั้น' }; }
function list(k) { return (prop(k) || '').split(',').filter(Boolean); }
function addList(k, v) { const l = list(k); if (!l.includes(v)) l.push(v); P().setProperty(k, l.join(',')); }
function monthList() { const out = []; const d = todayBkk(); for (let i = 0; i < 14; i++) { if (ym(d) < START_YM) break; out.push(ym(d)); d.setMonth(d.getMonth() - 1); } return out; }

/* ---------- อ่านแผ่น ---------- */
/** อ่านแผ่นตั้งแต่แถวแรกที่วันที่ ≥ START_DATE (ข้อมูลเก่าจาก Excel 1,343 แถวอยู่ด้านบน ไม่ต้องอ่าน) — อ่านคอลัมน์ A ก่อนเพื่อหาจุดเริ่ม ถูกกว่าอ่านทั้งแผ่น 16 คอลัมน์ ~10 เท่า */
function rowsOf(name, cols) { return memoRead('rows:' + name + ':' + cols, () => { const s = sh(name); const last = s.getLastRow(); if (last < 2) return [];
  const mc = Math.min(cols, s.getMaxColumns()); /* แผ่นที่ยังไม่มีคอลัมน์ใหม่ (เช่น ยอดรายวัน Q) — อ่านเท่าที่มี แล้วเติมช่องว่าง ไม่ให้ error */
  const fill = (rows, r0) => rows.map((r, k) => { while (r.length < cols) r.push(''); r.__row = r0 + k; return r; });
  // ทางเร็ว: จุดเริ่มที่จำไว้ (CacheService) → อ่านครั้งเดียวตั้งแต่ "แถวก่อนจุดเริ่ม" แล้วตรวจขอบจากข้อมูลชุดเดียวกัน (เดิมอ่าน 2 ครั้ง: ตรวจขอบ + อ่านข้อมูล) · ไม่ผ่าน = ใช้ทางเดิม
  try { const rc = +CacheService.getScriptCache().get('sr:' + name); if (rc >= 3 && rc <= last) { const v = s.getRange(rc - 1, 1, last - rc + 2, mc).getValues(); if (dateKey(v[1][0]) >= START_DATE && dateKey(v[0][0]) < START_DATE) return fill(v.slice(1), rc); } } catch (e) {}
  const r0 = startRow(s, name, last);
  return r0 > last ? [] : fill(s.getRange(r0, 1, last - r0 + 1, mc).getValues(), r0); }); }
/** แถวแรกที่วันที่ ≥ START_DATE — จำไว้ใน CacheService 6 ชม. แล้วตรวจแค่ 2 เซลล์ (แถวนั้น ≥ START และแถวก่อนหน้า < START) · ถ้าไม่ตรงค่อยสแกนคอลัมน์ A ใหม่ */
function startRow(s, name, last) {
  const key = 'sr:' + name; let c = null; try { c = CacheService.getScriptCache(); } catch (e) {}
  let r = c ? +c.get(key) : 0;
  if (r >= 2 && r <= last) { const v = s.getRange(Math.max(2, r - 1), 1, r === 2 ? 1 : 2, 1).getValues(); const cur = dateKey(v[v.length - 1][0]), prev = r === 2 ? '' : dateKey(v[0][0]); if (cur >= START_DATE && prev < START_DATE) return r; }
  const a = s.getRange(2, 1, last - 1, 1).getValues(); let i = 0; while (i < a.length && dateKey(a[i][0]) < START_DATE) i++; r = 2 + i; // แถวเก่าอยู่บนสุด
  if (c) try { c.put(key, String(r), 21600); } catch (e) {}
  return r;
}
function dailyRows(filter) { return memoRead('m:daily', () => rowsOf(SH_DAILY, D_NOCUT).map(r => ({ row: r.__row, d: dateKey(r[0]), shop: String(r[D_SHOP - 1]).trim(), name: String(r[D_NAME - 1]).trim(), heads: num(r[D_HEADS - 1]), sales: num(r[D_SALES - 1]), cash: num(r[D_CASH - 1]), transfer: num(r[D_TRANSFER - 1]), calc: num(r[D_CALC - 1]), over: r[D_OVER - 1] === '' ? '' : num(r[D_OVER - 1]), paid: num(r[D_PAID - 1]), note: String(r[D_NOTE - 1] || ''), by: String(r[D_BY - 1] || ''), tip: r[D_TIP - 1] === '' || r[D_TIP - 1] == null ? null : num(r[D_TIP - 1]), dye: num(r[D_DYE - 1]), chem: num(r[D_CHEM - 1]), nocut: num(r[D_NOCUT - 1]) }))).filter(x => x.d >= START_DATE && (!filter || filter(x))); }
/** ทิปโอน: ลูกค้าโอนรวมทิปมา ช่างหยิบเงินสดในลิ้นชักคืน — บันทึก 2 ทางแล้วเทียบกัน
 *  (1) ช่างกดเมนู หยิบเงินสด › ทิป → รายจ่าย ทิปช่าง จ่ายจากเงินสดร้าน (หักเงินสดลิ้นชัก) = tipTaken
 *  (2) ผู้จัดการกรอก ทิปโอน ตอนปิดวัน → ยอดรายวัน คอลัมน์ Q (หักออกจากยอดตัด: ยอดขาย = เงินสด + โอนตามสลิป − ทิป · คอลัมน์ โอน เก็บยอดหลังหักทิป)
 *  แถวเก่าที่ Q ว่าง ใช้ยอดที่ช่างกดแทน */
function tipTaken() { const m = {}; expenseRows().forEach(x => { if (x.type === 'ทิปช่าง') { const k = x.d + '|' + x.shop + '|' + x.name; m[k] = (m[k] || 0) + x.amt; } }); return m; }
/** ทิปค้างหยิบ ต่อช่าง/ร้าน (สะสม) — ช่างมาหยิบเงินทิป + กดเมนูวันถัดไปได้ จึงไม่เทียบวันต่อวัน
 *  due = ทิปโอนที่ผู้จัดการกรอกรวม (Q) − ที่ช่างกดหยิบรวม (นับตั้งแต่วันแรกที่มี Q) · overdue = ค้างเกิน 1 วัน (ของวันที่ ≤ วันนี้−2) · over = ช่างกดเกิน */
function tipDue() {
  const cut = ymd(new Date(todayBkk().getTime() - 86400000)); const m = {};
  dailyRows(r => r.tip != null).forEach(r => { const k = r.shop + '|' + r.name; const o = m[k] = m[k] || { shop: r.shop, name: r.name, first: r.d, owed: 0, must: 0, taken: 0 }; if (r.d < o.first) o.first = r.d; o.owed += r.tip; if (r.d < cut) o.must += r.tip; });
  expenseRows().forEach(x => { if (x.type !== 'ทิปช่าง') return; const o = m[x.shop + '|' + x.name]; if (o && x.d >= o.first) o.taken += x.amt; });
  Object.keys(m).forEach(k => { const o = m[k]; o.due = o.owed - o.taken; o.overdue = Math.max(0, o.must - o.taken); o.over = Math.max(0, o.taken - o.owed); });
  return m;
}
function tipOf(r, m) { return r.tip != null ? r.tip : (m[r.d + '|' + r.shop + '|' + r.name] || 0); }
function expenseRows(ymStr) { return memoRead('m:exp', () => rowsOf(SH_EXP, X_AT).map(r => ({ row: r.__row, d: dateKey(r[0]), shop: String(r[X_SHOP - 1]).trim(), type: String(r[X_TYPE - 1]).trim(), name: String(r[X_NAME - 1] || '').trim(), amt: num(r[X_AMT - 1]), detail: String(r[X_DETAIL - 1] || ''), by: String(r[X_BY - 1] || ''), link: String(r[X_LINK - 1] || ''), from: String(r[X_FROM - 1] || ''), at: tStr(r[X_AT - 1]) }))).filter(x => x.d >= START_DATE && (!ymStr || x.d.slice(0, 7) === ymStr)); }
function cashRows(ymStr) { return memoRead('m:cash', () => rowsOf(SH_CASH, C_KEY).map(r => ({ row: r.__row, d: dateKey(r[0]), shop: String(r[C_SHOP - 1]).trim(), method: String(r[C_METHOD - 1]), amt: num(r[C_AMT - 1]), who: String(r[C_WHO - 1] || ''), by: String(r[C_BY - 1] || ''), link: String(r[C_LINK - 1] || ''), at: tStr(r[C_AT - 1]), chk: String(r[C_CHK - 1] || ''), key: String(r[C_KEY - 1] || '') }))).filter(x => x.d >= START_DATE && (!ymStr || x.d.slice(0, 7) === ymStr)); }
function gpsDist(v) { const m = /\((\d+) ม\.\)/.exec(String(v || '')); return m ? +m[1] : (String(v || '').trim() ? null : ''); }
function timeRows(filter) { return memoRead('m:time', () => rowsOf(SH_TIME, T_GPSOUT).map(r => ({ d: dateKey(r[0]), name: String(r[T_NAME - 1]).trim(), shop: String(r[T_SHOP - 1]).trim(), shift: String(r[T_SHIFT - 1]), tin: tStr(r[T_IN - 1]), tout: tStr(r[T_OUT - 1]), late: num(r[T_LATE - 1]), distIn: gpsDist(r[T_GPSIN - 1]), distOut: gpsDist(r[T_GPSOUT - 1]), status: String(r[T_STATUS - 1] || ''), note: String(r[T_NOTE - 1] || '') }))).filter(x => x.d >= START_DATE && (!filter || filter(x))); }

/* ---------- เงินสดคงเหลือควรมี ต่อร้าน ---------- */
function cashBalance(upTo) {
  const out = {}; const S = shops();
  const d = dailyRows(), x = expenseRows(), c = cashRows();
  S.forEach(s => {
    const from = s.cashFrom || '0000-00-00'; const ge = r => r.shop === s.name && r.d >= from && (!upTo || r.d <= upTo);
    const inCash = d.filter(ge).reduce((a, r) => a + r.cash, 0) + prodRows(r => ge(r) && r.cash).reduce((a, r) => a + r.amt, 0); // + ขายผลิตภัณฑ์ที่รับเงินสด
    const outCash = x.filter(r => ge(r) && r.from === CASH_FROM).reduce((a, r) => a + r.amt, 0);
    const coll = c.filter(ge).reduce((a, r) => a + r.amt, 0);
    out[s.name] = { start: s.cash0, from: s.cashFrom, in: inCash, out: outCash, collected: coll, balance: s.cash0 + inCash - outCash - coll };
  });
  return out;
}

/* ---------- วันนี้ ---------- */
function todayData(dateStr, lite) {
  const day = dateStr && parseYmd(dateStr) ? dateStr : ymd(todayBkk()); const S = shops().map(s => s.name);
  const d = dailyRows(r => r.d === day), t = timeRows(r => r.d === day); const act = barbers(false);
  const byShop = S.map(s => ({ shop: s, heads: d.filter(r => r.shop === s).reduce((a, r) => a + r.heads, 0), sales: d.filter(r => r.shop === s).reduce((a, r) => a + r.sales, 0), wage: d.filter(r => r.shop === s).reduce((a, r) => a + r.paid, 0), staff: t.filter(r => r.shop === s).map(r => ({ name: r.name, tin: r.tin, tout: r.tout, late: r.late, status: r.status, distIn: r.distIn, distOut: r.distOut, shift: r.shift })) }));
  // ยังไม่กดเข้างาน = ช่างที่ "ควรมาวันนี้" เท่านั้น — ตัดวันหยุดประจำ (ตั้งค่า!K), ลาที่อนุมัติแล้ว, ช่างทดสอบ ออก
  const punched = t.map(r => r.name); let ex = {}, wd = wdOf(day), lvOk = []; try { ex = barberExtra(); lvOk = leaveRows(r => r.d === day && r.approved).map(r => r.name); } catch (e) {}
  const notYet = act.filter(b => !punched.includes(b.name) && !(ex[b.name] && (ex[b.name].test || ex[b.name].off.includes(wd))) && !lvOk.includes(b.name)).map(b => b.name);
  const offToday = act.filter(b => ex[b.name] && ex[b.name].off.includes(wd) && !punched.includes(b.name)).map(b => b.name);
  const ymStr = day.slice(0, 7); const tg = targets(ymStr); const md = dailyRows(r => r.d.slice(0, 7) === ymStr);
  const mtd = S.map(s => ({ shop: s, heads: md.filter(r => r.shop === s).reduce((a, r) => a + r.heads, 0), target: tg[s] || 0, sales: md.filter(r => r.shop === s).reduce((a, r) => a + r.sales, 0) }));
  const perBarber = d.map(r => ({ name: r.name, shop: r.shop, heads: r.heads, sales: r.sales, wage: r.paid })).sort((a, b) => S.indexOf(a.shop) - S.indexOf(b.shop) || (a.name < b.name ? -1 : 1));
  // lite = ดูย้อนหลังในหน้าแรก: ส่งเฉพาะส่วนที่ขึ้นกับวันที่ (ยอด/เข้างาน/เป้า) — กล่องต้องดู เงินสด โอนปอน บัญชี ไม่ขึ้นกับวันที่ หน้าเว็บใช้ของรอบล่าสุด (ไม่ต้องอ่านอีก 6-7 แผ่น)
  if (lite && day !== ymd(todayBkk())) return { ok: true, lite: true, date: day, byShop, notYet, offToday, mtd, perBarber };
  const ad = alertData(day);
  return { ok: true, date: day, byShop, notYet, offToday, mtd, alerts: ad.open, done: ad.done, rv: ad.rv, fw: ad.fw, live: ad.live, cash: cashBalance(), pond: pondData().today, recent: byDateDesc(expenseRows(ymStr)).slice(0, 8), lastCollect: byDateDesc(cashRows()).slice(0, 3), home: (() => { try { return homeData(); } catch (e) { return null; } })(), bank: (() => { try { const b = bankData(); return { balance: b.balance, open: b.open, from: b.from, last: b.days[0] || null, check: b.checks[0] || null, float: b.float, used: b.used, mism: b.mism, miss: b.miss, low: b.low, missM: b.tr ? b.tr.missM : [], diffM: b.tr ? b.tr.diffM : [] }; } catch (e) { return null; } })(), perBarber };
}

/** กล่องเตือนหน้าแรก — รวมสิ่งที่ค้าง/ผิดปกติ (ไม่รวมโอนปอน/บัญชี ซึ่งหน้าเว็บเติมเองจาก pond/bank) */
function alertList(day) {
  const out = []; const today = ymd(todayBkk()); const S = shops().map(s => s.name);
  // 1) เมื่อวานยังไม่กรอกยอด (นับตั้งแต่วันเริ่มระบบ) — ร้านที่มีคนลงเวลาแต่ไม่มีแถวยอด
  const y = ymd(new Date(todayBkk().getTime() - 86400000));
  if (y >= START_DATE) { const d = dailyRows(r => r.d === y), t = timeRows(r => r.d === y && !!r.tin); const miss = S.filter(s => t.some(r => r.shop === s) && !d.some(r => r.shop === s)); if (miss.length) out.push({ t: '✏️ ยังไม่กรอกยอด ' + y.slice(5) + ': ' + miss.join(', '), go: 'daily', b: 'กรอก' }); }
  // 2) ลารออนุมัติ
  try { const w = leaveRows(r => r.d >= today && !r.approved); const names = []; w.forEach(r => { if (!names.includes(r.name)) names.push(r.name); }); if (names.length) out.push({ t: '⏳ ลารออนุมัติ: ' + names.join(', '), go: 'lv', b: 'ดู' }); } catch (e) {}
  // 3) โอนที่กรอกไว้ไม่ตรงสลิป + ทิปโอนไม่ตรงกับที่ช่างกดหยิบ (7 วันล่าสุด)
  try { const from = ymd(new Date(todayBkk().getTime() - 7 * 86400000)); const tk = tipTaken(); const all = dailyRows(r => r.d >= from && r.d < today); const sl = slipRows(x => x.d >= from && slipCounted(x) && x.amount != null);
    const pt = {}; prodRows(x => x.d >= from && !x.cash).forEach(x => { const k = x.d + '|' + x.shop + '|' + x.name; pt[k] = (pt[k] || 0) + x.amt; }); const ptOf = r => pt[r.d + '|' + r.shop + '|' + r.name] || 0;
    const bad = all.filter(r => r.transfer > 0 || tipOf(r, tk) > 0 || ptOf(r) > 0).filter(r => { const s = sl.filter(x => x.d === r.d && x.shop === r.shop && x.name === r.name).reduce((a, x) => a + num(x.amount), 0); return s !== r.transfer + tipOf(r, tk) + ptOf(r); });
    // 1 รายการต่อ ช่าง/วัน — มี k (key) + sig (ค่าที่ไม่ตรง) ให้ผู้จัดการคอมเมนต์ "ตรวจแล้ว" ได้ · sig เปลี่ยน = ขึ้นใหม่
    bad.forEach(r => { const s = sl.filter(x => x.d === r.d && x.shop === r.shop && x.name === r.name).reduce((a, x) => a + num(x.amount), 0), e = r.transfer + tipOf(r, tk) + ptOf(r); out.push({ t: '🧾 สลิปไม่ตรงยอดโอน ' + r.name + ' ' + r.d.slice(5) + ' ' + r.shop + ' (สลิป ' + money(s) + ' / กรอก ' + money(e) + ')', go: 'daily', b: 'ดู', d: r.d, shop: r.shop, k: 'slip|' + r.d + '|' + r.shop + '|' + r.name, sig: s + '/' + e, amt: Math.abs(s - e) }); });
    const wp = slipRows(x => x.d >= from && slipCounted(x) && slipBadPay(x));
    wp.forEach(x => out.push({ t: '🏦 สลิปโอนผิดบัญชี ' + x.name + ' ' + x.d.slice(5) + ' ' + x.shop + ' · ' + (x.amount == null ? '?' : money(x.amount)), go: 'pond', b: 'ดู', k: 'pay|' + x.d + '|' + x.shop + '|' + x.name + '|' + (x.amount == null ? '?' : x.amount), amt: num(x.amount) }));
const tdm = tipDue(); const td = Object.keys(tdm).map(k => tdm[k]); const late = td.filter(o => o.overdue > 0), over = td.filter(o => o.over > 0);
    late.forEach(o => out.push({ t: '💵 ทิปค้างหยิบเกิน 1 วัน: ' + o.name + ' ' + money(o.overdue) + ' (' + o.shop + ') — ให้ช่างหยิบ + กดเมนูทิป', go: 'daily', b: 'ดู', k: 'tiplate|' + o.shop + '|' + o.name, sig: o.overdue, amt: o.overdue }));
    over.forEach(o => out.push({ t: '💵 ช่างกดหยิบทิปเกินที่กรอก: ' + o.name + ' ' + money(o.over) + ' (' + o.shop + ')', go: 'daily', b: 'ดู', k: 'tipover|' + o.shop + '|' + o.name, sig: o.over, amt: o.over })); } catch (e) {}
  // 3.2) ค่าคอมขายผลิตภัณฑ์: ช่างกดหยิบเกินจำนวนชิ้นที่ผู้จัดการกรอก / ค้างหยิบเกิน 1 วัน
  try { const pd = prodDue(); const ks = Object.keys(pd); const over = ks.filter(k => pd[k].overOld > 0), late = ks.filter(k => pd[k].overdue > 0 && !pd[k].over);
    over.forEach(k => out.push({ t: '🧴 ช่างกดหยิบค่าขายผลิตภัณฑ์เกินรายการขาย: ' + k.split('|')[1] + ' (' + k.split('|')[0] + ') ' + money(pd[k].overOld) + ' — ตรวจสมุด/กรอกรายการขาย แล้วแจ้งช่าง', go: 'daily', b: 'ดู', k: 'prodover|' + k, sig: pd[k].overOld, amt: pd[k].overOld }));
    late.forEach(k => out.push({ t: '🧴 ค่าคอมขายผลิตภัณฑ์ค้างหยิบเกิน 1 วัน: ' + k.split('|')[1] + ' (' + k.split('|')[0] + ') ' + money(pd[k].overdue), go: 'daily', b: 'ดู', k: 'prodlate|' + k, sig: pd[k].overdue, amt: pd[k].overdue })); } catch (e) {}
  // 3.4) ใบฝากเงินสดที่ระบบตรวจแล้วไม่ผ่าน (ยอดบนใบไม่ตรง / ไม่ใช่บัญชีร้าน / อ่านรูปไม่ได้)
  try { const f14 = ymd(new Date(todayBkk().getTime() - 14 * 86400000)); const bad = cashRows().filter(x => x.d >= f14 && /ธนาคาร|โอน/.test(x.method) && /^⚠/.test(x.chk)); bad.forEach(x => out.push({ t: '🏧 ใบฝากเงินสดต้องตรวจ ' + x.shop + ' ' + x.d.slice(5) + ' ' + money(x.amt) + ' — ' + x.chk.slice(2), go: 'pond', b: 'ดู', k: 'dep|' + x.d + '|' + x.shop + '|' + x.amt, amt: x.amt })); } catch (e) {}
  // 3.3) เงินสดนับได้ (จากสมุด) ไม่ตรงกับที่ระบบควรมี — เตือนเฉพาะวันที่ "เริ่ม" ไม่ตรง · ไม่เตือนวันที่อยู่ก่อนวันตั้งต้นเงินสดของร้าน (c.on) เพราะเทียบกับยอดตั้งต้นใหม่ไม่ได้ · และเมื่อวานยังไม่กรอกยอดนับ
  try { const cr = countRows(); if (cr.length) { const first = cr.reduce((m, x) => x.d < m ? x.d : m, cr[0].d); const f7 = ymd(new Date(todayBkk().getTime() - 7 * 86400000));
      S.forEach(s => { for (let i = 7; i >= 0; i--) { const dd = ymd(new Date(todayBkk().getTime() - i * 86400000)); if (dd < first || dd < f7) continue; const c = countInfo(dd, s); if (c.on && c.amount != null && c.newDiff && !c.ack) out.push({ t: '💵 เงินสดลิ้นชัก' + s + ' ' + dd.slice(5) + ' ' + (c.newDiff < 0 ? 'ขาด ' : 'เกิน ') + money(Math.abs(c.newDiff)) + ' (นับได้ ' + money(c.amount) + ' / ควรมี ' + money(c.exp) + ')' + (c.reason ? ' — ' + c.reason : ''), go: 'daily', b: 'ดู', d: dd, shop: s, k: 'cash|' + s + '|' + dd, sig: c.newDiff, amt: Math.abs(c.newDiff) }); } });
      if (y >= first) { const dy = dailyRows(r => r.d === y); const miss = S.filter(s => dy.some(r => r.shop === s) && countInfo(y, s).amount == null); if (miss.length) out.push({ t: '✏️ ยังไม่กรอกเงินสดนับได้ ' + y.slice(5) + ': ' + miss.join(', '), go: 'daily', b: 'กรอก', d: y, shop: miss[0] }); } } } catch (e) {}
  // 3.35) เงินสดที่มีคนมาเก็บ — รอ owner ยืนยันว่าได้รับ (เฉพาะ owner เห็น) · ที่ได้รับไม่ตรง เห็นทั้งคู่
  try { const cc = cashRows().filter(x => x.d >= CASH_CONFIRM_FROM && !/ธนาคาร|โอน/.test(x.method));
    cc.filter(x => !x.chk).forEach(x => out.push({ t: '🧾 ' + (x.who || 'มีคน') + 'เก็บเงินสด ' + x.shop + ' ' + money(x.amt) + ' (' + x.d.slice(5) + ') — รอ owner ยืนยัน', go: 'pond', b: 'ยืนยัน', own: true }));
    cc.filter(x => /^⚠/.test(x.chk)).slice(-3).forEach(x => out.push({ t: '🧾 เงินสดที่เก็บ ' + x.shop + ' ' + x.d.slice(5) + ' ไม่ตรง: ' + x.chk.slice(2), go: 'pond', b: 'ดู', k: 'coll|' + x.d + '|' + x.shop + '|' + x.amt, amt: x.amt })); } catch (e) {}
  // 3.5) เงินสดลิ้นชักเกินกำหนด (CASH_MAX) → ให้ช่างนำฝากธนาคาร แล้วลงเมนู เก็บเงินสด › โอนเข้าธนาคาร · เห็นทั้ง owner และ manager
  try { const cb = cashBalance(); Object.keys(CASH_MAX).forEach(s => { const b = cb[s] ? num(cb[s].balance) : 0; if (b > CASH_MAX[s]) out.push({ t: '💵 เงินสดลิ้นชัก' + s + ' ' + money(b) + ' (เกิน ' + money(CASH_MAX[s]) + ') — ให้ช่างนำฝากธนาคาร + ลงเมนู เก็บเงินสด', go: 'pond', b: 'ดู' }); }); } catch (e) {}
  // 4) ช่างลืมกดเลิกงาน (เมื่อวาน)
  const noOut = timeRows(r => r.d === y && !!r.tin && !r.tout).map(r => r.name); if (noOut.length) out.push({ t: '🕗 ไม่ได้กดเลิกงาน ' + y.slice(5) + ': ' + noOut.join(', ') });
  return out;
}
/* ---------- ต้องดู › ตรวจแล้ว (owner สั่ง 9 ธ.ค. 69) ----------
 * รายการ "ยอดไม่ตรง" ใน ต้องดู มี k + sig · ผู้จัดการ/owner กด "ตรวจแล้ว" + คอมเมนต์ → แผ่น "ตรวจแล้ว" (1 แถวต่อ k) → รายการย้ายไปกล่อง ตรวจแล้ว
 * สถานะ 2 แบบ (owner 10 ธ.ค.): ok = "ตัวเลขถูกแล้ว มีคำอธิบาย" → ย้ายไปกล่อง ตรวจแล้ว · follow = "กำลังตาม ยังไม่จบ" → ยังอยู่ใน ต้องดู พร้อมป้าย + คอมเมนต์
 * sig (ค่าที่ไม่ตรง) เปลี่ยนจากตอนตรวจ → รายการ ok กลับมาขึ้น ต้องดู ใหม่ · เหตุผลที่ผู้จัดการใส่ตอนกรอกเงินสดนับได้ ไม่ปิดรายการ (ต้องกด ตรวจแล้ว เอง)
 * live = k→sig ของทุกรายการยอดไม่ตรงที่ระบบยังตรวจเจอ (หน้าเว็บใช้บอกว่า รายการใน ตรวจแล้ว "ยังไม่ตรง" หรือ "ตรงแล้ว") */
const SH_REVIEW = 'ตรวจแล้ว', RV_HEAD = ['key', 'sig', 'รายการ', 'คอมเมนต์', 'ผู้ตรวจ', 'เวลา', 'วันที่ตรวจ', 'สถานะ', 'ยอดต่าง'];
function reviewRows() { return memoRead('review', () => { const s = ss().getSheetByName(SH_REVIEW); if (!s || s.getLastRow() < 2) return []; return s.getRange(2, 1, s.getLastRow() - 1, Math.min(9, s.getMaxColumns())).getValues(); }).map((r, i) => ({ row: i + 2, k: String(r[0]).trim(), sig: String(r[1]), t: String(r[2]), c: String(r[3]), by: String(r[4]), at: String(r[5]), d: dateKey(r[6]), mode: String(r[7] || 'ok').trim() === 'follow' ? 'follow' : 'ok', amt: num(r[8]) })).filter(x => x.k); }
function alertData(day) {
  const all = alertList(day); let rows = []; try { rows = reviewRows(); } catch (e) {} const by = {}; rows.forEach(x => by[x.k] = x);
  const f30 = ymd(new Date(todayBkk().getTime() - 30 * 86400000)); const sg = a => String(a.sig == null ? '' : a.sig); const live = {};
  const open = []; all.forEach(a => { if (!a.k) { open.push(a); return; } live[a.k] = sg(a); const r = by[a.k]; if (r && r.mode === 'ok' && r.sig === sg(a)) return; if (r && r.mode === 'follow') a.fw = { c: r.c, by: r.by, at: r.at }; open.push(a); });
  const done = rows.filter(x => x.mode === 'ok' && x.d >= f30).map(x => ({ k: x.k, sig: x.sig, t: x.t, c: x.c, by: x.by, at: x.at, d: x.d, amt: x.amt })).sort((a, b) => a.d < b.d ? 1 : a.d > b.d ? -1 : 0);
  const rv = {}; rows.forEach(x => { if (x.mode === 'ok') rv[x.k] = x.sig; }); const fw = {}; rows.forEach(x => { if (x.mode === 'follow') fw[x.k] = { c: x.c, by: x.by, at: x.at }; });
  return { open, done, rv, fw, live };
}
function alertReview(a, p) {
  const k = clean(p.k, 120), c = clean(p.comment, 300); if (!k) return { ok: false, msg: 'ไม่พบรายการ' }; const mode = p.mode === 'ok' ? 'ok' : p.mode === 'follow' ? 'follow' : ''; if (!mode) return { ok: false, msg: 'เลือกก่อนว่า ตัวเลขถูกแล้ว หรือ กำลังตาม' }; if (c.length < 3) return { ok: false, msg: 'ใส่คอมเมนต์ว่าตรวจแล้วพบอะไร' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { let s = ss().getSheetByName(SH_REVIEW); if (!s) { s = ss().insertSheet(SH_REVIEW); s.getRange(1, 1, 1, 9).setValues([RV_HEAD]).setFontWeight('bold'); s.setFrozenRows(1); s.getRange('A:F').setNumberFormat('@'); s.getRange('G:G').setNumberFormat('yyyy-mm-dd'); s.getRange('H:H').setNumberFormat('@'); }
    ensureCols(s, 9, { 8: 'สถานะ', 9: 'ยอดต่าง' });
    clearMemo(); const ex = reviewRows().find(x => x.k === k); const row = ex ? ex.row : s.getLastRow() + 1;
    s.getRange(row, 1, 1, 9).setValues([[k, String(p.sig == null ? '' : p.sig).slice(0, 60), clean(p.t, 300), c, a.name, nowText(), todayBkk(), mode, Math.abs(num(p.amt))]]); clearMemo();
  } finally { lock.releaseLock(); }
  return { ok: true, msg: mode === 'ok' ? 'ย้ายไป "ตรวจแล้ว" แล้ว' : 'บันทึกว่ากำลังตามแล้ว' };
}
function alertReopen(p) { clearMemo(); const ex = reviewRows().find(x => x.k === clean(p.k, 120)); if (!ex) return { ok: false, msg: 'ไม่พบรายการ' }; ss().getSheetByName(SH_REVIEW).deleteRow(ex.row); clearMemo(); return { ok: true, msg: 'เปิดรายการใหม่แล้ว' }; }

/** ตั้งต้นเงินสดใหม่: นับเงินจริง ณ สิ้นวัน D → ตั้งค่า!K = ยอดนับได้, L = D+1 (เริ่มนับใหม่วันถัดไป) · บันทึกประวัติไว้ในแผ่น เงินสด (วิธี "นับเงิน") */
function cashReset(a, p) {
  const shop = clean(p.shop, 20); const i = shops().findIndex(s => s.name === shop); if (i < 0) return { ok: false, msg: 'ไม่พบร้าน' };
  const amt = num(p.amount); if (!(amt >= 0) || p.amount === '') return { ok: false, msg: 'ใส่ยอดเงินสดที่นับได้' };
  const d = parseYmd(p.date) ? p.date : ymd(todayBkk()); if (d > ymd(todayBkk())) return { ok: false, msg: 'วันที่ต้องไม่เกินวันนี้' };
  const next = new Date(parseYmd(d).getTime() + 86400000);
  const s = sh(SH_SET); s.getRange(S_ROW0 + i, 11).setValue(amt); s.getRange(S_ROW0 + i, 12).setValue(next).setNumberFormat('yyyy-mm-dd');
  const before = cashBalance(d)[shop]; // ยอดที่ระบบคิดได้ก่อนตั้งต้นใหม่ (ไว้เทียบ)
  const c = sh(SH_CASH), row = c.getLastRow() + 1; c.getRange(row, 1, 1, 7).setValues([[parseYmd(d), shop, 'นับเงิน', 0, 'ตั้งต้นใหม่ ' + money(amt) + ' (ระบบคิด ' + money(before ? before.balance : 0) + ')', a.name, '']]); c.getRange(row, 1).setNumberFormat('yyyy-mm-dd'); // จำนวน 0 = ไม่กระทบยอดเก็บ · ไม่แตะคอลัมน์ H (สูตร)
  clearMemo();
  const diff = before ? amt - before.balance : 0;
  return { ok: true, msg: 'ตั้งต้น ' + shop + ' = ' + money(amt) + ' บาท เริ่มนับใหม่ ' + ymd(next) + (diff ? ' · ต่างจากที่ระบบคิด ' + (diff > 0 ? '+' : '') + money(diff) : ' · ตรงกับระบบ ✓') };
}

/* ---------- รายเดือน ---------- */
function monthData(ymStr, who) {
  ymStr = /^\d{4}-\d{2}$/.test(ymStr || '') ? ymStr : ym(todayBkk()); const S = shops().map(s => s.name);
  const d = dailyRows(r => r.d.slice(0, 7) === ymStr), x = expenseRows(ymStr), t = timeRows(r => r.d.slice(0, 7) === ymStr);
  const days = {}; d.forEach(r => { const k = r.d; days[k] = days[k] || { d: k }; days[k][r.shop] = days[k][r.shop] || { heads: 0, sales: 0 }; days[k][r.shop].heads += r.heads; days[k][r.shop].sales += r.sales; });
  const perBarber = {}; d.forEach(r => { const o = perBarber[r.name] = perBarber[r.name] || { name: r.name, days: 0, heads: 0, sales: 0, wage: 0, late: 0, lateMin: 0 }; o.days++; o.heads += r.heads; o.sales += r.sales; o.wage += r.paid; });
  t.forEach(r => { if (r.late > 0 && perBarber[r.name]) { perBarber[r.name].late++; perBarber[r.name].lateMin += r.late; } });
  const paidSet = {}; dailyPayRows().forEach(x => paidSet[x.name + '|' + x.forDate] = x.paidOn);
  const dailyNames = barbers(true).filter(b => b.daily).map(b => b.name);
  const perDay = d.slice().sort((a, b) => a.d < b.d ? 1 : a.d > b.d ? -1 : a.name < b.name ? -1 : 1).map(r => ({ d: r.d, name: r.name, shop: r.shop, heads: r.heads, sales: r.sales, wage: r.paid, daily: dailyNames.includes(r.name), paidOn: paidSet[r.name + '|' + r.d] || '' }));
  const tg = targets(ymStr);
  const byShop = S.map(s => { const rows = d.filter(r => r.shop === s); const ex = x.filter(r => r.shop === s && r.type !== 'เบิกช่าง' && r.type !== 'ทิปช่าง'); /* ทิปช่าง = ทิปที่ลูกค้าโอนรวมมา ช่างหยิบเงินสดคืน — ไม่ใช่รายจ่ายร้าน (แผ่น กำไรขาดทุน ก็ไม่นับ) */ const byType = {}; ex.forEach(r => byType[r.type] = (byType[r.type] || 0) + r.amt); const sales = rows.reduce((a, r) => a + r.sales, 0), wage = rows.reduce((a, r) => a + r.paid, 0), exp = ex.reduce((a, r) => a + r.amt, 0), prod = prodRows(r => r.shop === s && r.d.slice(0, 7) === ymStr).reduce((a, r) => a + r.amt, 0); return { shop: s, heads: rows.reduce((a, r) => a + r.heads, 0), target: tg[s] || 0, sales, prod, wage, expenses: byType, expTotal: exp, profit: sales + prod - wage - exp }; });
  const customers = who && who.role === 'owner' ? customerSummary(ymStr) : null;
  return { ok: true, ym: ymStr, days: Object.values(days).sort((a, b) => a.d < b.d ? 1 : -1), barbers: Object.values(perBarber), perDay, byShop, total: { prod: byShop.reduce((a, s) => a + s.prod, 0), sales: byShop.reduce((a, s) => a + s.sales, 0), wage: byShop.reduce((a, s) => a + s.wage, 0), exp: byShop.reduce((a, s) => a + s.expTotal, 0), profit: byShop.reduce((a, s) => a + s.profit, 0) }, closed: list('CLOSED_MONTHS').includes(ymStr), paid: list('PAID_MONTHS').includes(ymStr) , customers };
}

/** สรุปลูกค้ารายเดือนจากข้อความสรุปร้าน (เฉพาะ owner) — ใหม่/ประจำ + ที่มาลูกค้าใหม่ */
function customerSummary(ymStr) {
  const out = {};
  noteRows(x => x.d.slice(0, 7) === ymStr && x.customers != null).forEach(x => {
    const o = out[x.shop] = out[x.shop] || { shop: x.shop, days: 0, total: 0, newC: 0, regC: 0, noDetail: 0, sources: {} };
    o.days++; o.total += x.customers;
    if (x.newC == null) { o.noDetail += x.customers; return; }
    o.newC += x.newC; o.regC += x.regC;
    String(x.sources || '').split(',').map(s => s.replace(/เห็นจาก|มาจาก|รู้จักจาก|ผ่าน/g, ' ').replace(/\s+/g, ' ').trim()).filter(Boolean).forEach(s => { const k = s.toLowerCase(); o.sources[k] = (o.sources[k] || 0) + 1; });
  });
  return Object.values(out).map(o => Object.assign(o, { sources: Object.keys(o.sources).map(k => ({ src: k, n: o.sources[k] })).sort((a, b) => b.n - a.n) }));
}

/* ---------- กรอกยอดรายวัน (ปิ๊ก) ---------- */
function dailyGet(dateStr, shop) {
  const day = parseYmd(dateStr) ? dateStr : ymd(todayBkk()); const ex = dailyRows(r => r.d === day && r.shop === shop);
  // แสดงเฉพาะช่างที่ลงเวลาเข้างานร้านนี้วันนั้น + คนที่มียอดกรอกไว้แล้ว · ช่างคนอื่น (ลืมลงเวลา) เพิ่มเองได้จาก others
  const punched = timeRows(r => r.d === day && r.shop === shop && !!r.tin).map(r => r.name); // ไม่นับแถว ลา
  const names = []; punched.concat(ex.map(r => r.name)).forEach(n => { if (!names.includes(n)) names.push(n); });
  const others = barbers(false).map(b => b.name).filter(n => !names.includes(n)); const tdue = tipDue();
  const rows = names.map(n => { const r = ex.find(e => e.name === n); const b = barberByName(n); return { name: n, main: b && b.shop === shop, punched: punched.includes(n), heads: r ? r.heads : '', sales: r ? r.sales : '', cash: r ? r.cash : '', transfer: r ? r.transfer : '', tip: r ? r.tip : null, dye: r ? r.dye : 0, chem: r ? r.chem : 0, nocut: r ? r.nocut : 0, due: (tdue[shop + '|' + n] || {}).due || 0, overdue: (tdue[shop + '|' + n] || {}).overdue || 0, calc: r ? r.calc : '', over: r ? r.over : '', paid: r ? r.paid : '', note: r ? r.note : '', exists: !!r }; });
  rows.sort((a, b) => (b.main - a.main) || (b.punched - a.punched));
  const sl = slipRows(x => x.d === day && x.shop === shop && slipCounted(x)), bk = slipRows(x => x.d === day && x.shop === shop && x.note === 'สมุด'), tips = expenseRows().filter(x => x.d === day && x.shop === shop && x.type === 'ทิปช่าง');
  rows.forEach(r => { const m = sl.filter(x => x.name === r.name); r.slips = m.map(x => ({ row: x.row, amount: x.amount, read: x.read, link: x.link, at: x.at, note: x.note, badPay: slipBadPay(x) })); r.tips = tips.filter(x => x.name === r.name).reduce((a, x) => a + x.amt, 0); });
  return { ok: true, date: day, shop, rows, others, books: bk.map(x => ({ link: x.link, at: x.at, name: x.name })), shopNote: noteRows(x => x.d === day && x.shop === shop)[0] || null, cashAt: (cashBalance(day)[shop] || {}).balance, cash: cashBalance()[shop] || null, count: countInfo(day, shop), products: prodGet(day, shop) };
}
function dailySave(a, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const day = parseYmd(p.date); if (!day) return { ok: false, msg: 'วันที่ไม่ถูกต้อง' }; const shop = clean(p.shop, 20); if (!shops().find(s => s.name === shop)) return { ok: false, msg: 'ไม่พบร้าน' };
    const ex = dailyRows(r => r.d === p.date && r.shop === shop); const s = sh(SH_DAILY); let n = 0, deleted = 0;
    if (s.getMaxColumns() < D_NOCUT) s.insertColumnsAfter(s.getMaxColumns(), D_NOCUT - s.getMaxColumns());
    [[D_TIP, 'ทิปโอน'], [D_DYE, 'ยอดงานย้อม'], [D_CHEM, 'ยอดงานเคมี'], [D_NOCUT, 'หัวงานย้อม/เคมี']].forEach(([c, t]) => { if (s.getRange(1, c).getValue() === '') s.getRange(1, c).setValue(t); });
    const shopObj = shops().find(x => x.name === shop), perHead = shopObj && shopObj.method === 'ต่อหัว';
    for (const r of (p.rows || [])) { const sv = r.sales === '' ? num(r.cash) + num(r.transfer) : num(r.sales), dy = num(r.dye), ch = num(r.chem), nc = num(r.nocut);
      if (dy < 0 || ch < 0 || nc < 0) return { ok: false, msg: clean(r.name, 30) + ': ยอดย้อม/เคมีติดลบไม่ได้' };
      if (dy + ch > sv) return { ok: false, msg: clean(r.name, 30) + ': ยอดย้อม + เคมี มากกว่ายอดขาย' };
      if (perHead && nc > num(r.heads)) return { ok: false, msg: clean(r.name, 30) + ': หัวงานย้อม/เคมี มากกว่าจำนวนหัว' }; }
    (p.rows || []).forEach(r => {
      const name = clean(r.name, 30); if (!name) return;
      const heads = r.heads === '' ? '' : num(r.heads), cash = r.cash === '' ? '' : num(r.cash), tr = r.transfer === '' ? '' : num(r.transfer); let sales = r.sales === '' ? '' : num(r.sales); if ((sales === '' || sales === 0) && (cash !== '' || tr !== '')) sales = num(cash) + num(tr); const over = r.over === '' || r.over == null ? '' : num(r.over);
      const cur = ex.find(e => e.name === name);
      const tip = r.tip === '' || r.tip == null ? 0 : Math.max(0, Math.round(num(r.tip)));
      if (heads === '' && sales === '' && cash === '' && tr === '') { if (cur && r.remove) { [[1, 7], [D_OVER, 1], [D_NOTE, 1], [D_BY, 1], [D_TIP, 1], [D_DYE, 3]].forEach(([c, w]) => s.getRange(cur.row, c, 1, w).clearContent()); deleted++; } return; } // ไม่แตะคอลัมน์สูตร (H J L N O P)
      const vals = [[day, shop, name, heads, sales, cash, tr]]; const row = cur ? cur.row : s.getLastRow() + 1;
      s.getRange(row, 1, 1, 7).setValues(vals); s.getRange(row, D_OVER).setValue(over); s.getRange(row, D_NOTE).setValue(clean(r.note, 120)); s.getRange(row, D_BY).setValue(a.name); s.getRange(row, D_DATE).setNumberFormat('yyyy-mm-dd'); if (r.tip !== undefined) s.getRange(row, D_TIP).setValue(tip).setNumberFormat('#,##0'); if (r.dye !== undefined) s.getRange(row, D_DYE, 1, 3).setValues([[num(r.dye) || '', num(r.chem) || '', perHead && num(r.nocut) ? num(r.nocut) : '']]); n++;
    });
    SpreadsheetApp.flush();
    clearMemo();
    return { ok: true, msg: 'บันทึก ' + n + ' รายการ' + (deleted ? ' ลบ ' + deleted : ''), data: dailyGet(p.date, shop) };
  } finally { lock.releaseLock(); }
}

/* ---------- รายจ่าย ---------- */
function expenseAdd(a, p) {
  const day = parseYmd(p.date) || todayBkk(); const shop = clean(p.shop, 20); const type = clean(p.type, 30); const amt = num(p.amount);
  if (!shop || !type || amt <= 0) return { ok: false, msg: 'กรอก ร้าน ประเภท จำนวนเงิน' };
  if (!expenseTypes().includes(type)) return { ok: false, msg: 'ประเภทไม่ถูกต้อง' };
  const name = type === 'เบิกช่าง' || type === 'ค่าแรงพิเศษ' ? clean(p.name, 30) : ''; if (type === 'เบิกช่าง' && !name) return { ok: false, msg: 'เบิกช่าง ต้องเลือกชื่อช่าง' };
  let link = ''; if (p.image) { const f = saveImage(p.image, 'ใบเสร็จ ' + ym(day), ymd(day) + ' ' + shop + ' ' + type + ' ' + money(amt), false); if (f) link = f.url; }
  const x = sh(SH_EXP); const row = x.getLastRow() + 1;
  x.getRange(row, 1, 1, X_LINK).setValues([[day, shop, type, name, amt, clean(p.detail, 150), a.name, link]]); x.getRange(row, X_FROM).setValue(p.from === CASH_FROM ? CASH_FROM : 'โอน/' + a.name); x.getRange(row, X_DATE).setNumberFormat('yyyy-mm-dd');
  if (type === 'เบิกช่าง') pushBarber(name, '📝 บันทึกเบิกล่วงหน้า ' + money(amt) + ' บาท (' + ymd(day) + ') ' + ((barberByName(name) || {}).daily ? 'จะหักจากค่าแรงรายวัน วันละ ' + ADV_PER_DAY + ' · ที่เหลือหักสิ้นเดือน' : 'จะหักจากค่าแรงสิ้นเดือน'));
  return { ok: true, msg: 'บันทึก ' + type + ' ' + money(amt) + ' บาท (' + shop + ')' };
}

/* ---------- โอนปอนรายวัน (ปิ๊ก) ---------- */
function dailyPayRows() { return memoRead('dailypay', () => { const s = ss().getSheetByName(SH_DAILYPAY); if (!s || s.getLastRow() < 2) return []; return s.getRange(2, 1, s.getLastRow() - 1, Math.min(10, s.getMaxColumns())).getValues(); }).map(r => ({ paidOn: dateKey(r[0]), name: String(r[1]).trim(), forDate: dateKey(r[2]), amt: num(r[3]), ded: num(r[7]), sso: num(r[9]), by: String(r[4] || ''), link: String(r[5] || '') })).filter(x => x.forDate >= START_DATE); }
function pondData() {
  const dailyB = barbers(false).filter(b => b.daily); const paid = dailyPayRows(); const today = todayBkk(); const out = { ok: true, barbers: [], today: [] };
  // เริ่มนับโอนรายวันตั้งแต่วันเริ่มใช้ระบบ (START_DATE) — ก่อนหน้านั้นจ่ายไปแล้วนอกระบบ
  const start = START_DATE;
  dailyB.forEach(b => {
    const rows = byDateDesc(dailyRows(r => r.name === b.name && r.d >= start)).slice(0, 45).map(r => { const pd = paid.find(x => x.name === b.name && x.forDate === r.d); return { d: r.d, shop: r.shop, heads: r.heads, sales: r.sales, wage: r.paid, paid: !!pd, paidOn: pd ? pd.paidOn : '', link: pd ? pd.link : '', ded: pd ? pd.ded : 0, sso: pd ? pd.sso : 0 }; });
    const due = rows.filter(r => !r.paid && r.wage > 0 && r.d <= ymd(new Date(today.getTime() - 2 * 86400000)));
    const mNow = ymd(today).slice(0, 7), mPrev = prevMonth(); // เบิกล่วงหน้า: เดือนนี้ + เดือนก่อน (ยอดของปลายเดือนก่อนอาจยังไม่ได้โอน)
    out.barbers.push({ name: b.name, shop: b.shop, rows, due, dueTotal: due.reduce((a, r) => a + r.wage, 0), adv: [mNow, mPrev].map(m => advOf(b.name, m, paid)).filter(x => x.total > 0 || x.m === mNow), advDay: ADV_PER_DAY, sso: ssoOf(b, paid), ssoDay: SSO_PER_DAY });
    out.today.push({ name: b.name, due: due.length, dueTotal: due.reduce((a, r) => a + r.wage, 0) });
  });
  return out;
}
/** เบิกล่วงหน้าของช่างจ่ายรายวัน: เบิก = รายจ่ายประเภท "เบิกช่าง" ของเดือนนั้น · หักแล้ว = คอลัมน์ หักเบิก ของยอดวันที่ในเดือนเดียวกัน
 *  ที่เหลือตอนสิ้นเดือน แผ่น เงินเดือน หักเองจากสุทธิ (ค่าแรง + โบนัส − เบิก − ปกส. − โอนจริง) */
const ADV_PER_DAY = 200;
function advOf(name, m, paid) {
  const total = expenseRows(m).filter(x => x.type === 'เบิกช่าง' && x.name === name).reduce((a, x) => a + x.amt, 0);
  const ded = (paid || dailyPayRows()).filter(x => x.name === name && x.forDate.slice(0, 7) === m).reduce((a, x) => a + x.ded, 0);
  return { m, total, ded, left: Math.max(0, total - ded) };
}
/** ปกส. ของช่างจ่ายรายวัน (owner 8 ธ.ค. 69): เดือนก่อนได้โบนัส → แผ่น เงินเดือน หักจากโบนัส · ไม่ได้โบนัส → หักจากค่าแรงรายวันของเดือนนี้ วันละ SSO_PER_DAY
 *  หักแล้ว = คอลัมน์ J "หัก ปกส." ของ โอนรายวัน ที่ ยอดของวันที่ อยู่ในเดือนนี้ · เริ่มงวด SSO_FROM (งวดก่อนหน้าเก็บนอกระบบแล้ว) */
const SSO_PER_DAY = 200, SSO_FROM = '2026-12';
function ssoOf(b, paid) {
  const m = prevMonth(), mNow = ym(todayBkk()); if (!b || !num(b.sso) || m < SSO_FROM) return null;
  const md = dailyRows(r => r.d.slice(0, 7) === m); if (!md.some(r => r.name === b.name)) return null;
  const tg = num(targets(m)[b.shop]), heads = md.filter(r => r.shop === b.shop).reduce((a, r) => a + r.heads, 0); const bonus = tg > 0 && heads >= tg;
  const ded = (paid || dailyPayRows()).filter(x => x.name === b.name && x.forDate.slice(0, 7) === mNow).reduce((a, x) => a + x.sso, 0);
  const total = bonus ? 0 : num(b.sso);
  return { m, total, ded, left: Math.max(0, total - ded), bonus };
}
/** ยกเลิกรายการ "โอนแล้ว" (กดผิด) — ลบแถวในแผ่น โอนรายวัน */
function pondUnpay(a, p) {
  const name = clean(p.name, 30), d = dateKey(p.date); const s = ss().getSheetByName(SH_DAILYPAY); if (!s || !name || !d) return { ok: false, msg: 'ไม่พบรายการ' };
  const rows = s.getRange(2, 1, Math.max(s.getLastRow() - 1, 1), 3).getValues(); let n = 0;
  for (let i = rows.length - 1; i >= 0; i--) if (String(rows[i][1]).trim() === name && dateKey(rows[i][2]) === d) { s.deleteRow(i + 2); n++; }
  return { ok: true, msg: n ? 'ยกเลิกโอน ' + name + ' ' + d + ' แล้ว' : 'ไม่พบรายการ', data: pondData() };
}
function pondPaid(a, p) {
  const name = clean(p.name, 30); const dates = (p.dates || []).map(d => dateKey(d)).filter(Boolean); if (!name || !dates.length) return { ok: false, msg: 'เลือกวันที่' };
  const today = todayBkk(); const s = ss().getSheetByName(SH_DAILYPAY) || (setup(), ss().getSheetByName(SH_DAILYPAY)); const d = dailyRows(r => r.name === name && dates.includes(r.d)); const done = dailyPayRows();
  let link = ''; if (p.image) { const f = saveImage(p.image, 'โอนรายวัน ' + ym(today), ymd(today) + ' ' + name, false); if (f) link = f.url; }
  let total = 0, dedTotal = 0; const lines = []; const deds = p.deds || {}; const left = {}; // เบิกคงเหลือต่อเดือน (หักได้ไม่เกินนี้)
  const ssos = p.ssos || {}; const so = ssoOf(barberByName(name), done); let ssoLeft = so ? so.left : 0, ssoTotal = 0; const mNow = ym(today); ensureCols(s, 10, { 10: 'หัก ปกส.' });
  if (s.getRange(1, 8).getValue() === '') s.getRange(1, 8, 1, 2).setValues([['หักเบิก', 'โอนจริง']]);
  d.sort((x, y) => x.d < y.d ? -1 : 1).forEach(r => { if (done.find(x => x.name === name && x.forDate === r.d)) return;
    const m = r.d.slice(0, 7); if (!(m in left)) left[m] = advOf(name, m, done).left;
    const ded = Math.max(0, Math.min(Math.round(num(deds[r.d])), r.paid, left[m])); left[m] -= ded;
    const sd = r.d.slice(0, 7) === mNow ? Math.max(0, Math.min(Math.round(num(ssos[r.d])), r.paid - ded, ssoLeft)) : 0; ssoLeft -= sd; ssoTotal += sd;
    s.appendRow([today, name, parseYmd(r.d), r.paid, a.name, link, r.shop + ' ' + r.heads + ' หัว', ded || '', r.paid - ded - sd, sd || '']); total += r.paid - ded - sd; dedTotal += ded;
    lines.push(r.d + ' ' + money(r.paid) + (ded ? ' − หักเบิก ' + money(ded) : '') + (sd ? ' − หัก ปกส. ' + money(sd) : '') + (ded || sd ? ' = ' + money(r.paid - ded - sd) : '')); });
  const leftAll = Object.keys(left).reduce((x, k) => x + left[k], 0);
  if (lines.length) pushBarber(name, '💸 โอนค่าแรงแล้ว ' + money(total) + ' บาท\n' + lines.join('\n') + (dedTotal ? '\nหักเบิกล่วงหน้า ' + money(dedTotal) + ' · เบิกคงเหลือ ' + money(leftAll) : '') + (ssoTotal ? '\nหักประกันสังคม ' + so.m + ' ' + money(ssoTotal) + ' · เหลือหัก ' + money(ssoLeft) : '') + '\nโดย ' + a.name + ' ' + nowText());
  return { ok: true, msg: 'บันทึกโอน ' + name + ' ' + money(total) + ' บาท (' + lines.length + ' วัน)', data: pondData() };
}

/* ---------- เงินเดือน ---------- */
function payrollData(ymStr) {
  ymStr = /^\d{4}-\d{2}$/.test(ymStr || '') ? ymStr : prevMonth(); if (ymStr < START_YM) ymStr = START_YM; const s = sh(SH_PAY);
  s.getRange('B2').setValue(parseYmd(ymStr + '-01')); SpreadsheetApp.flush();
  const pw = Math.min(16, s.getMaxColumns()); const ex = barberExtra(); // P = สวัสดิการ/เดือน (ตั้งค่า!M)
  const head = s.getRange(5, 1, 1, pw).getValues()[0]; const rows = s.getRange(6, 1, 20, pw).getValues().filter(r => r[0] !== '' && (num(r[2]) > 0 || num(r[12]) !== 0));
  const people = rows.map(r => { const o = {}; head.forEach((h, i) => o[h] = r[i]); return { name: String(r[0]), shop: String(r[1]), days: num(r[2]), heads: num(r[3]), sales: num(r[4]), wage: num(r[5]), shopHeads: num(r[6]), target: num(r[7]), bonus: num(r[8]), advance: num(r[9]), sso: num(r[10]), dailyPaid: num(r[11]), net: num(r[12]), late: num(r[13]), lateMin: num(r[14]), extra: num(r[15]), bonusBy: (ex[String(r[0])] || {}).bonusText || '', carry: (barberByName(r[0]) || {}).daily && num(r[12]) < 0 ? -num(r[12]) : 0 }; });
  const shopsSum = s.getRange('A29:F31').getValues().map(r => ({ shop: String(r[0]), heads: num(r[1]), target: num(r[2]), hit: String(r[3]), sales: num(r[4]), wage: num(r[5]) }));
  return { ok: true, ym: ymStr, people, shops: shopsSum, closed: list('CLOSED_MONTHS').includes(ymStr), paid: list('PAID_MONTHS').includes(ymStr), total: people.reduce((a, p) => a + Math.max(0, p.net), 0) }; // สุทธิติดลบ = ไม่ต้องโอน (ช่างจ่ายรายวัน: ยกไปหักรายวัน)
}
/** ปิดงวด: ล็อกเดือน + บันทึกโบนัสเป็นรายจ่าย (ประเภท โบนัส) ต่อร้าน เพื่อให้ P&L นับ */
function closeMonth(ymStr) {
  if (!/^\d{4}-\d{2}$/.test(ymStr || '')) return { ok: false, msg: 'เดือนไม่ถูกต้อง' };
  if (list('CLOSED_MONTHS').includes(ymStr)) return { ok: false, msg: 'ปิดงวด ' + ymStr + ' แล้ว' };
  const pr = payrollData(ymStr); const x = sh(SH_EXP); const last = parseYmd(ymStr + '-01'); last.setMonth(last.getMonth() + 1); last.setDate(0);
  const exist = expenseRows(ymStr).filter(r => r.type === 'โบนัส'); const byShop = {};
  // โบนัสลง P&L ตามร้าน: ช่างที่ตั้ง "โบนัสตามร้าน" (ตั้งค่า!N เช่น ราม=600,โลตัส=400) แยกตามร้านที่ถึงเป้า · คนอื่นลงร้านหลัก
  const bex = barberExtra(), hit = {}; pr.shops.forEach(s => hit[s.shop] = s.target > 0 && s.heads >= s.target);
  pr.people.forEach(p => { if (!(p.bonus > 0)) return; const bm = (bex[p.name] || {}).bonusBy || {}; let left = p.bonus;
    Object.keys(bm).forEach(sn => { if (!hit[sn] || left <= 0) return; const v = Math.min(left, bm[sn]); byShop[sn] = (byShop[sn] || 0) + v; left -= v; });
    if (left > 0) byShop[p.shop] = (byShop[p.shop] || 0) + left; });
  let n = 0; Object.keys(byShop).forEach(sName => { if (exist.find(r => r.shop === sName)) return; const row = x.getLastRow() + 1; x.getRange(row, 1, 1, X_LINK).setValues([[last, sName, 'โบนัส', '', byShop[sName], 'โบนัสถึงเป้า ' + ymStr + ' (ปิดงวด)', 'ระบบ', '']]); x.getRange(row, X_FROM).setValue('โอน/ทิพย์'); x.getRange(row, X_DATE).setNumberFormat('yyyy-mm-dd'); n++; });
  // สวัสดิการ/เดือน (เช่น ค่าเปลี่ยนสาขา) → รายจ่าย "ค่าแรงพิเศษ" แบ่งเท่ากันทุกร้านที่ช่างประจำ (ร้านหลัก + ร้านตามวัน)
  const exX = expenseRows(ymStr).filter(r => r.type === 'ค่าแรงพิเศษ');
  pr.people.forEach(p => { if (!(p.extra > 0)) return; const sl = [p.shop].concat(Object.values((bex[p.name] || {}).alt || {})).filter((v, i, a2) => v && a2.indexOf(v) === i); const each = Math.round(p.extra / sl.length); const det = 'สวัสดิการ ' + p.name + ' ' + ymStr + ' (ปิดงวด)';
    sl.forEach((sn, i) => { if (exX.find(r => r.shop === sn && r.detail === det)) return; const row = x.getLastRow() + 1; x.getRange(row, 1, 1, X_LINK).setValues([[last, sn, 'ค่าแรงพิเศษ', p.name, i === sl.length - 1 ? p.extra - each * (sl.length - 1) : each, det, 'ระบบ', '']]); x.getRange(row, X_FROM).setValue('โอน/ทิพย์'); x.getRange(row, X_DATE).setNumberFormat('yyyy-mm-dd'); n++; }); });
  addList('CLOSED_MONTHS', ymStr);
  const lines = pr.people.map(p => '• ' + p.name + ' สุทธิ ' + money(p.net) + (p.bonus ? ' (โบนัส ' + money(p.bonus) + ')' : '') + (p.extra ? ' (สวัสดิการ ' + money(p.extra) + ')' : '') + (p.carry ? ' → ไม่ต้องโอน ยกไปหักรายวัน' : ''));
  pushAdmins('🔒 ปิดงวด ' + ymStr + ' แล้ว รวมจ่ายวันที่ 2 = ' + money(pr.total) + ' บาท\n' + lines.join('\n') + '\n\nโอนเสร็จแล้วกด "โอนแล้ว" ในแอป (แนบสลิปได้) หรือพิมพ์ "โอนแล้ว ' + ymStr + '" ในไลน์', ['owner'], null, true);
  return { ok: true, msg: 'ปิดงวด ' + ymStr + ' แล้ว' + (n ? ' บันทึกโบนัส/สวัสดิการ ' + n + ' รายการ' : ''), data: payrollData(ymStr) };
}
/** โอนแล้ว: สร้างสลิป PDF ทุกคน → เก็บ Drive → ส่งไลน์ช่าง (+ รูปสลิปโอนถ้ามี) */
function confirmPaid(ymStr, slips) {
  if (!/^\d{4}-\d{2}$/.test(ymStr || '')) return { ok: false, msg: 'เดือนไม่ถูกต้อง' };
  if (!list('CLOSED_MONTHS').includes(ymStr)) { const c = closeMonth(ymStr); if (!c.ok) return c; }
  const pr = payrollData(ymStr); const sent = [];
  pr.people.forEach(p => {
    try {
      const blob = slipPdfBlob(p, ymStr); const f = subFolder('สลิป ' + ymStr); const old = f.getFilesByName(blob.getName()); while (old.hasNext()) old.next().setTrashed(true); f.createFile(blob);
      let img = ''; const s = slips && slips[p.name]; if (s) { const r = saveImage(s, 'สลิป ' + ymStr, 'โอน ' + p.name, true); if (r) img = r.img; }
      const txt = '💰 สลิปเงินเดือน ' + ymStr + ' — ' + p.name + '\n' + slipLines(p.name, ymStr, p).join('\n') + '\n\nดู/ดาวน์โหลดสลิป PDF: https://liff.line.me/' + LIFF_ID() + '?mode=slip';
      sent.push(p.name + (pushBarber(p.name, txt, img, true) ? ' ✓' : ' (ไม่มี LINE)'));
    } catch (e) { sent.push(p.name + ' ✗ ' + e.message); }
  });
  addList('PAID_MONTHS', ymStr);
  return { ok: true, msg: 'ส่งสลิป ' + ymStr + ': ' + sent.join(', ') };
}

/* ---------- เพิ่ม/แก้ช่าง (ทิพย์) ---------- */
function barberSave(p) {
  clearMemo();
  const name = clean(p.name, 30); if (!name) return { ok: false, msg: 'ใส่ชื่อ' }; const s = sh(SH_SET); const b = barberByName(name);
  let row = b ? b.row : 0;
  if (!row) { const names = s.getRange(B_ROW0, 1, B_ROWS, 1).getValues().map(r => String(r[0]).trim()); const i = names.indexOf(''); if (i < 0) return { ok: false, msg: 'แถวช่างเต็ม (20 คน) ลบช่างเก่าออกก่อน' }; row = B_ROW0 + i; }
  if (p.end) { s.getRange(row, B_END).setValue(parseYmd(p.end)); return { ok: true, msg: name + ' ออกวันที่ ' + p.end }; }
  const pin = clean(p.pin, 10) || (b ? b.pin : ''); if (!pin) return { ok: false, msg: 'ใส่ PIN' };
  if (barbers(true).find(x => x.pin === pin && x.name !== name)) return { ok: false, msg: 'PIN ซ้ำกับช่างคนอื่น' };
  const vals = [name, clean(p.shop, 20), num(p.min), num(p.sso), !!p.daily, pin, b ? b.uid : '', p.start ? parseYmd(p.start) : (b && b.start ? parseYmd(b.start) : todayBkk()), ''];
  s.getRange(row, 1, 1, 9).setValues([vals]); s.getRange(row, B_START, 1, 2).setNumberFormat('yyyy-mm-dd');
  if (p.unbind) s.getRange(row, B_LINE).clearContent();
  return { ok: true, msg: (b ? 'แก้ไข ' : 'เพิ่ม ') + name + ' แล้ว' + (b ? '' : ' — ให้ช่างเปิดเมนู "ลงเวลา" ในไลน์ แล้วใส่ PIN ' + clean(p.pin, 10)) };
}

/* ---------- เงินสดนับได้ (manager กรอกจากท้ายหน้าสมุดช่าง) ----------
 * แผ่น "นับเงินสด": A วันที่ B ร้าน C นับได้ D ระบบควรมีตอนกรอก E ผู้กรอก F เวลา — 1 แถวต่อ วัน/ร้าน (กรอกซ้ำ = แก้แถวเดิม)
 * Kraft ที่ช่างพิมพ์สรุปเข้า OA: ถ้ายังไม่กรอกเอง ใช้ยอดนับจากข้อความสรุป (แผ่น สรุปร้าน)
 * เทียบ: ระบบควรมี ณ สิ้นวัน = cashBalance(วันนั้น) · newDiff = ส่วนต่างที่ "เพิ่มขึ้นจากครั้งนับก่อนหน้า" → ชี้วันที่เริ่มไม่ตรง
 * จับได้: เงินออกจากลิ้นชักโดยไม่มีรายการ / มีรายการแต่เงินไม่ออก · จับไม่ได้: ช่างรับเงินสดแล้วไม่เขียนลงสมุดเลย (ใช้จำนวนหัวจากกล้องเทียบ) */
const SH_COUNT = 'นับเงินสด';
// A วันที่ B ร้าน C นับได้ D ระบบควรมีตอนกรอก E ผู้กรอก F เวลา G ส่วนต่างของวันนั้น H เหตุผล (เมื่อบันทึกทั้งที่ไม่ตรง) I owner รับทราบ
function countSheet() { let s = ss().getSheetByName(SH_COUNT); if (s) return s; s = ss().insertSheet(SH_COUNT); s.getRange('A1:I1').setValues([['วันที่', 'ร้าน', 'เงินสดนับได้', 'ระบบควรมีตอนกรอก', 'ผู้กรอก', 'เวลา', 'ส่วนต่าง', 'เหตุผล', 'owner รับทราบ']]).setFontWeight('bold'); s.setFrozenRows(1); s.getRange('A:A').setNumberFormat('yyyy-mm-dd'); s.getRange('C:D').setNumberFormat('#,##0'); s.getRange('G:G').setNumberFormat('#,##0'); return s; }
function countRows() { return memoRead('count', () => { const s = ss().getSheetByName(SH_COUNT); if (!s || s.getLastRow() < 2) return []; return s.getRange(2, 1, s.getLastRow() - 1, 9).getValues(); }).map((r, i) => ({ row: i + 2, d: dateKey(r[0]), shop: String(r[1]).trim(), amount: r[2] === '' ? null : num(r[2]), by: String(r[4] || ''), at: String(r[5] || ''), reason: String(r[7] || ''), ack: String(r[8] || ''), diff0: num(r[6]) })).filter(x => x.d && x.amount != null); }
/** ยอดนับของ วัน/ร้าน: ที่ manager กรอก → ไม่มีก็ใช้ยอดจากข้อความสรุปร้าน (Kraft) */
function countOf(day, shop) { const m = countRows().filter(x => x.d === day && x.shop === shop).pop(); if (m) return { amount: m.amount, by: m.by, src: 'manager', reason: m.reason, ack: m.ack, row: m.row }; let n = null; try { n = noteRows(x => x.d === day && x.shop === shop && x.cash != null)[0]; } catch (e) {} return n ? { amount: n.cash, by: n.name, src: 'สรุปร้าน', reason: '', ack: '', row: 0 } : null; }
/** ยอดที่ควรมี ณ สิ้นวัน = cashBalance(วันนั้น) + carry · carry = ส่วนต่างของครั้งนับก่อนหน้าที่ยังไม่ได้แก้ → วันใหม่เริ่มเทียบจากยอดนับจริงครั้งก่อน ไม่สะสม */
function countInfo(day, shop) {
  const bal = (cashBalance(day)[shop] || {}).balance; const sp = shops().find(s => s.name === shop) || {}; const on = r => r.shop === shop && r.d === day && r.d >= (sp.cashFrom || '');
  const inC = dailyRows(on).reduce((a, r) => a + r.cash, 0) + prodRows(r => on(r) && r.cash).reduce((a, r) => a + r.amt, 0), takes = expenseRows().filter(r => on(r) && r.from === CASH_FROM), outC = takes.reduce((a, r) => a + r.amt, 0), coll = cashRows().filter(on).reduce((a, r) => a + r.amt, 0);
  const o = { bal, carry: 0, exp: bal, prev: null, in: inC, out: outC, coll, takes: takes.map(r => ({ type: r.type, name: r.name, amt: r.amt })), amount: null, by: '', src: '', diff: null, newDiff: null, prevD: '', reason: '', ack: '', row: 0, on: !(sp.cashFrom && day < sp.cashFrom) };
  if (bal == null) return o;
  for (let i = 1; i <= 14; i++) { const d0 = ymd(new Date(parseYmd(day).getTime() - i * 86400000)); if (sp.cashFrom && d0 < sp.cashFrom) break; const p = countOf(d0, shop); if (p) { o.carry = p.amount - (cashBalance(d0)[shop] || {}).balance; o.prevD = d0; break; } }
  o.exp = bal + o.carry; o.prev = o.exp - inC + outC + coll;
  const c = countOf(day, shop); if (!c) return o; o.amount = c.amount; o.by = c.by; o.src = c.src; o.reason = c.reason; o.ack = c.ack; o.row = c.row; o.diff = c.amount - bal; o.newDiff = c.amount - o.exp; return o;
}
/** ตรวจก่อนบันทึกยอดรายวัน: มียอดของวันนั้นต้องใส่เงินสดนับได้ · ไม่ตรงกับที่ควรมี (คิดจากเงินสดที่กำลังจะบันทึก) ต้องมีเหตุผล → { ok, amount, exp, diff } */
function countValidate(p, prodItems) {
  const day = String(p.date || ''), shop = clean(p.shop, 20); if (!parseYmd(day)) return { ok: false, msg: 'วันที่ไม่ถูกต้อง' };
  const rows = (p.rows || []).filter(r => clean(r.name, 30)); const has = rows.some(r => String(r.heads) !== '' || String(r.cash) !== '' || String(r.transfer) !== '');
  const v = String(p.count == null ? '' : p.count).replace(/,/g, '').trim();
  if (v === '') return has ? { ok: false, needCount: true, msg: 'ใส่ "เงินสดนับได้" (ยอดนับท้ายหน้าสมุด) ก่อนบันทึก' } : { ok: true, amount: null };
  const amt = Number(v); if (!isFinite(amt) || amt < 0) return { ok: false, msg: 'เงินสดนับได้ไม่ถูกต้อง' };
  const C = countInfo(day, shop); if (C.bal == null || !C.on) return { ok: true, amount: amt, exp: amt, diff: 0 };
  const names = rows.map(r => clean(r.name, 30)); const keep = dailyRows(r => r.d === day && r.shop === shop && !names.includes(r.name)).reduce((a, r) => a + r.cash, 0);
  const prodCash = prodItems ? prodItems.filter(x => x.pay === 'สด').reduce((a, x) => a + x.amt, 0) : prodCashOf(day, shop); const inNew = keep + rows.reduce((a, r) => a + num(r.cash), 0) + prodCash; const exp = C.exp - C.in + inNew; const diff = amt - exp;
  if (diff && !clean(p.reason, 200)) return { ok: false, needReason: true, exp, diff, msg: 'เงินสดนับได้ ' + money(amt) + ' ไม่ตรงกับที่ควรมี ' + money(exp) + ' (' + (diff < 0 ? 'ขาด ' : 'เกิน ') + money(Math.abs(diff)) + ') — แก้ให้ตรง หรือใส่เหตุผลแล้วบันทึก' };
  return { ok: true, amount: amt, exp, diff };
}
function countSave(a, dateStr, shop, amt, diff, reason) {
  const day = parseYmd(dateStr); if (!day) return { ok: false, msg: 'วันที่ไม่ถูกต้อง' };
  const s = countSheet(); if (s.getMaxColumns() < 9) s.insertColumnsAfter(s.getMaxColumns(), 9 - s.getMaxColumns()); clearMemo(); const old = countRows().filter(x => x.d === ymd(day) && x.shop === shop).pop(); const exp = (cashBalance(ymd(day))[shop] || {}).balance;
  const keepAck = old && old.ack && old.amount === amt && old.reason === (reason || '') ? old.ack : ''; // แก้ยอด/เหตุผล = owner ต้องรับทราบใหม่
  const vals = [[day, shop, amt, exp == null ? '' : exp, a.name, nowText(), diff || 0, reason || '', keepAck]];
  if (old) s.getRange(old.row, 1, 1, 9).setValues(vals); else s.getRange(s.getLastRow() + 1, 1, 1, 9).setValues(vals);
  clearMemo(); return { ok: true };
}
/* ---------- เตือน manager ทางไลน์ให้ปิดยอดของวันนี้ ----------
 * owner สั่ง 24 พ.ย. 69: ร้านปิด 21:00 → เตือนตอน 22:00 (ตั้ง time trigger รายวัน เวลา 22:00 ให้เรียก closeRemind)
 * ส่งเฉพาะวันที่ยังปิดไม่ครบ: ร้านที่เปิดวันนี้ (มีช่างกดเข้างาน หรือมียอดแล้ว) ยังไม่กรอกยอด หรือยังไม่กรอกเงินสดนับได้
 * manager ปิดครบแล้ว = ไม่ส่ง (ไม่เสียโควตา push) · วันละไม่เกิน 1 ข้อความ */
function closePending(day) {
  const S = shops().map(s => s.name); const tin = timeRows(r => r.d === day && !!r.tin), dr = dailyRows(r => r.d === day); const lines = [];
  S.forEach(s => { if (!tin.some(r => r.shop === s) && !dr.some(r => r.shop === s)) return; // ร้านปิด/ไม่มีคนเข้างาน
    if (!dr.some(r => r.shop === s)) lines.push('• ' + s + ': ยังไม่กรอกยอด'); else if (countInfo(day, s).amount == null) lines.push('• ' + s + ': ยังไม่กรอกเงินสดนับได้'); });
  return lines;
}
/** เรียกจาก time trigger → คืนข้อความที่ส่ง ('' = ไม่ต้องส่ง) · dry = true ใช้ทดสอบ: ไม่ส่งไลน์ ไม่ตั้งธง */
function closeRemind(dry) {
  const day = ymd(todayBkk()); const c = CacheService.getScriptCache(), key = 'closeRem_' + day; if (dry !== true && c.get(key)) return '';
  const lines = closePending(day); if (!lines.length) return '';
  const text = '⏰ กรุณาปิดยอดของวันนี้ (' + day.slice(8) + '/' + day.slice(5, 7) + ')\n' + lines.join('\n') + '\nเปิดแอป › บันทึก › กรอกยอด';
  if (dry !== true) { c.put(key, '1', 21600); pushAdmins(text, ['office'], null, true); }
  return text;
}

/** owner ยืนยันเงินสดที่มีคนมาเก็บ: ใส่ยอดที่ได้รับจริง → เก็บผลที่ เงินสด คอลัมน์ J (รับ … / ⚠ …) · ไม่ตรง = ไลน์แจ้ง manager */
function cashRecv(a, p) {
  const r = cashRows().find(x => x.row === num(p.row)); if (!r || /ธนาคาร|โอน/.test(r.method)) return { ok: false, msg: 'ไม่พบรายการ' };
  const v = String(p.amount == null ? '' : p.amount).replace(/,/g, '').trim(); if (v === '' || !isFinite(Number(v)) || Number(v) < 0) return { ok: false, msg: 'ใส่ยอดที่ได้รับจริง' };
  const got = Number(v); const diff = got - r.amt; const c = sh(SH_CASH); ensureCols(c, C_KEY, { [C_AT]: 'เวลา', [C_CHK]: 'ตรวจใบฝาก', [C_KEY]: 'คีย์ใบฝาก' });
  c.getRange(r.row, C_CHK).setNumberFormat('@').setValue((diff ? '⚠ ได้รับ ' + money(got) + ' ≠ ที่ลง ' + money(r.amt) + ' (' + (diff < 0 ? 'ขาด ' : 'เกิน ') + money(Math.abs(diff)) + ')' : 'รับ ' + money(got)) + ' · ' + a.name + ' ' + nowText()); clearMemo();
  if (diff) try { pushAdmins('⚠️ เงินสดที่' + (r.who || 'มีคน') + 'เก็บ ร้าน' + r.shop + ' ' + r.d + ' ไม่ตรง\nช่างลง ' + money(r.amt) + ' (' + r.by + ')\nowner ได้รับ ' + money(got) + ' → ' + (diff < 0 ? 'ขาด ' : 'เกิน ') + money(Math.abs(diff)) + ' บาท', ['office'], null, true); } catch (e) {}
  return { ok: true, msg: diff ? 'บันทึกแล้ว: ได้รับ ' + money(got) + ' ไม่ตรงกับที่ลง ' + money(r.amt) + ' — แจ้ง manager ทางไลน์แล้ว' : 'ยืนยันแล้ว: ได้รับครบ ' + money(got) };
}

/* ---------- บัญชีผู้จัดการ / วงเงินสำรอง (manager) ----------
 * มี 2 โหมด (ดูจาก ตั้งค่า!B78):
 * (ก) B78 ว่าง = แบบเดิม — บัญชีผู้จัดการรับโอนลูกค้าของร้านที่ตั้งไว้
 *     ยอดควรมี = ยอดยกมา + เงินโอนลูกค้า (คอลัมน์ โอน ที่ manager กรอก + ทิปที่ลูกค้าโอนรวมมา) − โอนรายวัน (ปอน) − รายการออก
 * (ข) B78 มีตัวเลข = วงเงินสำรอง — เงินโอนลูกค้าเข้าบัญชี owner โดยตรง · manager ถือแค่วงเงินสำรองไว้โอนปอน + รายการที่ขออนุญาตแล้ว
 *     คงเหลือ = วงเงินตั้งต้น (B76 ณ เช้า B77) + ที่ owner เติม − โอนรายวัน (ปอน) − รายการออก
 *     เงินโอนลูกค้าทั้ง 3 ร้านเข้าบัญชี owner (บัญชีต่อร้านดูที่ ตั้งค่า!A79:D82 — payCfg ใน Staff.gs) → transferData()
 *     รายวัน: ระบบเทียบ โอน+ทิป ที่ manager กรอก กับสลิปที่ช่างส่ง + ตรวจผู้รับบนสลิป · ตรง = owner ไม่ต้องทำอะไร
 *     รายเดือน: owner กรอก "เงินเข้าบัญชีจริง" ต่อบัญชี เดือนละครั้ง (ชนิด เข้าจริงเดือน) · ไม่ตรง = เตือนหน้าแรก + ไลน์แจ้ง manager
 * สลิปลูกค้า (แผ่น สลิปโอน ไม่นับ ซ้ำ/สมุด/ไม่ใช่สลิป) ใช้ตรวจ — วันไหนสลิปไม่ตรงกับ โอน+ทิป ขึ้นเตือน
 * รายการออก: manager โทรขออนุญาต owner ก่อน แล้วลงเอง (ไม่มีขั้นอนุมัติในแอป) · ส่วนตัวต้องเลือก ให้ / เบิก
 * ตั้งค่า!B75 ร้าน · B76 ยอดยกมา/วงเงินตั้งต้น · B77 ณ เช้าวันที่ · B78 วงเงินสำรอง
 * แผ่น "บัญชีผู้จัดการ": A รหัส B วันที่ C ชนิด(ออก/ยอดจริง/เติม/เข้าจริงเดือน [B = วันที่ 1 ของเดือน, E = 'acct:' + เลขท้ายบัญชี] · เข้าจริง = แบบรายวันเดิม เลิกใช้) D ประเภท E ร้าน F ช่าง G จำนวน H รายละเอียด I สถานะ J ผู้บันทึก K บันทึกเมื่อ L ลิงก์สลิป M ยอดควรมีตอนกรอก */
const SH_BANK = 'บัญชีผู้จัดการ', BANK_FROM = 'บัญชีผู้จัดการ';
const BANK_GIVE = 'ส่วนตัว: ให้', BANK_ADV = 'ส่วนตัว: เบิก';
// ไม่ใช่รายจ่ายร้าน (ไม่เข้า P&L) · 'ส่วนตัว (ไม่ใช่ร้าน)' = ประเภทเก่าก่อนแยก ให้/เบิก (ยังรับได้ แต่ไม่แสดงให้เลือก)
const BANK_OTHER = [BANK_GIVE, BANK_ADV, 'ส่งเงินให้ owner', 'ส่วนตัว (ไม่ใช่ร้าน)'];
// ประเภทเพิ่มเฉพาะบัญชีผู้จัดการ (ค่าใช้จ่ายร้าน) → ลงแผ่นรายจ่ายเป็น อื่นๆ (P&L มีคอลัมน์ตายตัว) รายละเอียดขึ้นต้นด้วยชื่อประเภท
const BANK_EXTRA = { 'ค่าน้ำมัน': 'อื่นๆ', 'ค่าทางด่วน': 'อื่นๆ' };
const FLOAT_LOW = 700;
const SLIP_FROM = '2026-11-06'; // วันแรกที่ช่างส่งสลิปเข้า OA จริง — การเทียบ โอนที่กรอก กับ สลิป เริ่มนับจากวันนี้
const CASH_CONFIRM_FROM = '2026-11-24'; // เงินสดที่มีคนมาเก็บ ตั้งแต่วันนี้ ต้องให้ owner ยืนยันยอดที่ได้รับ (owner สั่ง 24 พ.ย. 69 — ไม่ย้อนหลัง)
const CASH_MAX = { 'โลตัส': 2000 }; // เงินสดลิ้นชักต่อร้านที่ยอมให้ค้าง — เกินนี้เตือนให้นำฝาก (ราม: ดีนเข้าไปเก็บ · Kraft: owner เก็บ จึงไม่ตั้ง) // วงเงินสำรองเหลือต่ำกว่านี้ → เตือน owner ให้เติม
function bankSheet() {
  let s = ss().getSheetByName(SH_BANK); if (s) return s;
  s = ss().insertSheet(SH_BANK); s.getRange('A1:M1').setValues([['รหัส', 'วันที่', 'ชนิด', 'ประเภท', 'ร้าน', 'ช่าง', 'จำนวน', 'รายละเอียด', 'สถานะ', 'ผู้บันทึก', 'บันทึกเมื่อ', 'ลิงก์สลิป', 'ยอดควรมีตอนกรอก']]).setFontWeight('bold'); s.setFrozenRows(1);
  s.getRange('B:B').setNumberFormat('yyyy-mm-dd'); s.getRange('G:G').setNumberFormat('#,##0'); s.getRange('M:M').setNumberFormat('#,##0'); return s;
}
function bankCfg() {
  const s = sh(SH_SET); const v = s.getRange('A75:B78').getValues();
  if (!v[0][0]) { s.getRange('A75:B77').setValues([['บัญชีผู้จัดการ: ร้านที่ลูกค้าโอนเข้า', 'โลตัส'], ['บัญชีผู้จัดการ: ยอดยกมา', ''], ['บัญชีผู้จัดการ: ณ เช้าวันที่', parseYmd(START_DATE)]]); s.getRange('B77').setNumberFormat('yyyy-mm-dd'); return { shop: 'โลตัส', open: null, from: START_DATE, float: null }; }
  return { shop: String(v[0][1]).trim() || 'โลตัส', open: v[1][1] === '' ? null : num(v[1][1]), from: dateKey(v[2][1]) || START_DATE, float: v[3][1] === '' ? null : num(v[3][1]) };
}
function bankRows() {
  return memoRead('bank', () => { const s = ss().getSheetByName(SH_BANK); if (!s || s.getLastRow() < 2) return []; return s.getRange(2, 1, s.getLastRow() - 1, 13).getValues(); }).map((r, i) => ({ row: i + 2, id: String(r[0]), d: dateKey(r[1]), kind: String(r[2]), type: String(r[3]), shop: String(r[4] || ''), name: String(r[5] || ''), amt: num(r[6]), detail: String(r[7] || ''), status: String(r[8] || ''), by: String(r[9] || ''), at: String(r[10] || ''), link: String(r[11] || ''), expect: r[12] === '' ? null : num(r[12]) })).filter(x => x.id);
}
function bankData() {
  const c = bankCfg(); const from = c.from; const fl = c.float != null; const today = ymd(todayBkk());
  const slips = slipRows(x => x.shop === c.shop && x.d >= from && slipCounted(x) && x.amount > 0);
  const pays = dailyPayRows().filter(x => x.paidOn >= from);
  const rows = bankRows(); const live = rows.filter(x => x.status !== 'ยกเลิก' && x.d >= from);
  const outs = live.filter(x => x.kind === 'ออก'), tops = live.filter(x => x.kind === 'เติม');
  const tk = tipTaken(); const tr = dailyRows(r => r.shop === c.shop && r.d >= from && (r.transfer > 0 || tipOf(r, tk) > 0)); // เงินเข้าบัญชีจริง = โอน (หลังหักทิป) + ทิปโอน
  const days = {}; const day = k => days[k] = days[k] || { d: k, in: 0, tip: 0, slip: 0, nIn: 0, pond: 0, out: 0, top: 0, act: null };
  tr.forEach(r => { const o = day(r.d), t = tipOf(r, tk); o.in += r.transfer + t; o.tip += t; });
  slips.forEach(x => { const o = day(x.d); o.slip += x.amount; o.nIn++; });
  pays.forEach(x => { day(x.paidOn).pond += x.amt - x.ded - x.sso; }); // โอนจริง = ค่าแรง − หักเบิก − หัก ปกส.
  outs.forEach(x => { day(x.d).out += x.amt; });
  tops.forEach(x => { day(x.d).top += x.amt; });
  const list = Object.values(days).sort((a, b) => a.d < b.d ? -1 : 1); let bal = c.open || 0;
  list.forEach(o => { bal += (fl ? o.top : o.in) - o.pond - o.out; o.bal = bal; o.warn = o.nIn > 0 && o.slip !== o.in; });
  const sum = k => list.reduce((a, o) => a + o[k], 0);
  const tot = { warn: list.filter(o => o.warn).length, in: sum('in'), pond: sum('pond'), out: sum('out'), top: sum('top') };
  const balance = c.open == null ? null : c.open + (fl ? tot.top : tot.in) - tot.pond - tot.out;
  const checks = rows.filter(x => x.kind === 'ยอดจริง' && x.status !== 'ยกเลิก').slice(-5).reverse().map(x => ({ id: x.id, d: x.d, at: x.at, by: x.by, actual: x.amt, expect: x.expect, diff: x.expect == null ? null : x.amt - x.expect, link: x.link }));
  const out = { ok: true, shop: c.shop, from, open: c.open, balance, tot, days: list.slice().reverse().slice(0, 40), outs: byDateDesc(rows.filter(x => x.kind === 'ออก')).slice(0, 60).map(x => ({ id: x.id, d: x.d, type: x.type, shop: x.shop, name: x.name, amt: x.amt, detail: x.detail, status: x.status, by: x.by, at: x.at, link: x.link })), checks, types: expenseTypes().filter(t => t !== 'โบนัส' && t !== 'ทิปช่าง').concat(Object.keys(BANK_EXTRA), [BANK_GIVE, BANK_ADV, 'ส่งเงินให้ owner']), float: c.float, used: null, mism: [], miss: 0 };
  if (!fl) return out;
  // ---- วงเงินสำรอง ----
  const mNow = today.slice(0, 7); const pers = t => rows.filter(x => x.kind === 'ออก' && x.status !== 'ยกเลิก' && x.type === t && x.d.slice(0, 7) === mNow).reduce((a, x) => a + x.amt, 0); // ทั้งเดือน (รวมก่อนวันเริ่มวงเงิน) — ใช้หักเงินเดือน manager
  out.used = balance == null ? null : c.float - balance; out.give = pers(BANK_GIVE); out.adv = pers(BANK_ADV); out.low = FLOAT_LOW;
  out.tr = transferData(rows, today); // เงินโอนลูกค้า 3 ร้าน (mism/miss รายวันเลิกใช้ — คงไว้เป็นค่าว่างให้หน้าเว็บรุ่นเก่าไม่พัง)
  // รายการเคลื่อนไหวของวงเงิน: เติม (+) · โอนปอน (−, รวมต่อวัน/ช่าง) · รายการออก (−)
  const pg = {}; pays.forEach(x => { const k = x.paidOn + '|' + x.name; const o = pg[k] = pg[k] || { d: x.paidOn, t: 'โอนค่าแรง ' + x.name, amt: 0, n: 0, kind: 'ปอน', link: x.link }; o.amt -= x.amt - x.ded - x.sso; o.n++; });
  const mv = Object.values(pg).map(o => Object.assign(o, { detail: o.n + ' วัน' }))
    .concat(rows.filter(x => x.d >= from && x.kind === 'เติม').map(x => ({ d: x.d, t: 'เติมวงเงิน', amt: x.amt, detail: x.detail, id: x.id, status: x.status, by: x.by, link: x.link, kind: 'เติม', row: x.row })))
    .concat(rows.filter(x => x.d >= from && x.kind === 'ออก').map(x => ({ d: x.d, t: x.type + (x.name ? ' ' + x.name : ''), type: x.type, amt: -x.amt, detail: x.detail, id: x.id, status: x.status, by: x.by, link: x.link, kind: 'ออก', row: x.row })));
  out.moves = byDateDesc(mv).slice(0, 60);
  return out;
}
/** manager ลงรายการออก (โทรขออนุญาต owner แล้ว) · ประเภทร้าน → ลงแผ่นรายจ่ายด้วย (จ่ายจาก บัญชีผู้จัดการ) เพื่อให้ P&L / หักเบิกช่าง ถูก · ส่วนตัว (ให้/เบิก) ไม่เข้า P&L */
function bankOut(a, p) {
  const day = parseYmd(p.date) || todayBkk(); const type = clean(p.type, 30); const amt = num(p.amount); const detail = clean(p.detail, 150);
  const shopType = (expenseTypes().includes(type) && type !== 'โบนัส' && type !== 'ทิปช่าง') || !!BANK_EXTRA[type]; const xType = BANK_EXTRA[type] || type;
  if (!(amt > 0)) return { ok: false, msg: 'ใส่จำนวนเงิน' };
  if (!shopType && !BANK_OTHER.includes(type)) return { ok: false, msg: 'ประเภทไม่ถูกต้อง' };
  if (!detail) return { ok: false, msg: 'ใส่รายละเอียด (ใช้ทำอะไร)' };
  const shop = shopType ? clean(p.shop, 20) : ''; if (shopType && !shops().find(s => s.name === shop)) return { ok: false, msg: 'เลือกร้าน' };
  const name = type === 'เบิกช่าง' || type === 'ค่าแรงพิเศษ' ? clean(p.name, 30) : ''; if (type === 'เบิกช่าง' && !name) return { ok: false, msg: 'เบิกช่าง ต้องเลือกชื่อช่าง' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    let link = ''; if (p.image) { const f = saveImage(p.image, 'บัญชีผู้จัดการ ' + ym(day), ymd(day) + ' ' + type + ' ' + money(amt), false); if (f) link = f.url; }
    const id = 'B' + seq('B_SEQ'); const s = bankSheet();
    s.appendRow([id, day, 'ออก', type, shop, name, amt, detail, 'บันทึก', a.name, nowText(), link, '']);
    if (shopType) { const x = sh(SH_EXP); const row = x.getLastRow() + 1; x.getRange(row, 1, 1, X_LINK).setValues([[day, shop, xType, name, amt, (BANK_EXTRA[type] ? type + ': ' : '') + detail + ' [#' + id + ']', a.name, link]]); x.getRange(row, X_FROM).setValue(BANK_FROM); x.getRange(row, X_DATE).setNumberFormat('yyyy-mm-dd'); }
    if (type === 'เบิกช่าง') pushBarber(name, '📝 บันทึกเบิกล่วงหน้า ' + money(amt) + ' บาท (' + ymd(day) + ') ' + ((barberByName(name) || {}).daily ? 'จะหักจากค่าแรงรายวัน วันละ ' + ADV_PER_DAY + ' · ที่เหลือหักสิ้นเดือน' : 'จะหักจากค่าแรงสิ้นเดือน'));
    clearMemo();
    return { ok: true, msg: 'บันทึก #' + id + ' ' + type + ' ' + money(amt) + ' บาท', data: bankData() };
  } finally { lock.releaseLock(); }
}
/** ยกเลิกรายการ (ลงผิด) — สถานะ ยกเลิก + ลบแถวรายจ่ายที่ผูกไว้ (ล้างค่า ไม่ลบแถว เพื่อไม่กระทบสูตร) · รายการออก = manager ยกเลิก · รายการเติม = owner ยกเลิก */
function bankCancel(a, p) {
  const own = a.role === 'owner';
  const id = clean(p.id, 12); const r = bankRows().find(x => x.id === id); if (!r) return { ok: false, msg: 'ไม่พบรายการ' };
  if (r.kind !== 'ออก' && r.kind !== 'เติม') return { ok: false, msg: 'รายการนี้ยกเลิกไม่ได้' };
  if (r.kind === 'ออก' && own) return { ok: false, msg: 'owner ดูอย่างเดียว — ให้ manager ยกเลิก' };
  if (r.kind === 'เติม' && !own) return { ok: false, msg: 'รายการเติมวงเงิน ให้ owner ยกเลิก' };
  if (r.status === 'ยกเลิก') return { ok: false, msg: 'ยกเลิกไปแล้ว' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const s = bankSheet(); s.getRange(r.row, 9).setValue('ยกเลิก'); s.getRange(r.row, 11).setValue(r.at + ' · ยกเลิกโดย ' + a.name + ' ' + nowText());
    if (r.kind === 'ออก') { const x = sh(SH_EXP); const tag = '[#' + id + ']'; const n = x.getLastRow() - 1;
      if (n > 0) x.getRange(2, X_DETAIL, n, 1).getValues().forEach((v, i) => { if (String(v[0]).indexOf(tag) >= 0) { x.getRange(i + 2, 1, 1, X_LINK).clearContent(); x.getRange(i + 2, X_FROM).clearContent(); } }); }
    clearMemo();
    return { ok: true, msg: 'ยกเลิก #' + id + ' แล้ว', data: bankData() };
  } finally { lock.releaseLock(); }
}
/** กรอกยอดจริงจากแอปธนาคาร → เก็บยอดควรมี ณ ตอนนั้น เพื่อดูส่วนต่าง */
function bankCheck(a, p) {
  if (p.amount === '' || p.amount == null || !isFinite(Number(p.amount))) return { ok: false, msg: 'ใส่ยอดในแอปธนาคาร' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const exp = bankData().balance; const today = todayBkk();
    let link = ''; if (p.image) { const f = saveImage(p.image, 'บัญชีผู้จัดการ ' + ym(today), ymd(today) + ' ยอดจริง', false); if (f) link = f.url; }
    const id = 'B' + seq('B_SEQ'); bankSheet().appendRow([id, today, 'ยอดจริง', '', '', '', num(p.amount), '', 'บันทึก', a.name, nowText(), link, exp == null ? '' : exp]);
    const d = exp == null ? null : num(p.amount) - exp;
    return { ok: true, msg: d == null ? 'บันทึกยอดจริงแล้ว (ยังไม่ได้ตั้งยอดยกมา)' : d === 0 ? 'ยอดตรง ✓' : 'ส่วนต่าง ' + (d > 0 ? '+' : '') + money(d) + ' บาท', data: bankData() };
  } finally { lock.releaseLock(); }
}
/** owner ตั้งยอดยกมา (ยอดในบัญชี ณ เช้าวันที่ …) */
function bankOpen(p) {
  const d = parseYmd(p.date); if (!d) return { ok: false, msg: 'วันที่ไม่ถูกต้อง' }; if (p.amount === '' || !isFinite(Number(p.amount))) return { ok: false, msg: 'ใส่ยอด' };
  bankCfg(); const s = sh(SH_SET); s.getRange('B76').setValue(num(p.amount)); s.getRange('B77').setValue(d).setNumberFormat('yyyy-mm-dd');
  return { ok: true, msg: 'ตั้งยอดยกมา ' + money(p.amount) + ' ณ เช้า ' + p.date, data: bankData() };
}

/* ---------- วงเงินสำรอง (owner) ---------- */
/** owner เริ่ม/แก้วงเงินสำรอง: วงเงิน X (B78) · ยอดตั้งต้น open (B76) ณ เช้าวันที่ D (B77 = วันแรกที่เงินโอนลูกค้าเข้าบัญชี owner) · amount ว่าง = กลับไปแบบเดิม */
function bankFloat(p) {
  bankCfg(); const s = sh(SH_SET);
  if (p.amount === '' || p.amount == null) { s.getRange('B78').clearContent(); clearMemo(); return { ok: true, msg: 'ปิดวงเงินสำรอง (กลับไปแบบบัญชีผู้จัดการ)', data: bankData() }; }
  const amt = num(String(p.amount).replace(/,/g, '')); const d = parseYmd(p.date);
  if (!(amt > 0)) return { ok: false, msg: 'ใส่วงเงิน' }; if (!d) return { ok: false, msg: 'วันที่ไม่ถูกต้อง (ปปปป-ดด-วว)' };
  const open = p.open === '' || p.open == null ? amt : num(String(p.open).replace(/,/g, '')); if (!(open >= 0)) return { ok: false, msg: 'ยอดในบัญชีผู้จัดการไม่ถูกต้อง' }; // ยอดตั้งต้น = เงินที่อยู่ในบัญชีผู้จัดการ ณ เช้าวันเริ่ม (ไม่จำเป็นต้องเท่าวงเงิน)
  s.getRange('A78').setValue('วงเงินสำรองผู้จัดการ (เว้นว่าง = ยังไม่ใช้)'); s.getRange('B76').setValue(open); s.getRange('B77').setValue(d).setNumberFormat('yyyy-mm-dd'); s.getRange('B78').setValue(amt);
  clearMemo();
  return { ok: true, msg: 'วงเงินสำรอง ' + money(amt) + ' บาท · ตั้งต้น ' + money(open) + ' ณ เช้า ' + ymd(d), data: bankData() };
}
/** owner เติมวงเงิน (โอนให้ manager แล้ว) → ไลน์แจ้ง manager */
function bankTopup(a, p) {
  const amt = num(String(p.amount == null ? '' : p.amount).replace(/,/g, '')); if (!(amt > 0)) return { ok: false, msg: 'ใส่จำนวนเงินที่เติม' };
  if (bankCfg().float == null) return { ok: false, msg: 'ยังไม่ได้ตั้งวงเงินสำรอง (รายงาน › ตั้งค่า)' };
  const day = parseYmd(p.date) || todayBkk();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    let link = ''; if (p.image) { const f = saveImage(p.image, 'บัญชีผู้จัดการ ' + ym(day), ymd(day) + ' เติมวงเงิน ' + money(amt), false); if (f) link = f.url; }
    const id = 'B' + seq('B_SEQ'); bankSheet().appendRow([id, day, 'เติม', '', '', '', amt, clean(p.detail, 150), 'บันทึก', a.name, nowText(), link, '']);
    clearMemo(); const data = bankData();
    try { pushAdmins('💼 owner เติมวงเงินสำรอง ' + money(amt) + ' บาท\nคงเหลือในระบบ ' + money(data.balance) + ' บาท', ['office']); } catch (e) {}
    return { ok: true, msg: 'เติม ' + money(amt) + ' บาท · คงเหลือ ' + money(data.balance), data };
  } finally { lock.releaseLock(); }
}
/** เงินโอนลูกค้าทุกร้าน (เข้าบัญชี owner) — เทียบ โอน+ทิป ที่ manager กรอก กับสลิปที่ช่างส่ง + ผู้รับบนสลิป + เงินเข้าบัญชีจริงรายเดือน
 *  ร้านนับตั้งแต่วันที่เริ่มรับโอนเข้าบัญชี owner (ตั้งค่า D80:D82) · วันนี้ที่ manager ยังไม่กรอกยอดไม่นับ (กันเตือนก่อนปิดร้าน)
 *  เทียบระดับ ร้าน/วัน (ลูกค้าจ่ายรวมให้ช่าง 2 คน สลิปอยู่กับช่างคนเดียว แต่ยอดรวมร้านต้องตรง) */
function transferData(bRows, today) {
  const pc = payCfg(); const S = shops().map(s => s.name); const tk = tipTaken(); const mNow = today.slice(0, 7);
  const fromOf = s => (pc.shops[s] ? pc.shops[s].from : START_DATE), acctOf = s => (pc.shops[s] && pc.shops[s].acct) || s;
  const m = {}; const cell = (d, s) => m[d + '|' + s] = m[d + '|' + s] || { d, shop: s, in: 0, slip: 0, n: 0, ent: false, who: {} };
  dailyRows(r => r.d >= fromOf(r.shop)).forEach(r => { const o = cell(r.d, r.shop), v = r.transfer + tipOf(r, tk); o.ent = true; o.in += v; o.who[r.name] = (o.who[r.name] || 0) + v; });
  prodRows(r => !r.cash && r.d >= fromOf(r.shop)).forEach(r => { const o = cell(r.d, r.shop); o.ent = true; o.in += r.amt; o.who[r.name] = (o.who[r.name] || 0) + r.amt; }); // ขายผลิตภัณฑ์ที่รับโอน
  slipRows(x => x.d >= fromOf(x.shop) && slipCounted(x) && x.amount > 0).forEach(x => { const o = cell(x.d, x.shop); o.slip += num(x.amount); o.n++; o.who[x.name] = (o.who[x.name] || 0) - num(x.amount); });
  const cells = Object.keys(m).map(k => m[k]).filter(o => S.includes(o.shop) && (o.ent || o.d < today) && (o.in || o.slip));
  const inM = (ymStr, s) => cells.filter(o => o.shop === s && o.d.slice(0, 7) === ymStr);
  const sum = (a, k) => a.reduce((t, o) => t + o[k], 0);
  // เทียบกับสลิปได้ตั้งแต่วันที่ช่างเริ่มส่งสลิปเข้า OA (SLIP_FROM) — ก่อนหน้านั้นไม่มีสลิปในระบบ ไม่นับว่าไม่ตรง
  const sf = s => fromOf(s) > SLIP_FROM ? fromOf(s) : SLIP_FROM;
  const byShop = S.map(s => { const c = inM(mNow, s).filter(o => o.d >= sf(s)); return { shop: s, acct: acctOf(s), from: sf(s), in: sum(c, 'in'), slip: sum(c, 'slip') }; });
  const bad = cells.filter(o => o.d >= sf(o.shop) && o.in !== o.slip).sort((a, b) => a.d < b.d ? 1 : a.d > b.d ? -1 : 0).slice(0, 30).map(o => ({ d: o.d, shop: o.shop, in: o.in, slip: o.slip, names: Object.keys(o.who).filter(n => o.who[n]) }));
  const wrong = slipRows(x => x.d >= fromOf(x.shop) && slipCounted(x) && slipBadPay(x)).slice(-30).reverse().map(x => ({ d: x.d, shop: x.shop, name: x.name, amount: x.amount, link: x.link, row: x.row, payee: x.payee }));
  // ---- รายเดือน ต่อบัญชี ----
  const accts = []; S.forEach(s => { const a = acctOf(s); let o = accts.find(x => x.acct === a); if (!o) accts.push(o = { acct: a, shops: [] }); o.shops.push(s); });
  const acts = bRows.filter(x => x.kind === 'เข้าจริงเดือน' && x.status !== 'ยกเลิก');
  const bankCash = cashRows().filter(x => /โอน/.test(x.method)); // เงินสดร้านที่ช่างฝาก/โอนเข้าธนาคาร (เมนู เก็บเงินสด › โอนเข้าธนาคาร) — เข้าบัญชีร้านเดียวกัน จึงนับรวมในยอดที่ควรเข้า
  const mk = ymStr => ({ ym: ymStr, accts: accts.map(a => { const tr = a.shops.reduce((t, s) => t + sum(inM(ymStr, s), 'in'), 0), cash = bankCash.filter(x => x.d.slice(0, 7) === ymStr && a.shops.includes(x.shop) && x.d >= fromOf(x.shop)).reduce((t, x) => t + x.amt, 0), exp = tr + cash; const r = acts.filter(x => x.d.slice(0, 7) === ymStr && x.shop === 'acct:' + a.acct).pop(); const act = r ? r.amt : null; return { acct: a.acct, shops: a.shops, tr, cash, exp, act, diff: act == null ? null : act - exp }; }) });
  const months = []; for (let d = parseYmd(mNow + '-01'), i = 0; i < 6; i++) { d.setMonth(d.getMonth() - 1); const k = ym(d); if (k < START_DATE.slice(0, 7)) break; months.push(mk(k)); } // เดือนที่ปิดแล้ว ล่าสุดก่อน
  const missM = months.filter(o => o.accts.some(a => a.act == null && a.exp > 0)).map(o => o.ym);
  const diffM = []; months.forEach(o => o.accts.forEach(a => { if (a.diff) diffM.push({ ym: o.ym, acct: a.acct, shops: a.shops, exp: a.exp, act: a.act, diff: a.diff }); }));
  return { ym: mNow, byShop, bad, wrong, months, cur: mk(mNow), missM, diffM, set: pc.names.length > 0 };
}
/** owner กรอกเงินเข้าบัญชีจริงของทั้งเดือน ต่อบัญชี (จากแอปธนาคาร) → เทียบกับ โอน+ทิป ที่ manager กรอก + เงินสดที่ช่างฝากเข้าธนาคาร · ไม่ตรง = ไลน์แจ้ง manager · กรอกซ้ำ = แก้
 *  p.ym = 'yyyy-MM' (เดือนที่ปิดแล้วเท่านั้น) · p.items = [{ acct, amount }] */
function bankActual(a, p) {
  const today = ymd(todayBkk()); const ymStr = String(p.ym || ''); if (!/^\d{4}-\d{2}$/.test(ymStr)) return { ok: false, msg: 'เลือกเดือน' };
  if (ymStr >= today.slice(0, 7)) return { ok: false, msg: 'กรอกได้เมื่อจบเดือนแล้ว (วันที่ 1 ของเดือนถัดไป)' }; if (ymStr < START_DATE.slice(0, 7)) return { ok: false, msg: 'ก่อนวันเริ่มระบบ' };
  const items = (Array.isArray(p.items) ? p.items : []).map(x => ({ acct: clean(x.acct, 20), v: String(x.amount == null ? '' : x.amount).replace(/,/g, '').trim() })).filter(x => x.v !== '');
  if (!items.length) return { ok: false, msg: 'ใส่ยอดเงินเข้าบัญชี' }; if (items.some(x => !isFinite(Number(x.v)) || Number(x.v) < 0)) return { ok: false, msg: 'ยอดเงินไม่ถูกต้อง' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const mo = (transferData(bankRows(), today).months.find(o => o.ym === ymStr) || { accts: [] }).accts; const s = bankSheet(); const first = parseYmd(ymStr + '-01'); const res = [];
    for (const it of items) { const ac = mo.find(x => x.acct === it.acct); if (!ac) return { ok: false, msg: 'ไม่พบบัญชี ' + it.acct }; }
    items.forEach(it => { const ac = mo.find(x => x.acct === it.acct), amt = num(it.v);
      bankRows().filter(x => x.kind === 'เข้าจริงเดือน' && x.d.slice(0, 7) === ymStr && x.shop === 'acct:' + it.acct && x.status !== 'ยกเลิก').forEach(x => { s.getRange(x.row, 9).setValue('ยกเลิก'); s.getRange(x.row, 11).setValue(x.at + ' · แก้โดย ' + a.name + ' ' + nowText()); });
      s.appendRow([ 'B' + seq('B_SEQ'), first, 'เข้าจริงเดือน', '', 'acct:' + it.acct, '', amt, ac.shops.join(' + '), 'บันทึก', a.name, nowText(), '', ac.exp]); clearMemo();
      res.push({ acct: it.acct, shops: ac.shops, amt, exp: ac.exp, diff: amt - ac.exp }); });
    const bad = res.filter(x => x.diff);
    if (bad.length) try { pushAdmins('⚠️ เงินเข้าบัญชีจริง ' + ymStr + ' ไม่ตรง\n' + bad.map(x => 'บัญชี …' + x.acct + ' (' + x.shops.join(' + ') + ')\nเข้าจริง ' + money(x.amt) + ' · ระบบ (โอนลูกค้า + เงินสดฝากธนาคาร) ' + money(x.exp) + ' → ' + (x.diff < 0 ? 'ขาด ' : 'เกิน ') + money(Math.abs(x.diff))).join('\n') + '\nไล่ดูรายวันที่ บันทึก › เงิน / กรอกยอด', ['office'], null, true); } catch (e) {}
    return { ok: true, msg: ymStr + ': ' + res.map(x => '…' + x.acct + (x.diff ? ' ' + (x.diff > 0 ? 'เกิน ' : 'ขาด ') + money(Math.abs(x.diff)) : ' ตรง ✓')).join(' · ') + (bad.length ? ' — แจ้ง manager ทางไลน์แล้ว' : ''), data: bankData() };
  } finally { lock.releaseLock(); }
}
/** owner สลับรายการส่วนตัวของ manager: ให้ ↔ เบิก */
function bankRetype(p) {
  const id = clean(p.id, 12); const r = bankRows().find(x => x.id === id); if (!r || r.kind !== 'ออก' || r.status === 'ยกเลิก') return { ok: false, msg: 'ไม่พบรายการ' };
  if (r.type !== BANK_GIVE && r.type !== BANK_ADV) return { ok: false, msg: 'สลับได้เฉพาะรายการส่วนตัว' };
  const t = r.type === BANK_GIVE ? BANK_ADV : BANK_GIVE; bankSheet().getRange(r.row, 4).setValue(t); clearMemo();
  return { ok: true, msg: '#' + id + ' → ' + t, data: bankData() };
}

/* ---------- ร้านช่างปิ๊ก (ร้านที่บ้านของ manager ตัดเอง) ----------
 * owner ดูจำนวนหัว + ยอดเงินต่อวัน (นับตั้งแต่ 1 พ.ย. 69) — ไม่เข้ายอด/ค่าแรง/กำไรของ 3 ร้าน
 * แผ่น "ร้านช่างปิ๊ก": A วันที่ B หัว C ยอดเงิน D สถานะ(เปิด/ไม่ได้เปิด) E หมายเหตุ F ผู้บันทึก G บันทึกเมื่อ · 1 แถว/วัน */
const SH_HOME = 'ร้านช่างปิ๊ก';
function homeSheet() {
  let s = ss().getSheetByName(SH_HOME); if (s) return s;
  s = ss().insertSheet(SH_HOME); s.getRange('A1:G1').setValues([['วันที่', 'หัว', 'ยอดเงิน', 'สถานะ', 'หมายเหตุ', 'ผู้บันทึก', 'บันทึกเมื่อ']]).setFontWeight('bold'); s.setFrozenRows(1);
  s.getRange('A:A').setNumberFormat('yyyy-mm-dd'); s.getRange('B:B').setNumberFormat('0'); s.getRange('C:C').setNumberFormat('#,##0'); return s;
}
function homeRows() {
  return memoRead('home', () => { const s = ss().getSheetByName(SH_HOME); if (!s || s.getLastRow() < 2) return []; return s.getRange(2, 1, s.getLastRow() - 1, 7).getValues(); }).map((r, i) => ({ row: i + 2, d: dateKey(r[0]), heads: num(r[1]), sales: r[2] === '' ? null : num(r[2]), closed: String(r[3]) === 'ไม่ได้เปิด', note: String(r[4] || ''), by: String(r[5] || ''), at: String(r[6] || '') })).filter(x => x.d >= START_DATE);
}
function homeData() {
  const rows = homeRows(); const today = todayBkk(); const map = {}; rows.forEach(x => map[x.d] = x);
  const days = []; for (let i = 0; i < 30; i++) { const d = ymd(new Date(today.getFullYear(), today.getMonth(), today.getDate() - i)); if (d < START_DATE) break; const x = map[d]; days.push({ d, heads: x ? x.heads : null, sales: x ? x.sales : null, closed: x ? x.closed : false, note: x ? x.note : '' }); }
  const ymStr = ymd(today).slice(0, 7); const m = rows.filter(x => x.d.slice(0, 7) === ymStr);
  return { ok: true, days, month: { ym: ymStr, heads: m.reduce((a, x) => a + (x.closed ? 0 : x.heads), 0), sales: m.reduce((a, x) => a + (x.closed ? 0 : x.sales || 0), 0), open: m.filter(x => !x.closed && x.heads > 0).length, recorded: m.length } };
}
/** manager บันทึกจำนวนหัวของวันนั้น (บันทึกซ้ำวันเดิม = แก้) · closed = ไม่ได้เปิด */
function homeSave(a, p) {
  if (a.role === 'owner') return { ok: false, msg: 'owner ดูอย่างเดียว — ให้ manager บันทึก' };
  const day = parseYmd(p.date); if (!day) return { ok: false, msg: 'วันที่ไม่ถูกต้อง' }; if (ymd(day) > ymd(todayBkk())) return { ok: false, msg: 'บันทึกล่วงหน้าไม่ได้' };
  const closed = !!p.closed; const heads = closed ? 0 : Math.round(num(p.heads)); const sales = closed ? 0 : (p.sales === '' || p.sales == null ? '' : num(String(p.sales).replace(/,/g, '')));
  if (!closed && (p.heads === '' || p.heads == null || heads < 0)) return { ok: false, msg: 'ใส่จำนวนหัว (0 ได้)' };
  if (!closed && sales !== '' && sales < 0) return { ok: false, msg: 'ยอดเงินไม่ถูกต้อง' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const s = homeSheet(); const cur = homeRows().find(x => x.d === ymd(day)); const row = cur ? cur.row : s.getLastRow() + 1;
    s.getRange(row, 1, 1, 7).setValues([[day, heads, sales, closed ? 'ไม่ได้เปิด' : 'เปิด', clean(p.note, 100), a.name, nowText()]]); s.getRange(row, 1).setNumberFormat('yyyy-mm-dd');
    return { ok: true, msg: 'ร้านช่างปิ๊ก ' + ymd(day).slice(5) + ': ' + (closed ? 'ไม่ได้เปิด' : heads + ' หัว' + (sales !== '' ? ' · ' + money(sales) + ' บาท' : '')) + (cur ? ' (แก้แล้ว)' : ''), data: homeData() };
  } finally { lock.releaseLock(); }
}

/* ---------- ขายผลิตภัณฑ์ (แป้ง ปอมเมด ฯลฯ) — ผู้จัดการกรอกในหน้า กรอกยอด (owner สั่ง 27 พ.ย.) ----------
 * แผ่น "ขายผลิตภัณฑ์": A วันที่ B ร้าน C ช่าง D สินค้า E ชิ้น F ยอด G รับเงิน (สด/โอน) H ผู้บันทึก I เวลา J key (สูตร ร้าน|เดือน — แผ่น กำไรขาดทุน คอลัมน์ P ใช้)
 * รายการสินค้า: ตั้งค่า!I60:K69 (ชื่อ / ราคา / ค่าคอมต่อชิ้น — ว่าง = 50)
 * - ค่าสินค้าไม่เข้ายอดตัด/หัว/ค่าแรง · เป็นรายได้ร้าน (กำไรขาดทุน)
 * - ค่าคอม: ช่างหยิบเงินสดเอง (เมนู หยิบเงินสด › ขายผลิตภัณฑ์ = รายจ่าย ขายผลิตภัณฑ์) · ระบบเทียบ ชิ้น × ค่าคอม กับที่ช่างกด แบบสะสม (หยิบวันถัดไปได้ เหมือนทิป)
 * - เงินสดลิ้นชัก: + ยอดที่รับเป็นเงินสด · สลิป: ยอดที่รับโอนนับรวมกับโอนของช่างคนนั้น */
const SH_PROD = 'ขายผลิตภัณฑ์', P_ROW0 = 60, P_ROWS = 10, PROD_COM = 50;
function prodSheet() {
  let s = ss().getSheetByName(SH_PROD); if (s) return s;
  s = ss().insertSheet(SH_PROD); s.getRange('A1:I1').setValues([['วันที่', 'ร้าน', 'ช่าง', 'สินค้า', 'ชิ้น', 'ยอด', 'รับเงิน', 'ผู้บันทึก', 'เวลา']]).setFontWeight('bold'); s.setFrozenRows(1);
  s.getRange('J1').setFormula('={"key";ARRAYFORMULA(IF(LEN(B2:B),B2:B&"|"&(EOMONTH(A2:A,-1)+1),))}'); s.getRange('A:A').setNumberFormat('yyyy-mm-dd'); s.getRange('F:F').setNumberFormat('#,##0'); return s;
}
function prodList() { const s = sh(SH_SET); if (s.getMaxColumns() < 11) return []; return s.getRange(P_ROW0, 9, P_ROWS, 3).getValues().filter(r => String(r[0]).trim()).map(r => ({ name: String(r[0]).trim(), price: num(r[1]), com: r[2] === '' ? PROD_COM : num(r[2]) })); }
function prodRows(filter) { return memoRead('m:prod', () => { const s = ss().getSheetByName(SH_PROD); if (!s || s.getLastRow() < 2) return []; return s.getRange(2, 1, s.getLastRow() - 1, 9).getValues().map((r, i) => (r.__row = i + 2, r)); })
  .filter(r => r[0] !== '' && String(r[2]).trim()).map(r => ({ row: r.__row, d: dateKey(r[0]), shop: String(r[1]).trim(), name: String(r[2]).trim(), item: String(r[3]).trim(), qty: num(r[4]), amt: num(r[5]), cash: String(r[6]).trim() !== 'โอน', by: String(r[7] || ''), at: tStr(r[8]) }))
  .filter(x => x.d >= START_DATE && (!filter || filter(x))); }
function prodComOf(item) { const p = prodList().find(x => x.name === item); return p ? p.com : PROD_COM; }
/** ค่าคอมค้างหยิบ ต่อร้าน/ช่าง (สะสมตั้งแต่วันเริ่มระบบ) — owed = Σ ชิ้น × ค่าคอม · taken = Σ ที่ช่างกด ขายผลิตภัณฑ์ · skip = วันที่ไม่นับ owed (หน้ากรอกยอดคิดของวันนั้นสดจากหน้าจอ) */
function prodDue(skipDay) {
  const today = ymd(todayBkk()), cut = ymd(new Date(todayBkk().getTime() - 86400000)); const m = {}, o = k => m[k] = m[k] || { owed: 0, must: 0, taken: 0, day: 0, takeDay: 0, takenOld: 0 };
  prodRows().forEach(r => { const x = o(r.shop + '|' + r.name), c = r.qty * prodComOf(r.item); if (r.d === skipDay) x.day += c; else x.owed += c; if (r.d < cut) x.must += c; });
  expenseRows().forEach(e => { if (e.type !== 'ขายผลิตภัณฑ์' || !e.name) return; const x = o(e.shop + '|' + e.name); x.taken += e.amt; if (e.d === skipDay) x.takeDay += e.amt; if (e.d < today) x.takenOld += e.amt; });
  // over = ช่างกดหยิบเกินรายการขาย · overOld = นับเฉพาะที่กดก่อนวันนี้ (ที่กดวันนี้รอผู้จัดการกรอกตอนปิดยอดก่อน = เหลือง ยังไม่ขึ้น "ต้องดู" — owner สั่ง 27 พ.ย.)
  Object.keys(m).forEach(k => { const x = m[k], all = x.owed + x.day; x.due = all - x.taken; x.overdue = Math.max(0, x.must - x.taken); x.over = Math.max(0, x.taken - all); x.overOld = Math.max(0, x.takenOld - all); });
  return m;
}
function prodCashOf(day, shop) { return prodRows(r => r.d === day && r.shop === shop && r.cash).reduce((a, r) => a + r.amt, 0); }
function prodGet(day, shop) {
  const due = prodDue(day); const com = {}; Object.keys(due).forEach(k => { const [s, n] = k.split('|'); if (s === shop) com[n] = { other: due[k].owed - (due[k].taken - due[k].takeDay), takeDay: due[k].takeDay, overdue: due[k].overdue }; }); // other = ค้างจากวันอื่น (ไม่รวมที่กดในวันนี้ของหน้า)
  return { list: prodList(), rows: prodRows(r => r.d === day && r.shop === shop).map(r => ({ name: r.name, item: r.item, qty: r.qty, amt: r.amt, cash: r.cash })), com, takeToday: expenseRows().filter(e => e.d === day && e.shop === shop && e.type === 'ขายผลิตภัณฑ์').map(e => ({ name: e.name, amt: e.amt, at: e.at })) };
}
/** ตรวจรายการขาย (ก่อนบันทึกอะไรทั้งนั้น) → { ok, items } */
function prodCheck(p) {
  if (!Array.isArray(p.products)) return { ok: true, items: null };
  const items = []; for (const r of p.products) {
    const name = clean(r.name, 30), item = clean(r.item, 60), qty = num(r.qty), amt = num(r.amt), pay = r.cash === false || r.pay === 'โอน' ? 'โอน' : 'สด';
    if (!name && !item && !qty && !amt) continue;
    if (!name || !item) return { ok: false, msg: 'ขายผลิตภัณฑ์: เลือกช่างและสินค้าให้ครบ' };
    if (!(qty > 0) || Math.round(qty) !== qty) return { ok: false, msg: 'ขายผลิตภัณฑ์: จำนวนชิ้นของ ' + name + ' ไม่ถูกต้อง' };
    if (!(amt >= 0)) return { ok: false, msg: 'ขายผลิตภัณฑ์: ยอดของ ' + name + ' ไม่ถูกต้อง' };
    items.push({ name, item, qty, amt, pay });
  }
  return { ok: true, items };
}
/** แทนรายการขายของ วัน/ร้าน ทั้งชุด (แถวเดิมเขียนทับ ที่เหลือล้างทิ้ง — ไม่ลบแถว) */
function prodSave(a, day, shop, items) {
  if (!items) return 0; const s = prodSheet(); clearMemo(); const old = prodRows(r => r.d === day && r.shop === shop).map(r => r.row); const at = hm(new Date()); const dt = parseYmd(day);
  items.forEach((x, i) => { const row = i < old.length ? old[i] : s.getLastRow() + 1; s.getRange(row, 1, 1, 9).setValues([[dt, shop, x.name, x.item, x.qty, x.amt, x.pay, a.name, at]]); s.getRange(row, 1).setNumberFormat('yyyy-mm-dd'); s.getRange(row, 9).setNumberFormat('@'); });
  old.slice(items.length).forEach(row => s.getRange(row, 1, 1, 9).clearContent());
  clearMemo(); return items.length;
}
