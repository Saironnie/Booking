// ═══════════════════════════════════════════════════════════════
// LIWLIWA BEACH HOUSE — Google Apps Script (v5 — OWNER-ONLY ACCESS)
//
// The standalone Staff app has been removed. The Owner app is now the
// only staff-facing client, and OWNER_PIN is the only write credential.
// ("isStaff" is kept as an internal variable name in a few places below
// since it's used widely as a "not-a-guest" check — it's simply equal
// to isOwner now.)
//
// Security hardening applied:
//   1. Financial fields (rate/total) stripped server-side for guest requests
//   2. Guest price/status/payment computed server-side
//   3. Atomic multi-night conflict check (per-night)
//   4. source field is DERIVED from PIN — never trusted from client
//   5. All input fields validated + length-capped server-side
//   6. Date format and range enforced (no past dates, max 30 nights)
//   7. Daily write throttle (max 50 guest submissions/day)
//   8. Safe guest-rollback action (can only delete guest-source rows)
//   9. Editing financial fields (total) requires OWNER_PIN specifically
// ═══════════════════════════════════════════════════════════════

// ─── CONFIGURATION ────────────────────────────────────────────
const OWNER_PIN       = 'Liw2026Owner!';  // ← CHANGE THIS. Full access — you & your wife only.
const MAX_NIGHTS       = 30;       // maximum bookable nights per reservation
const MAX_DAILY_WRITES = 50;       // max guest save requests per calendar day

const SERVER_RATES = {
  weekday: 2500,
  weekend: 3500,
  holiday: 4500,
  holidays: [
    '2026-12-25','2026-01-01','2026-04-09',
    '2026-06-12','2026-11-01','2026-11-30'
  ]
};
// ──────────────────────────────────────────────────────────────

function doGet(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const action = e.parameter.action || 'get';

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['date','unit','guest','contact','checkin','checkout','nights','pax','rate','total','payment','status','note','source','stage','dpamount','dpdue','paymentlog']);
  }

  // ── AUTO-EXPIRY ───────────────────────────────────────────────
  // Runs on every single request (guest availability check, staff
  // refresh, owner dashboard poll — whichever happens first). Any
  // 'Awaiting DP' hold whose deadline has passed with no down
  // payment received is freed automatically. No manual cleanup,
  // no separate trigger to configure, no button to press.
  try { expireStaleHolds(sheet); } catch (err) {}

  // ── Determine access level from PIN (used by 'get' and write actions) ──
  const clientPin  = e.parameter.pin || '';
  const isOwner    = (clientPin === OWNER_PIN);
  // Staff app removed — the owner PIN is the only credential with
  // write access now. "isStaff" is kept as a name (used throughout this
  // file for "staff-level" write access) but it's just an alias for
  // isOwner since there's no separate staff tier anymore.
  const isStaff    = isOwner;
  const isGuest    = !isStaff;

  // ── STATS (small aggregates the dashboard can't derive from 'get') ──
  // Currently just "Expired Today" — every other dashboard number
  // (check-ins, check-outs, awaiting DP, pending/confirmed revenue,
  // occupancy) is computed client-side from the live 'get' response.
  // This one can't be, because auto-expired holds are deleted from the
  // live sheet by design — the count only survives in the audit log.
  if (action === 'stats') {
    if (!isStaff) return output({ status: 'unauthorized', message: 'Invalid PIN.' });
    const statType = String(e.parameter.type || 'expired').toLowerCase().trim();

    // ── type=expired (default, unchanged from v1) ──────────────────
    // Powers the "Expired Today" dashboard card. Kept as the default
    // when no ?type= is passed, so any old client calling plain
    // action=stats keeps working exactly as before.
    if (statType === 'expired') {
      let expiredToday = 0;
      try {
        const logSheet = getExpiredLogSheet();
        const lastRow  = logSheet.getLastRow();
        if (lastRow > 1) {
          const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Manila', 'yyyy-MM-dd');
          const dates = logSheet.getRange(2, 2, lastRow - 1, 1).getValues(); // column B = expiredDate
          expiredToday = dates.filter(row => String(row[0]).trim() === todayStr).length;
        }
      } catch (err) {}
      return output({ expiredToday });
    }

    // ── type=monthly (owner-only) ───────────────────────────────────
    // Cheap lookup against the pre-built "Monthly Revenue" tab instead
    // of scanning the live bookings sheet. This is what makes Reports
    // correct for ANY month — including ones outside the ~6-month
    // window the app's normal 'get' calls fetch — without the client
    // ever pulling raw booking rows for that month.
    if (statType === 'monthly') {
      if (!isOwner) return output({ status: 'unauthorized', message: 'Only the owner can view revenue.' });

      const year  = parseInt(e.parameter.year)  || new Date().getFullYear();
      const month = Math.min(Math.max(parseInt(e.parameter.month) || (new Date().getMonth() + 1), 1), 12); // 1-12
      const unit  = sanitizeEnum(e.parameter.unit, ['a', 'b', 'all'], 'all');

      const monthLabel = Utilities.formatDate(new Date(year, month - 1, 1), Session.getScriptTimeZone() || 'Asia/Manila', 'MMMM yyyy');
      const unitLabel  = unit === 'all' ? 'All Units' : 'Unit ' + unit.toUpperCase();

      let found = null;
      try {
        const rpt = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Monthly Revenue');
        if (rpt) {
          const data = rpt.getDataRange().getValues();
          for (let r = 1; r < data.length; r++) {
            if (String(data[r][0]).trim() === monthLabel && String(data[r][1]).trim() === unitLabel) {
              found = {
                bookings: Number(data[r][2]) || 0,
                nights:   Number(data[r][3]) || 0,
                paid:     Number(data[r][4]) || 0,
                partial:  Number(data[r][5]) || 0,
                unpaid:   Number(data[r][6]) || 0,
                total:    Number(data[r][7]) || 0
              };
              break;
            }
          }
        }
      } catch (err) {}

      // Fallback: the "Monthly Revenue" tab might not exist yet (fresh
      // deployment), might not have this particular month yet, or might
      // simply be stale if bookings were ever edited directly in the
      // sheet UI. Rather than show zeros in that case, compute this one
      // month's numbers directly from the live bookings sheet — still
      // cheap, since it's a single pass filtered to one month.
      if (!found) {
        found = computeMonthlyStatsLive(sheet, year, month, unit);
      }

      const daysInMonth  = new Date(year, month, 0).getDate();
      const unitCount    = unit === 'all' ? 2 : 1;
      const occupancyPct = daysInMonth > 0 ? Math.round((found.nights / (daysInMonth * unitCount)) * 100) : 0;

      return output(Object.assign({ year, month, unit, monthLabel, occupancyPct }, found));
    }

    // ── type=outstanding (owner-only) ───────────────────────────────
    // One pass over the sheet, server-side, returning only the six
    // fields Payments needs per booking (not full rows — no contact,
    // notes, or full payment log). Unlike the client's cached BK
    // object, this always reflects the ENTIRE sheet, so a balance from
    // a booking outside the app's normal fetch window still shows up.
    if (statType === 'outstanding') {
      if (!isOwner) return output({ status: 'unauthorized', message: 'Only the owner can view balances.' });

      const data = sheet.getDataRange().getValues();
      if (data.length <= 1) return output([]);
      const headers = data[0].map(h => normalizeHeader(h));
      const col = {}; headers.forEach((h, i) => { col[h] = i; });

      const seen = new Set();
      const out = [];
      for (let r = 1; r < data.length; r++) {
        const row = data[r];
        if (!row[col['date']]) continue;

        const stage = col['stage'] !== undefined ? String(row[col['stage']] || '').toLowerCase().trim() : 'confirmed';
        if (stage !== 'confirmed' && stage !== 'dp_requested') continue; // pending/cancelled/checked-out aren't "outstanding"

        const unit  = String(row[col['unit']]  || 'a').toLowerCase().trim();
        const guest = String(row[col['guest']] || '').trim();
        let checkin  = row[col['checkin']];
        checkin  = checkin  instanceof Date ? fmtDate(checkin)  : String(checkin  || '').trim();
        let checkout = row[col['checkout']];
        checkout = checkout instanceof Date ? fmtDate(checkout) : String(checkout || '').trim();

        const dedupeKey = unit + '|' + guest + '|' + checkin;
        if (seen.has(dedupeKey)) continue; // one row per night — only count each stay once
        seen.add(dedupeKey);

        const total    = parseFloat(row[col['total']]) || 0;
        const log      = parsePaymentLog(col['paymentlog'] !== undefined ? row[col['paymentlog']] : '');
        const received = log.reduce((s, p) => s + (parseFloat(p.amount) || 0), 0);
        const balance  = Math.max(total - received, 0);
        if (balance <= 0) continue;

        out.push({ unit, guest, checkin, checkout, balance });
      }
      out.sort((a, b) => a.checkin < b.checkin ? -1 : 1);
      return output(out);
    }

    return output({ status: 'error', message: 'Unknown stats type: ' + statType });
  }

  // ── READ (public — no PIN required for basic availability) ──────
  // VULN-FIX: financial fields (rate, total) are stripped unless
  // the request includes a valid OWNER_PIN. Staff PIN and no-PIN
  // requests both receive operational data only.
  if (action === 'get') {
    const data      = sheet.getDataRange().getValues();
    if (data.length <= 1) return output([]);
    const headers   = data[0].map(h => normalizeHeader(h));
    const fromDate  = e.parameter.from || null;
    const toDate    = e.parameter.to   || null;

    // Determine if THIS read request is authorized for financial data.
    // Guests browsing availability get rate/total stripped. Both PIN
    // tiers (owner and staff) are now trusted with money fields —
    // staff has full owner-level visibility into amounts/payment history.
    const includeFinancials = isStaff;

    const rows = data.slice(1)
      .filter(r => r[0])
      // Guests never see cancelled bookings at all — dropping the row here
      // is what makes a cancelled date look "available" again on their
      // calendar, without needing to physically delete the record (staff/
      // owner still see it, so the 🔴 Cancelled color and history survive).
      .filter(r => {
        if (isStaff) return true;
        const stageIdx = headers.indexOf('stage');
        if (stageIdx === -1) return true;
        return String(r[stageIdx] || '').toLowerCase().trim() !== 'cancelled';
      })
      .map(r => {
        const obj = {};
        headers.forEach((h, i) => {
          let val = r[i];
          if (val instanceof Date) {
            val = fmtDate(val);
          } else {
            val = val !== undefined && val !== null ? String(val) : '';
          }
          obj[h] = val;
        });
        // Strip financial fields for non-owner requests
        if (!includeFinancials) {
          obj.rate     = '';
          obj.total    = '';
          obj.dpamount = '';
          obj.dpdue    = '';
        }
        // Review-workflow stage and payment history are operational/
        // financial data — visible to staff/owner, hidden from public/
        // guest reads.
        if (!isStaff) {
          obj.stage       = '';
          obj.dpamount    = '';
          obj.dpdue       = '';
          obj.paymentlog  = '';
        }
        return obj;
      })
      .filter(r => {
        if (!fromDate && !toDate) return true;
        if (fromDate && r.date < fromDate) return false;
        if (toDate   && r.date > toDate)   return false;
        return true;
      });
    return output(rows);
  }

  // ── SAVE ────────────────────────────────────────────────────
  if (action === 'save') {
    // Staff/Owner requires a correct PIN of either tier
    if (!isStaff) {
      // Guest path — throttle check first
      if (!checkAndIncrementDailyCount(sheet)) {
        return output({ status: 'throttled', message: 'Too many booking requests today. Please try again tomorrow.' });
      }
    }

    // ── Input validation ────────────────────────
    const date     = sanitizeDate(e.parameter.date);
    const unit     = sanitizeUnit(e.parameter.unit);
    const guest    = sanitizeStr(e.parameter.guest,   100);
    const contact  = sanitizeStr(e.parameter.contact, 50);
    const checkin  = sanitizeDate(e.parameter.checkin);
    const checkout = sanitizeDate(e.parameter.checkout);
    const note     = sanitizeStr(e.parameter.note, 200);
    const pax      = Math.min(Math.max(parseInt(e.parameter.pax) || 1, 1), 50);

    if (!date || !unit)  return output({ status: 'error', message: 'Missing required fields.' });
    if (!guest)          return output({ status: 'error', message: 'Guest name required.' });

    // Date range validation for guest (staff/owner can book anything)
    if (isGuest) {
      const today    = new Date(); today.setHours(0,0,0,0);
      const dateObj  = new Date(date + 'T00:00:00');
      if (dateObj < today) return output({ status: 'error', message: 'Cannot book past dates.' });

      if (checkin && checkout) {
        const ci     = new Date(checkin  + 'T00:00:00');
        const co     = new Date(checkout + 'T00:00:00');
        const nights = Math.round((co - ci) / 86400000);
        if (nights < 1)          return output({ status: 'error', message: 'Checkout must be after checkin.' });
        if (nights > MAX_NIGHTS) return output({ status: 'error', message: 'Maximum ' + MAX_NIGHTS + ' nights per booking.' });
      }
    }

    const nights = Math.min(Math.max(parseInt(e.parameter.nights) || 1, 1), MAX_NIGHTS);

    let rate, total, payment, status, stage;
    if (isGuest) {
      // Always compute server-side for guests
      rate    = getServerRateForDate(date);
      total   = computeServerTotal(checkin, checkout);
      payment = 'unpaid';
      status  = 'reserved';
      stage   = 'pending';   // every guest request starts in the review queue

      // Conflict check — a cancelled booking doesn't block the date.
      if (isDateBlocked(sheet, date, unit)) {
        return output({ status: 'conflict', message: 'This date was just booked by someone else. Please choose another date.' });
      }
    } else if (isOwner) {
      // Owner — full control over rate/total
      rate    = Math.max(parseFloat(e.parameter.rate)  || 0, 0);
      total   = Math.max(parseFloat(e.parameter.total) || 0, 0);
      payment = sanitizeEnum(e.parameter.payment, ['unpaid','partial','paid'], 'unpaid');
      status  = sanitizeEnum(e.parameter.status,  ['reserved','occupied','checked_out'],    'reserved');
      stage   = sanitizeEnum(e.parameter.stage, ['pending','dp_requested','confirmed','cancelled'], 'confirmed');
    } else {
      // Staff (non-owner) — can create bookings but rate/total are
      // ALWAYS server-computed, never trusted from client, so staff
      // cannot inflate/zero the price even if they tamper with requests.
      rate    = getServerRateForDate(date);
      total   = computeServerTotal(checkin, checkout) || (rate * nights);
      payment = sanitizeEnum(e.parameter.payment, ['unpaid','partial','paid'], 'unpaid');
      status  = sanitizeEnum(e.parameter.status,  ['reserved','occupied','checked_out'],    'reserved');
      stage   = 'confirmed'; // staff-entered walk-ins/phone bookings skip the review queue
    }

    const source   = isOwner ? 'owner' : (isStaff ? 'staff' : 'guest');  // always derived
    const existing = findRow(sheet, date, unit);

    // VULN-FIX: when overwriting an existing row (not creating a new one),
    // never silently wipe the payment history / DP fields — they aren't
    // part of the create/edit form and would otherwise be blanked on every
    // re-save. Stage is preserved too unless the owner explicitly passes one.
    //
    // EXCEPTION: if the row being reused was 'cancelled', this is really a
    // brand-new booking landing on a freed-up date, not an edit of the old
    // one — so we deliberately do NOT inherit the old stage/DP/payment.
    // It starts completely clean.
    let prevDpAmount = '', prevDpDue = '', prevPaymentLog = '';
    if (existing) {
      const hdrs2 = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normalizeHeader(h));
      const col2  = {}; hdrs2.forEach((h, i) => { col2[h] = i; });
      const prevRow = sheet.getRange(existing, 1, 1, sheet.getLastColumn()).getValues()[0];
      const prevStage = col2['stage'] !== undefined ? String(prevRow[col2['stage']] || '').toLowerCase().trim() : '';
      const reusingCancelledSlot = prevStage === 'cancelled';
      if (!reusingCancelledSlot) {
        if (col2['dpamount']   !== undefined) prevDpAmount   = prevRow[col2['dpamount']]   || '';
        if (col2['dpdue']      !== undefined) prevDpDue      = prevRow[col2['dpdue']]      || '';
        if (col2['paymentlog'] !== undefined) prevPaymentLog = prevRow[col2['paymentlog']] || '';
        if (!(isOwner && e.parameter.stage !== undefined) && col2['stage'] !== undefined && prevRow[col2['stage']]) {
          stage = prevRow[col2['stage']];
        }
      }
    }

    // AUTO-LOG FIX: the quick payment-status picker (Paid/Partial/Unpaid) used
    // when creating a booking only sets the "payment" label — it never used to
    // touch the actual payment history (paymentlog), so a booking saved as
    // "Paid" showed ₱0 received and an empty history in the details view.
    // When the picker is set to "paid", credit the full total as a payment
    // entry (unless the log already covers it) so the label and the ledger
    // always agree.
    let paymentLogArr = parsePaymentLog(prevPaymentLog);
    if (payment === 'paid' && total > 0) {
      const receivedSoFar = paymentLogArr.reduce((s, p) => s + (parseFloat(p.amount) || 0), 0);
      if (receivedSoFar < total) {
        paymentLogArr.push({
          method: 'cash',
          reference: 'Marked Paid at booking',
          amount: total - receivedSoFar,
          date: date,
          loggedAt: new Date().toISOString()
        });
      }
    }
    const newPaymentLog = JSON.stringify(paymentLogArr);

    const rowData  = [date, unit, guest, contact, checkin, checkout, nights, pax, rate, total, payment, status, note, source, stage, prevDpAmount, prevDpDue, newPaymentLog];

    let rowIndex;
    if (existing) {
      sheet.getRange(existing, 1, 1, rowData.length).setValues([rowData]);
      rowIndex = existing;
    } else {
      rowIndex = writeToFirstEmptyRow(sheet, rowData);
    }
    // VULN-FIX: Date, Check In, and Check Out must all stay plain text.
    // Without this, Sheets silently auto-converts a written string like
    // "2026-07-04" into a real Date value. Reading it back later then
    // depends on timezone handling to reconstruct the same string — if
    // that ever drifts, exact-string matches (used by checkin/checkout/
    // review/payment) silently fail to find the row at all.
    sheet.getRange(rowIndex, 1).setNumberFormat('@');
    sheet.getRange(rowIndex, 5).setNumberFormat('@');
    sheet.getRange(rowIndex, 6).setNumberFormat('@');
    autoFormat(rowIndex);

    // Keep the Monthly Revenue tab in sync automatically whenever a
    // booking is saved (guest, staff, or owner).
    try { buildMonthlyRevenueReport(); } catch (err) {}

    // Response also respects financial visibility
    const resp = { status: 'saved', date, unit };
    if (isOwner) { resp.rate = rate; resp.total = total; }
    return output(resp);
  }

  // ── EDIT ────────────────────────────────────────────────────
  if (action === 'edit') {
    if (!isStaff) return output({ status: 'unauthorized', message: 'Invalid PIN.' });

    const date   = sanitizeDate(e.parameter.date);
    const unit   = sanitizeUnit(e.parameter.unit);
    if (!date || !unit) return output({ status: 'error', message: 'Missing date or unit.' });

    const rowIdx = findRow(sheet, date, unit);
    if (!rowIdx)  return output({ status: 'notfound' });

    const data    = sheet.getDataRange().getValues();
    const headers = data[0].map(h => normalizeHeader(h));
    const colMap  = {};
    headers.forEach((h, i) => { colMap[h] = i; });

    // VULN-FIX: editing the financial TOTAL requires OWNER_PIN specifically.
    // Staff PIN can change payment/status but never the peso amount.
    // (Applied before the payment-status block below so that, if both total
    // and payment are changed in the same request, the auto-log fix credits
    // against the NEW total, not the stale one.)
    if (e.parameter.total !== undefined && colMap['total'] !== undefined) {
      if (!isOwner) {
        return output({ status: 'unauthorized', message: 'Only the owner can change the booking total.' });
      }
      const newTotal = parseFloat(e.parameter.total);
      if (!isNaN(newTotal) && newTotal >= 0) sheet.getRange(rowIdx, colMap['total'] + 1).setValue(newTotal);
    }

    // Payment status and booking status: both staff and owner can edit
    if (e.parameter.payment !== undefined && colMap['payment'] !== undefined) {
      const p = sanitizeEnum(e.parameter.payment, ['unpaid','partial','paid'], null);
      if (p) {
        sheet.getRange(rowIdx, colMap['payment'] + 1).setValue(p);

        // AUTO-LOG FIX: flipping a booking's payment status to "Paid" from
        // the edit modal used to only change this label — the payment
        // history (paymentlog) was never touched, so the details view kept
        // showing ₱0 received / no history even though the badge said Paid.
        // Credit the remaining balance as a payment entry so the ledger
        // matches the label.
        if (p === 'paid' && colMap['paymentlog'] !== undefined && colMap['total'] !== undefined) {
          const rowNow     = sheet.getRange(rowIdx, 1, 1, sheet.getLastColumn()).getValues()[0];
          const totalNow   = parseFloat(rowNow[colMap['total']]) || 0;
          const logNow     = parsePaymentLog(rowNow[colMap['paymentlog']]);
          const receivedNow = logNow.reduce((s, x) => s + (parseFloat(x.amount) || 0), 0);
          if (totalNow > 0 && receivedNow < totalNow) {
            logNow.push({
              method: 'cash',
              reference: 'Marked Paid (edit)',
              amount: totalNow - receivedNow,
              date: fmtDate(new Date()),
              loggedAt: new Date().toISOString()
            });
            sheet.getRange(rowIdx, colMap['paymentlog'] + 1).setValue(JSON.stringify(logNow));
          }
        }
      }
    }
    if (e.parameter.status !== undefined && colMap['status'] !== undefined) {
      const s = sanitizeEnum(e.parameter.status, ['reserved','occupied','checked_out'], null);
      if (s) sheet.getRange(rowIdx, colMap['status'] + 1).setValue(s);
    }

    autoFormat(rowIdx);
    try { buildMonthlyRevenueReport(); } catch (err) {}
    return output({ status: 'edited', date, unit });
  }

  // ── EDIT-DATES (change / extend / shorten an existing booking) ──
  // A booking is one row per night, all sharing the same unit+checkin.
  // Moving or resizing it means: find every row of the current stay,
  // check the new date range for conflicts (ignoring the stay's own
  // existing dates), then delete the old rows and write fresh ones for
  // the new range — carrying over guest info, stage, DP fields,
  // payment log so none of that history is lost.
  // Staff can extend/shorten/move dates but never set the price by
  // hand — total is always server-computed for them, exactly like a
  // new staff booking. Owner may pass an explicit total to override.
  if (action === 'editDates') {
    if (!isStaff) return output({ status: 'unauthorized', message: 'Invalid PIN.' });

    const unit         = sanitizeUnit(e.parameter.unit);
    const checkin       = sanitizeDate(e.parameter.checkin);       // current checkin — identifies the booking
    const newCheckin    = sanitizeDate(e.parameter.newCheckin);
    const newCheckout   = sanitizeDate(e.parameter.newCheckout);
    if (!unit || !checkin) return output({ status: 'error', message: 'Missing unit or checkin.' });
    if (!newCheckin || !newCheckout) return output({ status: 'error', message: 'Missing new checkin or checkout.' });

    const ciObj  = new Date(newCheckin  + 'T00:00:00');
    const coObj  = new Date(newCheckout + 'T00:00:00');
    const newNights = Math.round((coObj - ciObj) / 86400000);
    if (newNights < 1)          return output({ status: 'error', message: 'Checkout must be after checkin.' });
    if (newNights > MAX_NIGHTS) return output({ status: 'error', message: 'Maximum ' + MAX_NIGHTS + ' nights per booking.' });

    // Find every existing row of this booking.
    const data0    = sheet.getDataRange().getValues();
    const headers0 = data0[0].map(h => normalizeHeader(h));
    const col      = {}; headers0.forEach((h, i) => { col[h] = i; });

    const oldRowNums = [];
    const oldDateSet = new Set();
    for (let r = 1; r < data0.length; r++) {
      const u = String(data0[r][col['unit']] || '').trim().toLowerCase();
      let ci = data0[r][col['checkin']];
      ci = ci instanceof Date ? fmtDate(ci) : String(ci || '').trim();
      if (u === unit && ci === checkin) {
        oldRowNums.push(r + 1); // 1-indexed
        let d = data0[r][col['date']];
        d = d instanceof Date ? fmtDate(d) : String(d || '').trim();
        oldDateSet.add(d);
      }
    }
    if (!oldRowNums.length) return output({ status: 'notfound' });

    const firstOld = data0[oldRowNums[0] - 1];
    const guest    = firstOld[col['guest']]   || '';
    const contact  = firstOld[col['contact']] || '';
    const pax      = firstOld[col['pax']]     || 1;
    const note     = firstOld[col['note']]    || '';
    const payment  = firstOld[col['payment']] || 'unpaid';
    const status   = firstOld[col['status']]  || 'reserved';
    const stage    = col['stage']      !== undefined ? (firstOld[col['stage']]      || 'confirmed') : 'confirmed';
    const dpAmount = col['dpamount']    !== undefined ? (firstOld[col['dpamount']]   || '') : '';
    const dpDue    = col['dpdue']       !== undefined ? (firstOld[col['dpdue']]      || '') : '';
    const payLog   = col['paymentlog']  !== undefined ? (firstOld[col['paymentlog']] || '') : '';
    const source   = firstOld[col['source']] || (isOwner ? 'owner' : 'staff');

    // Build the new date list and check each genuinely NEW date (i.e.
    // not already part of this same stay) for a conflict with some
    // OTHER non-cancelled booking on that unit.
    const newDates = [];
    for (let i = 0; i < newNights; i++) {
      const d = new Date(ciObj); d.setDate(d.getDate() + i);
      newDates.push(fmtDate(d));
    }
    const conflicts = [];
    newDates.forEach(d => {
      if (oldDateSet.has(d)) return; // already part of this stay — not a conflict with itself
      if (isDateBlocked(sheet, d, unit)) conflicts.push(d);
    });
    if (conflicts.length) {
      return output({ status: 'conflict', message: 'New dates overlap another booking: ' + conflicts.join(', ') });
    }

    // Price: owner may override with an explicit total; otherwise
    // (owner or staff) it's always recomputed server-side.
    let rate, total;
    if (isOwner && e.parameter.total !== undefined) {
      total = Math.max(parseFloat(e.parameter.total) || 0, 0);
      rate  = newNights > 0 ? Math.round(total / newNights) : 0;
    } else {
      total = computeServerTotal(newCheckin, newCheckout);
      rate  = newNights > 0 ? Math.round(total / newNights) : getServerRateForDate(newCheckin);
    }

    // Delete the old rows (highest index first so earlier indices stay valid).
    oldRowNums.sort((a, b) => b - a).forEach(r => sheet.deleteRow(r));

    // Write the new rows.
    const newRowNums = [];
    newDates.forEach(d => {
      const rowData = [d, unit, guest, contact, newCheckin, newCheckout, newNights, pax, rate, total, payment, status, note, source, stage, dpAmount, dpDue, payLog];
      const r = writeToFirstEmptyRow(sheet, rowData);
      sheet.getRange(r, 1).setNumberFormat('@');
      sheet.getRange(r, 5).setNumberFormat('@');
      sheet.getRange(r, 6).setNumberFormat('@');
      autoFormat(r);
      newRowNums.push(r);
    });

    try { buildMonthlyRevenueReport(); } catch (err) {}

    const resp = { status: 'updated', unit, checkin: newCheckin, checkout: newCheckout, nights: newNights, rowsUpdated: newRowNums.length };
    if (isOwner) { resp.rate = rate; resp.total = total; }
    return output(resp);
  }

  // ── REVIEW (owner/staff decision on a pending guest request) ───
  // A guest's multi-night stay is stored as one row per date, all
  // sharing the same unit + checkin. This action applies a decision
  // to every row of that booking at once:
  //   decision=dp      → marks 'dp_requested', computes the down
  //                       payment (default 50%) and a due deadline
  //                       (12 or 24 hours from now).
  //   decision=reject  → marks 'cancelled'. The booking record and its
  //                       history are KEPT (for the calendar's 🔴
  //                       Cancelled color and reporting), but the
  //                       dates themselves are freed — guest reads
  //                       silently omit cancelled rows, so the dates
  //                       look available again immediately.
  //   decision=confirm → marks 'confirmed' (e.g. after DP is paid, or
  //                       a manual "Confirm Booking" override).
  if (action === 'review') {
    if (!isStaff) return output({ status: 'unauthorized', message: 'Invalid PIN.' });


    const unit     = sanitizeUnit(e.parameter.unit);
    const checkin  = sanitizeDate(e.parameter.checkin);
    const decision = sanitizeEnum(e.parameter.decision, ['dp', 'reject', 'confirm'], '');
    if (!unit || !checkin || !decision) {
      return output({ status: 'error', message: 'Missing unit, checkin, or decision.' });
    }

    const data    = sheet.getDataRange().getValues();
    const headers = data[0].map(h => normalizeHeader(h));
    const col     = {};
    headers.forEach((h, i) => { col[h] = i; });

    // Find every row belonging to this booking (same unit + checkin date)
    const matches = [];
    for (let r = 1; r < data.length; r++) {
      let ci = data[r][col['checkin']];
      ci = ci instanceof Date ? fmtDate(ci) : String(ci || '').trim();
      const u = String(data[r][col['unit']] || '').trim().toLowerCase();
      if (u === unit && ci === checkin) matches.push(r + 1); // 1-indexed sheet row
    }
    if (!matches.length) return output({ status: 'notfound' });

    if (decision === 'reject') {
      matches.forEach(r => {
        if (col['stage'] !== undefined) sheet.getRange(r, col['stage'] + 1).setValue('cancelled');
        autoFormat(r);
      });
      try { buildMonthlyRevenueReport(); } catch (err) {}
      return output({ status: 'rejected', unit, checkin, rowsUpdated: matches.length });
    }

    // POLICY: a guest-submitted booking can't be manually confirmed with
    // zero money down. It has to go through Send DP Request → the guest
    // actually pays → Record Payment (which auto-advances the stage on
    // its own once the DP is met) — never a direct Pending → Confirmed
    // jump with nothing paid. This does NOT apply to staff/owner-entered
    // bookings (walk-ins, phone bookings), which start at 'confirmed'
    // immediately on creation and never reach this decision at all.
    if (decision === 'confirm') {
      const firstRow = data[matches[0] - 1];
      const source   = col['source'] !== undefined ? String(firstRow[col['source']] || '').toLowerCase().trim() : '';
      const received = col['paymentlog'] !== undefined
        ? parsePaymentLog(firstRow[col['paymentlog']]).reduce((s, p) => s + (parseFloat(p.amount) || 0), 0)
        : 0;
      if (source === 'guest' && received <= 0) {
        return output({ status: 'unpaid', message: 'This is a guest booking with no down payment recorded yet. Send a DP request, or record a payment, before confirming.' });
      }
    }

    let dpAmount = '', dpDue = '', newStage = 'confirmed';
    if (decision === 'dp') {
      const total = parseFloat(data[matches[0] - 1][col['total']]) || 0;
      const pct   = Math.min(Math.max(parseFloat(e.parameter.dppercent) || 50, 1), 100);
      const hours = (parseInt(e.parameter.duehours) === 12) ? 12 : 24;
      dpAmount = Math.round(total * pct / 100);
      const due = new Date();
      due.setHours(due.getHours() + hours);
      dpDue = due.toISOString();
      newStage = 'dp_requested';
    }

    matches.forEach(r => {
      if (col['stage']    !== undefined) sheet.getRange(r, col['stage']    + 1).setValue(newStage);
      if (col['dpamount'] !== undefined) sheet.getRange(r, col['dpamount'] + 1).setValue(dpAmount);
      if (col['dpdue']    !== undefined) sheet.getRange(r, col['dpdue']    + 1).setValue(dpDue);
      autoFormat(r);
    });

    try { buildMonthlyRevenueReport(); } catch (err) {}
    return output({ status: 'updated', unit, checkin, stage: newStage, dpAmount, dpDue, rowsUpdated: matches.length });
  }

  // ── PAYMENT (record a payment against a booking) ────────────────
  // Appends a payment record {method, reference, amount, date} to the
  // booking's shared payment log (stored as JSON, mirrored across every
  // date-row of the stay). Payment status (unpaid/partial/paid) is then
  // recomputed automatically from received-vs-total — never set by hand.
  // Recording a payment while a booking is 'dp_requested' and the down
  // payment has now been met also auto-advances it to 'confirmed'.
  if (action === 'payment') {
    if (!isStaff) return output({ status: 'unauthorized', message: 'Invalid PIN.' });

    const unit   = sanitizeUnit(e.parameter.unit);
    const checkin= sanitizeDate(e.parameter.checkin);
    const method = sanitizeEnum(e.parameter.method, ['gcash','cash','bank_transfer','other'], 'other');
    const reference = sanitizeStr(e.parameter.reference, 100);
    const amount = Math.max(parseFloat(e.parameter.amount) || 0, 0);
    const payDate = sanitizeDate(e.parameter.paydate) || fmtDate(new Date());

    if (!unit || !checkin) return output({ status: 'error', message: 'Missing unit or checkin.' });
    if (amount <= 0)        return output({ status: 'error', message: 'Amount must be greater than zero.' });

    const data    = sheet.getDataRange().getValues();
    const headers = data[0].map(h => normalizeHeader(h));
    const col     = {};
    headers.forEach((h, i) => { col[h] = i; });

    const matches = [];
    for (let r = 1; r < data.length; r++) {
      let ci = data[r][col['checkin']];
      ci = ci instanceof Date ? fmtDate(ci) : String(ci || '').trim();
      const u = String(data[r][col['unit']] || '').trim().toLowerCase();
      if (u === unit && ci === checkin) matches.push(r + 1);
    }
    if (!matches.length) return output({ status: 'notfound' });

    const firstRow = data[matches[0] - 1];
    const total    = parseFloat(firstRow[col['total']]) || 0;
    const dpAmount = parseFloat(firstRow[col['dpamount']]) || 0;
    const curStage = String(firstRow[col['stage']] || '').toLowerCase().trim();

    const log = parsePaymentLog(firstRow[col['paymentlog']]);
    log.push({ method, reference, amount, date: payDate, loggedAt: new Date().toISOString() });

    const received = log.reduce((s, p) => s + (parseFloat(p.amount) || 0), 0);
    const newPayment = received <= 0 ? 'unpaid' : (received >= total && total > 0 ? 'paid' : 'partial');
    const newStage = (curStage === 'dp_requested' && received >= dpAmount && dpAmount > 0) ? 'confirmed' : curStage;

    const logStr = JSON.stringify(log);
    matches.forEach(r => {
      if (col['paymentlog'] !== undefined) sheet.getRange(r, col['paymentlog'] + 1).setValue(logStr);
      if (col['payment']    !== undefined) sheet.getRange(r, col['payment']    + 1).setValue(newPayment);
      if (col['stage']      !== undefined && newStage) sheet.getRange(r, col['stage'] + 1).setValue(newStage);
      autoFormat(r);
    });

    try { buildMonthlyRevenueReport(); } catch (err) {}
    return output({ status: 'updated', unit, checkin, received, total, balance: total - received, payment: newPayment, stage: newStage, rowsUpdated: matches.length });
  }

  // ── DELETE-PAYMENT (correct a mistaken payment entry) ───────────
  // Either PIN tier can correct a logged payment — staff now has
  // full owner-level access to payment history and its corrections.
  if (action === 'deletePayment') {
    if (!isStaff) return output({ status: 'unauthorized', message: 'Invalid PIN.' });

    const unit    = sanitizeUnit(e.parameter.unit);
    const checkin = sanitizeDate(e.parameter.checkin);
    const idx     = parseInt(e.parameter.index);
    if (!unit || !checkin || isNaN(idx) || idx < 0) {
      return output({ status: 'error', message: 'Missing unit, checkin, or index.' });
    }

    const data    = sheet.getDataRange().getValues();
    const headers = data[0].map(h => normalizeHeader(h));
    const col     = {};
    headers.forEach((h, i) => { col[h] = i; });

    const matches = [];
    for (let r = 1; r < data.length; r++) {
      let ci = data[r][col['checkin']];
      ci = ci instanceof Date ? fmtDate(ci) : String(ci || '').trim();
      const u = String(data[r][col['unit']] || '').trim().toLowerCase();
      if (u === unit && ci === checkin) matches.push(r + 1);
    }
    if (!matches.length) return output({ status: 'notfound' });

    const firstRow = data[matches[0] - 1];
    const total    = parseFloat(firstRow[col['total']]) || 0;
    const log      = parsePaymentLog(firstRow[col['paymentlog']]);
    if (idx >= log.length) return output({ status: 'notfound', message: 'Payment record not found.' });

    log.splice(idx, 1);
    const received = log.reduce((s, p) => s + (parseFloat(p.amount) || 0), 0);
    const newPayment = received <= 0 ? 'unpaid' : (received >= total && total > 0 ? 'paid' : 'partial');

    const logStr = JSON.stringify(log);
    matches.forEach(r => {
      if (col['paymentlog'] !== undefined) sheet.getRange(r, col['paymentlog'] + 1).setValue(logStr);
      if (col['payment']    !== undefined) sheet.getRange(r, col['payment']    + 1).setValue(newPayment);
      autoFormat(r);
    });

    try { buildMonthlyRevenueReport(); } catch (err) {}
    return output({ status: 'updated', unit, checkin, received, total, balance: total - received, payment: newPayment, rowsUpdated: matches.length });
  }

  // ── CHECK IN (manual) ────────────────────────────────────────────
  // Marks a confirmed booking as 'checked_in'. This is now a REQUIRED
  // step before checkout — introduced so the two actions can no longer
  // happen out of order (e.g. accidentally checking someone out who
  // never actually checked in). Only a booking currently in the
  // 'confirmed' stage can be checked in.
  if (action === 'checkin') {
    if (!isStaff) return output({ status: 'unauthorized', message: 'Invalid PIN.' });

    const unit    = sanitizeUnit(e.parameter.unit);
    const checkin = sanitizeDate(e.parameter.checkin);
    if (!unit || !checkin) return output({ status: 'error', message: 'Missing unit or checkin.' });

    const data    = sheet.getDataRange().getValues();
    const headers = data[0].map(h => normalizeHeader(h));
    const col     = {};
    headers.forEach((h, i) => { col[h] = i; });

    const matches = [];
    for (let r = 1; r < data.length; r++) {
      let ci = data[r][col['checkin']];
      ci = ci instanceof Date ? fmtDate(ci) : String(ci || '').trim();
      const u = String(data[r][col['unit']] || '').trim().toLowerCase();
      if (u === unit && ci === checkin) matches.push(r + 1);
    }
    if (!matches.length) return output({ status: 'notfound' });

    const curStage = col['stage'] !== undefined
      ? String(data[matches[0] - 1][col['stage']] || '').toLowerCase().trim()
      : '';
    if (curStage !== 'confirmed') {
      return output({ status: 'error', message: 'Only a confirmed booking can be checked in. Current stage: ' + (curStage || 'unknown') + '.' });
    }

    matches.forEach(r => {
      if (col['stage']  !== undefined) sheet.getRange(r, col['stage']  + 1).setValue('checked_in');
      // Keep the legacy Status column truthful — 'stage' is the real
      // source of truth for the check-in/out lifecycle, but Status is
      // still visible in the sheet, so it shouldn't silently freeze at
      // whatever it was set to when the booking was first created.
      if (col['status'] !== undefined) sheet.getRange(r, col['status'] + 1).setValue('occupied');
      autoFormat(r);
    });

    try { buildMonthlyRevenueReport(); } catch (err) {}
    return output({ status: 'updated', unit, checkin, stage: 'checked_in', rowsUpdated: matches.length });
  }

  // ── CHECK OUT (manual) ──────────────────────────────────────────
  // Requires the booking to already be in the 'checked_in' stage — a
  // guest must be checked in before they can be checked out. This
  // stamps every row of the stay with stage='checked_out' directly;
  // it does not touch dates, payment log, or free up remaining nights.
  if (action === 'checkout') {
    if (!isStaff) return output({ status: 'unauthorized', message: 'Invalid PIN.' });

    const unit    = sanitizeUnit(e.parameter.unit);
    const checkin = sanitizeDate(e.parameter.checkin);
    if (!unit || !checkin) return output({ status: 'error', message: 'Missing unit or checkin.' });

    const data    = sheet.getDataRange().getValues();
    const headers = data[0].map(h => normalizeHeader(h));
    const col     = {};
    headers.forEach((h, i) => { col[h] = i; });

    const matches = [];
    for (let r = 1; r < data.length; r++) {
      let ci = data[r][col['checkin']];
      ci = ci instanceof Date ? fmtDate(ci) : String(ci || '').trim();
      const u = String(data[r][col['unit']] || '').trim().toLowerCase();
      if (u === unit && ci === checkin) matches.push(r + 1);
    }
    if (!matches.length) return output({ status: 'notfound' });

    // VULN-FIX/UX-FIX: a booking must be checked in before it can be
    // checked out, so the two steps can't be done out of order.
    const firstRow = data[matches[0] - 1];
    const curStage = col['stage'] !== undefined
      ? String(firstRow[col['stage']] || '').toLowerCase().trim()
      : '';
    if (curStage !== 'checked_in') {
      return output({ status: 'error', message: 'Guest must be checked in before they can be checked out. Current stage: ' + (curStage || 'unknown') + '.' });
    }

    // POLICY: can't check out with money still owed. Enforced here
    // (server-side), not just hidden in the UI, so it can't be
    // bypassed by calling the endpoint directly.
    const total    = parseFloat(firstRow[col['total']]) || 0;
    const received = parsePaymentLog(firstRow[col['paymentlog']]).reduce((s, p) => s + (parseFloat(p.amount) || 0), 0);
    const balance  = total - received;
    if (balance > 0) {
      return output({ status: 'unsettled', message: `Cannot check out — ₱${Math.round(balance).toLocaleString()} balance still unpaid.`, balance });
    }

    matches.forEach(r => {
      if (col['stage']  !== undefined) sheet.getRange(r, col['stage']  + 1).setValue('checked_out');
      // Keep the legacy Status column in sync — see note in the
      // check-in action above.
      if (col['status'] !== undefined) sheet.getRange(r, col['status'] + 1).setValue('checked_out');
      autoFormat(r);
    });

    try { buildMonthlyRevenueReport(); } catch (err) {}
    return output({ status: 'updated', unit, checkin, rowsUpdated: matches.length });
  }

  // ── DELETE (staff or owner) ───────────────────────────────────
  if (action === 'delete') {
    if (!isStaff) return output({ status: 'unauthorized', message: 'Invalid PIN.' });

    const date = sanitizeDate(e.parameter.date);
    const unit = sanitizeUnit(e.parameter.unit);
    if (!date || !unit) return output({ status: 'error', message: 'Missing date or unit.' });

    const row = findRow(sheet, date, unit);
    if (row) sheet.deleteRow(row);
    try { buildMonthlyRevenueReport(); } catch (err) {}
    return output({ status: 'deleted', date, unit });
  }

  // ── GUEST-ROLLBACK ──────────────────────────────────────────
  // Guests can roll back ONLY rows they created (source='guest').
  // Cannot touch staff/owner-created rows. No PIN required.
  if (action === 'guest-rollback') {
    const date = sanitizeDate(e.parameter.date);
    const unit = sanitizeUnit(e.parameter.unit);
    if (!date || !unit) return output({ status: 'error' });

    const row = findRow(sheet, date, unit);
    if (row) {
      const data     = sheet.getDataRange().getValues();
      const headers  = data[0].map(h => normalizeHeader(h));
      const sourceCol= headers.indexOf('source');
      const rowData  = data[row - 1];
      const rowSrc   = sourceCol >= 0 ? String(rowData[sourceCol]).toLowerCase().trim() : '';
      // Only delete if originally created by a guest — never remove staff/owner bookings
      if (rowSrc === 'guest') {
        sheet.deleteRow(row);
        try { buildMonthlyRevenueReport(); } catch (err) {}
        return output({ status: 'rolled-back', date, unit });
      } else {
        return output({ status: 'denied', message: 'Cannot roll back a staff booking.' });
      }
    }
    return output({ status: 'not-found' });
  }

  return output({ error: 'unknown action' });
}

// ── Daily write throttle ──────────────────────────────
function checkAndIncrementDailyCount(sheet) {
  const props    = PropertiesService.getScriptProperties();
  const today    = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const key      = 'guestWrites_' + today;
  const count    = parseInt(props.getProperty(key) || '0');
  if (count >= MAX_DAILY_WRITES) return false;
  props.setProperty(key, String(count + 1));
  return true;
}

// ── Sanitization helpers ───────────────────────────
function sanitizeStr(val, maxLen) {
  if (!val) return '';
  return String(val).trim().substring(0, maxLen);
}

function sanitizeDate(val) {
  if (!val) return '';
  const s = String(val).trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return '';
  const d = new Date(s + 'T00:00:00');
  if (isNaN(d.getTime())) return '';
  if (d.getFullYear() < 2020 || d.getFullYear() > 2099) return '';
  return s;
}

function sanitizeUnit(val) {
  const s = String(val || '').trim().toLowerCase();
  return (s === 'a' || s === 'b') ? s : '';
}

function sanitizeEnum(val, allowed, fallback) {
  const s = String(val || '').trim().toLowerCase();
  return allowed.includes(s) ? s : fallback;
}

// Safely parse the JSON-encoded payment history stored in the
// 'paymentlog' column. Always returns an array, never throws.
function parsePaymentLog(val) {
  if (!val) return [];
  try {
    const arr = JSON.parse(val);
    return Array.isArray(arr) ? arr : [];
  } catch (e) {
    return [];
  }
}

// ── AUTO-EXPIRY ──────────────────────────────────────────────────
// Finds every booking still sitting in 'dp_requested' whose DP
// deadline (dpdue) has passed, and deletes every row belonging to
// that stay — freeing the dates back to "available" with zero
// manual steps. Safe to call on every request: it's a no-op unless
// something is actually overdue, and it never touches bookings that
// have received their down payment (those get moved to 'confirmed'
// by the payment action, so they're not 'dp_requested' anymore).
function expireStaleHolds(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  const data    = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normalizeHeader(h));
  const col     = {};
  headers.forEach((h, i) => { col[h] = i; });
  if (col['stage'] === undefined || col['dpdue'] === undefined) return; // older sheet, columns not present yet

  const now = new Date();
  const expiredKeys = new Set();

  for (let r = 1; r < data.length; r++) {
    const row   = data[r];
    const stage = String(row[col['stage']] || '').toLowerCase().trim();
    if (stage !== 'dp_requested') continue;

    const dueRaw = row[col['dpdue']];
    if (!dueRaw) continue;
    const due = new Date(dueRaw);
    if (isNaN(due.getTime()) || due > now) continue; // not due yet

    const unit = String(row[col['unit']] || '').trim().toLowerCase();
    let checkin = row[col['checkin']];
    checkin = checkin instanceof Date ? fmtDate(checkin) : String(checkin || '').trim();
    expiredKeys.add(unit + '|' + checkin);
  }
  if (!expiredKeys.size) return;

  // Capture one summary record per expiring booking for the audit log
  // BEFORE we delete anything — once the rows are gone this data is gone.
  const nowIso   = now.toISOString();
  const todayStr = Utilities.formatDate(now, Session.getScriptTimeZone() || 'Asia/Manila', 'yyyy-MM-dd');
  const logRows  = [];
  expiredKeys.forEach(key => {
    const [unit, checkin] = key.split('|');
    const firstRow = data.find((row, i) => {
      if (i === 0) return false;
      const u = String(row[col['unit']] || '').trim().toLowerCase();
      let ci = row[col['checkin']];
      ci = ci instanceof Date ? fmtDate(ci) : String(ci || '').trim();
      return u === unit && ci === checkin;
    });
    if (!firstRow) return;
    logRows.push([
      nowIso, todayStr, unit,
      firstRow[col['guest']] || '',
      checkin, firstRow[col['checkout']] || '',
      parseFloat(firstRow[col['total']]) || 0,
      parseFloat(firstRow[col['dpamount']]) || 0
    ]);
  });
  if (logRows.length) {
    try {
      const logSheet = getExpiredLogSheet();
      logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, logRows[0].length).setValues(logRows);
    } catch (err) {}
  }

  const toDelete = [];
  for (let r = 1; r < data.length; r++) {
    const row  = data[r];
    const unit = String(row[col['unit']] || '').trim().toLowerCase();
    let checkin = row[col['checkin']];
    checkin = checkin instanceof Date ? fmtDate(checkin) : String(checkin || '').trim();
    if (expiredKeys.has(unit + '|' + checkin)) toDelete.push(r + 1); // 1-indexed sheet row
  }
  if (!toDelete.length) return;

  // Delete highest row index first so earlier indices stay valid.
  toDelete.sort((a, b) => b - a).forEach(r => sheet.deleteRow(r));

  try { buildMonthlyRevenueReport(); } catch (err) {}
}

// Hidden audit sheet: one row per auto-expired booking. Read by the
// 'stats' action to power the "Expired Today" dashboard card — this is
// the only piece of dashboard data that can't be derived from the live
// bookings sheet, since expired holds are deleted from it by design.
function getExpiredLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('ExpiredLog');
  if (!sheet) {
    sheet = ss.insertSheet('ExpiredLog');
    sheet.appendRow(['expiredAt', 'expiredDate', 'unit', 'guest', 'checkin', 'checkout', 'total', 'dpAmount']);
    sheet.hideSheet();
  }
  return sheet;
}

// Optional: install a 15-minute time-driven trigger so expired holds are
// freed even if nobody has the app open for a while. Not required for
// correctness (expireStaleHolds already runs on every request), but it
// tightens the worst-case delay during quiet periods. Run this once from
// the 🏖️ Liwliwa Tools menu; it's safe to run again (old triggers for this
// function are cleared first, so it never installs duplicates).
function installExpiryTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'expireStaleHoldsTrigger') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('expireStaleHoldsTrigger').timeBased().everyMinutes(15).create();
  SpreadsheetApp.getUi().alert('✅ Auto-expiry safety net enabled.\n\nExpired down-payment holds will now be freed within 15 minutes even if nobody has the app open.');
}

function expireStaleHoldsTrigger() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  try { expireStaleHolds(sheet); } catch (err) {}
}

// Computes the same aggregate buildMonthlyRevenueReport() would have
// cached for one month/unit, but directly from the live bookings sheet,
// scoped to just that month. Used by action=stats&type=monthly as a
// fallback so Reports is correct even before the cache has ever run.
function computeMonthlyStatsLive(sheet, year, month, unit) {
  const empty = { bookings: 0, nights: 0, paid: 0, partial: 0, unpaid: 0, total: 0 };
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return empty;

  const headers = data[0].map(h => normalizeHeader(h));
  const col = {}; headers.forEach((h, i) => { col[h] = i; });
  if (col['date'] === undefined) return empty;

  const ms = year + '-' + String(month).padStart(2, '0') + '-01';
  const dim = new Date(year, month, 0).getDate();
  const me = year + '-' + String(month).padStart(2, '0') + '-' + String(dim).padStart(2, '0');
  const units = unit === 'all' ? ['a', 'b'] : [unit];

  let bookings = 0, nights = 0, paid = 0, partial = 0, unpaid = 0;
  const seen = new Set();

  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    if (!row[col['date']]) continue;

    const u = String(row[col['unit']] || 'a').toLowerCase().trim();
    if (units.indexOf(u) === -1) continue;

    const stage = col['stage'] !== undefined ? String(row[col['stage']] || '').toLowerCase().trim() : 'confirmed';
    if (stage === 'cancelled') continue; // cancelled bookings don't count toward revenue or occupancy

    let dateStr = row[col['date']];
    dateStr = dateStr instanceof Date ? fmtDate(dateStr) : String(dateStr || '').trim();
    if (dateStr >= ms && dateStr <= me) nights++;

    const guest = String(row[col['guest']] || '').trim();
    let checkin = row[col['checkin']];
    checkin = checkin instanceof Date ? fmtDate(checkin) : String(checkin || '').trim();
    if (checkin < ms || checkin > me) continue; // only count the booking once, on its checkin month

    const dedupeKey = u + '|' + guest + '|' + checkin;
    if (seen.has(dedupeKey)) continue;
    seen.add(dedupeKey);

    bookings++;
    const total = parseFloat(row[col['total']]) || 0;
    const payment = String(row[col['payment']] || 'unpaid').toLowerCase().trim();
    if (payment === 'paid') paid += total;
    else if (payment === 'partial') partial += total;
    else unpaid += total;
  }

  return { bookings, nights, paid, partial, unpaid, total: paid + partial + unpaid };
}

// ── Server-side rate helpers ────────────────────────────────────
function getServerRateForDate(dateStr) {
  if ((SERVER_RATES.holidays || []).includes(dateStr)) return SERVER_RATES.holiday;
  const dow = new Date(dateStr + 'T00:00:00').getDay();
  return (dow === 5 || dow === 6) ? SERVER_RATES.weekend : SERVER_RATES.weekday;
}

function computeServerTotal(checkin, checkout) {
  if (!checkin || !checkout) return 0;
  const start  = new Date(checkin  + 'T00:00:00');
  const end    = new Date(checkout + 'T00:00:00');
  const nights = Math.round((end - start) / 86400000);
  if (nights < 1 || nights > MAX_NIGHTS) return 0;
  let total = 0;
  for (let i = 0; i < nights; i++) {
    const d = new Date(start);
    d.setDate(d.getDate() + i);
    total += getServerRateForDate(fmtDate(d));
  }
  return total;
}

// ── Utilities ───────────────────────────────────────────────────
function fmtDate(d) {
  // VULN-FIX: explicit timezone, not naive .getFullYear()/.getMonth()/
  // .getDate(). Those resolve using whatever timezone the executing
  // context defaults to, which is not guaranteed to match the timezone
  // Sheets used when it auto-converted a written date string into a
  // real Date value in the first place. A mismatch here silently shifts
  // the reconstructed string by a day, which breaks every exact-match
  // lookup (checkin/checkout/review/payment) for that row.
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'Asia/Manila', 'yyyy-MM-dd');
}

function normalizeHeader(h) {
  return String(h).trim().toLowerCase().replace(/[\s\-_]+/g, '');
}

function findRow(sheet, date, unit) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    let cellDate = data[i][0];
    cellDate = cellDate instanceof Date ? fmtDate(cellDate) : String(cellDate).trim();
    if (cellDate === String(date).trim() &&
        String(data[i][1]).trim() === String(unit).trim()) {
      return i + 1;
    }
  }
  return null;
}

// A date only counts as "blocked" (unavailable for a new guest request)
// if a row exists for it AND that row isn't cancelled. A cancelled
// booking's dates are free to be rebooked.
function isDateBlocked(sheet, date, unit) {
  const row = findRow(sheet, date, unit);
  if (!row) return false;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normalizeHeader(h));
  const stageCol = headers.indexOf('stage');
  if (stageCol === -1) return true; // older sheet, no stage column — be conservative
  const stageVal = String(sheet.getRange(row, stageCol + 1).getValue() || '').toLowerCase().trim();
  return stageVal !== 'cancelled';
}


// VULN-FIX/UX-FIX: new bookings used to always be appended after the
// very last row with data, which meant blank rows left behind in the
// middle of the sheet (e.g. rows 2-5 after a deletion) were skipped
// and stayed empty forever. This now fills the first available blank
// row (checked by an empty "date" cell in column A) before falling
// back to appending at the bottom.
function writeToFirstEmptyRow(sheet, rowData) {
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const dateCol = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < dateCol.length; i++) {
      const v = dateCol[i][0];
      if (v === '' || v === null || v === undefined) {
        const r = i + 2;
        sheet.getRange(r, 1, 1, rowData.length).setValues([rowData]);
        return r;
      }
    }
  }
  sheet.appendRow(rowData);
  return sheet.getLastRow();
}

function output(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Guest color helper: same guest always gets same row color ──
const GUEST_PALETTE = [
  '#e0f2fe', '#fce7f3', '#fef9c3', '#dcfce7', '#ede9fe',
  '#ffe4e6', '#fff7ed', '#e0e7ff', '#d1fae5', '#fae8ff',
  '#fef3c7', '#cffafe', '#f3e8ff', '#ffedd5', '#ecfccb'
];
function colorForGuest(guest) {
  const name = String(guest || '').trim().toLowerCase();
  if (!name) return '#ffffff';
  let hash = 0;
  for (let i = 0; i < name.length; i++) {
    hash = (hash * 31 + name.charCodeAt(i)) >>> 0;
  }
  return GUEST_PALETTE[hash % GUEST_PALETTE.length];
}

// ── Custom menu ─────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏖️ Liwliwa Tools')
    .addItem('🎨 Format Bookings Sheet', 'formatSheet')
    .addItem('💰 Update Monthly Revenue Report', 'generateMonthlyRevenueReport')
    .addItem('⏱️ Enable Auto-Expiry Safety Net', 'installExpiryTrigger')
    .addItem('🧹 Remove Timeline Column (one-time)', 'removeTimelineColumn')
    .addItem('🔧 Repair Date Columns (one-time)', 'repairDateColumns')
    .addToUi();
}

// One-time migration: the app no longer records an activity timeline
// (v2 dropped it — Owner/Staff apps never displayed it, and it doubled
// the number of writes per action for no visible benefit). This finds
// whichever column on the CURRENTLY ACTIVE sheet is labeled "Timeline"
// and deletes it, including all its data. Safe to run more than
// once — if no such column is found, it just says so and does nothing.
// Run this once, with the Bookings sheet tab open, then you're done;
// new bookings already stop writing to that column regardless.
function removeTimelineColumn() {
  const ui    = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) { ui.alert('This sheet has no columns.'); return; }

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => normalizeHeader(h));
  const idx = headers.indexOf('timeline');
  if (idx === -1) {
    ui.alert('No "Timeline" column found on "' + sheet.getName() + '" — nothing to remove.');
    return;
  }

  const colLetter = columnToLetter(idx + 1);
  const resp = ui.alert(
    'Remove Timeline Column?',
    'This will permanently delete column ' + colLetter + ' ("Timeline") and all its data from "' + sheet.getName() + '". This cannot be undone. Continue?',
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) return;

  sheet.deleteColumn(idx + 1);
  ui.alert('✅ Column ' + colLetter + ' ("Timeline") removed from "' + sheet.getName() + '".');
}

// One-time repair: older rows may have their Date / Check In / Check
// Out cells stored as real Date values instead of plain text, because
// those columns weren't force-formatted as text at write time (only
// the Date column was — Check In/Check Out were missed). Sheets
// auto-converts a written date-like string into a Date value unless
// the cell is explicitly plain text, and reading that back depends on
// timezone handling lining up perfectly to reconstruct the same
// string — if it doesn't, actions like Check In/Check Out/Confirm/
// Record Payment can silently fail to find the row at all ("Could not
// check in" with no further detail).
//
// This rewrites every existing row's Date/Check In/Check Out cells as
// plain text, using the same corrected, explicit-timezone conversion
// the rest of the app now uses — so it fixes rows that are ALREADY
// broken today, not just prevents new ones. Safe to run more than
// once; rows that are already plain text are left untouched.
function repairDateColumns() {
  const ui    = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { ui.alert('No booking rows to repair on "' + sheet.getName() + '".'); return; }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normalizeHeader(h));
  const dateCol  = headers.indexOf('date')     + 1; // +1: back to 1-indexed column
  const ciCol    = headers.indexOf('checkin')  + 1;
  const coCol    = headers.indexOf('checkout') + 1;
  if (dateCol < 1 || ciCol < 1 || coCol < 1) {
    ui.alert('Could not find Date / Check In / Check Out columns on "' + sheet.getName() + '".');
    return;
  }

  const range  = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn());
  const values = range.getValues();
  let fixedCount = 0;

  values.forEach(row => {
    [dateCol, ciCol, coCol].forEach(col => {
      const v = row[col - 1];
      if (v instanceof Date) { row[col - 1] = fmtDate(v); fixedCount++; }
    });
  });

  range.setValues(values);
  sheet.getRange(2, dateCol, lastRow - 1, 1).setNumberFormat('@');
  sheet.getRange(2, ciCol,   lastRow - 1, 1).setNumberFormat('@');
  sheet.getRange(2, coCol,   lastRow - 1, 1).setNumberFormat('@');

  ui.alert(fixedCount
    ? '✅ Repaired ' + fixedCount + ' date cell(s) across ' + (lastRow - 1) + ' row(s) on "' + sheet.getName() + '". Check In / Check Out should work normally now.'
    : '✅ Checked ' + (lastRow - 1) + ' row(s) on "' + sheet.getName() + '" — all date cells were already plain text. Nothing needed fixing.');
}

function columnToLetter(col) {
  let letter = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    col = Math.floor((col - 1) / 26);
  }
  return letter;
}

// ── Monthly Revenue Report ──────────────────────────────────────
// generateMonthlyRevenueReport() is the menu-triggered entry point
// (shows a UI alert when done). buildMonthlyRevenueReport() does the
// actual work and is safe to call from doGet() or onEdit(), where
// there is no UI to alert.
function generateMonthlyRevenueReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheets().find(s => s.getName() !== 'Monthly Revenue') || ss.getSheets()[0];
  if (src.getDataRange().getValues().length <= 1) {
    SpreadsheetApp.getUi().alert('No bookings found to summarize.');
    return;
  }
  buildMonthlyRevenueReport();
  SpreadsheetApp.getUi().alert('✅ Monthly Revenue Report updated!');
}

// Simple trigger: auto-refresh the Monthly Revenue tab whenever
// someone edits the bookings sheet directly in the spreadsheet UI.
// (Saves made through the web app already call buildMonthlyRevenueReport()
// directly from doGet(), since programmatic edits don't fire onEdit.)
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    if (sheet.getName() === 'Monthly Revenue') return; // avoid self-trigger loop
    if (e.range.getRow() === 1) return; // header row edits don't need a report refresh
    buildMonthlyRevenueReport();
  } catch (err) {}
}

function buildMonthlyRevenueReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheets().find(s => s.getName() !== 'Monthly Revenue') || ss.getSheets()[0];
  const data = src.getDataRange().getValues();
  if (data.length <= 1) {
    return;
  }
  const headers = data[0].map(h => normalizeHeader(h));
  const col = {};
  headers.forEach((h, i) => { col[h] = i; });

  // Group unique bookings (unit + guest + checkin) by month, dedupe multi-night rows
  const months = {}; // key "YYYY-MM" -> {a:{...},b:{...},all:{...}}
  const seen = new Set();

  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    if (!row[col['date']]) continue;
    const unit = String(row[col['unit']] || 'a').toLowerCase().trim();
    const guest = String(row[col['guest']] || '').trim();
    let checkin = row[col['checkin']];
    checkin = checkin instanceof Date ? fmtDate(checkin) : String(checkin || '').trim();
    if (!checkin) continue;

    const dedupeKey = unit + '|' + guest + '|' + checkin;
    if (seen.has(dedupeKey)) continue;
    seen.add(dedupeKey);

    const monthKey = checkin.slice(0, 7); // "YYYY-MM"
    const total = parseFloat(row[col['total']]) || 0;
    const payment = String(row[col['payment']] || 'unpaid').toLowerCase().trim();
    const nights = parseInt(row[col['nights']]) || 1;

    if (!months[monthKey]) {
      months[monthKey] = {
        a:   { bookings: 0, nights: 0, paid: 0, partial: 0, unpaid: 0 },
        b:   { bookings: 0, nights: 0, paid: 0, partial: 0, unpaid: 0 },
        all: { bookings: 0, nights: 0, paid: 0, partial: 0, unpaid: 0 }
      };
    }
    const bucket = months[monthKey][unit] ? months[monthKey][unit] : months[monthKey].a;
    [bucket, months[monthKey].all].forEach(b => {
      b.bookings++;
      b.nights += nights;
      if (payment === 'paid') b.paid += total;
      else if (payment === 'partial') b.partial += total;
      else b.unpaid += total;
    });
  }

  const sortedKeys = Object.keys(months).sort();

  let report = ss.getSheetByName('Monthly Revenue');
  if (report) report.clear();
  else report = ss.insertSheet('Monthly Revenue');

  const headerRow = ['Month', 'Unit', 'Bookings', 'Nights', 'Paid', 'Partial', 'Unpaid', 'Total Revenue'];
  const out = [headerRow];

  sortedKeys.forEach(mk => {
    const [y, m] = mk.split('-');
    const label = Utilities.formatDate(new Date(Number(y), Number(m) - 1, 1), Session.getScriptTimeZone() || 'Asia/Manila', 'MMMM yyyy');
    ['all', 'a', 'b'].forEach(u => {
      const d = months[mk][u];
      const total = d.paid + d.partial + d.unpaid;
      const unitLabel = u === 'all' ? 'All Units' : 'Unit ' + u.toUpperCase();
      out.push([label, unitLabel, d.bookings, d.nights, d.paid, d.partial, d.unpaid, total]);
    });
  });

  // Grand total row across all months (All Units)
  const grand = { bookings: 0, nights: 0, paid: 0, partial: 0, unpaid: 0 };
  sortedKeys.forEach(mk => {
    const d = months[mk].all;
    grand.bookings += d.bookings; grand.nights += d.nights;
    grand.paid += d.paid; grand.partial += d.partial; grand.unpaid += d.unpaid;
  });
  out.push(['GRAND TOTAL', 'All Units', grand.bookings, grand.nights, grand.paid, grand.partial, grand.unpaid, grand.paid + grand.partial + grand.unpaid]);

  report.getRange(1, 1, out.length, headerRow.length).setValues(out);

  // Formatting
  const lastRow = out.length;
  report.getRange(1, 1, 1, headerRow.length)
    .setBackground('#0369a1').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  report.setFrozenRows(1);
  report.setRowHeight(1, 32);
  [100, 90, 80, 70, 90, 90, 90, 110].forEach((w, i) => report.setColumnWidth(i + 1, w));
  report.getRange(2, 5, lastRow - 1, 4).setNumberFormat('₱#,##0');
  report.getRange(2, 3, lastRow - 1, 2).setHorizontalAlignment('center');

  // Shade "All Units" summary rows and bold them; shade grand total
  for (let r = 2; r <= lastRow; r++) {
    const unitVal = report.getRange(r, 2).getValue();
    if (unitVal === 'All Units') {
      report.getRange(r, 1, 1, headerRow.length).setBackground('#e0f2fe').setFontWeight('bold');
    }
  }
  report.getRange(lastRow, 1, 1, headerRow.length).setBackground('#fef9c3').setFontWeight('bold')
    .setBorder(true, null, true, null, null, null, '#92400e', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  report.getRange(1, 1, lastRow, headerRow.length)
    .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  SpreadsheetApp.flush();
}

// ── Sheet formatter (run once manually) ────────────────────────
function formatSheet() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const lastRow = Math.max(sheet.getLastRow(), 2);
  const lastCol = 18;

  sheet.getRange(1, 1, lastRow, lastCol).clearFormat();
  sheet.clearConditionalFormatRules();
  const widths = [100,60,120,110,100,100,60,50,70,70,80,90,150,60,110,90,140,220];
  widths.forEach((w, i) => sheet.setColumnWidth(i+1, w));

  const headerRange = sheet.getRange(1, 1, 1, lastCol);
  headerRange.setBackground('#0369a1').setFontColor('#ffffff').setFontSize(11)
             .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 36);
  sheet.getRange(1,1,1,lastCol).setValues([[
    'Date','Unit','Guest','Contact','Check In','Check Out',
    'Nights','Pax','Rate','Total','Payment','Status','Note','Source',
    'Stage','DP Amount','DP Due','Payment Log'
  ]]);
  sheet.setFrozenRows(1);

  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow-1, lastCol)
         .setFontSize(10).setVerticalAlignment('middle').setHorizontalAlignment('left');
    sheet.setRowHeightsForced(2, lastRow-1, 30);

    for (let r = 2; r <= lastRow; r++) {
      const guestVal = sheet.getRange(r, 3).getValue();
      sheet.getRange(r, 1, 1, lastCol).setBackground(colorForGuest(guestVal));
    }
    for (let r = 2; r <= lastRow; r++) {
      const sc  = sheet.getRange(r, 12);
      const st  = String(sc.getValue()).toLowerCase().trim();
      if (st === 'occupied') sc.setBackground('#fee2e2').setFontColor('#991b1b').setFontWeight('bold');
      else if (st === 'reserved') sc.setBackground('#fef3c7').setFontColor('#92400e').setFontWeight('bold');
      else if (st === 'checked_out') sc.setBackground('#e5e7eb').setFontColor('#374151').setFontWeight('bold');
    }
    for (let r = 2; r <= lastRow; r++) {
      const pc  = sheet.getRange(r, 11);
      const pay = String(pc.getValue()).toLowerCase().trim();
      if (pay === 'paid') pc.setBackground('#dcfce7').setFontColor('#166534').setFontWeight('bold');
      else if (pay === 'partial') pc.setBackground('#fef3c7').setFontColor('#92400e').setFontWeight('bold');
      else if (pay === 'unpaid') pc.setBackground('#fee2e2').setFontColor('#991b1b').setFontWeight('bold');
    }
    for (let r = 2; r <= lastRow; r++) {
      const uc   = sheet.getRange(r, 2);
      const unit = String(uc.getValue()).toLowerCase().trim();
      if (unit === 'a') uc.setBackground('#e0f2fe').setFontColor('#0369a1').setFontWeight('bold').setHorizontalAlignment('center');
      else if (unit === 'b') uc.setBackground('#ede9fe').setFontColor('#7c3aed').setFontWeight('bold').setHorizontalAlignment('center');
    }
    for (let r = 2; r <= lastRow; r++) {
      const stc   = sheet.getRange(r, 15);
      const stage = String(stc.getValue()).toLowerCase().trim();
      if (stage === 'pending') stc.setBackground('#fef9c3').setFontColor('#92400e').setFontWeight('bold');
      else if (stage === 'dp_requested') stc.setBackground('#ffedd5').setFontColor('#9a3412').setFontWeight('bold');
      else if (stage === 'confirmed') stc.setBackground('#dcfce7').setFontColor('#166534').setFontWeight('bold');
      else if (stage === 'checked_in') stc.setBackground('#cffafe').setFontColor('#0e7490').setFontWeight('bold');
      else if (stage === 'checked_out') stc.setBackground('#e5e7eb').setFontColor('#374151').setFontWeight('bold');
      else if (stage === 'cancelled') stc.setBackground('#fee2e2').setFontColor('#991b1b').setFontWeight('bold');
    }
    sheet.getRange(2, 3, lastRow-1, 1).setFontWeight('bold');
    [1,2,7,8,9,10].forEach(col => sheet.getRange(2, col, lastRow-1, 1).setHorizontalAlignment('center'));
    sheet.getRange(2, 9, lastRow-1, 1).setNumberFormat('₱#,##0');
    sheet.getRange(2, 10, lastRow-1, 1).setNumberFormat('₱#,##0');
    sheet.getRange(2, 16, lastRow-1, 1).setNumberFormat('₱#,##0');
    sheet.getRange(2, 18, lastRow-1, 1).setWrap(true).setFontSize(9).setFontColor('#54666f');
  }

  sheet.getRange(1, 1, lastRow, lastCol)
       .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  try { sheet.getFilter().remove(); } catch(e) {}
  sheet.getRange(1, 1, lastRow, lastCol).createFilter();
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert('✅ Sheet formatted successfully!');
}

function autoFormat(rowIndex) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (rowIndex < 2) return;

  const rowRange = sheet.getRange(rowIndex, 1, 1, 18);
  const guestVal = sheet.getRange(rowIndex, 3).getValue();
  rowRange.setBackground(colorForGuest(guestVal)).setVerticalAlignment('middle');
  sheet.setRowHeight(rowIndex, 30);

  const sc  = sheet.getRange(rowIndex, 12);
  const st  = String(sc.getValue()).toLowerCase().trim();
  if (st === 'occupied') sc.setBackground('#fee2e2').setFontColor('#991b1b').setFontWeight('bold');
  else if (st === 'reserved') sc.setBackground('#fef3c7').setFontColor('#92400e').setFontWeight('bold');
  else if (st === 'checked_out') sc.setBackground('#e5e7eb').setFontColor('#374151').setFontWeight('bold');

  const pc  = sheet.getRange(rowIndex, 11);
  const pay = String(pc.getValue()).toLowerCase().trim();
  if (pay === 'paid') pc.setBackground('#dcfce7').setFontColor('#166534').setFontWeight('bold');
  else if (pay === 'partial') pc.setBackground('#fef3c7').setFontColor('#92400e').setFontWeight('bold');
  else if (pay === 'unpaid') pc.setBackground('#fee2e2').setFontColor('#991b1b').setFontWeight('bold');

  const uc   = sheet.getRange(rowIndex, 2);
  const unit = String(uc.getValue()).toLowerCase().trim();
  if (unit === 'a') uc.setBackground('#e0f2fe').setFontColor('#0369a1').setFontWeight('bold').setHorizontalAlignment('center');
  else if (unit === 'b') uc.setBackground('#ede9fe').setFontColor('#7c3aed').setFontWeight('bold').setHorizontalAlignment('center');

  const stc   = sheet.getRange(rowIndex, 15);
  const stage = String(stc.getValue()).toLowerCase().trim();
  if (stage === 'pending') stc.setBackground('#fef9c3').setFontColor('#92400e').setFontWeight('bold');
  else if (stage === 'dp_requested') stc.setBackground('#ffedd5').setFontColor('#9a3412').setFontWeight('bold');
  else if (stage === 'confirmed') stc.setBackground('#dcfce7').setFontColor('#166534').setFontWeight('bold');
  else if (stage === 'checked_in') stc.setBackground('#cffafe').setFontColor('#0e7490').setFontWeight('bold');
  else if (stage === 'checked_out') stc.setBackground('#e5e7eb').setFontColor('#374151').setFontWeight('bold');
  else if (stage === 'cancelled') stc.setBackground('#fee2e2').setFontColor('#991b1b').setFontWeight('bold');

  sheet.getRange(rowIndex, 3).setFontWeight('bold');
  [1,2,7,8,9,10].forEach(col => sheet.getRange(rowIndex, col).setHorizontalAlignment('center'));
  sheet.getRange(rowIndex, 9).setNumberFormat('₱#,##0');
  sheet.getRange(rowIndex, 10).setNumberFormat('₱#,##0');
  sheet.getRange(rowIndex, 16).setNumberFormat('₱#,##0');
}
