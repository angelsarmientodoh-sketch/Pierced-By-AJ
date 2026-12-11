/** PIERCED BY AJ — Google Sheets + Calendar + Email booking receiver
 * Create a Google Sheet, open Extensions > Apps Script, paste this file,
 * set OWNER_EMAIL, save, then Deploy as Web app (Execute as: Me; Access: Anyone).
 */
const OWNER_EMAIL = 'PUT_YOUR_GMAIL_HERE';
const SHEET_NAME = 'Bookings';
const TZ = 'Asia/Manila';
const SLOT_TIMES = ['10:00 AM','11:00 AM','12:00 PM','1:00 PM','2:00 PM','3:00 PM','4:00 PM','5:00 PM','6:00 PM','7:00 PM'];

function doGet() {
  return ContentService.createTextOutput('PIERCED BY AJ booking endpoint is ready.');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const raw = e && e.parameter && e.parameter.payload;
    if (!raw) throw new Error('Missing booking details.');
    const b = JSON.parse(raw);
    validateBooking_(b);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) sh = ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Booking ID','Submitted At','Full Name','Mobile','Email','Service','Preferred Date','Preferred Time','Jewelry Add-on','Item Numbers','Jewelry Qty','NeilMed','Estimated Total','Estimated 50% DP','Notes','Status','Calendar Event ID']);
      sh.setFrozenRows(1);
    }
    const date = String(b.date);
    const time = String(b.time);
    const rows = sh.getLastRow() > 1 ? sh.getRange(2,1,sh.getLastRow()-1,17).getValues() : [];
    const duplicate = rows.some(r => String(r[6]) === date && String(r[7]) === time && String(r[15]).toUpperCase() !== 'CANCELLED');
    if (duplicate) throw new Error('That appointment slot is already requested. Please choose another time.');

    const id = 'AJ-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '-' + Math.floor(100 + Math.random()*900);
    const start = makeDateTime_(date, time);
    const end = new Date(start.getTime() + 60*60*1000);
    const title = 'PENDING — ' + b.name + ' (' + b.service + ')';
    const description = [
      'Booking ID: ' + id,
      'Status: PENDING — verify schedule and 50% DP with customer.',
      'Name: ' + b.name,
      'Mobile: ' + b.phone,
      'Email: ' + (b.email || 'Not provided'),
      'Service: ' + b.service,
      'Jewelry: ' + (b.jewelry || 'None'),
      'Item numbers: ' + (b.itemNumbers || 'None'),
      'Jewelry quantity: ' + (b.jewelryQty || 0),
      'NeilMed: ' + (b.neilmed || 'No'),
      'Estimated total: PHP ' + b.estimate,
      'Estimated 50% DP: PHP ' + b.deposit,
      'Notes: ' + (b.notes || 'None'),
      'Payment proof must be sent through https://m.me/PiercedbyAJ'
    ].join('\n');
    const event = CalendarApp.getDefaultCalendar().createEvent(title, start, end, {description: description});
    const submitted = new Date();
    sh.appendRow([id, submitted, b.name, b.phone, b.email || '', b.service, date, time, b.jewelry || '', b.itemNumbers || '', Number(b.jewelryQty || 0), b.neilmed || 'No', Number(b.estimate || 0), Number(b.deposit || 0), b.notes || '', 'PENDING', event.getId()]);

    const subject = 'New PIERCED BY AJ booking request — ' + id;
    const body = 'A new appointment request was received.\n\n' + description + '\n\nGoogle Calendar event created as PENDING. Please verify availability, confirm the final total/payment instructions, and update the Status column in the Bookings sheet after handling the request.\n\nFacebook Page: https://www.facebook.com/PiercedbyAJ\nMessenger: https://m.me/PiercedbyAJ';
    if (OWNER_EMAIL && OWNER_EMAIL.indexOf('PUT_YOUR') === -1) MailApp.sendEmail(OWNER_EMAIL, subject, body);
    if (b.email) MailApp.sendEmail(String(b.email), 'We received your PIERCED BY AJ booking request — ' + id,
      'Hi ' + b.name + ',\n\nWe received your appointment request for ' + date + ' at ' + time + '. Your request is PENDING and is not yet confirmed. AJ will verify the schedule and send the final amount and payment instructions. Please pay only after AJ confirms.\n\nAfter payment, send your booking confirmation and payment receipt screenshots through https://m.me/PiercedbyAJ.\n\nBooking reference: ' + id + '\n\nPIERCED BY AJ');
    return ContentService.createTextOutput(JSON.stringify({ok:true, bookingId:id})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false, error:String(err.message || err)})).setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function validateBooking_(b) {
  ['name','phone','service','date','time'].forEach(k => { if (!b[k]) throw new Error('Please complete all required booking fields.'); });
  if (SLOT_TIMES.indexOf(String(b.time)) === -1) throw new Error('Invalid appointment time.');
  const parts = String(b.date).split('-').map(Number);
  if (parts.length !== 3) throw new Error('Invalid appointment date.');
  const chosen = new Date(parts[0], parts[1]-1, parts[2]);
  const min = new Date(); min.setHours(0,0,0,0); min.setDate(min.getDate()+7);
  if (chosen < min) throw new Error('Appointments must be booked at least 7 days ahead.');
  if (Number(b.jewelryQty || 0) > 0 && !String(b.itemNumbers || '').trim()) throw new Error('Please provide jewelry item number(s).');
}

function makeDateTime_(dateStr, timeStr) {
  const p = dateStr.split('-').map(Number);
  const m = timeStr.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (!m) throw new Error('Invalid time.');
  let h = Number(m[1]); if (m[3].toUpperCase() === 'PM' && h !== 12) h += 12; if (m[3].toUpperCase() === 'AM' && h === 12) h = 0;
  return new Date(p[0], p[1]-1, p[2], h, Number(m[2]), 0);
}
