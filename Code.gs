/** PIERCED BY AJ — Google Sheets + Email booking receiver.
 * No Messenger and no Google Calendar integration.
 * Set OWNER_EMAIL, then deploy as a Web App (Execute as: Me; Access: Anyone).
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
      sh.appendRow(['Booking ID','Submitted At','Full Name','Mobile','Email','Piercing Placements','Preferred Date','Preferred Time','Jewelry Selection','Item Numbers','Jewelry Qty','NeilMed','Estimated Total','Estimated 50% DP','Notes','Status']);
      sh.setFrozenRows(1);
      sh.getRange(1,1,1,16).setFontWeight('bold').setBackground('#d71920').setFontColor('#ffffff');
    }
    const date = String(b.date), time = String(b.time);
    const last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2,1,last-1,16).getValues() : [];
    const duplicate = rows.some(r => String(r[6]) === date && String(r[7]) === time && String(r[15]).toUpperCase() !== 'CANCELLED');
    if (duplicate) throw new Error('That appointment slot already has a pending or confirmed request.');

    const id = 'AJ-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '-' + Math.floor(100 + Math.random()*900);
    const placements = (b.piercings || []).map(p => `${p.name} x${p.quantity}${p.name === 'Earlobe' ? ` (Left ${p.left || 0}, Right ${p.right || 0})` : ''}`).join(', ');
    const total = Number(b.estimate || 0);
    const dp = Number(b.deposit || total * 0.5);
    const details = [
      `Booking reference: ${id}`,
      `Customer: ${b.name}`,
      `Mobile: ${b.phone}`,
      `Email: ${b.email}`,
      `Piercing/s: ${placements}`,
      `Preferred date: ${date}`,
      `Preferred time: ${time}`,
      `Jewelry: ${b.jewelry || 'None'}`,
      `Jewelry item number(s): ${b.itemNumbers || 'None'}`,
      `Jewelry quantity: ${b.jewelryQty || 0}`,
      `NeilMed: ${b.neilmed || 'No'}`,
      `Estimated total: PHP ${total.toLocaleString('en-PH')}`,
      `Estimated 50% down payment: PHP ${dp.toLocaleString('en-PH')}`,
      `Notes: ${b.notes || 'None'}`,
      'Status: PENDING — AJ must verify availability and confirm the final amount/payment instructions.'
    ].join('\n');

    sh.appendRow([id,new Date(),b.name,b.phone,b.email,placements,date,time,b.jewelry || 'No additional jewelry',b.itemNumbers || '',Number(b.jewelryQty || 0),b.neilmed || 'No',total,dp,b.notes || '', 'PENDING']);
    const ownerSubject = `New PIERCED BY AJ booking request — ${id}`;
    if (OWNER_EMAIL && OWNER_EMAIL.indexOf('PUT_YOUR') === -1) {
      MailApp.sendEmail({to:OWNER_EMAIL,subject:ownerSubject,body:`A new booking request was received and saved in the Google Sheet.\n\n${details}\n\nPlease check availability, confirm the final total, and email the customer with payment instructions. Change the Status in the Bookings sheet after handling the request.`});
    }
    if (b.email) {
      MailApp.sendEmail({to:String(b.email),subject:`We received your PIERCED BY AJ booking request — ${id}`,body:`Hi ${b.name},\n\nWe received your appointment request. Your request is PENDING and is not yet confirmed. AJ will check the schedule and email you the final amount and payment instructions. Please wait for AJ's confirmation before paying.\n\n${details}\n\nAfter AJ confirms and you make the 50% down payment, reply to AJ's email with your booking confirmation and payment receipt screenshots. Your appointment is confirmed only after AJ verifies your payment and sends confirmation.\n\nThank you,\nPIERCED BY AJ`});
    }
    return ContentService.createTextOutput(JSON.stringify({ok:true,bookingId:id})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false,error:String(err.message || err)})).setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function validateBooking_(b) {
  ['name','phone','email','date','time'].forEach(k => { if (!b[k]) throw new Error('Please complete all required fields.'); });
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(b.email))) throw new Error('Invalid email address.');
  if (SLOT_TIMES.indexOf(String(b.time)) === -1) throw new Error('Invalid appointment time.');
  if (!Array.isArray(b.piercings) || !b.piercings.length) throw new Error('Please select at least one piercing placement.');
  const parts = String(b.date).split('-').map(Number);
  if (parts.length !== 3) throw new Error('Invalid appointment date.');
  const chosen = new Date(parts[0],parts[1]-1,parts[2]);
  const today = new Date(); today.setHours(0,0,0,0);
  if (chosen < today) throw new Error('Please choose today or a future date.');
  if (String(b.jewelry) === 'Titanium jewelry add-on') {
    const min = new Date(today); min.setDate(min.getDate()+7);
    if (chosen < min) throw new Error('Titanium Jewelry requires at least 7 days advance booking.');
    if (!String(b.itemNumbers || '').trim() || Number(b.jewelryQty || 0) < 1) throw new Error('Please provide Titanium item number(s) and quantity.');
  }
}
