/**
 * หาเวลาประชุมร่วมกัน — Google Apps Script backend
 * หน้าที่: อัปโหลดเอกสารไป Google Drive, ส่งอีเมลเชิญพร้อมลิงก์ส่วนตัว, สร้างนัดในปฏิทินเมื่อยืนยัน
 * วิธีตั้งค่าอยู่ในไฟล์ README.md
 */

// ===== ตั้งค่า =====
const DB_URL = 'https://meeting-slot-finder-c57ae-default-rtdb.asia-southeast1.firebasedatabase.app';
const SITE_URL = 'https://samongmee04-spec.github.io/meeting-slot-finder/';
const FOLDER_NAME = 'meeting-slot-finder-attachments';
const MAX_BYTES = 10 * 1024 * 1024;
const ALLOWED_EXT = ['doc', 'docx', 'ppt', 'pptx', 'pdf', 'jpg', 'jpeg', 'png'];

// ===== จุดรับคำขอ =====
function doGet() {
  return json({ ok: true, service: 'meeting-slot-finder' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    let out;
    if (req.action === 'upload') out = uploadFile(req);
    else if (req.action === 'invite') out = sendInvites(req);
    else if (req.action === 'confirm') out = confirmMeeting(req);
    else throw new Error('ไม่รู้จักคำสั่งนี้');
    return json(Object.assign({ ok: true }, out));
  } catch (err) {
    return json({ ok: false, error: err.message || String(err) });
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===== Firebase REST (ฐานข้อมูลเปิดให้อ่าน/เขียนตามกฎที่ตั้งไว้) =====
function dbGet(path) {
  const res = UrlFetchApp.fetch(DB_URL + '/' + path + '.json', { muteHttpExceptions: true });
  return JSON.parse(res.getContentText() || 'null');
}

function dbPut(path, value) {
  UrlFetchApp.fetch(DB_URL + '/' + path + '.json', {
    method: 'put',
    contentType: 'application/json',
    payload: JSON.stringify(value),
    muteHttpExceptions: true
  });
}

// ตรวจว่าคนเรียกเป็นคนนัดประชุมจริง โดยเทียบ headKey กับฐานข้อมูล
function loadMeeting(meetingId, headKey) {
  if (!/^[a-z0-9]{6,20}$/.test(meetingId || '')) throw new Error('รหัสนัดไม่ถูกต้อง');
  const m = dbGet('meetings/' + meetingId);
  if (!m) throw new Error('ไม่พบนัดประชุมนี้');
  if (!headKey || m.headKey !== headKey) throw new Error('ไม่มีสิทธิ์ — เฉพาะคนนัดประชุมเท่านั้น');
  return m;
}

// ===== 1) อัปโหลดเอกสารไป Google Drive =====
function uploadFile(req) {
  const name = String(req.name || 'file').replace(/[\\/:*?"<>|]/g, '_');
  const ext = name.split('.').pop().toLowerCase();
  if (ALLOWED_EXT.indexOf(ext) < 0) throw new Error('ชนิดไฟล์ไม่รองรับ: ' + name);
  if (!/^[a-z0-9]{6,20}$/.test(req.meetingId || '')) throw new Error('รหัสนัดไม่ถูกต้อง');

  const bytes = Utilities.base64Decode(req.data || '');
  if (bytes.length > MAX_BYTES) throw new Error('ไฟล์ใหญ่เกิน 10 MB: ' + name);

  const blob = Utilities.newBlob(bytes, 'application/octet-stream', name);
  const file = getFolder().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { url: file.getUrl(), id: file.getId() };
}

function getFolder() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

// ===== 2) ส่งอีเมลเชิญให้ทุกคนที่ยังไม่เคยได้รับ =====
function sendInvites(req) {
  const m = loadMeeting(req.meetingId, req.headKey);
  const people = Object.keys(m.people || {}).map(pid => Object.assign({ pid: pid }, m.people[pid]));
  const pending = people.filter(p => !p.invitedAt && p.email);

  const dateTxt = Utilities.formatDate(new Date(m.date + 'T00:00:00+07:00'), 'Asia/Bangkok', 'dd/MM/yyyy');
  const attachLines = Object.keys(m.attachments || {}).map(k => '- ' + m.attachments[k].name + ': ' + m.attachments[k].url);
  const sent = [];

  pending.forEach(p => {
    const link = SITE_URL + '#/m/' + req.meetingId + '?t=' + p.token;
    const lines = [
      'เรียนคุณ ' + p.name,
      '',
      'ขอเชิญเข้าร่วมประชุม: ' + m.title,
      'วันที่: ' + dateTxt,
      'ช่วงเวลาที่ให้เลือก: ' + m.start + ' – ' + m.end + ' น.',
      'ระยะเวลาประชุม: ' + m.duration + ' นาที',
      'ประเภทการเข้าร่วม: ' + (p.required ? 'ต้องมา' : 'มาได้ถ้าว่าง')
    ];
    if (p.isHead) lines.push('คุณเป็นผู้นัดประชุม เมื่อเวลาว่างตรงกันแล้ว คุณจะเป็นผู้กดยืนยัน');
    lines.push('');
    if (m.detail) lines.push('รายละเอียด:', m.detail, '');
    if (attachLines.length) lines.push('เอกสารประกอบ:', attachLines.join('\n'), '');
    lines.push('กรุณากดลิงก์ส่วนตัวด้านล่างเพื่อเลือกเวลาที่คุณว่าง (ลิงก์นี้เป็นของคุณคนเดียว อย่าส่งต่อ)');
    lines.push(link, '', 'ขอบคุณครับ/ค่ะ');

    MailApp.sendEmail({
      to: p.email,
      subject: 'เชิญประชุม: ' + m.title,
      body: lines.join('\n'),
      name: 'หาเวลาประชุมร่วมกัน'
    });
    sent.push(p.pid);
  });

  return { sent: sent };
}

// ===== 3) ยืนยันเวลา: สร้างนัดในปฏิทินและเชิญทุกคน =====
function confirmMeeting(req) {
  const m = loadMeeting(req.meetingId, req.headKey);
  if (m.confirmed) throw new Error('นัดนี้ยืนยันไปแล้ว');
  if (!/^\d{2}:\d{2}$/.test(req.time || '')) throw new Error('เวลาไม่ถูกต้อง');

  const start = new Date(m.date + 'T' + req.time + ':00+07:00');
  const end = new Date(start.getTime() + Number(m.duration) * 60000);
  const people = Object.keys(m.people || {}).map(pid => m.people[pid]);
  const emails = [];
  people.forEach(p => { if (p.email && emails.indexOf(p.email) < 0) emails.push(p.email); });

  const description = (m.detail ? m.detail + '\n\n' : '') +
    'ผู้เข้าร่วม: ' + people.map(p => p.name + (p.required ? ' (ต้องมา)' : '')).join(', ');

  // เมื่อใส่ guests และ sendInvites ระบบจะส่งคำเชิญไปยัง Gmail, Outlook และอีเมลอื่นทั้งหมด
  const event = CalendarApp.getDefaultCalendar().createEvent(m.title, start, end, {
    description: description,
    guests: emails.join(','),
    sendInvites: true
  });

  dbPut('meetings/' + req.meetingId + '/confirmed', req.time);
  return { eventId: event.getId() };
}
