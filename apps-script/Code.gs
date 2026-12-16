// EB Outing 2026 - nhận phản hồi từ landing page và ghi vào tab "Phản hồi".
// Mỗi domain giữ 1 dòng: gửi lại thì dòng cũ được ghi đè bằng bài mới nhất.

const SHEET_NAME = 'Phản hồi';
const MEMBERS = ['AnhBQ','BinhNTC','ChauLNB2','DaNTL3','DungNTT3','HoaiDT2','HuyNN9','KhangPCB',
  'LinhNH8','LinhNH9','MaiLN3','NgocNB6','NgocNPB','NhiLNY','QuanHLM','ThoaNTK4','ToanLM','TrinhMT','TuyetNHN'];
// Hạn chót: hết ngày 20/12/2026 giờ Việt Nam (23:59:59 +07:00). Sau giờ này không nhận phiếu mới hay phiếu sửa.
const DEADLINE = new Date('2026-12-20T23:59:59+07:00');
const ATTEND = { yes: 'Có', late: 'Có, tới trễ', no: 'Không' };

function canon(x) {
  const t = String(x || '').trim().toLowerCase();
  return MEMBERS.find(m => m.toLowerCase() === t) || '';
}

// Chặn công thức: ô bắt đầu bằng = + - @ sẽ được ghi như chữ thường.
function txt(x, max) {
  let s = String(x == null ? '' : x).slice(0, max || 300);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return out({ ok: true, service: 'EB Outing 2026', closed: new Date() > DEADLINE });
}

function doPost(e) {
  if (new Date() > DEADLINE) return out({ ok: false, error: 'closed' });
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents || '{}');
    const domain = canon(d.name);
    if (!domain) return out({ ok: false, error: 'domain' });
    if (!ATTEND[d.attend]) return out({ ok: false, error: 'attend' });

    const v = d.votes || {}, ev = d.evidence || {}, pf = d.profile || {};
    const pick = (k, sep) => [...new Set([canon(v[k]), canon(v[k + '2'])].filter(Boolean))].sort((a, b) => a.localeCompare(b)).join(sep || ', ');
    const duo = pick('duo', ' & ');
    const tick = b => (b ? '✓' : '');
    const when = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM HH:mm');

    const row = [
      domain, ATTEND[d.attend], txt(d.arrive, 40), txt(d.drink, 80), txt(d.diet, 200),
      tick(d.informed), tick(d.dress), tick(d.gift),
      duo, txt(ev.duo), pick('team'), txt(ev.team), pick('heart'), txt(ev.heart),
      pick('writer'), txt(ev.writer), pick('trust'), txt(ev.trust), when,
      txt(pf.fun, 400), txt(pf.twist, 400)
    ];

    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const last = sh.getLastRow();
    let target = 0;
    if (last >= 2) {
      const names = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < names.length; i++) {
        if (String(names[i][0]).toLowerCase() === domain.toLowerCase()) { target = i + 2; break; }
      }
    }
    if (!target) target = last + 1;
    sh.getRange(target, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), row.length).sort(1);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}
