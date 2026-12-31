/**
 * 狗狗奔跑吧 Doggo Run! — Google Apps Script Backend v1.0
 * Sheets required (auto-created on first request):
 *   - Users: [nick, pinHash, dogId, createdAt, lastLoginAt]
 *   - Leaderboard: [nick, bestKm, bestStage, bossCount, dogId, updatedAt]
 *   - Visits: [visitorHash, lastDate]
 *
 * Deployment:
 *   1. Open Google Sheets -> Extensions -> Apps Script
 *   2. Paste this entire file and Save
 *   3. Deploy -> New deployment -> Web app
 *      - Execute as: Me
 *      - Who has access: Anyone
 *   4. Copy the /exec Web App URL into index.html (DEFAULT_GAS_URL) or in-game settings.
 */

function getOrCreateSheet(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sh;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'leaderboard';
  if (action === 'leaderboard') {
    return handleGetLeaderboard();
  }
  if (action === 'visit') {
    return handleVisit(e.parameter.vid || '');
  }
  return jsonOut({ ok: true, service: 'doggo-run-gas-v1' });
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var action = body.action || '';
    if (action === 'login') return handleLogin(body);
    if (action === 'submitScore') return handleSubmitScore(body);
    if (action === 'leaderboard') return handleGetLeaderboard();
    return jsonOut({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function handleLogin(body) {
  var nick = String(body.nick || '').trim().slice(0, 16);
  var pinHash = String(body.pinHash || '').trim();
  var dogId = String(body.dogId || 'shiba');
  if (!nick || !pinHash) return jsonOut({ ok: false, error: '暱稱與 PIN 碼不可為空' });

  var sh = getOrCreateSheet('Users', ['nick', 'pinHash', 'dogId', 'createdAt', 'lastLoginAt']);
  var rows = sh.getDataRange().getValues();
  var now = new Date().toISOString();

  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === nick) {
      if (String(rows[i][1]) !== pinHash) {
        return jsonOut({ ok: false, error: 'PIN 碼錯誤（此暱稱已被註冊）' });
      }
      sh.getRange(i + 1, 3).setValue(dogId);
      sh.getRange(i + 1, 5).setValue(now);
      return jsonOut({ ok: true, status: 'logged_in', nick: nick, dogId: dogId });
    }
  }

  sh.appendRow([nick, pinHash, dogId, now, now]);
  return jsonOut({ ok: true, status: 'registered', nick: nick, dogId: dogId });
}

function handleSubmitScore(body) {
  var nick = String(body.nick || '').trim().slice(0, 16);
  var pinHash = String(body.pinHash || '').trim();
  var bestKm = Math.max(0, Number(body.bestKm) || 0);
  var bestStage = Math.min(7, Math.max(1, parseInt(body.bestStage, 10) || 1));
  var bossCount = Math.min(7, Math.max(0, parseInt(body.bossCount, 10) || 0));
  var dogId = String(body.dogId || 'shiba');

  if (!nick || !pinHash) return jsonOut({ ok: false, error: '請先登入帳號' });

  // Verify user PIN
  var userSh = getOrCreateSheet('Users', ['nick', 'pinHash', 'dogId', 'createdAt', 'lastLoginAt']);
  var uRows = userSh.getDataRange().getValues();
  var verified = false;
  for (var u = 1; u < uRows.length; u++) {
    if (String(uRows[u][0]) === nick && String(uRows[u][1]) === pinHash) {
      verified = true;
      break;
    }
  }
  if (!verified) return jsonOut({ ok: false, error: '帳號驗證失敗' });

  var lbSh = getOrCreateSheet('Leaderboard', ['nick', 'bestKm', 'bestStage', 'bossCount', 'dogId', 'updatedAt']);
  var rows = lbSh.getDataRange().getValues();
  var now = new Date().toISOString();

  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === nick) {
      var prevKm = Number(rows[i][1]) || 0;
      var prevStage = Number(rows[i][2]) || 1;
      var prevBoss = Number(rows[i][3]) || 0;
      var newKm = Math.max(prevKm, bestKm);
      var newStage = Math.max(prevStage, bestStage);
      var newBoss = Math.max(prevBoss, bossCount);
      lbSh.getRange(i + 1, 2, 1, 5).setValues([[newKm, newStage, newBoss, dogId, now]]);
      return jsonOut({ ok: true, updated: true, bestKm: newKm, bestStage: newStage });
    }
  }

  lbSh.appendRow([nick, bestKm, bestStage, bossCount, dogId, now]);
  return jsonOut({ ok: true, created: true, bestKm: bestKm, bestStage: bestStage });
}

function handleGetLeaderboard() {
  var lbSh = getOrCreateSheet('Leaderboard', ['nick', 'bestKm', 'bestStage', 'bossCount', 'dogId', 'updatedAt']);
  var rows = lbSh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    list.push({
      nick: String(rows[i][0]),
      bestKm: Number(rows[i][1]) || 0,
      bestStage: Number(rows[i][2]) || 1,
      bossCount: Number(rows[i][3]) || 0,
      dogId: String(rows[i][4] || 'shiba'),
      updatedAt: String(rows[i][5] || '')
    });
  }
  list.sort(function(a, b) {
    if (b.bestKm !== a.bestKm) return b.bestKm - a.bestKm;
    return b.bestStage - a.bestStage;
  });
  return jsonOut({ ok: true, leaderboard: list.slice(0, 30) });
}

function handleVisit(vid) {
  var sh = getOrCreateSheet('Visits', ['visitorHash', 'lastDate']);
  var today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
  var rows = sh.getDataRange().getValues();
  if (vid) {
    var found = false;
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === vid && String(rows[i][1]) === today) {
        found = true;
        break;
      }
    }
    if (!found) sh.appendRow([vid, today]);
  }
  return jsonOut({ ok: true, totalVisits: Math.max(0, sh.getLastRow() - 1) });
}
