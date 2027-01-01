/**
 * 狗狗奔跑吧 Doggo Run! — Google Apps Script Backend v1.3
 * Sheets required (auto-created / auto-upgraded on first request):
 *   - Users: [nick, pinHash, dogId, createdAt, lastLoginAt]
 *   - Leaderboard: [nick, bestKm, bestStage, bossCount, dogId, updatedAt, defeatedBossIds, clearCount, endlessBestKm, totalKm]
 *   - Visits: [visitorHash, lastDate]
 *
 * Deployment / Update:
 *   1. Open Google Sheets -> Extensions -> Apps Script
 *   2. Paste this entire file and Save
 *   3. Deploy -> Manage deployments -> Edit (pencil) -> Version: New version -> Deploy
 *      (Keeps the EXACT same /exec Web App URL — no need to change index.html!)
 */

var BOSS_ORDER = ['boss_street', 'boss_park', 'boss_tech', 'boss_grave', 'boss_hell', 'boss_egypt', 'boss_space'];
var LB_HEADERS = ['nick', 'bestKm', 'bestStage', 'bossCount', 'dogId', 'updatedAt', 'defeatedBossIds', 'clearCount', 'endlessBestKm', 'totalKm'];

function getOrCreateSheet(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  } else if (sh.getLastColumn() < headers.length) {
    for (var c = sh.getLastColumn() + 1; c <= headers.length; c++) {
      sh.getRange(1, c).setValue(headers[c - 1]).setFontWeight('bold');
    }
  }
  return sh;
}

function parseBossIds(raw, fallbackCount) {
  var list = [];
  if (raw) {
    var parts = String(raw).split(',');
    for (var i = 0; i < parts.length; i++) {
      var id = parts[i].trim();
      if (id && list.indexOf(id) === -1) list.push(id);
    }
  }
  var cnt = parseInt(fallbackCount, 10) || 0;
  if (list.length === 0 && cnt > 0) {
    list = BOSS_ORDER.slice(0, Math.min(cnt, BOSS_ORDER.length));
  }
  return list;
}

function mergeBossIds(a, b) {
  var out = [];
  var all = (a || []).concat(b || []);
  for (var i = 0; i < all.length; i++) {
    var id = String(all[i] || '').trim();
    if (id && out.indexOf(id) === -1) out.push(id);
  }
  return out;
}

function round1(n) {
  return Math.round((Number(n) || 0) * 10) / 10;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'leaderboard';
  if (action === 'leaderboard') return handleGetLeaderboard();
  if (action === 'visit') return handleVisit(e.parameter.vid || '');
  return jsonOut({ ok: true, service: 'doggo-run-gas-v1.3' });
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

function getPlayerProgressByNick(nick) {
  var lbSh = getOrCreateSheet('Leaderboard', LB_HEADERS);
  var rows = lbSh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === nick) {
      var bossIds = parseBossIds(rows[i][6], rows[i][3]);
      var clears = Math.max(0, parseInt(rows[i][7], 10) || 0);
      var cKm = round1(rows[i][1]);
      var eKm = round1(rows[i][8]);
      var tKm = round1(cKm + eKm);
      return {
        bestKm: cKm,
        endlessBestKm: eKm,
        totalKm: tKm,
        bestStage: Number(rows[i][2]) || 1,
        bossCount: Math.max(Number(rows[i][3]) || 0, bossIds.length),
        dogId: String(rows[i][4] || 'shiba'),
        defeatedBossIds: bossIds,
        clearCount: clears
      };
    }
  }
  return { bestKm: 0, endlessBestKm: 0, totalKm: 0, bestStage: 1, bossCount: 0, dogId: 'shiba', defeatedBossIds: [], clearCount: 0 };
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
      var prog = getPlayerProgressByNick(nick);
      return jsonOut({ ok: true, status: 'logged_in', nick: nick, dogId: prog.dogId || dogId, progress: prog });
    }
  }

  sh.appendRow([nick, pinHash, dogId, now, now]);
  return jsonOut({
    ok: true,
    status: 'registered',
    nick: nick,
    dogId: dogId,
    progress: { bestKm: 0, endlessBestKm: 0, totalKm: 0, bestStage: 1, bossCount: 0, dogId: dogId, defeatedBossIds: [], clearCount: 0 }
  });
}

function handleSubmitScore(body) {
  var nick = String(body.nick || '').trim().slice(0, 16);
  var pinHash = String(body.pinHash || '').trim();
  var bestKm = Math.max(0, round1(body.bestKm));
  var endlessBestKm = Math.max(0, round1(body.endlessBestKm));
  var bestStage = Math.min(7, Math.max(1, parseInt(body.bestStage, 10) || 1));
  var inBossIds = Array.isArray(body.defeatedBossIds) ? body.defeatedBossIds : parseBossIds(body.defeatedBossIds, body.bossCount);
  var bossCount = Math.min(7, Math.max(inBossIds.length, parseInt(body.bossCount, 10) || 0));
  var clearCount = Math.max(0, parseInt(body.clearCount, 10) || 0);
  var dogId = String(body.dogId || 'shiba');

  if (!nick || !pinHash) return jsonOut({ ok: false, error: '請先登入帳號' });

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

  var lbSh = getOrCreateSheet('Leaderboard', LB_HEADERS);
  var rows = lbSh.getDataRange().getValues();
  var now = new Date().toISOString();

  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === nick) {
      var prevKm = round1(rows[i][1]);
      var prevStage = Number(rows[i][2]) || 1;
      var prevBossIds = parseBossIds(rows[i][6], rows[i][3]);
      var prevClears = Math.max(0, parseInt(rows[i][7], 10) || 0);
      var prevEndless = round1(rows[i][8]);
      var mergedBossIds = mergeBossIds(prevBossIds, inBossIds);
      var newKm = Math.max(prevKm, bestKm);
      var newEndless = Math.max(prevEndless, endlessBestKm);
      var newTotal = round1(newKm + newEndless);
      var newStage = Math.max(prevStage, bestStage);
      var newBoss = Math.min(7, Math.max(Number(rows[i][3]) || 0, bossCount, mergedBossIds.length));
      var newClears = Math.max(prevClears, clearCount);
      lbSh.getRange(i + 1, 2, 1, 9).setValues([[newKm, newStage, newBoss, dogId, now, mergedBossIds.join(','), newClears, newEndless, newTotal]]);
      return jsonOut({
        ok: true,
        updated: true,
        bestKm: newKm,
        endlessBestKm: newEndless,
        totalKm: newTotal,
        bestStage: newStage,
        progress: { bestKm: newKm, endlessBestKm: newEndless, totalKm: newTotal, bestStage: newStage, bossCount: newBoss, dogId: dogId, defeatedBossIds: mergedBossIds, clearCount: newClears }
      });
    }
  }

  var initTotal = round1(bestKm + endlessBestKm);
  lbSh.appendRow([nick, bestKm, bestStage, bossCount, dogId, now, inBossIds.join(','), clearCount, endlessBestKm, initTotal]);
  return jsonOut({
    ok: true,
    created: true,
    bestKm: bestKm,
    endlessBestKm: endlessBestKm,
    totalKm: initTotal,
    bestStage: bestStage,
    progress: { bestKm: bestKm, endlessBestKm: endlessBestKm, totalKm: initTotal, bestStage: bestStage, bossCount: bossCount, dogId: dogId, defeatedBossIds: inBossIds, clearCount: clearCount }
  });
}

function handleGetLeaderboard() {
  var lbSh = getOrCreateSheet('Leaderboard', LB_HEADERS);
  var rows = lbSh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    var bossIds = parseBossIds(rows[i][6], rows[i][3]);
    var clears = Math.max(0, parseInt(rows[i][7], 10) || 0);
    var cKm = round1(rows[i][1]);
    var eKm = round1(rows[i][8]);
    var tKm = round1(cKm + eKm);
    list.push({
      nick: String(rows[i][0]),
      bestKm: cKm,
      endlessBestKm: eKm,
      totalKm: tKm,
      bestStage: Number(rows[i][2]) || 1,
      bossCount: Math.max(Number(rows[i][3]) || 0, bossIds.length),
      dogId: String(rows[i][4] || 'shiba'),
      updatedAt: String(rows[i][5] || ''),
      defeatedBossIds: bossIds,
      clearCount: clears
    });
  }
  list.sort(function(a, b) {
    if (b.totalKm !== a.totalKm) return b.totalKm - a.totalKm;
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
