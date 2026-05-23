// ============================================================
// Code.gs — Retro Arcade Hub — Google Apps Script Backend
// Execute as: User accessing the web app
// ============================================================

var SPREADSHEET_ID = null; // Set this to your Spreadsheet ID after first run, or use PropertiesService

function getSpreadsheet() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  // Create a new spreadsheet if none exists
  var ss = SpreadsheetApp.create('RetroArcadeHub_DB');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

function initSetup() {
  var ss = getSpreadsheet();
  var sheetNames = ss.getSheets().map(function(s) { return s.getName(); });

  if (sheetNames.indexOf('Users') === -1) {
    var users = ss.insertSheet('Users');
    users.appendRow(['Email', 'Nickname', 'TotalCoins', 'JoinDate']);
    users.getRange(1, 1, 1, 4).setFontWeight('bold');
  }
  if (sheetNames.indexOf('Leaderboard') === -1) {
    var lb = ss.insertSheet('Leaderboard');
    lb.appendRow(['Email', 'GameID', 'Score', 'Timestamp']);
    lb.getRange(1, 1, 1, 4).setFontWeight('bold');
  }
  if (sheetNames.indexOf('Transactions') === -1) {
    var tx = ss.insertSheet('Transactions');
    tx.appendRow(['Email', 'Type', 'Amount', 'Timestamp']);
    tx.getRange(1, 1, 1, 4).setFontWeight('bold');
  }
  return true;
}

// ── User helpers ─────────────────────────────────────────────

function getUserSheet() {
  return getSpreadsheet().getSheetByName('Users');
}
function getLeaderboardSheet() {
  return getSpreadsheet().getSheetByName('Leaderboard');
}
function getTxSheet() {
  return getSpreadsheet().getSheetByName('Transactions');
}

function findUserRow(email) {
  var sheet = getUserSheet();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === email) return { row: i + 1, data: data[i] };
  }
  return null;
}

// ── Public API ───────────────────────────────────────────────

function doGet() {
  initSetup();
  var tpl = HtmlService.createHtmlOutputFromFile('index');
  tpl.setTitle('Retro Arcade Hub');
  tpl.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  return tpl;
}

function getOrCreateUser() {
  var email;
  try {
    email = Session.getActiveUser().getEmail();
  } catch(e) {
    email = 'guest@arcade.local';
  }
  if (!email || email === '') email = 'guest@arcade.local';

  initSetup();
  var found = findUserRow(email);
  if (found) {
    return {
      email: found.data[0],
      nickname: found.data[1],
      coins: found.data[2],
      joinDate: found.data[3]
    };
  }

  // New user
  var nickname = email.split('@')[0];
  var joinDate = new Date().toISOString();
  getUserSheet().appendRow([email, nickname, 500, joinDate]);
  getTxSheet().appendRow([email, 'WELCOME_BONUS', 500, joinDate]);
  return { email: email, nickname: nickname, coins: 500, joinDate: joinDate };
}

function updateNickname(newNick) {
  var email = Session.getActiveUser().getEmail();
  if (!email || email === '') return { ok: false, msg: 'Not signed in' };
  newNick = newNick.toString().trim().substring(0, 20);
  if (!newNick) return { ok: false, msg: 'Invalid nickname' };
  var found = findUserRow(email);
  if (!found) return { ok: false, msg: 'User not found' };
  getUserSheet().getRange(found.row, 2).setValue(newNick);
  return { ok: true, nickname: newNick };
}

function getCoins(email) {
  var found = findUserRow(email);
  if (!found) return 0;
  return Number(found.data[2]) || 0;
}

function addCoins(amount) {
  amount = parseInt(amount, 10);
  if (isNaN(amount) || amount <= 0 || amount > 100000) return { ok: false, msg: 'Invalid amount' };
  var email;
  try { email = Session.getActiveUser().getEmail(); } catch(e) { email = ''; }
  if (!email) return { ok: false, msg: 'Not signed in' };
  var found = findUserRow(email);
  if (!found) return { ok: false, msg: 'User not found' };
  var cur = Number(found.data[2]) || 0;
  var newBal = cur + amount;
  getUserSheet().getRange(found.row, 3).setValue(newBal);
  getTxSheet().appendRow([email, 'EARN', amount, new Date().toISOString()]);
  return { ok: true, coins: newBal };
}

function deductCoins(amount) {
  amount = parseInt(amount, 10);
  if (isNaN(amount) || amount <= 0) return { ok: false, msg: 'Invalid amount' };
  var email;
  try { email = Session.getActiveUser().getEmail(); } catch(e) { email = ''; }
  if (!email) return { ok: false, msg: 'Not signed in' };
  var found = findUserRow(email);
  if (!found) return { ok: false, msg: 'User not found' };
  var cur = Number(found.data[2]) || 0;
  if (cur < amount) return { ok: false, msg: 'Insufficient coins', coins: cur };
  var newBal = cur - amount;
  getUserSheet().getRange(found.row, 3).setValue(newBal);
  getTxSheet().appendRow([email, 'SPEND', amount, new Date().toISOString()]);
  return { ok: true, coins: newBal };
}

function purchaseCoinPack(packId) {
  var packs = {
    'pack_sm':  { coins: 1000,  label: '1,000 Coins',  price: '$4.99'  },
    'pack_md':  { coins: 5000,  label: '5,000 Coins',  price: '$19.99' },
    'pack_lg':  { coins: 12000, label: '12,000 Coins', price: '$39.99' },
    'pack_xl':  { coins: 30000, label: '30,000 Coins', price: '$79.99' }
  };
  var pack = packs[packId];
  if (!pack) return { ok: false, msg: 'Unknown pack' };
  var email;
  try { email = Session.getActiveUser().getEmail(); } catch(e) { email = ''; }
  if (!email) return { ok: false, msg: 'Not signed in' };
  var found = findUserRow(email);
  if (!found) return { ok: false, msg: 'User not found' };
  var cur = Number(found.data[2]) || 0;
  var newBal = cur + pack.coins;
  getUserSheet().getRange(found.row, 3).setValue(newBal);
  getTxSheet().appendRow([email, 'PURCHASE:' + packId, pack.coins, new Date().toISOString()]);
  return { ok: true, coins: newBal, pack: pack };
}

function submitScore(gameId, score) {
  score = parseInt(score, 10);
  if (isNaN(score) || score < 0) return { ok: false, msg: 'Invalid score' };
  var email;
  try { email = Session.getActiveUser().getEmail(); } catch(e) { email = ''; }
  if (!email) return { ok: false, msg: 'Not signed in' };
  getLeaderboardSheet().appendRow([email, gameId.toString(), score, new Date().toISOString()]);
  // Award bonus coins per 100 score points (capped at 500 per game)
  var bonus = Math.min(Math.floor(score / 100) * 5, 500);
  if (bonus > 0) addCoins(bonus);
  return { ok: true, bonus: bonus };
}

function getLeaderboard(gameId) {
  var sheet = getLeaderboardSheet();
  var data = sheet.getDataRange().getValues();
  var scores = {};
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] === gameId) {
      var em = data[i][0];
      var sc = Number(data[i][2]);
      if (!scores[em] || sc > scores[em]) scores[em] = sc;
    }
  }
  var usersSheet = getUserSheet();
  var uData = usersSheet.getDataRange().getValues();
  var nickMap = {};
  for (var j = 1; j < uData.length; j++) {
    nickMap[uData[j][0]] = uData[j][1];
  }
  var arr = Object.keys(scores).map(function(em) {
    return { nick: nickMap[em] || em.split('@')[0], score: scores[em] };
  });
  arr.sort(function(a, b) { return b.score - a.score; });
  return arr.slice(0, 10);
}

function getAllHighScores() {
  var sheet = getLeaderboardSheet();
  var data = sheet.getDataRange().getValues();
  var email;
  try { email = Session.getActiveUser().getEmail(); } catch(e) { email = ''; }
  var result = {};
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      var gid = data[i][1];
      var sc = Number(data[i][2]);
      if (!result[gid] || sc > result[gid]) result[gid] = sc;
    }
  }
  return result;
}
