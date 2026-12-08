const SHEETS = {
  '設定': ['項目', '値', '説明'],
  'チャンネル': ['有効', 'チャンネルID・URL', '認証・取得結果'],
  '配信一覧': ['動画ID', 'チャンネルID', 'タイトル', '開始予定', '自動判定', '配信ストリーム'],
  '管理データ': ['動画ID', 'チャンネルID', '連続消失', '開始予定', '自動判定', '予定操作'],
  'ログ': ['日時', '処理', '結果', '詳細', 'YouTube API 推定消費']
};
const SETTINGS = {
  playlistId: ['同期先の再生リスト', '', '専用の YouTube 再生リストの ID または URL を入力します。'],
  ownerChannelId: ['再生リストの所有者', '', '所有チャンネルの UC ID または /channel/UC… の URL を入力します。'],
  intervalMinutes: ['更新間隔', '5分', '定期実行の間隔を選びます。変更後は「定期実行を開始・間隔を更新」を実行します。'],
  manualOrder: ['手動並び順を確認', false, 'YouTube 側で再生リストを手動並び順に設定してからチェックします。'],
  pinnedVideoId: ['先頭に固定する配信', '', '任意です。配信の動画 ID または URL を1件入力します。空欄なら通常の順番で同期します。']
};
const CHANNEL = /^UC[\w-]{22}$/;
const VIDEO = /^[\w-]{11}$/;
const INTERVALS = {'5分': 5, '15分': 15, '30分': 30, '60分': 60, '12時間': 720, '24時間': 1440};
const QUOTA_KEY = 'youtubeQuota';
const OWNER_KEY = 'operatorKey';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('配信同期ツール')
    .addItem('初期設定', 'setup')
    .addItem('OAuth設定', 'configureOAuth')
    .addItem('チャンネル認証', 'authorizeChannel')
    .addSeparator()
    .addItem('接続テスト', 'testConnection')
    .addItem('事前確認', 'preview')
    .addItem('手動同期', 'syncNow')
    .addItem('再構築', 'rebuild')
    .addSeparator()
    .addItem('定期実行を開始・間隔を更新', 'startSchedule')
    .addItem('定期実行を停止', 'stopSchedule')
    .addToUi();
}

function setup() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw Error('別の処理が実行中です。');
  try {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty(OWNER_KEY)) {
      const key = Utilities.getUuid();
      PropertiesService.getUserProperties().setProperty(OWNER_KEY, key);
      props.setProperty(OWNER_KEY, key);
    }
    operator_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    props.setProperty('spreadsheetId', ss.getId());
    ss.setSpreadsheetTimeZone('Asia/Tokyo');
    const legacyNames = ['settings', 'channels'];
    Object.entries(SHEETS).forEach(([name, headers], i) => {
      let sheet = ss.getSheetByName(name);
      if (!sheet) {
        const previous = i < 2 ? ss.getSheetByName(legacyNames[i]) : null;
        sheet = previous ? previous.setName(name) : ss.insertSheet(name);
      }
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sheet.setFrozenRows(1);
      if (i >= 3 && !sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) {
        sheet.protect().setDescription('同期ツールが管理').setWarningOnly(true);
      }
    });
    ss.getSheetByName('配信一覧').getRange('D:D').setNumberFormat('yyyy/mm/dd hh:mm:ss');
    ss.getSheetByName('管理データ').getRange('D:D').setNumberFormat('yyyy/mm/dd hh:mm:ss');
    ss.getSheetByName('ログ').getRange('A:A').setNumberFormat('yyyy/mm/dd hh:mm:ss');
    setupSettings_(ss.getSheetByName('設定'));
  } finally {
    lock.releaseLock();
  }
}

function setupSettings_(sheet) {
  const rows = sheet.getDataRange().getValues().slice(1);
  for (const [key, [label, defaultValue, description]] of Object.entries(SETTINGS)) {
    let index = rows.findIndex(row => row[0] === label);
    if (index < 0) index = rows.findIndex(row => row[0] === key);
    let value = index < 0 ? defaultValue : rows[index][1];
    if (key === 'intervalMinutes') {
      // 旧版の 1分・10分は新しい選択肢にないため、初期値へ移行する。
      const legacyMinutes = Number(value);
      value = [0, 1, 10].includes(legacyMinutes)
        ? defaultValue : intervalLabel_(legacyMinutes) || value;
    }
    if (index < 0) {
      sheet.appendRow([label, value, description]);
      index = sheet.getLastRow() - 2;
    } else {
      sheet.getRange(index + 2, 1, 1, 3).setValues([[label, value, description]]);
    }
    const cell = sheet.getRange(index + 2, 2);
    if (key === 'intervalMinutes') {
      cell.setDataValidation(SpreadsheetApp.newDataValidation()
        .requireValueInList(Object.keys(INTERVALS), true).setAllowInvalid(false).build());
    } else if (key === 'manualOrder') {
      cell.setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    } else if (key === 'pinnedVideoId') {
      cell.setNumberFormat('@');
    }
  }
  sheet.setColumnWidth(1, 175);
  sheet.setColumnWidth(2, 300);
  sheet.getRange('C:C').setWrap(true);
  sheet.setColumnWidth(3, 420);
}

function readSettings_() {
  const values = new Map(rows_('設定'));
  return Object.fromEntries(Object.entries(SETTINGS).map(([key, [label]]) => [
    key, values.has(label) ? values.get(label) : values.get(key)
  ]));
}

function intervalLabel_(minutes) {
  return Object.keys(INTERVALS).find(label => INTERVALS[label] === minutes);
}

function intervalMinutes_(value) {
  const minutes = INTERVALS[value] || Number(value);
  if (!intervalLabel_(minutes)) {
    throw Error('更新間隔は ' + Object.keys(INTERVALS).join('・') + ' から選択してください。');
  }
  return minutes;
}

function operator_() {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty(OWNER_KEY);
  if (!key || PropertiesService.getUserProperties().getProperty(OWNER_KEY) !== key) {
    throw Error('初期設定を実行した Google アカウントで操作してください。');
  }
  return props;
}

function sheet_(name) {
  const id = PropertiesService.getScriptProperties().getProperty('spreadsheetId');
  if (!id) throw Error('初期設定を実行してください。');
  const sheet = SpreadsheetApp.openById(id).getSheetByName(name);
  if (!sheet) throw Error('シートがありません。初期設定を再実行してください。');
  return sheet;
}

function rows_(name) {
  return sheet_(name).getDataRange().getValues().slice(1);
}

function safeCell_(value) {
  return typeof value === 'string' && /^[=+\-@]/.test(value) ? "'" + value : value;
}

function write_(name, rows) {
  const sheet = sheet_(name);
  const previous = sheet.getLastRow() - 1;
  const width = SHEETS[name].length;
  if (rows.length) {
    const shortage = rows.length + 1 - sheet.getMaxRows();
    if (shortage > 0) sheet.insertRowsAfter(sheet.getMaxRows(), shortage);
    sheet.getRange(2, 1, rows.length, width)
      .setValues(rows.map(row => row.map(safeCell_)));
  }
  if (previous > rows.length) {
    sheet.getRange(rows.length + 2, 1, previous - rows.length, width).clearContent();
  }
}

function configureOAuth() {
  operator_();
  const ui = SpreadsheetApp.getUi();
  const id = prompt_('OAuthクライアントID');
  if (!id) return;
  const secret = prompt_('OAuthクライアントシークレット');
  if (!secret) return;
  withLock_(() => {
    const props = PropertiesService.getUserProperties();
    props.setProperties({clientId: id, clientSecret: secret});
  });
  ui.alert('Google Cloud の承認済みリダイレクト URI に登録してください。\n' +
    service_('example').getRedirectUri());
}

function service_(channel) {
  const props = PropertiesService.getUserProperties();
  const clientId = props.getProperty('clientId');
  const clientSecret = props.getProperty('clientSecret');
  if (!clientId || !clientSecret) throw Error('OAuth設定を実行してください。');
  return OAuth2.createService('youtube_' + channel)
    .setAuthorizationBaseUrl('https://accounts.google.com/o/oauth2/v2/auth')
    .setTokenUrl('https://oauth2.googleapis.com/token')
    .setClientId(clientId)
    .setClientSecret(clientSecret)
    .setCallbackFunction('authCallback')
    .setPropertyStore(props)
    .setLock(LockService.getUserLock())
    .setScope('https://www.googleapis.com/auth/youtube')
    .setParam('access_type', 'offline')
    .setParam('prompt', 'consent select_account')
    .setParam('include_granted_scopes', 'false');
}

function prompt_(message) {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(message, ui.ButtonSet.OK_CANCEL);
  return response.getSelectedButton() === ui.Button.OK ? response.getResponseText().trim() : '';
}

function authorizeChannel() {
  operator_();
  const input = prompt_('認証するチャンネルの UC ID・ハンドル・URL');
  if (!input) return;
  const url = run_('認証準備', ctx => {
    const id = resolveChannel_(ctx, input, ownerHint_());
    // 別名のサービスで認証し、認証先を照合してから既存トークンを置き換える。
    const pending = Utilities.getUuid();
    return service_('pending_' + pending).getAuthorizationUrl({channel: id, pending: pending});
  });
  const safe = url.replace(/&/g, '&amp;').replace(/"/g, '&quot;')
    .replace(/</g, '&lt;').replace(/>/g, '&gt;');
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(
    '<a target="_blank" rel="noopener noreferrer" href="' + safe +
    '">YouTube認証を開く</a><p>対象の YouTube チャンネルを選択してください。</p>'
  ), '認証');
}

function authCallback(request) {
  const id = request.parameter.channel;
  const pending = request.parameter.pending;
  if (!CHANNEL.test(id || '') || !/^[a-f0-9-]{36}$/.test(pending || '')) {
    return HtmlService.createHtmlOutput('認証要求が不正です。');
  }
  try {
    run_('チャンネル認証', ctx => {
      const label = 'pending_' + pending;
      const temporary = service_(label);
      try {
        let authorized;
        try {
          authorized = temporary.handleCallback(request);
        } catch (_) {
          throw Error('OAuth の認証コードをトークンに交換できませんでした。');
        }
        if (!authorized) throw Error('認証が拒否されました。');
        verify_(ctx, id, label);
        const props = PropertiesService.getUserProperties();
        const token = props.getProperty('oauth2.youtube_' + label);
        if (!token) throw Error('OAuth2 ライブラリの保存形式を確認してください。');
        props.setProperty('oauth2.youtube_' + id, token);
      } finally {
        temporary.reset();
      }
    });
    return HtmlService.createHtmlOutput('認証成功。スプレッドシートに戻ってください。');
  } catch (_) {
    return HtmlService.createHtmlOutput('認証に失敗しました。スプレッドシートのログを確認してください。');
  }
}

function withLock_(action) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw Error('別の処理が実行中です。');
  try {
    return action();
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

function run_(label, action) {
  return withLock_(() => {
    const props = operator_();
    const ctx = {props, units: 0, warnings: [], deadline: Date.now() + 250000};
    let result = 'OK';
    let detail = '';
    try {
      return action(ctx);
    } catch (error) {
      result = 'ERROR';
      detail = error.message;
      throw error;
    } finally {
      if (ctx.warnings.length && result === 'OK') result = 'WARN';
      const log = sheet_('ログ');
      const cutoff = Date.now() - 30 * 86400000;
      const expired = rows_('ログ').map((row, i) => ({date: row[0], index: i + 2}))
        .filter(row => row.date instanceof Date && row.date.getTime() < cutoff);
      // ログは追記順で、期限切れの行をまとめて取り除く。
      for (let i = expired.length - 1; i >= 0;) {
        const end = expired[i].index;
        let start = end;
        while (--i >= 0 && expired[i].index === start - 1) start--;
        log.deleteRows(start, end - start + 1);
      }
      log.appendRow([new Date(), label, result, safeCell_([detail, ...ctx.warnings].filter(Boolean).join(' / ')), ctx.units]);
    }
  });
}

function api_(ctx, credential, path, params, method = 'get', body) {
  const query = Object.entries(params).map(([key, value]) =>
    encodeURIComponent(key) + '=' + encodeURIComponent(value)).join('&');
  const url = 'https://www.googleapis.com/youtube/v3/' + path + '?' + query;
  const service = service_(credential);
  let token;
  try {
    if (service.hasAccess()) token = service.getAccessToken();
  } catch (_) {
    throw Error('OAuth トークンの取得に失敗しました。再認証してから再実行してください。');
  }
  if (!token) throw Error('未認証または認証期限切れです。');
  const options = {
    method, headers: {Authorization: 'Bearer ' + token},
    muteHttpExceptions: true, followRedirects: false
  };
  if (body) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(body);
  }
  const cost = method === 'get' ? 1 : 50;
  const day = Utilities.formatDate(new Date(), 'America/Los_Angeles', 'yyyy-MM-dd');
  const attempts = method === 'post' ? 1 : 3;
  for (let i = 0; i < attempts; i++) {
    if (Date.now() >= ctx.deadline) throw Error('実行時間の上限に達しました。');
    const previous = JSON.parse(ctx.props.getProperty(QUOTA_KEY) || '{}');
    const used = previous.day === day ? previous.used : 0;
    if (used + cost > 10000) throw Error('本ツールの日次推定 API 使用量が上限に達しました。');
    ctx.props.setProperty(QUOTA_KEY, JSON.stringify({day, used: used + cost}));
    ctx.units += cost;
    let response;
    try {
      response = UrlFetchApp.fetch(url, options);
    } catch (_) {
      if (i + 1 === attempts) throw Error(path + ' の通信に失敗しました。次回は実態を再取得します。');
    }
    if (response) {
      const status = response.getResponseCode();
      if (status >= 200 && status < 300) {
        return status === 204 ? {} : JSON.parse(response.getContentText());
      }
      let reason = '';
      try {
        reason = JSON.parse(response.getContentText()).error.errors[0].reason;
      } catch (_) {
        // 応答本文には認証情報や外部入力が含まれ得るため記録しない。
      }
      const retryable = status >= 500 || status === 429 ||
        ['rateLimitExceeded', 'userRateLimitExceeded'].includes(reason);
      if (!retryable || i + 1 === attempts) {
        const known = ['quotaExceeded', 'dailyLimitExceeded', 'playlistOperationUnsupported',
          'manualSortRequired', 'playlistContainsMaximumNumberOfVideos', 'playlistNotFound'];
        throw Error(path + ' HTTP ' + status + (known.includes(reason) ? ' (' + reason + ')' : ''));
      }
    }
    Utilities.sleep(300 * 2 ** i + Math.floor(Math.random() * 100));
  }
}

function items_(response) {
  // YouTube の空一覧は items の省略または空配列で表現される。
  if (response.items === undefined && response.pageInfo && response.pageInfo.totalResults === 0) return [];
  if (!Array.isArray(response.items)) throw Error('一覧 API の応答形式が不正です。');
  return response.items;
}

function all_(ctx, credential, path, params) {
  const result = [];
  const seen = new Set();
  let page;
  do {
    const response = api_(ctx, credential, path, page ? {...params, pageToken: page} : params);
    result.push(...items_(response));
    page = response.nextPageToken;
    if (page && seen.has(page)) throw Error('ページトークンが循環しています。');
    seen.add(page);
  } while (page);
  return result;
}

function verify_(ctx, id, credential = id) {
  const rows = all_(ctx, credential, 'channels', {part: 'id', mine: true, maxResults: 50});
  if (rows.length !== 1 || rows[0].id !== id) throw Error('認証先チャンネルIDが一致しません。');
}

function channelInput_(raw) {
  const value = String(raw).trim();
  if (CHANNEL.test(value)) return value;
  const match = value.match(/^(?:https?:\/\/)?(?:www\.|m\.)?youtube\.com\/(channel\/)?([^/?#]+)(?:[/?#].*)?$/i);
  if (match && match[1] && CHANNEL.test(match[2])) return match[2];
  let handle = match && !match[1] ? match[2] : value;
  try {
    handle = decodeURIComponent(handle).normalize('NFC');
  } catch (_) {
    throw Error('チャンネルURLのエンコードが不正です。');
  }
  if (handle.length > 1 && handle.length <= 121 && /^@[\p{L}\p{M}\p{N}_.·-]+$/u.test(handle)) return handle;
  throw Error('チャンネルには UC ID、@ハンドル、または対応する YouTube URL を入力してください。');
}

function ownerHint_(settings = readSettings_()) {
  return channelInput_(settings.ownerChannelId);
}

function resolveChannel_(ctx, raw, credential) {
  const input = channelInput_(raw);
  if (CHANNEL.test(input)) return input;
  if (!CHANNEL.test(credential)) throw Error('先に所有者の UC ID を設定し、所有者を認証してください。');
  const channels = items_(api_(ctx, credential, 'channels', {part: 'id', forHandle: input}));
  if (channels.length !== 1 || !CHANNEL.test(channels[0].id)) throw Error('ハンドルを解決できませんでした。');
  return channels[0].id;
}

function pinnedVideo_(raw) {
  const value = String(raw || '').trim();
  if (!value || VIDEO.test(value)) return value;
  const watchUrl = value.match(/^https?:\/\/(?:www\.|m\.)?youtube\.com\/watch(\?[^#]+)/i);
  const watch = watchUrl && watchUrl[1].match(/[?&]v=([\w-]{11})(?=&|$)/);
  const direct = value.match(/^https?:\/\/(?:(?:www\.|m\.)?youtube\.com\/live\/|youtu\.be\/)([\w-]{11})(?=[/?#]|$)/i);
  if (watch || direct) return (watch || direct)[1];
  throw Error('「先頭に固定する配信」に動画 ID または YouTube の配信 URL を入力してください。');
}

function config_(ctx) {
  const settings = readSettings_();
  const raw = String(settings.playlistId || '').trim();
  const url = raw.match(/^https?:\/\/(?:www\.|m\.)?youtube\.com\/(?:playlist|watch)\?[^#]*$/i);
  const playlist = url ? (raw.match(/[?&]list=([\w-]+)(?:&|$)/) || [])[1] : raw;
  if (!playlist || !/^PL[\w-]+$/.test(playlist)) throw Error('専用再生リストの ID または URL を設定してください。');
  const owner = ownerHint_(settings);
  if (!CHANNEL.test(owner)) throw Error('所有者には UC ID または /channel/UC… URL を設定してください。');
  const interval = intervalMinutes_(settings.intervalMinutes);
  const channels = [];
  const seen = new Set();
  const saved = JSON.parse(ctx.props.getProperty('monitoredChannels') || '[]');
  rows_('チャンネル').forEach(([enabled, input], index) => {
    if (input === '' && enabled === '') return;
    const value = String(enabled).trim().toUpperCase();
    if (!['TRUE', 'FALSE'].includes(value) || !input) {
      throw Error('チャンネルシート ' + (index + 2) + ' 行目に TRUE/FALSE とチャンネルを入力してください。');
    }
    const id = resolveChannel_(ctx, input, owner);
    if (seen.has(id)) throw Error('チャンネルが重複しています。');
    seen.add(id);
    channels.push({id, index: index + 2, enabled: value === 'TRUE'});
  });
  const ids = channels.filter(channel => channel.enabled).map(channel => channel.id);
  if (!ids.length || ids.length > 5) throw Error('有効な監視チャンネルは 1〜5 件にしてください。');
  if (saved.some(id => !seen.has(id))) {
    throw Error('監視解除するときは元のチャンネルを残して FALSE に変更し、同期してください。');
  }
  return {owner, playlist, interval, channels, ids, manualOrder: settings.manualOrder === true,
    pinnedVideoId: pinnedVideo_(settings.pinnedVideoId)};
}

function pair_(cfg) {
  return cfg.owner + '/' + cfg.playlist;
}

function assertReady_(ctx, cfg) {
  if (!cfg.manualOrder) throw Error('YouTube 側を手動並び順に設定し、設定シートの「手動並び順を確認」をオンにしてください。');
  if (ctx.props.getProperty('approvedPlaylist') !== pair_(cfg)) {
    throw Error('この出力先の事前確認を実行してください。');
  }
}

function readPlaylist_(ctx, cfg) {
  const rows = all_(ctx, cfg.owner, 'playlistItems', {
    part: 'snippet,contentDetails', playlistId: cfg.playlist, maxResults: 50
  });
  const ordered = rows.sort((a, b) => a.snippet.position - b.snippet.position).map(row => ({
    item: row.id,
    video: row.contentDetails.videoId,
    channel: row.snippet.videoOwnerChannelId || ''
  }));
  if (new Set(ordered.map(row => row.item)).size !== ordered.length ||
      ordered.some(row => !row.item || !VIDEO.test(row.video))) {
    throw Error('再生リストに識別できない項目があります。');
  }
  return ordered;
}

function dateValue_(raw) {
  if (!raw) return '';
  const timestamp = raw instanceof Date ? raw.getTime() : Date.parse(raw);
  return Number.isFinite(timestamp) ? new Date(timestamp).toISOString() : '';
}

function broadcasts_(ctx, id) {
  const found = new Map();
  for (const status of ['upcoming', 'active']) {
    const rows = all_(ctx, id, 'liveBroadcasts', {
      part: 'id,snippet,status,contentDetails',
      broadcastStatus: status, broadcastType: 'all', maxResults: 50
    });
    for (const row of rows) {
      if (!VIDEO.test(row.id || '') || row.snippet.channelId !== id) throw Error('配信の識別情報が一致しません。');
      if (!row.status || !['public', 'unlisted', 'private'].includes(row.status.privacyStatus)) {
        throw Error('配信の公開範囲を確認できません。');
      }
      const previous = found.get(row.id);
      found.set(row.id, {
        id: row.id, channel: id, title: row.snippet.title || '',
        time: dateValue_(row.snippet.scheduledStartTime) || (previous && previous.time) || '',
        privacy: row.status.privacyStatus,
        lifecycle: row.status.lifeCycleStatus,
        bound: Boolean(row.contentDetails && row.contentDetails.boundStreamId)
      });
    }
  }
  return found;
}

function lookupVideos_(ctx, credential, ids, result) {
  for (let i = 0; i < ids.length; i += 50) {
    const batch = ids.slice(i, i + 50);
    const rows = all_(ctx, credential, 'videos', {
      part: 'snippet,status,liveStreamingDetails', id: batch.join(',')
    });
    const seen = new Set();
    for (const row of rows) {
      if (!batch.includes(row.id) || seen.has(row.id) || !row.snippet || !row.status) {
        throw Error('個別確認の動画情報を照合できません。');
      }
      seen.add(row.id);
      result.set(row.id, row);
    }
    for (const id of batch) {
      if (!seen.has(id)) result.set(id, null);
    }
  }
}

function collect_(ctx, cfg) {
  verify_(ctx, cfg.owner);
  const playlists = items_(api_(ctx, cfg.owner, 'playlists', {part: 'snippet', id: cfg.playlist}));
  if (playlists.length !== 1 || playlists[0].id !== cfg.playlist || playlists[0].snippet.channelId !== cfg.owner) {
    throw Error('対象の再生リストが見つからないか、所有者が一致しません。');
  }
  const current = readPlaylist_(ctx, cfg);
  const candidates = new Map();
  const failed = new Set();
  const statuses = new Map();
  for (const channel of cfg.channels) {
    const {id, enabled} = channel;
    if (!enabled) {
      statuses.set(id, '監視解除');
      continue;
    }
    try {
      if (id !== cfg.owner) verify_(ctx, id);
      const found = broadcasts_(ctx, id);
      for (const [video, item] of found) candidates.set(video, item);
      statuses.set(id, '取得成功（' + found.size + '件）');
    } catch (error) {
      failed.add(id);
      statuses.set(id, '取得失敗 ' + error.message);
      ctx.warnings.push(id + ' ' + error.message);
    }
  }
  const channelSheet = sheet_('チャンネル');
  for (const channel of cfg.channels) {
    channelSheet.getRange(channel.index, 3).setValue(safeCell_(statuses.get(channel.id)));
  }
  if (failed.size === cfg.ids.length) throw Error('監視チャンネルをすべて取得できませんでした。');
  return {current, candidates, failed};
}

function memory_() {
  const memory = new Map();
  for (const [id, channel, count, time] of rows_('管理データ')) {
    if (VIDEO.test(id)) memory.set(id, {
      channel: CHANNEL.test(channel) ? channel : '',
      count: Number(count) === 1 || Number(count) >= 2 ? Math.min(2, Number(count)) : 0,
      time: dateValue_(time)
    });
  }
  return memory;
}

function inspectMissing_(ctx, cfg, data, memory) {
  const known = new Map();
  for (const row of data.current) {
    const channel = row.channel || (memory.get(row.video) || {}).channel || '';
    if (!known.has(row.video) || channel) known.set(row.video, channel);
  }
  for (const [id, item] of memory) {
    if (!known.has(id) && cfg.ids.includes(item.channel)) known.set(id, item.channel);
  }
  const groups = new Map();
  for (const [id, channel] of known) {
    if (data.candidates.has(id) || data.failed.has(channel) || (channel && !cfg.ids.includes(channel))) continue;
    const credential = channel || cfg.owner;
    if (!groups.has(credential)) groups.set(credential, []);
    groups.get(credential).push(id);
  }
  const individual = new Map();
  for (const [credential, ids] of groups) {
    const batchResults = new Map();
    try {
      lookupVideos_(ctx, credential, ids, batchResults);
      for (const [id, value] of batchResults) individual.set(id, value);
    } catch (error) {
      ctx.warnings.push('個別確認を保留しました ' + credential + ' ' + error.message);
    }
  }
  return {known, individual};
}

function decide_(cfg, data, memory, checked, advance) {
  const decisions = new Map();
  for (const [id, item] of data.candidates) {
    let action = '保留';
    let reason = item.bound ? '配信状態を確認できません' : '配信ストリーム未確認（自動で再判定）';
    if (item.privacy !== 'public' ||
        ['complete', 'revoked'].includes(item.lifecycle)) {
      action = '削除';
      reason = '対象外';
    } else if (item.bound &&
        ['created', 'ready', 'testStarting', 'testing', 'liveStarting', 'live'].includes(item.lifecycle)) {
      action = '同期';
      reason = '同期対象（' + item.lifecycle + '）';
    }
    decisions.set(id, {...item, action, reason, count: 0});
  }
  for (const [id, hint] of checked.known) {
    if (decisions.has(id)) continue;
    const previous = memory.get(id) || {};
    const video = checked.individual.get(id);
    const channel = (video && video.snippet.channelId) || hint;
    let count = previous.count || 0;
    let action = '保留';
    let reason = '所属または取得状態を確認できません';
    if (channel && !data.failed.has(channel)) {
      if (!cfg.ids.includes(channel)) {
        action = '削除';
        reason = '監視外・監視解除';
      } else if (checked.individual.has(id)) {
        const live = video && video.liveStreamingDetails;
        const state = video && video.snippet.liveBroadcastContent;
        const privacy = video && video.status.privacyStatus;
        if (video && (privacy && privacy !== 'public' ||
            live && live.actualEndTime ||
            state === 'none' && !live && !previous.time)) {
          action = '削除';
          reason = '終了・非公開・通常動画';
        } else if (live && (state === 'live' || state === 'upcoming' ||
                   live.scheduledStartTime && !live.actualEndTime)) {
          if (advance) count = 0;
          reason = '個別確認では配信中または配信予定';
        } else {
          const nextCount = Math.min(2, count + 1);
          if (advance) count = nextCount;
          if (nextCount >= 2) {
            action = '削除';
            reason = '個別確認後、正常な一覧から連続して消失';
          } else {
            reason = '一覧から消失（次回の正常取得で再確認）';
          }
        }
      }
    }
    // 取得失敗は連続する正常取得の回数を進めない。
    decisions.set(id, {
      id, channel, count, action, reason,
      time: (video && video.liveStreamingDetails && dateValue_(video.liveStreamingDetails.scheduledStartTime)) ||
        previous.time || ''
    });
  }
  return decisions;
}

function plan_(cfg, current, decisions) {
  const ordered = [...decisions.values()].filter(item => item.action === '同期').sort((a, b) => {
    const priority = Number(b.id === cfg.pinnedVideoId) - Number(a.id === cfg.pinnedVideoId);
    if (priority) return priority;
    const difference = (a.time ? Date.parse(a.time) : Infinity) - (b.time ? Date.parse(b.time) : Infinity);
    return difference || cfg.ids.indexOf(a.channel) - cfg.ids.indexOf(b.channel) ||
      (a.id < b.id ? -1 : Number(a.id > b.id));
  });
  const retained = [];
  const operations = [];
  const seen = new Set();
  for (const row of current) {
    const decision = decisions.get(row.video);
    if (decision && (decision.action === '削除' || decision.action === '同期' && seen.has(row.video))) {
      operations.push({type: '削除', ...row});
    } else {
      retained.push(row);
      seen.add(row.video);
    }
  }
  for (const [position, {id: video}] of ordered.entries()) {
    const index = retained.findIndex(row => row.video === video);
    if (index === -1) {
      operations.push({type: '追加', video, position});
      retained.splice(position, 0, {video});
    } else if (index !== position) {
      const [row] = retained.splice(index, 1);
      operations.push({type: '移動', ...row, position});
      retained.splice(position, 0, row);
    }
  }
  return {operations, expected: retained};
}

function showPlan_(data, decisions, plan, old, advance) {
  const byVideo = new Map();
  for (const op of plan.operations) {
    if (!byVideo.has(op.video)) byVideo.set(op.video, []);
    byVideo.get(op.video).push(op.type + (op.position === undefined ? '' : ' ' + (op.position + 1) + '番'));
  }
  const streamRows = [...data.candidates.values()].filter(item => item.privacy === 'public')
    .map(item => {
      const decision = decisions.get(item.id);
      return [item.id, item.channel, item.title, item.time ? new Date(item.time) : '', decision.reason, item.bound ? '紐づけあり' : '未確認'];
    });
  const currentIds = new Set(data.current.map(row => row.video));
  const states = [...decisions.values()].filter(item =>
    item.action !== '削除' || currentIds.has(item.id) || data.candidates.has(item.id));
  const stateRows = states.map(item => [
    item.id, item.channel, advance ? item.count : (old.get(item.id) || {}).count || 0,
    item.time ? new Date(item.time) : '', item.reason, (byVideo.get(item.id) || [item.reason]).join(' / ')
  ]);
  write_('管理データ', stateRows);
  write_('配信一覧', streamRows);
}

function scan_(ctx, cfg, advance) {
  const data = collect_(ctx, cfg);
  const memory = memory_();
  const checked = inspectMissing_(ctx, cfg, data, memory);
  const decisions = decide_(cfg, data, memory, checked, advance);
  const plan = plan_(cfg, data.current, decisions);
  showPlan_(data, decisions, plan, memory, advance);
  return {...data, ...plan};
}

function fingerprint_(rows) {
  return JSON.stringify(rows.map(row => [row.item, row.video]));
}

function apply_(ctx, cfg, plan) {
  assertReady_(ctx, cfg);
  if (plan.operations.length && fingerprint_(readPlaylist_(ctx, cfg)) !== fingerprint_(plan.current)) {
    throw Error('同期の直前に再生リストが変更されたため中断しました。');
  }
  const usage = JSON.parse(ctx.props.getProperty(QUOTA_KEY) || '{}');
  if (usage.used + plan.operations.length * 50 + Math.max(1, Math.ceil(plan.expected.length / 50)) > 10000) {
    throw Error('差分の反映と検証に必要な推定 API 使用量が日次残量を超えています。');
  }
  const inserted = new Map();
  for (const operation of plan.operations) {
    const {type, item, video, position} = operation;
    if (type === '削除') {
      api_(ctx, cfg.owner, 'playlistItems', {id: item}, 'delete');
      continue;
    }
    const snippet = {playlistId: cfg.playlist, position, resourceId: {kind: 'youtube#video', videoId: video}};
    const body = type === '追加' ? {snippet} : {id: item, snippet};
    const response = api_(ctx, cfg.owner, 'playlistItems', {part: 'snippet'}, type === '追加' ? 'post' : 'put', body);
    if (type === '追加') {
      if (!response.id) throw Error('追加後の項目IDを確認できません。');
      inserted.set(video, response.id);
    }
  }
  const expected = plan.expected.map(row => ({...row, item: row.item || inserted.get(row.video)}));
  if (fingerprint_(readPlaylist_(ctx, cfg)) !== fingerprint_(expected)) {
    throw Error('更新後の再生リストが予定差分と一致しません。次回は実態から再計算します。');
  }
}

function testConnection() {
  const report = run_('接続テスト', ctx => {
    const cfg = config_(ctx);
    const data = scan_(ctx, cfg, false);
    return cfg.ids.length - data.failed.size + '/' + cfg.ids.length + ' チャンネルを取得しました。';
  });
  SpreadsheetApp.getUi().alert(report + '\n配信一覧・管理データ・ログを確認してください。');
}

function preview() {
  const report = run_('事前確認', ctx => {
    // 確認をやり直す場合も、同意前は定期実行による書き込みを止める。
    ctx.props.deleteProperty('approvedPlaylist');
    const cfg = config_(ctx);
    if (!cfg.manualOrder) throw Error('YouTube 側を手動並び順に設定して「手動並び順を確認」をオンにしてください。');
    const plan = scan_(ctx, cfg, false);
    if (plan.failed.size || ctx.warnings.length) throw Error('取得エラーを解消してから事前確認を実行してください。');
    return {
      pair: pair_(cfg), current: fingerprint_(plan.current), operations: JSON.stringify(plan.operations),
      count: plan.operations.length
    };
  });
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('事前確認', '出力先 ' + report.pair.split('/')[1] + '\n' +
      '変更候補は ' + report.count + ' 件です。管理データの予定操作を確認してください。\n' +
      'この専用再生リストでは手動追加された項目も同期の対象です。同意しますか。',
      ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  run_('出力先の承認', ctx => {
    const cfg = config_(ctx);
    if (pair_(cfg) !== report.pair || !cfg.manualOrder) throw Error('設定が変わりました。事前確認をやり直してください。');
    const plan = scan_(ctx, cfg, false);
    if (plan.failed.size || ctx.warnings.length || fingerprint_(plan.current) !== report.current ||
        JSON.stringify(plan.operations) !== report.operations) {
      throw Error('取得状態または差分が変わりました。事前確認をやり直してください。');
    }
    ctx.props.setProperty('approvedPlaylist', report.pair);
  });
}

function synchronize_(ctx, cfg) {
  assertReady_(ctx, cfg);
  const plan = scan_(ctx, cfg, true);
  const previous = JSON.parse(ctx.props.getProperty('monitoredChannels') || '[]');
  ctx.props.setProperty('monitoredChannels', JSON.stringify([...new Set([...previous, ...cfg.ids])]));
  apply_(ctx, cfg, plan);
  ctx.props.setProperty('monitoredChannels', JSON.stringify(cfg.ids));
  return plan.operations.length;
}

function syncNow() {
  const count = run_('手動同期', ctx => synchronize_(ctx, config_(ctx)));
  SpreadsheetApp.getUi().alert(count + ' 件の操作を検証しました。取得状況はログを確認してください。');
}

function rebuild() {
  operator_();
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('再構築', '現在の再生リストと配信情報を読み直し、必要な差分を反映します。実行しますか。',
      ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const count = run_('再構築', ctx => synchronize_(ctx, config_(ctx)));
  ui.alert(count + ' 件の操作を検証しました。取得状況はログを確認してください。');
}

function scheduleBuilder_(builder, minutes) {
  if (minutes < 60) return builder.everyMinutes(minutes);
  if (minutes < 1440) return builder.everyHours(minutes / 60);
  return builder.everyDays(1);
}

function startSchedule() {
  const minutes = run_('定期実行の開始', ctx => {
    const cfg = config_(ctx);
    assertReady_(ctx, cfg);
    const existing = ScriptApp.getProjectTriggers().filter(trigger => trigger.getHandlerFunction() === 'scheduledSync');
    const trigger = scheduleBuilder_(ScriptApp.newTrigger('scheduledSync').timeBased(), cfg.interval).create();
    ctx.props.setProperties({triggerId: trigger.getUniqueId(), triggerInterval: String(cfg.interval)});
    for (const previous of existing) ScriptApp.deleteTrigger(previous);
    return cfg.interval;
  });
  SpreadsheetApp.getUi().alert(intervalLabel_(minutes) + '間隔で定期実行を設定しました。');
}

function stopSchedule() {
  run_('定期実行の停止', ctx => {
    ctx.props.deleteProperty('triggerId');
    ctx.props.deleteProperty('triggerInterval');
    for (const trigger of ScriptApp.getProjectTriggers()) {
      if (trigger.getHandlerFunction() === 'scheduledSync') ScriptApp.deleteTrigger(trigger);
    }
  });
}

function scheduledSync(event) {
  const props = operator_();
  if (!event || event.triggerUid !== props.getProperty('triggerId')) return;
  try {
    run_('定期同期', ctx => {
      if (event.triggerUid !== ctx.props.getProperty('triggerId')) return;
      const cfg = config_(ctx);
      if (cfg.interval !== Number(ctx.props.getProperty('triggerInterval'))) {
        ctx.warnings.push('間隔の変更を反映するには「定期実行を開始・間隔を更新」を実行してください。');
        return;
      }
      return synchronize_(ctx, cfg);
    });
  } catch (error) {
    // インストール型トリガーの失敗通知メールを避け、シートに記録済みの状態を残す。
    console.error('定期同期が完了しませんでした。スプレッドシートのログを確認してください。');
  }
}
