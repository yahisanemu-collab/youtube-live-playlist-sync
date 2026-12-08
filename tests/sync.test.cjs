const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const owner = 'UC' + 'o'.repeat(22);
const first = 'UC' + 'a'.repeat(22);
const second = 'UC' + 'b'.repeat(22);
const playlist = 'PLtest';
const vid = number => 'v' + String(number).padStart(10, '0');
const time = '2027-01-02T03:00:00Z';
const source = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');

function mock({approved = true} = {}) {
  const current = [];
  const broadcasts = new Map();
  const videos = new Map();
  const failed = new Set();
  const writes = [];
  const readCalls = [];
  const props = new Map();
  if (approved) props.set('approvedPlaylist', owner + '/' + playlist);
  const ctx = {
    props: {
      getProperty: key => props.get(key),
      setProperty: (key, value) => props.set(key, value)
    },
    warnings: []
  };
  const cfg = {
    owner, playlist, manualOrder: true, ids: [first, second],
    channels: [{id: first, index: 2, enabled: true}, {id: second, index: 3, enabled: true}]
  };
  let memory = new Map();
  let nextItem = 100;
  const state = {failPlaylist: false, failInsert: false, mutateBeforeWrite: false};
  function api(ctx, credential, endpoint, params, method = 'get', body) {
    if (method !== 'get') {
      writes.push({endpoint, method, params, body});
      if (endpoint !== 'playlistItems') throw Error('unexpected write');
      if (method === 'delete') {
        current.splice(current.findIndex(row => row.item === params.id), 1);
        return {};
      }
      const {position, resourceId: {videoId}} = body.snippet;
      if (method === 'put') {
        const index = current.findIndex(row => row.item === body.id);
        const [row] = current.splice(index, 1);
        current.splice(position, 0, row);
        return {id: row.item};
      }
      const id = 'item-' + nextItem++;
      current.splice(position, 0, {item: id, video: videoId, channel: videos.get(videoId)?.snippet.channelId || ''});
      if (state.failInsert) throw Error('response lost after insert');
      return {id};
    }
    readCalls.push({credential, endpoint, params});
    let rows;
    if (endpoint === 'channels') {
      if (failed.has(credential)) throw Error('token expired');
      rows = [{id: params.forHandle ? first : credential}];
    } else if (endpoint === 'playlists') {
      rows = [{id: playlist, snippet: {channelId: owner}}];
    } else if (endpoint === 'liveBroadcasts') {
      rows = (broadcasts.get(credential) || []).filter(row => row.mockStatus === params.broadcastStatus);
    } else if (endpoint === 'playlistItems') {
      if (state.failPlaylist) throw Error('playlist unavailable');
      if (state.mutateBeforeWrite && readCalls.filter(call =>
        call.endpoint === 'playlistItems' && !call.params.pageToken).length === 2) {
        putCurrent(999, second);
      }
      rows = current.map((row, position) => ({
        id: row.item,
        snippet: {position, videoOwnerChannelId: row.channel},
        contentDetails: {videoId: row.video}
      }));
    } else if (endpoint === 'videos') {
      rows = params.id.split(',').map(id => videos.get(id)).filter(Boolean);
    } else {
      throw Error('unexpected endpoint ' + endpoint);
    }
    const start = Number(params.pageToken || 0);
    return {
      items: rows.slice(start, start + 50),
      pageInfo: {totalResults: rows.length},
      nextPageToken: rows.length > start + 50 ? String(start + 50) : undefined
    };
  }
  const sandbox = vm.createContext({
    mockApi: api,
    mockSheet: () => ({getRange: () => ({setValue() {}})}),
    getMemory: () => memory,
    saveMemory: (decisions, old, advance) => {
      memory = new Map([...decisions].map(([id, row]) => [id, {
        channel: row.channel,
        count: advance ? row.count : old.get(id)?.count || 0,
        time: row.time
      }]));
    }
  });
  vm.runInContext(source + '\napi_ = mockApi; sheet_ = mockSheet; memory_ = getMemory; showPlan_ = (_, d, p, old, advance) => saveMemory(d, old, advance);', sandbox);
  const methods = vm.runInContext('({sync: synchronize_, scan: scan_, resolve: resolveChannel_, verify: verify_, safeCell: safeCell_})', sandbox);
  function add(num, channel, options = {}) {
    const id = vid(num);
    const items = broadcasts.get(channel) || [];
    items.push({
      id, mockStatus: options.state === 'live' ? 'active' : 'upcoming',
      snippet: {channelId: channel, title: options.title || id, scheduledStartTime: options.time === undefined ? time : options.time},
      contentDetails: options.bound === false ? {} : {boundStreamId: 'bound'},
      status: {privacyStatus: options.privacy || 'public', lifeCycleStatus: options.state || 'ready'}
    });
    broadcasts.set(channel, items);
    videos.set(id, {
      id, snippet: {channelId: channel, liveBroadcastContent: 'upcoming'},
      status: {privacyStatus: options.privacy || 'public'}, liveStreamingDetails: {scheduledStartTime: time}
    });
  }
  function putCurrent(num, channel) {
    current.push({item: 'initial-' + nextItem++, video: vid(num), channel});
  }
  return {
    add, putCurrent, current, videos, broadcasts, failed, writes, readCalls, cfg, ctx, state,
    sync: () => methods.sync(ctx, cfg),
    preview: () => methods.scan(ctx, cfg, false),
    resolve: input => methods.resolve(ctx, input, owner),
    verify: id => methods.verify(ctx, id),
    safeCell: methods.safeCell,
    count: n => memory.get(vid(n))?.count,
    order: () => current.map(row => row.video)
  };
}

test('adds, orders, deduplicates, excludes unlisted and revoked videos and restores a manually removed stream', () => {
  const m = mock();
  m.add(7, second, {time: ''});
  m.add(3, second, {state: 'live'});
  m.add(4, first);
  m.add(2, first);
  m.add(6, first, {privacy: 'unlisted'});
  m.add(8, first, {bound: false});
  m.add(9, first, {state: 'revoked'});
  m.putCurrent(3, second);
  m.putCurrent(3, second);
  m.putCurrent(6, first);
  m.putCurrent(9, first);
  m.putCurrent(10, 'UC' + 'z'.repeat(22));
  m.sync();
  assert.deepEqual(m.order(), [2, 4, 3, 7].map(vid));
  m.current.splice(1, 1);
  assert.equal(m.sync(), 1);
  assert.deepEqual(m.order(), [2, 4, 3, 7].map(vid));
  assert.equal(m.sync(), 0);
  assert.ok(m.writes.every(write => write.endpoint === 'playlistItems'));
});

test('preflight, full scan failure and playlist read failure prevent mutations', () => {
  const m = mock({approved: false});
  m.add(1, first);
  assert.equal(m.preview().operations.length, 1);
  assert.throws(m.sync, /事前確認/);
  assert.equal(m.writes.length, 0);
  const n = mock();
  n.add(1, first);
  n.failed.add(first);
  n.failed.add(second);
  assert.throws(n.sync, /すべて取得/);
  n.state.failPlaylist = true;
  assert.throws(n.sync, /playlist unavailable/);
  assert.equal(n.writes.length, 0);
});

test('partial failure, missing affiliation and delayed streams keep existing items', () => {
  const m = mock();
  m.putCurrent(10, first);
  m.putCurrent(11, '');
  m.putCurrent(12, second);
  m.videos.set(vid(12), {
    id: vid(12), snippet: {channelId: second, liveBroadcastContent: 'live'},
    status: {privacyStatus: 'public'}, liveStreamingDetails: {scheduledStartTime: time}
  });
  m.failed.add(first);
  m.add(1, second);
  m.sync();
  assert.deepEqual(m.order(), [1, 10, 11, 12].map(vid));
  assert.equal(m.count(10), 0);
  assert.equal(m.count(12), 0);
});

test('confirmed end is removed immediately, while uncertain disappearance needs two syncs', () => {
  const m = mock();
  m.putCurrent(1, first);
  m.putCurrent(2, first);
  m.putCurrent(3, first);
  m.videos.set(vid(2), {
    id: vid(2), snippet: {channelId: first, liveBroadcastContent: 'none'},
    status: {privacyStatus: 'public'}, liveStreamingDetails: {actualEndTime: time}
  });
  m.videos.set(vid(3), {
    id: vid(3), snippet: {channelId: first, liveBroadcastContent: 'none'},
    status: {privacyStatus: 'public'}
  });
  m.preview();
  m.preview();
  assert.equal(m.count(1), 0);
  m.sync();
  assert.deepEqual(m.order(), [vid(1)]);
  assert.equal(m.count(1), 1);
  m.failed.add(first);
  m.sync();
  assert.equal(m.count(1), 1);
  m.failed.clear();
  m.sync();
  assert.deepEqual(m.order(), []);
});

test('reads all pages, batches individual checks and preserves manually changed schedules', () => {
  const m = mock();
  for (let i = 1; i <= 55; i++) {
    m.add(i, first);
    m.putCurrent(i, first);
  }
  assert.equal(m.sync(), 0);
  assert.ok(m.readCalls.some(call => call.endpoint === 'liveBroadcasts' && call.params.pageToken === '50'));
  assert.ok(m.readCalls.some(call => call.endpoint === 'playlistItems' && call.params.pageToken === '50'));
  m.broadcasts.get(first)[54].snippet.scheduledStartTime = '2026-12-01T00:00:00Z';
  assert.equal(m.sync(), 1);
  assert.equal(m.order()[0], vid(55));
  m.broadcasts.clear();
  m.sync();
  assert.deepEqual(m.readCalls.filter(call => call.endpoint === 'videos')
    .map(call => call.params.id.split(',').length), [50, 5]);
});

test('partial mutation is reconciled from the real playlist on the next run', () => {
  const m = mock();
  m.add(1, first);
  m.add(2, first);
  m.state.failInsert = true;
  assert.throws(m.sync, /response lost/);
  assert.deepEqual(m.order(), [vid(1)]);
  m.state.failInsert = false;
  assert.equal(m.sync(), 1);
  assert.deepEqual(m.order(), [1, 2].map(vid));
});

test('changes since the scan cancel writes', () => {
  const m = mock();
  m.add(1, first);
  m.state.mutateBeforeWrite = true;
  assert.throws(m.sync, /直前/);
  assert.equal(m.writes.length, 0);
});

test('supports handle URLs, rejects foreign host and escapes formula text', () => {
  const m = mock();
  assert.equal(m.resolve('https://www.youtube.com/@%E9%85%8D%E4%BF%A1/live'), first);
  assert.equal(m.resolve('https://youtube.com/channel/' + second), second);
  assert.throws(() => m.resolve('https://example.com/@channel'), /チャンネル/);
  assert.equal(m.safeCell('=IMPORTXML("x", "y")'), '\'=IMPORTXML("x", "y")');
  m.failed.add(first);
  assert.throws(() => m.verify(first), /token expired/);
});

test('API client retries transient reads and counts each attempt, but does not replay inserts', () => {
  const props = new Map();
  let attempts = 0;
  let failure = 'status';
  const sandbox = vm.createContext({
    Utilities: {formatDate: () => '2026-12-08', sleep() {}},
    UrlFetchApp: {
      fetch(url, options) {
        attempts++;
        assert.equal(options.followRedirects, false);
        assert.equal(options.headers.Authorization, 'Bearer mocked-token');
        if (failure === 'transport') throw Error('request outcome unknown');
        return {
          getResponseCode: () => attempts === 1 ? 503 : 200,
          getContentText: () => '{"items":[]}'
        };
      }
    }
  });
  vm.runInContext(source + "\nservice_ = () => ({hasAccess: () => true, getAccessToken: () => 'mocked-token'});", sandbox);
  const api = vm.runInContext('api_', sandbox);
  const ctx = {props: {getProperty: key => props.get(key), setProperty: (key, value) => props.set(key, value)},
    deadline: Date.now() + 10000, units: 0};
  assert.equal(api(ctx, owner, 'playlistItems', {playlistId: playlist}).items.length, 0);
  assert.equal(attempts, 2);
  assert.equal(ctx.units, 2);
  failure = 'transport';
  assert.throws(() => api(ctx, owner, 'playlistItems', {part: 'snippet'}, 'post', {}), /次回/);
  assert.equal(attempts, 3);
  assert.equal(ctx.units, 52);
  assert.equal(JSON.parse(props.get('youtubeQuota')).used, 52);
});

test('requires a new approval for a new output and stops when manual ordering is unchecked', () => {
  const m = mock();
  m.add(1, first);
  m.cfg.playlist = 'PLanother';
  assert.throws(m.sync, /事前確認/);
  m.cfg.playlist = playlist;
  m.cfg.manualOrder = false;
  assert.throws(m.sync, /手動並び順/);
  assert.equal(m.writes.length, 0);
});

test('an explicitly disabled channel is removed while the other monitored channel remains', () => {
  const m = mock();
  m.add(1, first);
  m.add(2, second);
  m.sync();
  m.cfg.ids = [second];
  m.cfg.channels[0].enabled = false;
  assert.equal(m.sync(), 1);
  assert.deepEqual(m.order(), [vid(2)]);
});

test('pins a confirmed stream ahead of earlier streams and restores the default order when cleared', () => {
  const m = mock();
  m.add(1, first);
  m.add(2, second, {time: '2027-01-03T03:00:00Z'});
  m.add(3, first, {bound: false});
  m.cfg.pinnedVideoId = vid(2);
  m.sync();
  assert.deepEqual(m.order(), [2, 1].map(vid));
  m.cfg.pinnedVideoId = vid(3);
  m.sync();
  assert.deepEqual(m.order(), [1, 2].map(vid));
  m.cfg.pinnedVideoId = vid(2);
  m.sync();
  m.cfg.pinnedVideoId = '';
  m.sync();
  assert.deepEqual(m.order(), [1, 2].map(vid));
});

test('parses a pinned video ID or a supported YouTube link', () => {
  const sandbox = vm.createContext({});
  vm.runInContext(source, sandbox);
  const parse = vm.runInContext('pinnedVideo_', sandbox);
  const id = vid(42);
  assert.equal(parse(''), '');
  assert.equal(parse(id), id);
  assert.equal(parse('https://www.youtube.com/live/' + id + '?si=example'), id);
  assert.equal(parse('https://youtu.be/' + id), id);
  assert.equal(parse('https://www.youtube.com/watch?feature=share&v=' + id), id);
  assert.throws(() => parse('https://example.org/watch?v=' + id), /先頭に固定する配信/);
});

test('automatically adds a public candidate when the next scan finds a bound stream', () => {
  const m = mock();
  m.add(1, first, {bound: false});
  m.add(2, first, {privacy: 'private'});
  assert.equal(m.sync(), 0);
  assert.deepEqual(m.order(), []);
  m.broadcasts.get(first)[0].contentDetails.boundStreamId = 'new-stream';
  assert.equal(m.sync(), 1);
  assert.deepEqual(m.order(), [vid(1)]);
  assert.equal(m.sync(), 0);
});

test('maps all six interval choices to valid clock trigger methods', () => {
  const sandbox = vm.createContext({});
  vm.runInContext(source, sandbox);
  const {parse, schedule} = vm.runInContext('({parse: intervalMinutes_, schedule: scheduleBuilder_})', sandbox);
  const builder = {
    everyMinutes: value => ['minutes', value],
    everyHours: value => ['hours', value],
    everyDays: value => ['days', value]
  };
  for (const [label, method, value] of [
    ['5分', 'minutes', 5], ['15分', 'minutes', 15], ['30分', 'minutes', 30],
    ['60分', 'hours', 1], ['12時間', 'hours', 12], ['24時間', 'days', 1]
  ]) {
    assert.deepEqual(schedule(builder, parse(label)), [method, value]);
  }
  assert.throws(() => parse(10), /更新間隔/);
});

test('migrates existing settings in place and preserves a blank optional pin', () => {
  const values = [
    ['項目', '値'],
    ['playlistId', playlist],
    ['ownerChannelId', owner],
    ['intervalMinutes', 10],
    ['manualOrder', true],
    ['pinnedVideoId', '']
  ];
  const validation = {
    requireValueInList(options) {
      assert.deepEqual(Array.from(options), ['5分', '15分', '30分', '60分', '12時間', '24時間']);
      return this;
    },
    requireCheckbox() { return this; },
    setAllowInvalid() { return this; },
    build() { return {}; }
  };
  const sheet = {
    getDataRange: () => ({getValues: () => values}),
    getRange: row => ({
      setValues: ([entry]) => { values[row - 1] = Array.from(entry); },
      setDataValidation() {}, setNumberFormat() {}, setWrap() {}
    }),
    setColumnWidth() {}
  };
  const sandbox = vm.createContext({
    SpreadsheetApp: {newDataValidation: () => validation},
    mockRows: () => values.slice(1)
  });
  vm.runInContext(source + '\nrows_ = mockRows;', sandbox);
  const {setup, read, pin} = vm.runInContext(
    '({setup: setupSettings_, read: readSettings_, pin: pinnedVideo_})', sandbox
  );
  setup(sheet);
  setup(sheet);
  assert.deepEqual(values.slice(1).map(row => row.slice(0, 2)), [
    ['同期先の再生リスト', playlist], ['再生リストの所有者', owner],
    ['更新間隔', '5分'], ['手動並び順を確認', true], ['先頭に固定する配信', '']
  ]);
  assert.ok(values.slice(1).every(row => row[2]));
  assert.equal(read().ownerChannelId, owner);
  assert.equal(read().manualOrder, true);
  assert.equal(pin(read().pinnedVideoId), '');
});
