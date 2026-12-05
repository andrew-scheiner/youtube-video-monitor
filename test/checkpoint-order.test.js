const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const workflows = [
  {
    name: 'scheduled',
    file: path.join(__dirname, '..', 'src', 'Main.gs'),
    run: (context) => context.checkForNewVideos(),
  },
  {
    name: 'manual override',
    file: path.join(__dirname, '..', 'src', 'ManualOverride.gs'),
    run: (context) => context.checkForNewVideosWithOverrideDate(new Date('2025-01-01')),
  },
];

function createWorkflowContext(workflow, recipient, sendFails = false) {
  const events = [];
  const logs = [];
  const headers = ['ChannelName', 'UploadsPlaylistId', 'LastVideoDate', 'Person', 'Status'];
  const row = ['Example channel', 'uploads-playlist', '2024-01-01', 'AAS', 'active'];
  const sheet = {
    getDataRange: () => ({ getValues: () => [headers, row] }),
    getRange: (rowNumber, columnNumber) => ({ rowNumber, columnNumber }),
  };
  const context = {
    GASLibrary: {
      setDateValue: () => events.push('checkpoint'),
    },
    Logger: { log: (message) => logs.push(message) },
    PropertiesService: {
      getScriptProperties: () => ({ getProperty: () => 'test-api-key' }),
    },
    SpreadsheetApp: {
      getActive: () => ({ getSheetByName: () => sheet }),
    },
  };

  vm.runInNewContext(fs.readFileSync(workflow.file, 'utf8'), context, {
    filename: workflow.file,
  });

  context.generateEmailContent = () => ({ html: '<p>new video</p>', inlineImages: {} });
  context.getEmailRoutingFromSheet = () =>
    recipient ? { AAS: recipient } : { OTHER: 'other@example.com' };
  context.getNewVideosForChannel = () => [{ published: '2025-02-01T00:00:00Z' }];
  context.sendNotificationEmail = () => {
    events.push('send');
    if (sendFails) {
      throw new Error('delivery failed');
    }
  };

  return { context, events, logs };
}

for (const workflow of workflows) {
  test(`${workflow.name}: checkpoint advances only after successful delivery`, () => {
    const { context, events } = createWorkflowContext(workflow, 'person@example.com');

    workflow.run(context);

    assert.deepEqual(events, ['send', 'checkpoint']);
  });

  test(`${workflow.name}: missing recipient leaves checkpoint unchanged`, () => {
    const { context, events, logs } = createWorkflowContext(workflow);

    workflow.run(context);

    assert.deepEqual(events, []);
    assert.ok(logs.some((message) => message.includes('No email configured')));
  });

  test(`${workflow.name}: failed delivery leaves checkpoint unchanged`, () => {
    const { context, events } = createWorkflowContext(workflow, 'person@example.com', true);

    assert.throws(() => workflow.run(context), /delivery failed/);
    assert.deepEqual(events, ['send']);
  });
}

function playlistItem(id, published) {
  return {
    snippet: {
      title: `Video ${id}`,
      publishedAt: published,
      resourceId: { videoId: id },
    },
  };
}

function createPaginatedWorkflow(workflow, options = {}) {
  const events = [];
  const logs = [];
  const requests = [];
  const checkpoint = '2025-01-01T00:00:00.000Z';
  const headers = ['ChannelName', 'UploadsPlaylistId', 'LastVideoDate', 'Person', 'Status'];
  const row = ['Example channel', 'uploads-playlist', checkpoint, 'AAS', 'active'];
  const sheet = {
    getDataRange: () => ({ getValues: () => [headers, row] }),
    getRange: (rowNumber, columnNumber) => ({ rowNumber, columnNumber }),
  };
  const latest = '2025-02-07T12:34:56.789Z';
  const pages = options.pages || {
    '': {
      items: [
        playlistItem('1', '2025-02-01T00:00:00Z'),
        playlistItem('old', '2024-12-01T00:00:00Z'),
        playlistItem('2', '2025-02-02T00:00:00Z'),
        playlistItem('3', '2025-02-03T00:00:00Z'),
      ],
      nextPageToken: 'next/+',
    },
    'next/+': {
      items: [
        playlistItem('4', '2025-02-04T00:00:00Z'),
        playlistItem('5', '2025-02-05T00:00:00Z'),
        playlistItem('6', latest),
        playlistItem('7', latest),
      ],
    },
  };
  const context = {
    GASLibrary: {
      formatDate_ddMMyyyy: (date) => date.toISOString(),
      setDateValue: (range, value) => {
        events.push({ type: 'checkpoint', range, value });
        row[2] = value;
      },
    },
    Logger: { log: (message) => logs.push(message) },
    PropertiesService: {
      getScriptProperties: () => ({ getProperty: () => 'test-api-key' }),
    },
    SpreadsheetApp: {
      getActive: () => ({ getSheetByName: () => sheet }),
      getActiveSpreadsheet: () => ({ getUrl: () => 'https://example.com/sheet' }),
    },
    UrlFetchApp: {
      fetch: (url) => {
        const request = new URL(url);
        const token = request.searchParams.get('pageToken') || '';
        requests.push({ token, maxResults: request.searchParams.get('maxResults') });
        if (options.failPage === token) {
          return { getResponseCode: () => 503, getContentText: () => 'unavailable' };
        }
        assert.ok(Object.hasOwn(pages, token), `Unexpected page token: ${token}`);
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify(pages[token]),
        };
      },
    },
  };

  const mainFile = path.join(__dirname, '..', 'src', 'Main.gs');
  vm.runInNewContext(fs.readFileSync(mainFile, 'utf8'), context, { filename: mainFile });
  if (workflow.name === 'manual override') {
    vm.runInNewContext(fs.readFileSync(workflow.file, 'utf8'), context, {
      filename: workflow.file,
    });
  }
  context.getEmailRoutingFromSheet = () =>
    options.missingRecipient ? { OTHER: 'other@example.com' } : { AAS: 'person@example.com' };
  context.sendNotificationEmail = (html, recipient) => {
    events.push({ type: 'send', html, recipient });
    if (options.sendFails) {
      throw new Error('delivery failed');
    }
  };

  return { context, events, logs, requests, row, latest };
}

for (const workflow of workflows) {
  test(`${workflow.name}: sends all new videos from every page before checkpointing the newest`, () => {
    const { context, events, requests, row, latest } = createPaginatedWorkflow(workflow);

    workflow.run(context);

    assert.deepEqual(requests, [
      { token: '', maxResults: '50' },
      { token: 'next/+', maxResults: '50' },
    ]);
    assert.deepEqual(events.map((event) => event.type), ['send', 'checkpoint']);
    for (let id = 1; id <= 7; id++) {
      assert.match(events[0].html, new RegExp(`>\\s*Video ${id}\\s*</a>`));
    }
    assert.doesNotMatch(events[0].html, />\s*Video old\s*<\/a>/);
    assert.equal(events[0].recipient, 'person@example.com');
    assert.equal(events[1].value, latest);
    assert.deepEqual(events[1].range, { rowNumber: 2, columnNumber: 3 });
    assert.equal(row[2], latest);
  });

  test(`${workflow.name}: a later page failure does not send or checkpoint partial results`, () => {
    const options = { failPage: 'next/+' };
    const { context, events, logs, row } = createPaginatedWorkflow(workflow, options);

    workflow.run(context);

    assert.deepEqual(events, []);
    assert.equal(row[2], '2025-01-01T00:00:00.000Z');
    assert.ok(logs.some((message) => message.includes('HTTP 503')));

    options.failPage = undefined;
    workflow.run(context);
    for (let id = 1; id <= 7; id++) {
      assert.match(events[0].html, new RegExp(`>\\s*Video ${id}\\s*</a>`));
    }
    assert.deepEqual(events.map((event) => event.type), ['send', 'checkpoint']);
  });

  test(`${workflow.name}: missing recipient or failed send leaves all fetched videos retryable`, () => {
    for (const options of [{ missingRecipient: true }, { sendFails: true }]) {
      const { context, events, logs, row } = createPaginatedWorkflow(workflow, options);

      if (options.sendFails) {
        assert.throws(() => workflow.run(context), /delivery failed/);
        assert.deepEqual(events.map((event) => event.type), ['send']);
      } else {
        workflow.run(context);
        assert.deepEqual(events, []);
        assert.ok(logs.some((message) => message.includes('No email configured')));
      }
      assert.equal(row[2], '2025-01-01T00:00:00.000Z');

      context.getEmailRoutingFromSheet = () => ({ AAS: 'person@example.com' });
      context.sendNotificationEmail = (html) => events.push({ type: 'retry', html });
      workflow.run(context);
      const retry = events.find((event) => event.type === 'retry');
      for (let id = 1; id <= 7; id++) {
        assert.match(retry.html, new RegExp(`>\\s*Video ${id}\\s*</a>`));
      }
      assert.equal(events.at(-1).type, 'checkpoint');
    }
  });

  test(`${workflow.name}: no videos newer than the checkpoint produces no notification`, () => {
    const { context, events } = createPaginatedWorkflow(workflow, {
      pages: {
        '': {
          items: [
            playlistItem('old', '2024-12-01T00:00:00Z'),
            playlistItem('equal', '2025-01-01T00:00:00Z'),
          ],
        },
      },
    });

    workflow.run(context);

    assert.deepEqual(events, []);
  });
}

test('a malformed new playlist item does not allow partial results to be checkpointed', () => {
  const { context, events, logs } = createPaginatedWorkflow(workflows[0], {
    pages: {
      '': {
        items: [
          playlistItem('1', '2025-02-01T00:00:00Z'),
          { snippet: { publishedAt: '2025-02-02T00:00:00Z' } },
        ],
      },
    },
  });

  context.checkForNewVideos();

  assert.deepEqual(events, []);
  assert.ok(logs.some((message) => message.includes('missing its title or video ID')));
});

test('a repeated page token fails instead of looping or returning partial results', () => {
  const { context, events, logs } = createPaginatedWorkflow(workflows[0], {
    pages: {
      '': { items: [playlistItem('1', '2025-02-01T00:00:00Z')], nextPageToken: 'repeat' },
      repeat: { items: [], nextPageToken: 'repeat' },
    },
  });

  context.checkForNewVideos();

  assert.deepEqual(events, []);
  assert.ok(logs.some((message) => message.includes('repeated page token')));
});
