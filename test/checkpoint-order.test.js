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
