function checkForNewVideos_Last7Days() {
  const sevenDaysAgo = new Date();
  sevenDaysAgo.setDate(sevenDaysAgo.getDate() - 7);

  checkForNewVideosWithOverrideDate(sevenDaysAgo);
}


function checkForNewVideosWithOverrideDate(overrideDate) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName('Channels');

  const EMAIL_ROUTING = getEmailRoutingFromSheet();
  const channelData = sheet.getDataRange().getValues();
  const headers = channelData[0].map(h => h.toString().trim());

  const col = {};
  headers.forEach((h, i) => col[h] = i);

  const channels = channelData.slice(1)
    .map((row, index) => {
      const statusValue = col.Status !== undefined ? row[col.Status] : '';
      const normalizedStatus = String(statusValue ?? '').trim().toLowerCase();

      if (normalizedStatus === 'ignore' || normalizedStatus === 'stopped') {
        Logger.log(`Row ${index + 2} skipped — status: ${statusValue}`);
        return null;
      }

      return {
        id: row[col.ID],
        channelName: row[col.ChannelName],
        channelId: row[col.ChannelID],
        uploadsPlaylistId: row[col.UploadsPlaylistId],
        lastVideoDate: overrideDate || row[col.LastVideoDate],
        person: (row[col.Person] || 'AAS').toString().trim().toUpperCase(),
        status: normalizedStatus || 'active',
        sheetRow: index + 2 // preserve original row since filter(Boolean) below shifts array indexes
      };
    })
    .filter(Boolean);

  const updatesByPerson = {};

  channels.forEach((channel) => {
    const videos = getNewVideosForChannel(channel);

    if (videos && videos.length > 0) {
      if (!updatesByPerson[channel.person]) {
        updatesByPerson[channel.person] = [];
      }

      updatesByPerson[channel.person].push({ channel, videos });
    }
  });

  Object.entries(updatesByPerson).forEach(([person, updates]) => {
    const recipient = EMAIL_ROUTING[person];

    if (!recipient) {
      Logger.log(`⚠️ No email configured for '${person}'`);
      return;
    }

    const { html, inlineImages } = generateEmailContent(updates);
    sendNotificationEmail(html, recipient, inlineImages);

    updates.forEach(({ channel, videos }) => {
      GASLibrary.setDateValue(
        sheet.getRange(channel.sheetRow, col.LastVideoDate + 1),
        videos[0].published,
        { format: 'yyyy-MM-dd' }
      );
    });
  });
}