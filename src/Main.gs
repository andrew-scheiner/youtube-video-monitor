function createMenu() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Custom')
    .addItem('Backup Spreadsheet', 'backupSpreadsheet')
    //.addItem('Reset Filter', 'resetFilter')
    .addItem('Sort Sheet', 'sortActiveSheet')
    .addSeparator()
    .addItem('View Config Changes', 'viewConfigChanges')
    /*
    .addSeparator()
    .addSubMenu(ui.createMenu('Actions')
      .addItem('Clear Notes', 'clearNotes')
      .addItem('Clear To Neutral', 'clearToNeutral')
      .addItem('Hide Done Actions', 'hideDoneActions')
      .addItem('Reset Status','resetStatus'))
    .addSeparator()
    .addSubMenu(ui.createMenu('Refresh Data Source(s)')
      .addItem('All', 'refreshDataSources')
      .addItem('Data Source 1', 'updateDataSource1'))
    */
    .addToUi();
}

//Source: https://spreadsheet.dev/youtube-channel-notifications-google-apps-script

//@OnlyCurrentDoc

// ======================================================================
// EMAIL ROUTING
// ======================================================================

function getEmailRoutingFromSheet() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName('Routing');

  if (!sheet) {
    throw new Error('Routing sheet not found');
  }

  const values = sheet.getDataRange().getValues();

  // Skip header
  return values.slice(1).reduce((map, row) => {
    const personCode = (row[0] || '').toString().trim().toUpperCase();
    const email = (row[1] || '').toString().trim();

    if (personCode && email) {
      map[personCode] = email;
    }

    Logger.log(map);
    return map;
  }, {});
}

// ======================================================================
// MAIN FUNCTION
// ======================================================================

function checkForNewVideos() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName('Channels');
  if (!sheet) {
    throw new Error('Could not find sheet named "Channels"');
  }

  const channelData = sheet.getDataRange().getValues();
  const headers = (channelData[0] || []).map((h) => h.toString().trim());
  const requiredHeaders = ['ChannelName', 'UploadsPlaylistId', 'LastVideoDate'];
  const missingHeaders = requiredHeaders.filter((header) => !headers.includes(header));

  if (missingHeaders.length > 0) {
    throw new Error(`Channels sheet is missing required column(s): ${missingHeaders.join(', ')}`);
  }

  if (!PropertiesService.getScriptProperties().getProperty('YOUTUBE_API_KEY')) {
    throw new Error('Missing YOUTUBE_API_KEY in Script Properties');
  }

  // 🔹 Load routing dynamically
  const EMAIL_ROUTING = getEmailRoutingFromSheet();
  if (Object.keys(EMAIL_ROUTING).length === 0) {
    throw new Error('Routing sheet has no valid person and email entries');
  }


  // Create a lookup of column indexes by header name
  const col = {};
  headers.forEach((h, i) => (col[h] = i));

  const channels = channelData
    .slice(1)
    .map((row, index) => {
      const statusValue = col.Status !== undefined ? row[col.Status] : '';
      const normalizedStatus = String(statusValue ?? '')
        .trim()
        .toLowerCase();

      if (normalizedStatus === 'ignore' || normalizedStatus === 'stopped') {
        const channelName = row[col.ChannelName] || `Row ${index + 2}`;
        Logger.log(
          `Skipping ${channelName} (row ${index + 2}) — status: ${statusValue || 'blank'}`
        );
        return null;
      }

      return {
        id: row[col.ID],
        channelName: row[col.ChannelName],
        channelId: row[col.ChannelID],
        uploadsPlaylistId: row[col.UploadsPlaylistId],
        lastVideoDate: row[col.LastVideoDate] || '2000-01-01T00:00:00Z',
        person: (row[col.Person] || 'AAS').toString().trim().toUpperCase(),
        status: normalizedStatus || 'active',
        sheetRow: index + 2, // preserve original row since filter(Boolean) below shifts array indexes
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

  // 🔹 Send emails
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

// ======================================================================
// FETCH NEW VIDEOS FOR ONE CHANNEL
// ======================================================================

function getNewVideosForChannel(channel) {
  try {
    const API_KEY = PropertiesService.getScriptProperties().getProperty('YOUTUBE_API_KEY');

    if (!API_KEY) {
      throw new Error('Missing YOUTUBE_API_KEY in Script Properties');
    }

    if (!channel.uploadsPlaylistId) {
      Logger.log(`⚠️ Missing UploadsPlaylistId for ${channel.channelName}`);
      return [];
    }

    const url =
      `https://www.googleapis.com/youtube/v3/playlistItems?` +
      `key=${encodeURIComponent(API_KEY)}` +
      `&playlistId=${encodeURIComponent(channel.uploadsPlaylistId)}` +
      `&part=snippet` +
      `&maxResults=50`;

    const lastNotificationDate = new Date(channel.lastVideoDate);

    const validLastDate = isNaN(lastNotificationDate.getTime())
      ? new Date('2000-01-01T00:00:00Z')
      : lastNotificationDate;

    const videos = [];
    const seenPageTokens = new Set();
    let pageToken = '';

    do {
      const pageUrl = pageToken ? `${url}&pageToken=${encodeURIComponent(pageToken)}` : url;
      const response = UrlFetchApp.fetch(pageUrl, { muteHttpExceptions: true });
      const responseCode = response.getResponseCode();

      if (responseCode !== 200) {
        Logger.log(
          `⚠️ API failed for ${channel.channelName} (${channel.uploadsPlaylistId}) - HTTP ${responseCode}`
        );
        Logger.log(response.getContentText());
        return [];
      }

      const data = JSON.parse(response.getContentText());
      if (!Array.isArray(data.items)) {
        throw new Error('YouTube API response is missing playlist items');
      }

      data.items.forEach((item) => {
        const snippet = item.snippet;
        const published = snippet?.publishedAt;
        const publishedDate = new Date(published);

        if (!published || isNaN(publishedDate.getTime())) {
          throw new Error('Playlist item has an invalid publication date');
        }

        if (publishedDate <= validLastDate) {
          return;
        }

        if (!snippet.title || !snippet.resourceId?.videoId) {
          throw new Error('New playlist item is missing its title or video ID');
        }

        videos.push({
          title: snippet.title,
          link: `https://www.youtube.com/watch?v=${snippet.resourceId.videoId}`,
          published: published,
          thumbnail: snippet.thumbnails?.medium?.url || '',
        });
      });

      pageToken = data.nextPageToken ?? '';
      if (typeof pageToken !== 'string' || (pageToken && seenPageTokens.has(pageToken))) {
        throw new Error('YouTube API returned an invalid or repeated page token');
      }
      if (pageToken) {
        seenPageTokens.add(pageToken);
      }
    } while (pageToken);

    return videos.sort((a, b) => new Date(b.published) - new Date(a.published));
  } catch (error) {
    Logger.log(
      `❌ Error fetching videos for ${channel.channelName} (UploadsPlaylistId: ${channel.uploadsPlaylistId}): ${error}`
    );
    return [];
  }
}

// ======================================================================
// EMAIL HTML GENERATOR
// ======================================================================

function generateEmailContent(newVideosByChannel) {
  const styles = {
    container: 'font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 20px;',
    mainTitle: 'color: #333; margin-bottom: 20px;',
    channelSection: 'margin-bottom: 30px;',
    channelTitle: 'color: #333; margin-bottom: 15px;',
    videoCard: 'margin-bottom: 20px; border: 1px solid #ddd; padding: 15px; border-radius: 5px;',
    videoContainer: 'display: flex; align-items: start;',
    thumbnail: 'width: 120px; height: 90px; margin-right: 15px; border-radius: 3px;',
    videoTitle: 'color: #167ac6; text-decoration: none; font-weight: bold; font-size: 16px;',
    publishDate: 'color: #666; margin: 5px 0; font-size: 14px;',
    footer: 'margin-top: 30px; font-size: 14px; color: #555; text-align: center;',
  };

  const spreadsheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
  // embed thumbnails inline (cid) instead of remote URLs, since remote images get silently blocked by some mail clients
  const inlineImages = {};
  let thumbnailCounter = 0;

  let html = `
    <div style="${styles.container}">
      <h1 style="${styles.mainTitle}">New YouTube Videos</h1>
  `;

  newVideosByChannel.forEach(({ channel, videos }) => {
    html += `
      <div style="${styles.channelSection}">
        <h2 style="${styles.channelTitle}">${channel.channelName}</h2>
    `;

    videos.forEach((video) => {
      const cid = video.thumbnail
        ? getInlineThumbnailCid(video.thumbnail, inlineImages, thumbnailCounter++)
        : '';

      html += `
        <div style="${styles.videoCard}">
          <div style="${styles.videoContainer}">
            ${
              cid
                ? `
              <img src="cid:${cid}"
                alt="Video thumbnail"
                style="${styles.thumbnail}"
              />
            `
                : ''
            }
            <div>
              <a href="${video.link}"
                style="${styles.videoTitle}">
                ${video.title}
              </a>
              <p style="${styles.publishDate}">
                Published: ${GASLibrary.formatDate_ddMMyyyy(new Date(video.published))}
              </p>
            </div>
          </div>
        </div>
      `;
    });

    html += `</div>`;
  });

  html += `
      <div style="${styles.footer}">
        <p>View or update your YouTube Channels list here:<br>
        <a href="${spreadsheetUrl}" style="color: #167ac6;">Open Spreadsheet</a></p>
      </div>
    </div>
  `;

  return { html, inlineImages };
}

// fetches a thumbnail as a blob and registers it under a unique cid, falling back to no image on failure
function getInlineThumbnailCid(thumbnailUrl, inlineImages, index) {
  try {
    const blob = UrlFetchApp.fetch(thumbnailUrl, { muteHttpExceptions: true }).getBlob();
    const cid = `thumbnail_${index}`;
    inlineImages[cid] = blob;
    return cid;
  } catch (error) {
    Logger.log(`⚠️ Failed to fetch thumbnail for inline embedding (${thumbnailUrl}): ${error}`);
    return '';
  }
}

// ======================================================================
// SEND EMAIL
// ======================================================================

function sendNotificationEmail(htmlContent, recipient, inlineImages) {
  const subject = 'New Videos From Your Favorite YouTube Channels 📺';

  MailApp.sendEmail({
    to: recipient,
    subject: subject,
    htmlBody: htmlContent,
    inlineImages: inlineImages,
  });
}
