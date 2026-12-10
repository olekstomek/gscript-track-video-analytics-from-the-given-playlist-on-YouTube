// https://docs.google.com/spreadsheets/d/1HS97RilldRiW7dInC4NbJvbpgi-x4YXzQGF6nTBok7A/edit?usp=sharing

/**
 * Sheet layout. Keep it in sync with the spreadsheet after renaming the tab or moving cells.
 *
 *   B1        date and time of the last update
 *   D1        link to the playlist (read back by "Refresh data" and by the time-driven trigger)
 *   A3:L      one row per video, filled in by this script:
 *             A:G  data from the YouTube API (title, published at, views, likes, dislikes, comments, duration)
 *             H:L  ratios computed by the script (L / V, D / V, % L, % D, C / V)
 */
const Config = Object.freeze({
  SHEET_NAME: 'Video Stats',
  LAST_UPDATE_CELL: 'B1',
  PLAYLIST_CELL: 'D1',
  FIRST_DATA_ROW: 3,
  FIRST_DATA_COLUMN: 1, // A
  DATE_FORMAT: 'dd-MMM-yyyy | HH:mm:ss',
  // Both playlistItems.list and videos.list accept at most 50 items per request.
  API_PAGE_SIZE: 50,
  // How long a write waits for another one (menu action or trigger) to finish.
  LOCK_TIMEOUT_MS: 30 * 1000
})

// Order of the columns written by the script, starting at column A.
const COLUMNS = Object.freeze([
  'title', 'publishedAt', 'views', 'likes', 'dislikes', 'comments', 'duration',
  'likesPerView', 'dislikesPerView', 'likesPercent', 'dislikesPercent', 'commentsPerView'
])

// Ratio columns are written as fractions (0.035) and shown as percents (3.50%).
const RATIO_COLUMNS = Object.freeze(['likesPerView', 'dislikesPerView', 'likesPercent', 'dislikesPercent', 'commentsPerView'])
const RATIO_NUMBER_FORMAT = '0.00%'

// ISO 8601 duration as returned by the YouTube API, e.g. PT1H36M26S, P1DT2H3M4S or P0D.
const ISO_8601_DURATION_REGEX = /^P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/

// A playlist ID is taken from the "list" query parameter of a URL, or accepted as is.
const PLAYLIST_ID_IN_URL_REGEX = /[?&]list=([\w-]+)/
const PLAYLIST_ID_REGEX = /^[\w-]{10,}$/

// =HYPERLINK("url";"label") or =HYPERLINK("url","label"): written by older versions of this script.
const HYPERLINK_FORMULA_URL_REGEX = /HYPERLINK\(\s*"([^"]+)"/i

/** Adds the "YouTube stats" menu to the spreadsheet. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('YouTube stats')
    .addItem('Add URL of playlist', 'updateStats')
    .addItem('Refresh data', 'refreshData')
    .addItem('Clear data', 'clearData')
    .addToUi()
}

/** Menu action: asks for a playlist URL, then loads the statistics of its videos. */
function updateStats() {
  const ui = SpreadsheetApp.getUi()
  const answer = ui.prompt('YouTube stats', 'Enter the URL of a playlist on YouTube', ui.ButtonSet.OK_CANCEL)
  if (answer.getSelectedButton() !== ui.Button.OK) {
    return
  }

  const input = answer.getResponseText().trim()
  const playlistId = extractPlaylistId(input)
  if (!playlistId) {
    ui.alert('This is not a link to a YouTube playlist: ' + input)
    return
  }

  // Download first: if the playlist does not exist or the API fails, the old data stays in the sheet.
  const videos = fetchPlaylistVideos(playlistId)
  withSheetLock(() => {
    writePlaylistLink(playlistId)
    writeStats(videos)
  })
}

/**
 * Menu action and time-driven trigger: reloads the statistics of the playlist saved in the sheet.
 * Works without a UI, so it is safe to call from a trigger.
 */
function refreshData() {
  const playlistUrl = readPlaylistLink()
  const playlistId = playlistUrl && extractPlaylistId(playlistUrl)
  if (!playlistId) {
    throw new Error('No playlist link in ' + Config.SHEET_NAME + '!' + Config.PLAYLIST_CELL +
      '. Use "YouTube stats > Add URL of playlist" first.')
  }

  const videos = fetchPlaylistVideos(playlistId)
  withSheetLock(() => writeStats(videos))
}

/** Menu action: removes the data written by the script. Cells to the right of the table are kept. */
function clearData() {
  withSheetLock(() => {
    const sheet = getStatsSheet()
    clearVideoRows(sheet)
    sheet.getRange(Config.LAST_UPDATE_CELL).clearContent()
    sheet.getRange(Config.PLAYLIST_CELL).clearContent()
  })
}

/**
 * Runs the given sheet writes while holding the document lock, so a time-driven trigger and a
 * menu action that run at the same time cannot interleave their clear and write steps.
 * Only writes are locked: downloading from the API can take long and needs no lock, and
 * whichever run writes last leaves a complete, consistent table.
 */
function withSheetLock(writeToSheet) {
  const lock = LockService.getDocumentLock()
  if (!lock.tryLock(Config.LOCK_TIMEOUT_MS)) {
    throw new Error('Another update of ' + Config.SHEET_NAME + ' is still running. Try again in a moment.')
  }
  try {
    writeToSheet()
    // Sheet writes are buffered: apply them before another run can take the lock.
    SpreadsheetApp.flush()
  } finally {
    lock.releaseLock()
  }
}

function fetchPlaylistVideos(playlistId) {
  return fetchVideos(fetchPlaylistVideoIds(playlistId))
}

/** Returns the IDs of all videos in the playlist, in playlist order. */
function fetchPlaylistVideoIds(playlistId) {
  const videoIds = []
  let pageToken

  do {
    const response = YouTube.PlaylistItems.list('contentDetails', {
      playlistId: playlistId,
      maxResults: Config.API_PAGE_SIZE,
      pageToken: pageToken,
      fields: 'nextPageToken,items/contentDetails/videoId'
    })
    for (const item of response.items || []) {
      const videoId = item.contentDetails && item.contentDetails.videoId
      if (videoId) {
        videoIds.push(videoId)
      }
    }
    pageToken = response.nextPageToken
  } while (pageToken)

  return videoIds
}

/**
 * Returns the details of the given videos, in the order of videoIds.
 * Videos that are private or deleted are not returned by the API and are skipped.
 */
function fetchVideos(videoIds) {
  const videosById = new Map()

  for (const batch of chunk(videoIds, Config.API_PAGE_SIZE)) {
    const response = YouTube.Videos.list('snippet,statistics,contentDetails', {
      // No maxResults here: the API does not support it together with id (max 50 IDs instead).
      id: batch.join(','),
      fields: 'items(id,snippet/title,snippet/publishedAt,statistics,contentDetails/duration)'
    })
    for (const video of response.items || []) {
      videosById.set(video.id, video)
    }
  }

  return videoIds.filter(id => videosById.has(id)).map(id => videosById.get(id))
}

/** Writes one row per video in a single batch and saves the time of the update. */
function writeStats(videos) {
  const sheet = getStatsSheet()
  const timeZone = sheet.getParent().getSpreadsheetTimeZone()

  // Rows left over from a longer playlist would otherwise stay in the sheet after a refresh.
  clearVideoRows(sheet)

  if (videos.length > 0) {
    const rows = videos.map(video => toRow(video, timeZone))
    const range = sheet.getRange(Config.FIRST_DATA_ROW, Config.FIRST_DATA_COLUMN, rows.length, COLUMNS.length)
    range.setValues(rows)

    // Columns are found by name, so the ratios must stay one contiguous block in COLUMNS.
    const firstRatioColumn = Config.FIRST_DATA_COLUMN + COLUMNS.indexOf(RATIO_COLUMNS[0])
    sheet.getRange(Config.FIRST_DATA_ROW, firstRatioColumn, rows.length, RATIO_COLUMNS.length)
      .setNumberFormat(RATIO_NUMBER_FORMAT)

    // Titles are rich text links rather than =HYPERLINK() formulas, so quotes in a title
    // cannot break the formula and the argument separator does not depend on the locale.
    const titleColumn = Config.FIRST_DATA_COLUMN + COLUMNS.indexOf('title')
    sheet.getRange(Config.FIRST_DATA_ROW, titleColumn, videos.length, 1)
      .setRichTextValues(videos.map(video => [link(video.snippet.title, videoUrl(video.id))]))
  }

  sheet.getRange(Config.LAST_UPDATE_CELL).setValue(formatDateAndTime(new Date(), timeZone))
}

function toRow(video, timeZone) {
  const statistics = video.statistics || {}
  const views = toNumber(statistics.viewCount)
  const likes = toNumber(statistics.likeCount)
  const dislikes = toNumber(statistics.dislikeCount)
  const comments = toNumber(statistics.commentCount)
  const values = {
    // Filled in below as a rich text link. Writing the raw title here would let a title such as
    // "=1+1" or "-- intro" be parsed as a formula, and "2024" as a number.
    title: '',
    publishedAt: formatDateAndTime(new Date(video.snippet.publishedAt), timeZone),
    views: views,
    likes: likes,
    // Since December 2021 the API returns dislikeCount only to the owner of the video,
    // so for most playlists this cell, and every ratio based on it, stays empty.
    dislikes: dislikes,
    comments: comments,
    duration: formatDuration((video.contentDetails || {}).duration),
    likesPerView: ratio(likes, views),
    dislikesPerView: ratio(dislikes, views),
    // Without dislikes these would always be 100% and 0%, which says nothing, so they stay empty.
    likesPercent: ratio(likes, sum(likes, dislikes)),
    dislikesPercent: ratio(dislikes, sum(likes, dislikes)),
    commentsPerView: ratio(comments, views)
  }
  return COLUMNS.map(column => values[column])
}

/** Converts an ISO 8601 duration (PT1H6M2S) to HH:mm:ss (01:06:02). Days are added to hours. */
function formatDuration(iso8601Duration) {
  const matches = ISO_8601_DURATION_REGEX.exec(iso8601Duration || '')
  if (!matches) {
    return ''
  }

  const [days, hours, minutes, seconds] = matches.slice(1).map(part => Number(part || 0))
  return [days * 24 + hours, minutes, seconds].map(part => String(part).padStart(2, '0')).join(':')
}

/** Returns the playlist ID from a playlist URL, or the input itself if it already is an ID. */
function extractPlaylistId(urlOrId) {
  const fromUrl = PLAYLIST_ID_IN_URL_REGEX.exec(urlOrId)
  if (fromUrl) {
    return fromUrl[1]
  }
  return PLAYLIST_ID_REGEX.test(urlOrId) ? urlOrId : null
}

/** Saves a canonical playlist URL, so the link works even if the user typed only the ID or a watch?v=...&list= URL. */
function writePlaylistLink(playlistId) {
  getStatsSheet().getRange(Config.PLAYLIST_CELL).setRichTextValue(link('playlist', playlistUrl(playlistId)))
}

/**
 * Reads the playlist URL from the sheet: a rich text link, a =HYPERLINK() formula from older versions,
 * or a URL / ID typed into the cell by hand.
 */
function readPlaylistLink() {
  const cell = getStatsSheet().getRange(Config.PLAYLIST_CELL)

  const formula = HYPERLINK_FORMULA_URL_REGEX.exec(cell.getFormula())
  if (formula) {
    return formula[1]
  }

  const richText = cell.getRichTextValue()
  const linkUrl = richText && (richText.getLinkUrl() || firstRunLinkUrl(richText))
  if (linkUrl) {
    return linkUrl
  }

  const text = String(cell.getDisplayValue()).trim()
  return text || null
}

/** getLinkUrl() is null when only part of the text is a link, so look at the runs too. */
function firstRunLinkUrl(richText) {
  const run = richText.getRuns().find(run => run.getLinkUrl())
  return run ? run.getLinkUrl() : null
}

function clearVideoRows(sheet) {
  const lastRow = sheet.getLastRow()
  if (lastRow >= Config.FIRST_DATA_ROW) {
    sheet.getRange(Config.FIRST_DATA_ROW, Config.FIRST_DATA_COLUMN,
      lastRow - Config.FIRST_DATA_ROW + 1, COLUMNS.length).clearContent()
  }
}

/**
 * Always the stats tab by name, never the active sheet: a time-driven trigger has no active
 * sheet, and the user may run a menu action while looking at a chart tab.
 */
function getStatsSheet() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(Config.SHEET_NAME)
  if (!sheet) {
    throw new Error('Sheet "' + Config.SHEET_NAME + '" not found. Update Config.SHEET_NAME after renaming the tab.')
  }
  return sheet
}

function formatDateAndTime(date, timeZone) {
  return Utilities.formatDate(date, timeZone, Config.DATE_FORMAT)
}

function link(text, url) {
  return SpreadsheetApp.newRichTextValue().setText(text).setLinkUrl(url).build()
}

function playlistUrl(playlistId) {
  return 'https://www.youtube.com/playlist?list=' + playlistId
}

function videoUrl(videoId) {
  return 'https://www.youtube.com/watch?v=' + videoId
}

/**
 * The API returns counters as strings, and leaves them out when they are hidden.
 * Anything that is not a number becomes an empty cell too, so a ratio is never NaN.
 */
function toNumber(value) {
  if (value === undefined || value === null || value === '') {
    return ''
  }
  const number = Number(value)
  return Number.isFinite(number) ? number : ''
}

/**
 * numerator / denominator, or an empty cell when either value is hidden by the API ('')
 * or the denominator is 0, e.g. a premiere with no views yet. Never #DIV/0! like a sheet formula.
 */
function ratio(numerator, denominator) {
  if (numerator === '' || denominator === '' || denominator === 0) {
    return ''
  }
  return numerator / denominator
}

/** a + b, or '' when either value is hidden by the API. */
function sum(a, b) {
  return a === '' || b === '' ? '' : a + b
}

function chunk(items, size) {
  const chunks = []
  for (let i = 0; i < items.length; i += size) {
    chunks.push(items.slice(i, i + size))
  }
  return chunks
}
