var CONFIG = {
  SHEET_ID: '14e_C84kfyNpRCsFb4VyM8JirPz3P1NqYSpPiXfU0tao',
  SHEET_NAME: '', // leave blank to use first tab
  OUTPUT_FOLDER_ID: '1kOpo0-xQOKB30O3jbVdqbTMSpB9MyEpA', // Symposium Notes folder
  DOC_TITLE_BASE: 'Symposium Notes',
  PHASE: 'both' // '1' | '2' | 'both'
};

function generateSymposiumDocs() {
  var entries = loadEntries_();
  if (!entries.length) {
    throw new Error('No usable rows found in sheet.');
  }

  if (CONFIG.PHASE === '1' || CONFIG.PHASE === 'both') {
    var url1 = createStyledDoc_(entries, false, CONFIG.DOC_TITLE_BASE + ' - Phase 1');
    Logger.log('Created Google Doc (Phase 1): ' + url1);
  }

  if (CONFIG.PHASE === '2' || CONFIG.PHASE === 'both') {
    var url2 = createStyledDoc_(entries, true, CONFIG.DOC_TITLE_BASE + ' - Phase 2');
    Logger.log('Created Google Doc (Phase 2): ' + url2);
  }
}

function loadEntries_() {
  var ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  var sheet = CONFIG.SHEET_NAME ? ss.getSheetByName(CONFIG.SHEET_NAME) : ss.getSheets()[0];
  if (!sheet) throw new Error('Worksheet not found.');

  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  var headers = [];
  for (var h = 0; h < values[0].length; h++) {
    headers.push(normalizeHeader_(String(values[0][h] || '')));
  }

  var idx = {
    order: findColumn_(headers, ['order', 'sequence', 'position', 'index', '#']),
    presenter: findColumn_(headers, ['presenter_names', 'presenters', 'presenter', 'speaker', 'speakers', 'name', 'names', 'name_s']),
    topic: findColumn_(headers, ['topic_description', 'topic', 'title', 'description', 'session']),
    video: findColumn_(headers, ['video_link', 'video', 'recording', 'recording_link', 'url', 'link', 'video_url']),
    time: findColumn_(headers, ['time', 'duration', 'length', 'video_time']),
    secondary: findColumn_(headers, ['secondary_links', 'secondary_docs', 'secondary_doc_links', 'doc_links', 'resources', 'links', 'survey_links', 'followup_links'])
  };

  if (idx.presenter === -1) throw new Error('Could not infer presenter column.');
  if (idx.video === -1) throw new Error('Could not infer video column.');

  var entries = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var presenter = readCell_(row, idx.presenter);
    var topic = readCell_(row, idx.topic) || '(Topic missing)';
    var videoLink = readCell_(row, idx.video);

    if (!presenter && !topic && !videoLink) continue;
    if (!videoLink) continue;

    var time = readCell_(row, idx.time);
    if (!time) time = getVideoDurationFromLink_(videoLink);

    entries.push({
      rawOrder: readCell_(row, idx.order),
      orderNum: parseOrder_(readCell_(row, idx.order)),
      presenter: presenter || '(Presenter missing)',
      topic: topic,
      timeText: time || '(missing)',
      videoLink: videoLink,
      secondaryLinks: parseSecondaryLinks_(readCell_(row, idx.secondary))
    });
  }

  var withOrder = [];
  var withoutOrder = [];
  for (var i = 0; i < entries.length; i++) {
    if (entries[i].orderNum === null) withoutOrder.push(entries[i]);
    else withOrder.push(entries[i]);
  }
  withOrder.sort(function(a, b) { return a.orderNum - b.orderNum; });
  return withOrder.concat(withoutOrder);
}

function createStyledDoc_(entries, includeSecondary, title) {
  var doc = DocumentApp.create(title);
  var body = doc.getBody();
  body.clear();

  // Match reference style: simple list with extra top spacing.
  for (var pre = 0; pre < 4; pre++) body.appendParagraph('');

  for (var i = 0; i < entries.length; i++) {
    var entry = entries[i];
    appendMainEntryLine_(body, entry);
  }

  if (includeSecondary) {
    for (var gap = 0; gap < 3; gap++) body.appendParagraph('');
    appendSecondaryLinksSection_(body, entries);
  }

  doc.saveAndClose();

  if (CONFIG.OUTPUT_FOLDER_ID) {
    var file = DriveApp.getFileById(doc.getId());
    var folder = DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID);
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);
  }

  return doc.getUrl();
}

function appendMainEntryLine_(body, entry) {
  var paragraph = body.appendParagraph('');
  paragraph.setSpacingAfter(0);
  paragraph.setSpacingBefore(0);
  paragraph.setLineSpacing(1.15);
  var text = paragraph.editAsText();

  var name = entry.presenter;
  var suffix = ' (' + entry.timeText + ', ' + entry.topic + ')';
  var line = name + suffix;
  text.setText(line);
  text.setFontFamily('Arial');
  text.setFontSize(11);
  if (name.length > 0) {
    text.setLinkUrl(0, name.length - 1, entry.videoLink);
    text.setUnderline(0, name.length - 1, true);
  }
}

function appendSecondaryLinksSection_(body, entries) {
  var seen = {};
  var links = [];

  for (var i = 0; i < entries.length; i++) {
    for (var j = 0; j < entries[i].secondaryLinks.length; j++) {
      var raw = entries[i].secondaryLinks[j];
      var parsed = parseLabeledLink_(raw);
      var dedupeKey = (parsed.url || '') + '|' + (parsed.label || '');
      if (!seen[dedupeKey]) {
        seen[dedupeKey] = true;
        links.push(parsed);
      }
    }
  }

  for (var k = 0; k < links.length; k++) {
    var item = links[k];
    var paragraph = body.appendParagraph('');
    paragraph.setSpacingAfter(0);
    paragraph.setSpacingBefore(0);
    paragraph.setLineSpacing(1.15);
    var text = paragraph.editAsText();
    var label = item.label || item.url || '';
    text.setText(label);
    text.setFontFamily('Arial');
    text.setFontSize(11);
    if (item.url) {
      text.setLinkUrl(0, label.length - 1, item.url);
      text.setUnderline(0, label.length - 1, true);
    }
  }
}

function parseLabeledLink_(raw) {
  var item = String(raw || '').replace(/^\s+|\s+$/g, '');
  if (!item) return {label: '', url: ''};

  var md = item.match(/^\[([^\]]+)\]\((https?:\/\/[^)]+)\)$/);
  if (md) return {label: md[1], url: md[2]};

  var pipe = item.match(/^(.+?)\s*\|\s*(https?:\/\/\S+)$/);
  if (pipe) return {label: pipe[1].replace(/^\s+|\s+$/g, ''), url: pipe[2]};

  var urlOnly = item.match(/^(https?:\/\/\S+)$/);
  if (urlOnly) return {label: urlOnly[1], url: urlOnly[1]};

  return {label: item, url: ''};
}

function normalizeHeader_(value) {
  return value.toLowerCase().replace(/^\s+|\s+$/g, '').replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
}

function findColumn_(headers, aliases) {
  var normalizedAliases = [];
  for (var i = 0; i < aliases.length; i++) normalizedAliases.push(normalizeHeader_(aliases[i]));
  for (var h = 0; h < headers.length; h++) {
    for (var a = 0; a < normalizedAliases.length; a++) {
      if (headers[h] === normalizedAliases[a]) return h;
    }
  }
  return -1;
}

function readCell_(row, index) {
  if (index === -1 || index >= row.length) return '';
  var v = row[index];
  return (v === null || v === undefined) ? '' : String(v).replace(/^\s+|\s+$/g, '');
}

function parseOrder_(value) {
  if (!value) return null;
  var n = Number(value);
  return isFinite(n) ? n : null;
}

function parseSecondaryLinks_(cell) {
  var text = String(cell || '').replace(/^\s+|\s+$/g, '');
  if (!text) return [];

  var parts = text.split(/[\n;]+/);
  var out = [];
  for (var p = 0; p < parts.length; p++) {
    var s = parts[p].replace(/^\s+|\s+$/g, '');
    if (s) out.push(s);
  }
  return out;
}

function getVideoDurationFromLink_(url) {
  try {
    var fileId = extractDriveFileId_(url);
    if (!fileId) return '';
    // Requires Apps Script Advanced Service: Drive API.
    var file = Drive.Files.get(fileId, {fields: 'videoMediaMetadata'});
    if (!file || !file.videoMediaMetadata || !file.videoMediaMetadata.durationMillis) return '';
    return formatDuration_(Number(file.videoMediaMetadata.durationMillis) / 1000);
  } catch (err) {
    return '';
  }
}

function extractDriveFileId_(url) {
  if (!url) return '';
  var s = String(url);
  var patterns = [
    /\/file\/d\/([a-zA-Z0-9_-]+)/,
    /[?&]id=([a-zA-Z0-9_-]+)/,
    /^([a-zA-Z0-9_-]{20,})$/
  ];

  for (var i = 0; i < patterns.length; i++) {
    var m = s.match(patterns[i]);
    if (m && m[1]) return m[1];
  }
  return '';
}

function formatDuration_(seconds) {
  if (!isFinite(seconds) || seconds <= 0) return '';
  var total = Math.floor(seconds);
  var h = Math.floor(total / 3600);
  var m = Math.floor((total % 3600) / 60);
  var s = total % 60;

  if (h > 0) return h + ':' + pad2_(m) + ':' + pad2_(s);
  return m + ':' + pad2_(s);
}

function pad2_(n) {
  var s = String(n);
  return s.length < 2 ? '0' + s : s;
}
