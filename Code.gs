var CONFIG = {
  SHEET_ID: '14e_C84kfyNpRCsFb4VyM8JirPz3P1NqYSpPiXfU0tao',
  SHEET_NAME: '', // leave blank to use first tab
  OUTPUT_FOLDER_ID: '1kOpo0-xQOKB30O3jbVdqbTMSpB9MyEpA', // Symposium Notes folder
  DOC_TITLE_BASE: 'Symposium Notes',
  CREATE_FORM: true
};

function generateSymposiumDocs() {
  var payload = loadPayload_();
  var entries = payload.entries;
  if (!entries.length) {
    throw new Error('No usable rows found in sheet.');
  }

  var docTitle = payload.notesTitle || CONFIG.DOC_TITLE_BASE;
  var docUrl = createStyledDoc_(entries, docTitle);
  Logger.log('Created Google Doc: ' + docUrl);

  var formUrl = '';
  var formEditUrl = '';
  var sheetUrl = '';
  if (CONFIG.CREATE_FORM) {
    var formResult = createSurveyForm_(payload, docTitle);
    formUrl = formResult.formUrl;
    formEditUrl = formResult.formEditUrl;
    sheetUrl = formResult.sheetUrl;
    Logger.log('Created Google Form (published URL): ' + formUrl);
    Logger.log('Created Google Form (edit URL): ' + formEditUrl);
    Logger.log('Linked response sheet: ' + sheetUrl);
  }

  var result = {
    docUrl: docUrl,
    formUrl: formUrl,
    formEditUrl: formEditUrl,
    sheetUrl: sheetUrl
  };

  persistGenerationArtifacts_(result);

  return result;
}

function getOrCreateMetaSheet_(ss) {
  var metaSheet = ss.getSheetByName('Meta');
  if (!metaSheet) {
    metaSheet = ss.insertSheet('Meta');
  }

  var headerKey = String(metaSheet.getRange(1, 1).getValue() || '').replace(/^\s+|\s+$/g, '');
  var headerValue = String(metaSheet.getRange(1, 2).getValue() || '').replace(/^\s+|\s+$/g, '');
  if (headerKey !== 'key' || headerValue !== 'value') {
    metaSheet.getRange(1, 1, 1, 2).setValues([['key', 'value']]);
  }

  return metaSheet;
}

function upsertMetaValue_(metaSheet, key, value) {
  var normalizedKey = String(key || '').replace(/^\s+|\s+$/g, '');
  if (!normalizedKey) return;

  var lastRow = metaSheet.getLastRow();
  if (lastRow < 2) {
    metaSheet.getRange(2, 1, 1, 2).setValues([[normalizedKey, value || '']]);
    return;
  }

  var keys = metaSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < keys.length; i++) {
    if (String(keys[i][0] || '').replace(/^\s+|\s+$/g, '') === normalizedKey) {
      metaSheet.getRange(i + 2, 2).setValue(value || '');
      return;
    }
  }

  metaSheet.appendRow([normalizedKey, value || '']);
}

function persistGenerationArtifacts_(result) {
  var ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  var metaSheet = getOrCreateMetaSheet_(ss);
  var nowIso = new Date().toISOString();

  upsertMetaValue_(metaSheet, 'source_doc_url', result.docUrl || '');
  upsertMetaValue_(metaSheet, 'form_url', result.formUrl || '');
  upsertMetaValue_(metaSheet, 'form_edit_url', result.formEditUrl || '');
  upsertMetaValue_(metaSheet, 'response_sheet_url', result.sheetUrl || '');
  upsertMetaValue_(metaSheet, 'last_generated_at', nowIso);
}

function loadPayload_() {
  var ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  var sheet = CONFIG.SHEET_NAME ? ss.getSheetByName(CONFIG.SHEET_NAME) : ss.getSheets()[0];
  if (!sheet) throw new Error('Worksheet not found.');

  var values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return {
      entries: [],
      notesTitle: '',
      formTitle: 'Audience survey',
      gridColumns: [],
      question1: '',
      question2: ''
    };
  }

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
    secondary: findColumn_(headers, ['secondary_links', 'secondary_docs', 'secondary_doc_links', 'doc_links', 'resources', 'links', 'survey_links', 'followup_links']),
    notesTitle: findColumn_(headers, ['notes_title', 'doc_title', 'notes_title_name']),
    formTitle: findColumn_(headers, ['form_title', 'survey_title', 'form_name']),
    gridColumns: findColumn_(headers, ['columns', 'options', 'grid_columns']),
    question1: findColumn_(headers, ['question_1', 'question1', 'q1', 'question_2', 'question2']),
    question2: findColumn_(headers, ['question_2', 'question2', 'q2', 'question_3', 'question3', 'q3'])
  };
  if (idx.question2 === idx.question1) {
    idx.question2 = findColumnExcluding_(headers, ['question_3', 'question3', 'q3', 'question_2', 'question2', 'q2'], idx.question1);
  }

  if (idx.presenter === -1) throw new Error('Could not infer presenter column.');
  if (idx.video === -1) throw new Error('Could not infer video column.');

  var entries = [];
  var gridColumns = [];
  var gridSeen = {};
  var notesTitle = '';
  var formTitle = '';
  var question1 = '';
  var question2 = '';

  for (var r = 1; r < values.length; r++) {
    var row = values[r];

    // Collect form-related fields from all rows (arbitrary number of options),
    // not only presenter rows.
    var colOpt = readCell_(row, idx.gridColumns);
    if (colOpt) {
      var colKey = normalizeHeader_(colOpt);
      if (!gridSeen[colKey]) {
        gridSeen[colKey] = true;
        gridColumns.push(colOpt);
      }
    }
    if (!notesTitle) notesTitle = readCell_(row, idx.notesTitle);
    if (!formTitle) formTitle = readCell_(row, idx.formTitle);
    if (!question1) question1 = readCell_(row, idx.question1);
    if (!question2) question2 = readCell_(row, idx.question2);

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
      timeText: time || 'time missing',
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
  return {
    entries: withOrder.concat(withoutOrder),
    notesTitle: notesTitle,
    formTitle: formTitle || 'Audience survey',
    gridColumns: gridColumns,
    question1: question1,
    question2: question2
  };
}

function createStyledDoc_(entries, title) {
  var doc = DocumentApp.create(title);
  var body = doc.getBody();
  clearBody_(body);

  for (var i = 0; i < entries.length; i++) {
    var entry = entries[i];
    appendMainEntryLine_(body, entry, i === 0);
  }

  if (hasAnySecondaryLinks_(entries)) {
    for (var gap = 0; gap < 3; gap++) body.appendParagraph('');
    appendSecondaryLinksSection_(body, entries);
  }

  doc.saveAndClose();

  if (CONFIG.OUTPUT_FOLDER_ID) {
    moveFileToFolder_(doc.getId(), CONFIG.OUTPUT_FOLDER_ID);
  }

  return doc.getUrl();
}

function clearBody_(body) {
  while (body.getNumChildren() > 1) {
    body.removeChild(body.getChild(0));
  }
  if (body.getNumChildren() === 1 && body.getChild(0).getType() === DocumentApp.ElementType.PARAGRAPH) {
    body.getChild(0).asParagraph().setText(' ');
  }
}

function hasAnySecondaryLinks_(entries) {
  for (var i = 0; i < entries.length; i++) {
    if (entries[i].secondaryLinks && entries[i].secondaryLinks.length) return true;
  }
  return false;
}

function createSurveyForm_(payload, docTitle) {
  var form = FormApp.create(payload.formTitle || 'Audience survey');
  form.setCollectEmail(true);
  form.setLimitOneResponsePerUser(false);
  form.setAllowResponseEdits(false);

  var grid = form.addCheckboxGridItem();
  grid.setTitle('The following presentations have caused me to...');
  grid.setRows(getPresenterRows_(payload.entries));
  var surveyOptions = requireSurveyGridOptions_(payload.gridColumns, 'createSurveyForm_');
  grid.setColumns(surveyOptions);
  grid.setRequired(false);

  if (payload.question1) {
    form.addParagraphTextItem().setTitle(payload.question1).setRequired(false);
  }
  if (payload.question2 && payload.question2 !== payload.question1) {
    form.addParagraphTextItem().setTitle(payload.question2).setRequired(false);
  }

  var responseSheetName = (docTitle || payload.formTitle || 'Audience survey') + ' - Responses';
  var responseSheet = SpreadsheetApp.create(responseSheetName);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, responseSheet.getId());

  if (CONFIG.OUTPUT_FOLDER_ID) {
    moveFileToFolder_(form.getId(), CONFIG.OUTPUT_FOLDER_ID);
    moveFileToFolder_(responseSheet.getId(), CONFIG.OUTPUT_FOLDER_ID);
  }

  return {
    formUrl: form.getPublishedUrl(),
    formEditUrl: form.getEditUrl(),
    sheetUrl: responseSheet.getUrl()
  };
}

function requireSurveyGridOptions_(gridColumns, contextLabel) {
  var options = [];
  for (var i = 0; i < (gridColumns || []).length; i++) {
    var value = String(gridColumns[i] || '').replace(/^\s+|\s+$/g, '');
    if (value) options.push(value);
  }
  if (!options.length) {
    var context = contextLabel ? ' in ' + contextLabel : '';
    throw new Error(
      'Missing survey options' + context +
      '. Populate the control-sheet \"columns\" values before running.'
    );
  }
  return options;
}

function getPresenterRows_(entries) {
  var seen = {};
  var rows = [];
  for (var i = 0; i < entries.length; i++) {
    var name = entries[i].presenter;
    var key = normalizeHeader_(name);
    if (!name) continue;
    if (!seen[key]) {
      seen[key] = true;
      rows.push(name);
    }
  }
  return rows;
}

function moveFileToFolder_(fileId, folderId) {
  var file = DriveApp.getFileById(fileId);
  var folder = DriveApp.getFolderById(folderId);
  folder.addFile(file);
  try {
    DriveApp.getRootFolder().removeFile(file);
  } catch (err) {
    // file may not be in root
  }
}

function appendMainEntryLine_(body, entry, useFirstParagraph) {
  var paragraph;
  if (useFirstParagraph && body.getNumChildren() > 0 && body.getChild(0).getType() === DocumentApp.ElementType.PARAGRAPH) {
    paragraph = body.getChild(0).asParagraph();
    paragraph.setText(' ');
  } else {
    paragraph = body.appendParagraph('');
  }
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

function findColumnExcluding_(headers, aliases, excludedIndex) {
  var normalizedAliases = [];
  for (var i = 0; i < aliases.length; i++) normalizedAliases.push(normalizeHeader_(aliases[i]));
  for (var h = 0; h < headers.length; h++) {
    if (h === excludedIndex) continue;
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
