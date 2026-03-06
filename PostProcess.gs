var AUTO_LINKS_START_MARKER = '--- AUTO LINKS START ---';
var AUTO_LINKS_END_MARKER = '--- AUTO LINKS END ---';

function postProcessSymposiumLinksAndSurveySummary() {
  var ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  var linkInputs = loadPostProcessLinkInputs_(ss);

  var sourceDocUrl = getMetaValue_(ss, 'source_doc_url');
  if (!sourceDocUrl) {
    throw new Error('Meta key "source_doc_url" is missing. Run generateSymposiumDocs() first.');
  }

  var sourceDocId = extractGoogleDocId_(sourceDocUrl);
  if (!sourceDocId) {
    throw new Error('Meta key "source_doc_url" is not a valid Google Doc URL: ' + sourceDocUrl);
  }

  var payload = loadPayload_();
  var optionOrder = payload.gridColumns && payload.gridColumns.length
    ? payload.gridColumns
    : getDefaultSurveyGridOptions_();

  var responsesData = loadSurveyResponses_(linkInputs.sheetsUrl, payload.question1, payload.question2);
  var gridCounts = buildGridCounts_(responsesData, optionOrder);

  var summaryDoc = createSurveySummaryDoc_({
    notesTitle: payload.notesTitle || CONFIG.DOC_TITLE_BASE,
    gridQuestionTitle: responsesData.gridQuestionTitle,
    presenters: gridCounts.presenters,
    options: gridCounts.options,
    countsByPresenter: gridCounts.countsByPresenter,
    question1Title: responsesData.question1Title,
    question1Responses: responsesData.question1Responses,
    question2Title: responsesData.question2Title,
    question2Responses: responsesData.question2Responses
  });

  var sourceDoc = DocumentApp.openById(sourceDocId);
  var sourceBody = sourceDoc.getBody();
  replaceManagedLinksBlock_(sourceBody, [
    {label: linkInputs.link1Label, url: linkInputs.link1Url},
    {label: linkInputs.formLabel, url: linkInputs.formUrl},
    {label: linkInputs.sheetsLabel, url: summaryDoc.url}
  ]);
  sourceDoc.saveAndClose();

  var result = {
    sourceDocUrl: sourceDocUrl,
    sourceDocId: sourceDocId,
    summaryDocUrl: summaryDoc.url,
    summaryDocId: summaryDoc.id,
    link1Label: linkInputs.link1Label,
    link1Url: linkInputs.link1Url,
    formLabel: linkInputs.formLabel,
    formUrl: linkInputs.formUrl,
    sheetsLabel: linkInputs.sheetsLabel,
    sheetsSummaryUrl: summaryDoc.url,
    sheetsUrl: linkInputs.sheetsUrl,
    processedAt: new Date().toISOString(),
    presenterCount: gridCounts.presenters.length,
    optionCount: gridCounts.options.length
  };

  Logger.log('Post-process summary result: ' + JSON.stringify(result));
  return result;
}

function replaceManagedLinksBlock_(body, linkItems) {
  var markers = findManagedLinksMarkers_(body);
  if (markers.startIndex !== -1 && markers.endIndex !== -1) {
    removeBodyRangeSafely_(body, markers.startIndex, markers.endIndex);
  }

  ensureSingleBlankSeparatorAtEnd_(body);

  appendManagedMarkerParagraph_(body, AUTO_LINKS_START_MARKER);
  for (var li = 0; li < linkItems.length; li++) {
    appendHyperlinkLine_(body, linkItems[li].label, linkItems[li].url);
  }
  appendManagedMarkerParagraph_(body, AUTO_LINKS_END_MARKER);
}

function removeBodyRangeSafely_(body, startIndex, endIndex) {
  for (var i = endIndex; i >= startIndex; i--) {
    var child = body.getChild(i);
    if (
      isParagraphLikeElement_(child) &&
      countParagraphLikeChildren_(body) <= 1
    ) {
      clearElementText_(child);
      continue;
    }
    try {
      body.removeChild(child);
    } catch (err) {
      if (String(err).indexOf("Can't remove the last paragraph in a document section.") !== -1) {
        clearElementText_(child);
        continue;
      }
      throw err;
    }
  }
}

function countParagraphLikeChildren_(body) {
  var count = 0;
  for (var i = 0; i < body.getNumChildren(); i++) {
    if (isParagraphLikeElement_(body.getChild(i))) {
      count++;
    }
  }
  return count;
}

function isParagraphLikeElement_(element) {
  var type = element.getType();
  return type === DocumentApp.ElementType.PARAGRAPH || type === DocumentApp.ElementType.LIST_ITEM;
}

function clearElementText_(element) {
  var type = element.getType();
  if (type === DocumentApp.ElementType.PARAGRAPH) {
    element.asParagraph().setText(' ');
    return;
  }
  if (type === DocumentApp.ElementType.LIST_ITEM) {
    element.asListItem().setText(' ');
  }
}

function ensureSingleBlankSeparatorAtEnd_(body) {
  var last = body.getChild(body.getNumChildren() - 1);
  if (last.getType() === DocumentApp.ElementType.PARAGRAPH) {
    var text = String(last.asParagraph().getText() || '').replace(/^\s+|\s+$/g, '');
    if (!text) return;
  }
  body.appendParagraph('');
}

function appendManagedMarkerParagraph_(body, textValue) {
  var p = body.appendParagraph(textValue);
  p.setSpacingAfter(0);
  p.setSpacingBefore(0);
  p.setLineSpacing(1.0);
  p.editAsText().setFontFamily('Arial').setFontSize(1).setForegroundColor('#FFFFFF');
}

function appendHyperlinkLine_(body, label, url) {
  var cleanLabel = String(label || '').replace(/^\s+|\s+$/g, '');
  var cleanUrl = String(url || '').replace(/^\s+|\s+$/g, '');
  if (!cleanLabel) {
    throw new Error('Hyperlink label cannot be empty.');
  }
  if (!cleanUrl) {
    throw new Error('Hyperlink URL cannot be empty for label: ' + cleanLabel);
  }

  var paragraph = body.appendParagraph(cleanLabel);
  paragraph.setSpacingAfter(0);
  paragraph.setSpacingBefore(0);
  paragraph.setLineSpacing(1.15);

  var text = paragraph.editAsText();
  text.setFontFamily('Arial');
  text.setFontSize(11);
  text.setLinkUrl(0, cleanLabel.length - 1, cleanUrl);
  text.setUnderline(0, cleanLabel.length - 1, true);
}

function findManagedLinksMarkers_(body) {
  var startIndex = -1;
  var endIndex = -1;

  for (var i = 0; i < body.getNumChildren(); i++) {
    var child = body.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) continue;

    var text = child.asParagraph().getText();
    if (text === AUTO_LINKS_START_MARKER && startIndex === -1) {
      startIndex = i;
      continue;
    }
    if (text === AUTO_LINKS_END_MARKER && startIndex !== -1) {
      endIndex = i;
      break;
    }
  }

  if (startIndex !== -1 && endIndex === -1) {
    endIndex = body.getNumChildren() - 1;
  }

  return {
    startIndex: startIndex,
    endIndex: endIndex
  };
}

function loadPostProcessLinkInputs_(ss) {
  var sheet = CONFIG.SHEET_NAME ? ss.getSheetByName(CONFIG.SHEET_NAME) : ss.getSheets()[0];
  if (!sheet) {
    throw new Error('Worksheet not found for post-process input resolution.');
  }

  if (sheet.getLastRow() < 3) {
    throw new Error('Expected at least 3 rows in control sheet (headers, labels, URLs).');
  }

  var headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var headers = [];
  for (var i = 0; i < headerRow.length; i++) {
    headers.push(normalizeHeader_(String(headerRow[i] || '')));
  }

  var link1Idx = findRequiredColumn_(headers, 'link_1');
  var formIdx = findRequiredColumn_(headers, 'form_link');
  var sheetsIdx = findRequiredColumn_(headers, 'sheets_link');

  var labels = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
  var urls = sheet.getRange(3, 1, 1, sheet.getLastColumn()).getValues()[0];
  var metaFormUrl = getMetaValue_(ss, 'form_url');
  var metaResponseSheetUrl = getMetaValue_(ss, 'response_sheet_url');

  var link1Label = readRequiredCellByColumn_(labels, link1Idx, 'link_1 label (row 2)');
  var link1Url = readRequiredCellByColumn_(urls, link1Idx, 'link_1 URL (row 3)');
  var formLabel = readRequiredCellByColumn_(labels, formIdx, 'form_link label (row 2)');
  var formUrl = resolveRequiredUrl_(
    metaFormUrl,
    readOptionalCellByColumn_(urls, formIdx),
    'form_link URL'
  );
  var sheetsLabel = readRequiredCellByColumn_(labels, sheetsIdx, 'sheets_link label (row 2)');
  var sheetsUrl = resolveRequiredUrl_(
    metaResponseSheetUrl,
    readOptionalCellByColumn_(urls, sheetsIdx),
    'sheets_link URL'
  );

  return {
    link1Label: link1Label,
    link1Url: link1Url,
    formLabel: formLabel,
    formUrl: formUrl,
    sheetsLabel: sheetsLabel,
    sheetsUrl: sheetsUrl
  };
}

function findRequiredColumn_(normalizedHeaders, requiredHeaderName) {
  for (var i = 0; i < normalizedHeaders.length; i++) {
    if (normalizedHeaders[i] === requiredHeaderName) {
      return i;
    }
  }
  throw new Error('Required column not found in header row: ' + requiredHeaderName);
}

function readRequiredCellByColumn_(rowValues, columnIndex, label) {
  var value = readOptionalCellByColumn_(rowValues, columnIndex);
  if (!value) {
    throw new Error('Missing required value for ' + label + '.');
  }
  return value;
}

function readOptionalCellByColumn_(rowValues, columnIndex) {
  var raw = columnIndex >= 0 && columnIndex < rowValues.length ? rowValues[columnIndex] : '';
  return String(raw === null || raw === undefined ? '' : raw).replace(/^\s+|\s+$/g, '');
}

function resolveRequiredUrl_(primaryUrl, fallbackUrl, label) {
  var primary = String(primaryUrl || '').replace(/^\s+|\s+$/g, '');
  if (primary) return primary;

  var fallback = String(fallbackUrl || '').replace(/^\s+|\s+$/g, '');
  if (fallback) return fallback;

  throw new Error('Missing required value for ' + label + '. Provide it in Meta first, or row 3 fallback.');
}

function getMetaValue_(ss, key) {
  var metaSheet = ss.getSheetByName('Meta');
  if (!metaSheet) {
    throw new Error('Meta sheet is missing. Run generateSymposiumDocs() first.');
  }

  var normalizedKey = String(key || '').replace(/^\s+|\s+$/g, '');
  if (!normalizedKey) return '';

  var lastRow = metaSheet.getLastRow();
  if (lastRow < 2) return '';

  var rows = metaSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    var rowKey = String(rows[i][0] || '').replace(/^\s+|\s+$/g, '');
    if (rowKey === normalizedKey) {
      return String(rows[i][1] || '').replace(/^\s+|\s+$/g, '');
    }
  }

  return '';
}

function extractGoogleDocId_(url) {
  var s = String(url || '').replace(/^\s+|\s+$/g, '');
  if (!s) return '';

  var patterns = [
    /\/document\/d\/([a-zA-Z0-9_-]+)/,
    /[?&]id=([a-zA-Z0-9_-]+)/,
    /^([a-zA-Z0-9_-]{20,})$/
  ];

  for (var i = 0; i < patterns.length; i++) {
    var m = s.match(patterns[i]);
    if (m && m[1]) return m[1];
  }
  return '';
}

function loadSurveyResponses_(responsesSheetUrl, question1Title, question2Title) {
  var responsesSheetId = extractGoogleSpreadsheetId_(responsesSheetUrl);
  if (!responsesSheetId) {
    throw new Error('Invalid responses sheet URL for sheets_link: ' + responsesSheetUrl);
  }

  var responsesSs = SpreadsheetApp.openById(responsesSheetId);
  var responsesSheet = responsesSs.getSheets()[0];
  if (!responsesSheet) {
    throw new Error('Response spreadsheet has no sheets: ' + responsesSheetUrl);
  }

  var values = responsesSheet.getDataRange().getValues();
  if (!values.length) {
    throw new Error('Response sheet is empty: ' + responsesSheet.getName());
  }

  var headers = values[0];
  var gridQuestionTitle = 'The following presentations have caused me to...';
  var gridColumns = [];

  for (var c = 0; c < headers.length; c++) {
    var headerText = String(headers[c] || '').replace(/^\s+|\s+$/g, '');
    var gridMatch = headerText.match(/^The following presentations have caused me to\.\.\.\s*\[(.+)\]$/);
    if (gridMatch) {
      gridColumns.push({
        index: c,
        presenter: String(gridMatch[1] || '').replace(/^\s+|\s+$/g, ''),
        header: headerText
      });
    }
  }

  if (!gridColumns.length) {
    throw new Error('No checkbox-grid presenter columns found in response sheet headers.');
  }

  var q1Norm = normalizeHeader_(String(question1Title || ''));
  var q2Norm = normalizeHeader_(String(question2Title || ''));
  var q1Index = -1;
  var q2Index = -1;

  for (var h = 0; h < headers.length; h++) {
    var headerNorm = normalizeHeader_(String(headers[h] || ''));
    if (q1Norm && headerNorm === q1Norm && q1Index === -1) {
      q1Index = h;
      continue;
    }
    if (q2Norm && headerNorm === q2Norm && q2Index === -1) {
      q2Index = h;
    }
  }

  if (question1Title && q1Index === -1) {
    throw new Error('Could not find free-response column for question_2: ' + question1Title);
  }
  if (question2Title && q2Index === -1) {
    throw new Error('Could not find free-response column for question_3: ' + question2Title);
  }

  var question1Responses = [];
  var question2Responses = [];
  var rows = [];

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var gridRow = {};

    for (var g = 0; g < gridColumns.length; g++) {
      var gridCol = gridColumns[g];
      var cellValue = gridCol.index < row.length ? row[gridCol.index] : '';
      gridRow[gridCol.presenter] = splitSelections_(cellValue);
    }

    rows.push(gridRow);

    if (q1Index !== -1 && q1Index < row.length) {
      var q1 = String(row[q1Index] || '').replace(/^\s+|\s+$/g, '');
      if (q1) question1Responses.push(q1);
    }
    if (q2Index !== -1 && q2Index < row.length) {
      var q2 = String(row[q2Index] || '').replace(/^\s+|\s+$/g, '');
      if (q2) question2Responses.push(q2);
    }
  }

  return {
    gridQuestionTitle: gridQuestionTitle,
    gridColumns: gridColumns,
    rows: rows,
    question1Title: String(question1Title || ''),
    question1Responses: question1Responses,
    question2Title: String(question2Title || ''),
    question2Responses: question2Responses
  };
}

function buildGridCounts_(responsesData, optionOrder) {
  var options = optionOrder && optionOrder.length ? optionOrder.slice() : getDefaultSurveyGridOptions_();
  var optionTokens = [];
  for (var o = 0; o < options.length; o++) {
    optionTokens.push(normalizeSelectionToken_(options[o]));
  }

  var presenters = [];
  for (var g = 0; g < responsesData.gridColumns.length; g++) {
    presenters.push(responsesData.gridColumns[g].presenter);
  }

  var countsByPresenter = {};
  for (var p = 0; p < presenters.length; p++) {
    var presenter = presenters[p];
    countsByPresenter[presenter] = {};
    for (var x = 0; x < options.length; x++) {
      countsByPresenter[presenter][options[x]] = 0;
    }
  }

  for (var r = 0; r < responsesData.rows.length; r++) {
    var responseRow = responsesData.rows[r];
    for (var pi = 0; pi < presenters.length; pi++) {
      var presenterName = presenters[pi];
      var selectedValues = responseRow[presenterName] || [];
      for (var sv = 0; sv < selectedValues.length; sv++) {
        var token = normalizeSelectionToken_(selectedValues[sv]);
        for (var oi = 0; oi < optionTokens.length; oi++) {
          if (token && token === optionTokens[oi]) {
            countsByPresenter[presenterName][options[oi]]++;
            break;
          }
        }
      }
    }
  }

  return {
    presenters: presenters,
    options: options,
    countsByPresenter: countsByPresenter
  };
}

function createSurveySummaryDoc_(summaryPayload) {
  var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  var title = (summaryPayload.notesTitle || CONFIG.DOC_TITLE_BASE) + ' - Survey Summary - ' + timestamp;

  var doc = DocumentApp.create(title);
  var body = doc.getBody();
  clearBody_(body);

  var gridTitleParagraph = body.getChild(0).asParagraph();
  gridTitleParagraph.setText(summaryPayload.gridQuestionTitle || 'The following presentations have caused me to...');
  gridTitleParagraph.editAsText().setFontFamily('Arial').setFontSize(11);

  var tableRows = [];
  var headerRow = ['Presenter'];
  for (var o = 0; o < summaryPayload.options.length; o++) {
    headerRow.push(summaryPayload.options[o]);
  }
  tableRows.push(headerRow);

  for (var p = 0; p < summaryPayload.presenters.length; p++) {
    var presenter = summaryPayload.presenters[p];
    var row = [presenter];
    for (var c = 0; c < summaryPayload.options.length; c++) {
      var option = summaryPayload.options[c];
      row.push(String(summaryPayload.countsByPresenter[presenter][option] || 0));
    }
    tableRows.push(row);
  }

  var table = body.appendTable(tableRows);
  styleTableArial11_(table);

  appendFreeResponseSection_(body, summaryPayload.question1Title, summaryPayload.question1Responses);
  appendFreeResponseSection_(body, summaryPayload.question2Title, summaryPayload.question2Responses);

  doc.saveAndClose();

  if (CONFIG.OUTPUT_FOLDER_ID) {
    moveFileToFolder_(doc.getId(), CONFIG.OUTPUT_FOLDER_ID);
  }

  return {
    id: doc.getId(),
    url: doc.getUrl()
  };
}

function appendFreeResponseSection_(body, sectionTitle, responses) {
  if (!sectionTitle) return;

  body.appendParagraph('');
  var heading = body.appendParagraph(sectionTitle);
  heading.editAsText().setFontFamily('Arial').setFontSize(11);

  var hasResponse = false;
  for (var i = 0; i < responses.length; i++) {
    var response = String(responses[i] || '').replace(/^\s+|\s+$/g, '');
    if (!response) continue;
    hasResponse = true;
    var item = body.appendListItem(response);
    item.setGlyphType(DocumentApp.GlyphType.BULLET);
    item.editAsText().setFontFamily('Arial').setFontSize(11);
  }

  if (!hasResponse) {
    var empty = body.appendParagraph('(No responses)');
    empty.editAsText().setFontFamily('Arial').setFontSize(11);
  }
}

function styleTableArial11_(table) {
  for (var r = 0; r < table.getNumRows(); r++) {
    var row = table.getRow(r);
    for (var c = 0; c < row.getNumCells(); c++) {
      row.getCell(c).editAsText().setFontFamily('Arial').setFontSize(11);
    }
  }
}

function splitSelections_(value) {
  var text = String(value || '').replace(/^\s+|\s+$/g, '');
  if (!text) return [];

  var pieces = text.split(',');
  var out = [];
  for (var i = 0; i < pieces.length; i++) {
    var token = String(pieces[i] || '').replace(/^\s+|\s+$/g, '');
    if (token) out.push(token);
  }
  return out;
}

function normalizeSelectionToken_(value) {
  return String(value || '').toLowerCase().replace(/^\s+|\s+$/g, '').replace(/\s+/g, ' ');
}

function getDefaultSurveyGridOptions_() {
  return [
    'question a prior belief',
    'talk to someone else',
    'look for other resources',
    'see new connections'
  ];
}

function extractGoogleSpreadsheetId_(url) {
  var s = String(url || '').replace(/^\s+|\s+$/g, '');
  if (!s) return '';

  var patterns = [
    /\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/,
    /[?&]id=([a-zA-Z0-9_-]+)/,
    /^([a-zA-Z0-9_-]{20,})$/
  ];

  for (var i = 0; i < patterns.length; i++) {
    var m = s.match(patterns[i]);
    if (m && m[1]) return m[1];
  }
  return '';
}
