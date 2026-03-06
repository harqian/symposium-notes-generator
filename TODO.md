make form link, doc, and generated sheets link be auto populated
- it may have already done this, in that case make it so that it uses that instead of the extra populated things i had in the main sheet
should check that form settings are the same as the sample


this??

function getDefaultSurveyGridOptions_() {
  return [
    'question a prior belief',
    'talk to someone else',
    'look for other resources',
    'see new connections'
  ];
}

is not ok. just fail graciously when no survey options
