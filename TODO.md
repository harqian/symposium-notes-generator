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
