// JCOS upgrades part 2 (19 Dec 2026). Keep this file after Upgrades.gs.
// Plan changes are written into Priorities & Goals with DocumentApp (the Docs REST API cannot be
// switched on for this Apps Script project). allowJcosAccess re-checks Calendar and Docs access.
function planNote_(e) {
  var t = KNOWLEDGE_DOCS['Priorities & Goals'];
  try {
    var d = DocumentApp.openById(t), b = d.getBody();
    if (b.getText().indexOf('Changes made from JCOS') < 0)
      b.appendParagraph('Changes made from JCOS (newest last; the Chief of Staff folds these into the sections above at its next run)').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    b.appendParagraph(Utilities.formatDate(new Date(), TZ, 'EEE d MMM yyyy, HH:mm') + ': ' + String(e).replace(/\s+/g, ' ').trim()).setHeading(DocumentApp.ParagraphHeading.NORMAL);
    d.saveAndClose();
    try { CacheService.getScriptCache().remove('DOC_' + t); } catch (x) {}
    up_refresh_();
    return true;
  } catch (x) { Logger.log('Plan note: ' + x); return false; }
}
function allowJcosAccess() { Logger.log('Calendar: ' + CalendarApp.getDefaultCalendar().getName() + ' | Doc: ' + DocumentApp.openById(KNOWLEDGE_DOCS['Priorities & Goals']).getName()); }
