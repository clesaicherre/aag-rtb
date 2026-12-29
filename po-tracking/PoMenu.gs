/**
 * The PO Tracking menu. This is the only script attached to the PO sheet.
 * The form and reminders live in a separate project, because anyone who can edit the sheet can edit this file.
 *
 * @OnlyCurrentDoc
 */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('PO Tracking')
    .addItem('New PO…', 'menuNewPo')
    .addSeparator()
    .addItem('Admin…', 'menuPoAdmin')
    .addToUi();
}

function menuNewPo() {
  var link = poLink_();
  if (!link) return;
  poShow_('<iframe src="' + link + '?popup=1" title="New PO form" style="display:block;border:0;width:100%;height:650px">' +
    '</iframe><p style="margin:8px 12px 0">Form not showing? <a href="' + link + '" target="_blank">Open it in a new tab</a></p>',
    680, 690, 'New PO');
}

function menuPoAdmin() {
  var link = poLink_();
  if (!link) return;
  poShow_('<div style="text-align:center;padding-top:18px"><a href="' + link + '?page=admin" target="_blank" ' +
    'onclick="setTimeout(function(){google.script.host.close()},500)" style="display:inline-block;background:#444;' +
    'color:#fff;font-weight:bold;padding:10px 20px;border-radius:4px;text-decoration:none">Open the admin page</a></div>',
    320, 90, 'PO admin');
}

function poShow_(body, width, height, title) {
  var html = '<style>body{margin:0;font:13px Arial,sans-serif}</style>' + body;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(width).setHeight(height), title);
}

/** The form's web app link from PO Settings, or '' after telling the person it is not set up. */
function poLink_() {
  var row = SpreadsheetApp.getActive().getSheetByName('PO Settings').getDataRange().getDisplayValues()
    .filter(function (r) { return r[0].trim() === 'Form link'; })[0];
  var link = row ? row[1].trim() : '';
  if (/^https:\/\/script\.google\.com\/[\w.\/-]+\/exec$/.test(link)) return link;
  SpreadsheetApp.getUi().alert('The PO form is not set up yet. "Form link" on the PO Settings tab should be the web app ' +
    'link ending in /exec.');
  return '';
}
