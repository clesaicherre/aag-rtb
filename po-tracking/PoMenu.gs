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

function menuNewPo() { poOpen_('', 'New PO', 'Open the PO form'); }

function menuPoAdmin() { poOpen_('?page=admin', 'PO admin', 'Open the admin page'); }

function poOpen_(query, title, label) {
  var ui = SpreadsheetApp.getUi();
  var row = SpreadsheetApp.getActive().getSheetByName('PO Settings').getDataRange().getDisplayValues()
    .filter(function (r) { return r[0].trim() === 'Form link'; })[0];
  var link = row ? row[1].trim() : '';
  if (!/^https:\/\/script\.google\.com\/[\w.\/-]+\/exec$/.test(link)) {
    ui.alert('The PO form is not set up yet. "Form link" on the PO Settings tab should be the web app link ending in /exec.');
    return;
  }
  var html = '<div style="font:14px Arial,sans-serif;text-align:center;padding-top:18px">' +
    '<a href="' + link + query + '" target="_blank" onclick="setTimeout(function(){google.script.host.close()},500)" ' +
    'style="display:inline-block;background:#444;color:#fff;font-weight:bold;padding:10px 20px;border-radius:4px;' +
    'text-decoration:none">' + label + '</a></div>';
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(320).setHeight(90), title);
}
