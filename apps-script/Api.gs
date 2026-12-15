/**
 * Api.gs - JSON API so the dashboard can also run on Vercel (or any static host).
 * Paste this as a NEW script file next to WebApp.gs, WebData.gs, WebEdit.gs and OrderForm_Submit.gs,
 * then Deploy > Manage deployments > pencil > New version (access stays "Anyone").
 *
 * The Vercel page sends POST {fn, args} as text/plain (no CORS pre-flight). Every call still carries the admin PIN
 * and goes through the same PIN check, lock-out and script lock as the Apps Script page - nothing is weaker.
 * Only the functions listed below can be called from outside.
 */
function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var table = {
      wa_publicInfo: wa_publicInfo, wa_bundle: wa_bundle, wa_ordersAll: wa_ordersAll, wa_submit: wa_submit, wa_orderSave: wa_orderSave, wa_orderDelete: wa_orderDelete,
      wa_studentSave: wa_studentSave, wa_studentDelete: wa_studentDelete,
      wa_ingSave: wa_ingSave, wa_ingDelete: wa_ingDelete, wa_settingsSave: wa_settingsSave
    };
    if (!Object.prototype.hasOwnProperty.call(table, String(body.fn))) return json_({ error: 'unknown function' });
    return json_({ result: table[body.fn].apply(null, Array.isArray(body.args) ? body.args : []) });
  } catch (err) {
    return json_({ error: String((err && err.message) || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
