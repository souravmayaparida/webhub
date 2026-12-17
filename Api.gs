/* ================= API ================= */
const API_KEY_PROP = "API_KEY";

function checkApiKey_(key) {
  const real = PropertiesService.getScriptProperties().getProperty(API_KEY_PROP);
  if (!real || String(key) !== real) throw new Error("Unauthorized");
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Routes: one function per "action"
const API_ROUTES = {
  ping:        ()  => "ok",
  getConfig:   ()  => getFormConfig(),
  getHistory:  (p) => getUserHistory(p.email),
  submit:      (p) => syncFormData(p.payload)
};

function handleApi_(action, params) {
  try {
    checkApiKey_(params.key);
    const fn = API_ROUTES[action];
    if (!fn) throw new Error("Unknown action: " + action);
    return json_({ ok: true, data: fn(params) });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function apiGet(e)  { return handleApi_(e.parameter.api, e.parameter); }

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || "{}"); } catch (x) {}
  return handleApi_(body.action, body);
}

/* Run ONCE from the editor to create your key, then read it in Project Settings → Script Properties */
function createApiKey() {
  PropertiesService.getScriptProperties().setProperty(API_KEY_PROP, Utilities.getUuid());
}
