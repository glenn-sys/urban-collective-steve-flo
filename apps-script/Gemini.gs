/**
 * RDG Flo - talking to Gemini
 * The AI only reads. It returns fields matching a schema; plain code does every check.
 * Settings live in Script properties: GEMINI_API_KEY (never in code) and GEMINI_MODEL.
 */

// Sends parts (text and PDFs) to Gemini and returns its JSON answer
function geminiJson_(parts, schema) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('GEMINI_API_KEY is missing. Add it in Project Settings > Script properties.');
  let model = props.getProperty('GEMINI_MODEL') || 'gemini-3.5-flash-lite';
  const body = {
    contents: [{ role: 'user', parts: parts }],
    generationConfig: { responseMimeType: 'application/json', responseSchema: schema, thinkingConfig: { thinkingLevel: 'low' } }
  };
  let res = callGemini_(model, key, body);
  if (res.getResponseCode() === 404) {                      // model retired: switch to the newest one available
    model = pickModel_(key);
    props.setProperty('GEMINI_MODEL', model);
    Logger.log('Model no longer available. Switched to ' + model);
    res = callGemini_(model, key, body);
  }
  if (res.getResponseCode() === 400 && /thinking/i.test(res.getContentText())) {
    delete body.generationConfig.thinkingConfig;          // some models do not support this setting
    res = callGemini_(model, key, body);
  }
  if (res.getResponseCode() !== 200) throw new Error('Gemini error ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
  const text = JSON.parse(res.getContentText()).candidates[0].content.parts
    .filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('');
  return JSON.parse(text);
}

// One call, retried with waits when Gemini is busy (429 or 5xx)
function callGemini_(model, key, body) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent';
  let res;
  for (let attempt = 0; attempt < 3; attempt++) {
    res = UrlFetchApp.fetch(url, {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body)
    });
    const code = res.getResponseCode();
    if (code !== 429 && code < 500) return res;
    Utilities.sleep(5000 * (attempt + 1));
  }
  return res;
}

// Newest Flash-Lite model, or newest Flash if there is no Lite
function pickModel_(key) {
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200',
    { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Could not list Gemini models: ' + res.getContentText().slice(0, 300));
  const names = (JSON.parse(res.getContentText()).models || [])
    .filter(function (m) { return (m.supportedGenerationMethods || []).indexOf('generateContent') !== -1; })
    .map(function (m) { return m.name.replace('models/', ''); });
  const byVersion = function (a, b) { return parseFloat(b.split('-')[1]) - parseFloat(a.split('-')[1]); };
  const lite = names.filter(function (n) { return /^gemini-[\d.]+-flash-lite$/.test(n); }).sort(byVersion);
  const flash = names.filter(function (n) { return /^gemini-[\d.]+-flash$/.test(n); }).sort(byVersion);
  const pick = lite[0] || flash[0];
  if (!pick) throw new Error('No Gemini Flash model available for this key.');
  return pick;
}

// Run by hand: checks the model in GEMINI_MODEL works, and how long it takes
function testModelSpeed() {
  const props = PropertiesService.getScriptProperties();
  const model = props.getProperty('GEMINI_MODEL');
  const started = Date.now();
  const res = callGemini_(model, props.getProperty('GEMINI_API_KEY'),
    { contents: [{ parts: [{ text: 'Reply with exactly: OK' }] }] });
  Logger.log(model + ' replied with code ' + res.getResponseCode() + ' in ' + ((Date.now() - started) / 1000).toFixed(1) + ' seconds');
  if (res.getResponseCode() !== 200) Logger.log(res.getContentText().slice(0, 300));
}
