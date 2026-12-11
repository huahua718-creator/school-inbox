// 共用 Gemini 呼叫。透過 HTTP header 傳送金鑰，避免金鑰進入 URL。
function gemini_(instruction, parts, schema) {
  const model = props_().getProperty('GEMINI_MODEL') || 'gemini-3.5-flash-lite';
  if (!/^gemini-[a-z0-9.-]+$/.test(model)) throw new Error('GEMINI_MODEL 格式有誤。');
  const generationConfig = {};
  if (schema) {
    generationConfig.responseMimeType = 'application/json';
    generationConfig.responseSchema = schema;
  }
  const response = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': property_('GEMINI_API_KEY') },
    payload: JSON.stringify({
      systemInstruction: { parts: [{ text: instruction }] },
      contents: [{ role: 'user', parts }],
      generationConfig
    }),
    muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) throw new Error('Gemini HTTP ' + response.getResponseCode());
  const candidate = (JSON.parse(response.getContentText()).candidates || [])[0];
  const text = candidate && candidate.finishReason === 'STOP' && candidate.content &&
    (candidate.content.parts || []).filter(part => !part.thought && part.text).map(part => part.text).join('');
  if (!text) throw new Error('Gemini 未回傳完整內容。');
  if (!schema) return text.trim();
  try { return JSON.parse(text); } catch (_) { throw new Error('Gemini 回傳無效 JSON。'); }
}
