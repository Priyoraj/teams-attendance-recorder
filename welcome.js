const result = document.getElementById('result');
const show = (cls, text) => { result.hidden = false; result.className = 'result ' + cls; result.textContent = text; };
document.getElementById('openSettings').addEventListener('click', () => chrome.runtime.sendMessage({ type: 'open-download-settings' }));
document.getElementById('test').addEventListener('click', async (e) => {
  const btn = e.currentTarget;
  btn.disabled = true;
  show('', 'Testing… (if a Save box appears, press Cancel)');
  let r;
  try { r = await chrome.runtime.sendMessage({ type: 'test-download' }); } catch (err) { r = { ok: false, error: String(err) }; }
  btn.disabled = false;
  if (r && r.ok) show('ok', `All good: files save automatically${r.folder ? ' to ' + r.folder : ''}. You can close this tab.`);
  else if (r && r.askDialog) show('bad', 'Chrome asked where to save the file. Click "Open download settings", turn off "Ask where to save each file before downloading", then test again.');
  else show('bad', `The test file could not be saved (${(r && r.error) || 'unknown error'}). Check that Chrome can save to your Downloads folder, then test again.`);
});
