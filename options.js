const webhook = document.getElementById('webhook');
const saved = document.getElementById('saved');

document.getElementById('save').addEventListener('click', () => {
  chrome.storage.sync.set({ webhookUrl: webhook.value.trim() }, () => {
    saved.textContent = 'Zapisano ✓';
    setTimeout(() => (saved.textContent = ''), 1500);
  });
});

window.addEventListener('DOMContentLoaded', () => {
  chrome.storage.sync.get(['webhookUrl'], ({ webhookUrl }) => {
    if (webhookUrl) webhook.value = webhookUrl;
  });
});