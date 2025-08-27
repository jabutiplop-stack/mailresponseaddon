

(function() {
  const STATE = { provider: null, emailData: null, suggestion: null, isEditing: false };

  // Create floating panel UI
  function createPanel() {
    if (document.getElementById('ersh-panel')) return;
    const panel = document.createElement('div');
    panel.id = 'ersh-panel';
    panel.innerHTML = `
      <div id="ersh-header">
        <div id="ersh-title">Proponowana odpowiedź</div>
        <button id="ersh-close" title="Zamknij">×</button>
      </div>
      <div id="ersh-body">
        <div id="ersh-status">Czekam na treść wiadomości…</div>
        <div id="ersh-suggestion"></div>
        <textarea id="ersh-textarea" placeholder="Edytuj odpowiedź…"></textarea>
      </div>
      <div id="ersh-footer">
        <button id="ersh-edit" class="ersh-btn">Edytuj</button>
        <button id="ersh-reject" class="ersh-btn danger">Odrzuć</button>
        <button id="ersh-send" class="ersh-btn primary" disabled>Wyślij</button>
      </div>
    `;
    document.documentElement.appendChild(panel);

    // Events
    panel.querySelector('#ersh-close').addEventListener('click', () => panel.classList.add('hidden'));
    panel.querySelector('#ersh-edit').addEventListener('click', onEditToggle);
    panel.querySelector('#ersh-reject').addEventListener('click', onReject);
    panel.querySelector('#ersh-send').addEventListener('click', onSend);
  }

  function setStatus(msg) {
    const el = document.getElementById('ersh-status');
    if (el) el.textContent = msg;
  }

  function setSuggestion(text) {
    STATE.suggestion = text || '';
    const sug = document.getElementById('ersh-suggestion');
    const ta = document.getElementById('ersh-textarea');
    sug.textContent = text || '';
    ta.value = text || '';
    document.getElementById('ersh-send').disabled = !text;
  }

  function onEditToggle() {
    STATE.isEditing = !STATE.isEditing;
    const sug = document.getElementById('ersh-suggestion');
    const ta = document.getElementById('ersh-textarea');
    if (STATE.isEditing) {
      sug.style.display = 'none';
      ta.style.display = 'block';
      ta.focus();
    } else {
      sug.style.display = 'block';
      ta.style.display = 'none';
      setSuggestion(ta.value);
    }
  }

  function onReject() {
    const panel = document.getElementById('ersh-panel');
    if (panel) panel.classList.add('hidden');
  }

  async function onSend() {
    const text = STATE.isEditing ? document.getElementById('ersh-textarea').value : STATE.suggestion;
    if (!text) return;

    try {
      if (STATE.provider === 'gmail') {
        await gmailInsertAndSend(text);
      } else if (STATE.provider === 'outlook') {
        await outlookInsertAndSend(text);
      } else {
        alert('Nieobsługiwany dostawca.');
      }
    } catch (e) {
      console.error(e);
      alert('Nie udało się wysłać. Spróbuj ręcznie wkleić odpowiedź.');
    }
  }

  // ===== Gmail helpers =====
  function isGmail() { return location.host === 'mail.google.com'; }

  function readGmailOpenEmail() {
    // Try to find the currently open email's subject and body
    const subjectEl = document.querySelector('h2.hP'); // subject
    const bodyEl = document.querySelector('div.a3s.aiL'); // message body container
    const fromEl = document.querySelector('span.gD'); // sender name

    const subject = subjectEl ? subjectEl.textContent.trim() : '';
    const body = bodyEl ? bodyEl.innerText.trim() : '';
    const from = fromEl ? fromEl.getAttribute('email') || fromEl.textContent.trim() : '';

    if (subject || body) {
      return { subject, body, from };
    }
    return null;
  }

  async function gmailOpenReplyBox() {
    // Click the Reply button if compose not visible
    const existing = document.querySelector('div[aria-label="Message Body"]');
    if (!existing) {
      const replyBtn = Array.from(document.querySelectorAll('div[aria-label="Reply"] , td[aria-label="Reply"] , div[role="button"][data-tooltip^="Reply"], div[aria-label^="Odpowiedz"], div[aria-label^="Reply"]')).find(Boolean);
      replyBtn && replyBtn.click();
      await waitFor(() => document.querySelector('div[aria-label="Message Body"]'), 3000);
    }
  }

  async function gmailInsertAndSend(text) {
    await gmailOpenReplyBox();
    const bodyBox = document.querySelector('div[aria-label="Message Body"]');
    if (!bodyBox) throw new Error('Gmail compose box not found');

    // Insert text
    bodyBox.focus();
    document.execCommand('selectAll', false, null);
    document.execCommand('insertText', false, text);

    // Try to click Send
    const sendBtn = document.querySelector('div[role="button"][data-tooltip^="Send"], div[role="button"][data-tooltip^="Wyślij"], div[aria-label^="Send"], div[aria-label^="Wyślij"]');
    if (sendBtn) {
      sendBtn.click();
    } else {
      // Fallback: Ctrl+Enter
      const evt = new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', ctrlKey: true, bubbles: true });
      bodyBox.dispatchEvent(evt);
    }
  }

  // ===== Outlook helpers =====
  function isOutlook() { return location.host === 'outlook.office.com' || location.host === 'outlook.live.com'; }

  function readOutlookOpenEmail() {
    const subjectEl = document.querySelector('[data-test-id="messageSubject"]') || document.querySelector('div[role="heading"][aria-level="2"]');
    const bodyEl = document.querySelector('[data-test-id="messageBody"]') || document.querySelector('div[data-test-id="messageBodyContainer"]');
    const fromEl = document.querySelector('[data-test-id="messageSender"] [role="button"], [data-test-id="messageSender"]');

    const subject = subjectEl ? subjectEl.textContent.trim() : '';
    const body = bodyEl ? bodyEl.innerText.trim() : '';
    const from = fromEl ? fromEl.textContent.trim() : '';

    if (subject || body) return { subject, body, from };
    return null;
  }

  async function outlookOpenReplyBox() {
    const replyBtn = document.querySelector('button[aria-label^="Reply"], button[aria-label^="Odpowiedz"], button[title^="Reply"]');
    replyBtn && replyBtn.click();
    await waitFor(() => document.querySelector('[contenteditable="true"][role="textbox"]'), 3000);
  }

  async function outlookInsertAndSend(text) {
    await outlookOpenReplyBox();
    const box = document.querySelector('[contenteditable="true"][role="textbox"]');
    if (!box) throw new Error('Outlook compose box not found');

    box.focus();
    document.execCommand('selectAll', false, null);
    document.execCommand('insertText', false, text);

    const sendBtn = document.querySelector('button[aria-label^="Send"], button[aria-label^="Wyślij"]');
    if (sendBtn) sendBtn.click();
  }

  // ===== Utilities =====
  function waitFor(predicate, timeout = 5000, interval = 100) {
    return new Promise((resolve, reject) => {
      const start = Date.now();
      const timer = setInterval(() => {
        if (predicate()) { clearInterval(timer); resolve(true); }
        else if (Date.now() - start > timeout) { clearInterval(timer); reject(new Error('waitFor timeout')); }
      }, interval);
    });
  }

  async function fetchSuggestion(emailData) {
    return new Promise((resolve) => {
      chrome.storage.sync.get(['webhookUrl'], async ({ webhookUrl }) => {
        if (!webhookUrl) {
          setStatus('Skonfiguruj adres webhook w opcjach rozszerzenia.');
          resolve(null);
          return;
        }
        try {
          setStatus('Pobieram propozycję odpowiedzi z n8n…');
          const res = await fetch(webhookUrl, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              provider: STATE.provider,
              subject: emailData.subject,
              body: emailData.body,
              from: emailData.from,
              url: location.href
            })
          });
          if (!res.ok) throw new Error('HTTP ' + res.status);
          const data = await res.json().catch(() => ({}));
          const text = data.suggestion || data.reply || (typeof data === 'string' ? data : '');
          resolve(text);
        } catch (e) {
          console.error(e);
          setStatus('Błąd pobierania odpowiedzi z n8n');
          resolve(null);
        }
      });
    });
  }

  async function handleEmailOpen() {
    createPanel();
    const panel = document.getElementById('ersh-panel');
    panel.classList.remove('hidden');
    setSuggestion('');

    let data = null;
    if (isGmail()) {
      STATE.provider = 'gmail';
      data = readGmailOpenEmail();
    } else if (isOutlook()) {
      STATE.provider = 'outlook';
      data = readOutlookOpenEmail();
    } else {
      STATE.provider = null;
    }

    if (!data) { setStatus('Nie wykryto treści wiadomości.'); return; }
    STATE.emailData = data;
    setStatus('Wiadomość odczytana.');

    const suggestion = await fetchSuggestion(data);
    if (suggestion) {
      setSuggestion(suggestion);
      setStatus('Propozycja gotowa.');
    } else {
      setStatus('Brak propozycji.');
    }
  }

  // Observe navigation changes (Gmail/Outlook are SPA)
  let lastPath = '';
  function checkNavChange() {
    if (location.href !== lastPath) {
      lastPath = location.href;
      // Delay to allow DOM to render
      setTimeout(() => {
        // Only trigger when an actual message appears
        if (isGmail() || isOutlook()) {
          setTimeout(handleEmailOpen, 800);
        }
      }, 250);
    }
  }
  setInterval(checkNavChange, 600);

  // Initial
  document.addEventListener('DOMContentLoaded', () => {
    createPanel();
  });
})();