/* APL Outlook AI Assistant prototype v0.1.0
   Privacy by design: no email content is sent to a backend or AI provider in this build.
   Outlook access is limited to the currently opened message (ReadItem permission).
*/
(function () {
  'use strict';

  const state = { officeReady: false, itemLoaded: false, currentEmail: null };
  const $ = (id) => document.getElementById(id);

  function escapeHtml(value) {
    return String(value == null ? '' : value).replace(/[&<>"']/g, (c) => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    }[c]));
  }

  function addMessage(text, role) {
    const row = document.createElement('div');
    row.className = 'message ' + (role === 'user' ? 'user-message' : 'assistant-message');
    const avatar = document.createElement('div');
    avatar.className = 'message-avatar';
    avatar.textContent = role === 'user' ? 'You' : '✦';
    const bubble = document.createElement('div');
    bubble.className = 'message-bubble';
    String(text).split(/\n+/).filter(Boolean).forEach((line) => {
      const p = document.createElement('p');
      p.textContent = line;
      bubble.appendChild(p);
    });
    row.appendChild(avatar);
    row.appendChild(bubble);
    $('chatHistory').appendChild(row);
    $('chatHistory').scrollTop = $('chatHistory').scrollHeight;
  }

  function setMailStatus(title, text) {
    $('mailStateTitle').textContent = title;
    $('mailStateText').textContent = text;
  }

  function getDemoEmail() {
    return {
      subject: 'RE: RFQ for Supply of LPG Pressure Regulators',
      from: 'Vendor Contact <vendor@example.com>',
      to: 'Procurement Team',
      date: 'Demo message',
      body: 'Dear Procurement Team,\n\nWith reference to your RFQ, please find our revised quotation for the supply of LPG pressure regulators. Our quoted price is PKR 328,000 before applicable taxes. Delivery can be arranged within 6 weeks from receipt of the purchase order. The quotation is valid for 30 days.\n\nKindly confirm whether the revised offer is acceptable so that we can proceed.\n\nRegards,\nVendor Contact',
      demo: true
    };
  }

  function loadCurrentOutlookItem() {
    if (!state.officeReady || !window.Office || !Office.context || !Office.context.mailbox || !Office.context.mailbox.item) {
      state.currentEmail = getDemoEmail();
      state.itemLoaded = true;
      setMailStatus('Demo email loaded', 'Outlook context is unavailable in browser preview. This is sample data, not your mailbox.');
      addMessage('I loaded a clearly labelled sample procurement email for preview. Nothing has been read from your mailbox.', 'assistant');
      return;
    }

    const item = Office.context.mailbox.item;
    let from = 'Sender unavailable';
    try {
      if (item.from) from = (item.from.displayName || '') + (item.from.emailAddress ? ' <' + item.from.emailAddress + '>' : '');
    } catch (_) { /* Some clients restrict optional properties. */ }

    let to = '';
    try {
      if (item.to && Array.isArray(item.to)) to = item.to.map((r) => r.displayName || r.emailAddress).join('; ');
    } catch (_) { /* Optional field. */ }

    const basic = {
      subject: item.subject || '(No subject)',
      from: from,
      to: to || 'Not available',
      date: item.dateTimeCreated ? new Date(item.dateTimeCreated).toLocaleString() : 'Not available',
      body: '',
      demo: false
    };

    if (!item.body || typeof item.body.getAsync !== 'function') {
      state.currentEmail = basic;
      state.itemLoaded = true;
      setMailStatus('Email context loaded with limited fields', 'The current message is available, but its body could not be read by this Outlook client.');
      addMessage('The current message subject and sender were detected. I could not retrieve the message body.', 'assistant');
      return;
    }

    item.body.getAsync(Office.CoercionType.Text, function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        basic.body = result.value || '';
        state.currentEmail = basic;
        state.itemLoaded = true;
        setMailStatus('Current Outlook email loaded', 'Only the message currently open in Outlook has been read. No mailbox-wide scan is active.');
        addMessage('Current email loaded: ' + basic.subject + '. You can now run a local preview summary, extract possible action items, or review procurement details.', 'assistant');
      } else {
        state.currentEmail = basic;
        state.itemLoaded = true;
        setMailStatus('Email loaded with body-access issue', result.error ? result.error.message : 'Outlook did not return the body.');
      }
    });
  }

  function getText() {
    return state.currentEmail ? [state.currentEmail.subject, state.currentEmail.from, state.currentEmail.body].join('\n') : '';
  }

  function sentences(text) {
    return String(text || '').replace(/\r/g, '').split(/(?<=[.!?])\s+|\n+/).map(s => s.trim()).filter(s => s.length > 18);
  }

  function findActions(text) {
    const lines = sentences(text);
    const cues = /(please|kindly|request|confirm|submit|provide|send|share|arrange|deliver|complete|review|approve|respond|revert|proceed|payment|schedule|within|before|by\s+\d)/i;
    const found = lines.filter(s => cues.test(s)).slice(0, 7);
    return found.length ? found : ['No clear action sentence was identified by the local rules. Review the full message manually.'];
  }

  function summarize(text) {
    const body = String(text || '').replace(/\s+/g, ' ').trim();
    const parts = sentences(body);
    const picks = parts.slice(0, 3);
    if (!picks.length) return 'There is not enough message text to create a preview summary.';
    return picks.join(' ') + (parts.length > 3 ? ' [Preview limited to the opening points; review the full email.]' : '');
  }

  function procurementData(email) {
    const t = [email.subject, email.body].join('\n');
    const patterns = [
      ['PO / Purchase Order', /\b(?:PO|P\.O\.?|purchase order)\s*(?:no\.?|#|number)?\s*[:\-]?\s*([A-Z0-9\-/]{3,})/i],
      ['RFQ reference', /\bRFQ\s*(?:no\.?|#|number)?\s*[:\-]?\s*([A-Z0-9\-/]{3,})/i],
      ['Quoted amount', /\b(?:PKR|Rs\.?|USD|EUR)\s*([\d,]+(?:\.\d{1,2})?)/i],
      ['Delivery period', /\b(?:within|in|after)\s+(\d+\s*(?:working\s*)?(?:days?|weeks?|months?))/i],
      ['Validity', /\b(?:valid(?:ity)?|valid for)\s*(?:for)?\s*(\d+\s*days?)/i]
    ];
    return patterns.map(([label, regex]) => ({ label, value: (t.match(regex) || [])[1] || 'Not detected' }));
  }

  function runAction(action) {
    if (!state.itemLoaded || !state.currentEmail) {
      addMessage('Please click “Load email” first. I will only use the currently opened message.', 'assistant');
      return;
    }
    const email = state.currentEmail;
    const txt = email.body || '';
    if (action === 'summary') {
      addMessage('Local preview summary (not AI-generated): ' + summarize(txt), 'assistant');
    } else if (action === 'actions') {
      addMessage('Possible action items detected by local text rules:\n• ' + findActions(txt).join('\n• '), 'assistant');
    } else if (action === 'reply') {
      const draft = 'Dear ' + (email.from.split('<')[0].trim() || 'Sir/Madam') + ',\n\nThank you for your email. We have noted the information shared. We will review the details and revert with our feedback shortly.\n\nRegards,\nProcurement';
      addMessage('Suggested reply draft (review and edit before use):\n' + draft, 'assistant');
    } else if (action === 'procurement') {
      renderProcurement();
      addMessage('I extracted a few procurement fields using local matching rules. Please verify each result against the original email.', 'assistant');
    }
  }

  function renderProcurement() {
    if (!state.currentEmail || !state.itemLoaded) {
      $('procurementResults').className = 'result-panel empty-state';
      $('procurementResults').textContent = 'Load an email first.';
      return;
    }
    const rows = procurementData(state.currentEmail);
    $('procurementResults').className = 'result-panel';
    $('procurementResults').innerHTML = '<div class="result-block"><h3>Message</h3><p>' + escapeHtml(state.currentEmail.subject) + '</p></div>' +
      '<div class="result-block"><h3>Detected details</h3><ul>' + rows.map(r => '<li><b>' + escapeHtml(r.label) + ':</b> ' + escapeHtml(r.value) + '</li>').join('') + '</ul></div>' +
      '<div class="result-block"><h3>Possible next actions</h3><ul>' + findActions(state.currentEmail.body).map(s => '<li>' + escapeHtml(s) + '</li>').join('') + '</ul></div>';
  }

  function renderFollowups() {
    if (!state.currentEmail || !state.itemLoaded) {
      $('followupList').className = 'followup-list empty-state';
      $('followupList').textContent = 'Load an email first.';
      $('actionCount').textContent = '0';
      $('dateCount').textContent = '0';
      return;
    }
    const actions = findActions(state.currentEmail.body);
    const dateMatches = (state.currentEmail.body.match(/\b(?:\d{1,2}[\/.-]\d{1,2}[\/.-]\d{2,4}|\d+\s+(?:days?|weeks?|months?))\b/gi) || []);
    $('actionCount').textContent = String(actions.length);
    $('dateCount').textContent = String(dateMatches.length);
    $('followupList').className = 'followup-list';
    $('followupList').innerHTML = actions.map(s => '<div class="followup-item">' + escapeHtml(s) + '</div>').join('');
  }

  function answerPrompt(prompt) {
    const p = prompt.toLowerCase();
    if (!state.itemLoaded || !state.currentEmail) return 'Load the current email first. This prototype does not search the mailbox or other folders.';
    if (/summar|brief|key point/.test(p)) return 'Local preview summary (not AI-generated): ' + summarize(state.currentEmail.body);
    if (/action|task|pending|follow.?up|commitment/.test(p)) return 'Possible actions detected by local text rules:\n• ' + findActions(state.currentEmail.body).join('\n• ');
    if (/procure|quotation|quote|rfq|purchase order|\bpo\b|vendor|supplier|price|delivery/.test(p)) {
      const fields = procurementData(state.currentEmail).map(x => x.label + ': ' + x.value).join('\n');
      return 'Procurement fields detected by local matching rules:\n' + fields + '\n\nPlease verify against the source email.';
    }
    if (/reply|respond|draft/.test(p)) return 'I can prepare a draft for review. Use “Draft a reply” under Quick actions. This prototype cannot send email.';
    return 'I can currently preview the open email, summarize its text, extract possible actions, and detect common procurement references. The AI model and mailbox-wide search are not connected in this first build.';
  }

  function switchView(view) {
    document.querySelectorAll('.tab').forEach(b => b.classList.toggle('active', b.dataset.view === view));
    document.querySelectorAll('.view').forEach(v => v.classList.toggle('active-view', v.id === 'view-' + view));
  }

  function init() {
    document.querySelectorAll('.tab').forEach(btn => btn.addEventListener('click', () => switchView(btn.dataset.view)));
    $('loadEmailBtn').addEventListener('click', loadCurrentOutlookItem);
    document.querySelectorAll('[data-action]').forEach(btn => btn.addEventListener('click', () => runAction(btn.dataset.action)));
    $('runProcurementBtn').addEventListener('click', renderProcurement);
    $('extractFollowupsBtn').addEventListener('click', renderFollowups);
    $('chatForm').addEventListener('submit', function (event) {
      event.preventDefault();
      const value = $('chatInput').value.trim();
      if (!value) return;
      addMessage(value, 'user');
      $('chatInput').value = '';
      addMessage(answerPrompt(value), 'assistant');
    });

    if (window.Office && Office.onReady) {
      Office.onReady(function (info) {
        state.officeReady = !!(info && info.host === Office.HostType.Outlook);
        $('environmentLabel').textContent = state.officeReady ? 'Outlook preview' : 'Browser demo';
        if (state.officeReady) setMailStatus('Outlook ready', 'Click Load email to read the message currently open.');
        else setMailStatus('Browser demo mode', 'Sample data only. Open this page through Outlook to test current-message access.');
      });
    } else {
      $('environmentLabel').textContent = 'Browser demo';
      setMailStatus('Browser demo mode', 'Office.js is not available. This preview uses sample data only.');
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})();
