/* APL Outlook AI Assistant prototype v0.1.0.3
   ES5-compatible for older Classic Outlook webviews.
   Privacy by design: no email content is sent to a backend or AI provider in this build.
   Outlook access is limited to the currently opened message (ReadItem permission).
*/
(function () {
  'use strict';

  var state = { officeReady: false, itemLoaded: false, currentEmail: null, monitorTimer: null, lastScanAt: null, handlerRegistered: false };
  function $(id) { return document.getElementById(id); }

  function escapeHtml(value) {
    return String(value == null ? '' : value).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function addMessage(text, role) {
    var row = document.createElement('div');
    row.className = 'message ' + (role === 'user' ? 'user-message' : 'assistant-message');
    var avatar = document.createElement('div');
    avatar.className = 'message-avatar';
    avatar.textContent = role === 'user' ? 'You' : '\u2726';
    var bubble = document.createElement('div');
    bubble.className = 'message-bubble';
    var lines = String(text).split(/\n+/);
    for (var i = 0; i < lines.length; i++) {
      if (!lines[i]) continue;
      var p = document.createElement('p');
      p.textContent = lines[i];
      bubble.appendChild(p);
    }
    row.appendChild(avatar);
    row.appendChild(bubble);
    $('chatHistory').appendChild(row);
    $('chatHistory').scrollTop = $('chatHistory').scrollHeight;
  }

  function setMailStatus(title, text) {
    var t = $('mailStateTitle'); var b = $('mailStateText');
    if (t) t.textContent = title;
    if (b) b.textContent = text;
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
    setMailStatus('Loading current email...', 'Reading only the message currently open in Outlook.');
    if (!window.Office || !Office.context || !Office.context.mailbox || !Office.context.mailbox.item) {
      state.currentEmail = getDemoEmail();
      state.itemLoaded = true;
      setMailStatus('Demo email loaded', 'Outlook context is unavailable in browser preview. This is sample data, not your mailbox.');
      addMessage('I loaded a clearly labelled sample procurement email for preview. Nothing has been read from your mailbox.', 'assistant');
      return;
    }

    var item = Office.context.mailbox.item;
    var from = 'Sender unavailable';
    try {
      if (item.from) from = (item.from.displayName || '') + (item.from.emailAddress ? ' <' + item.from.emailAddress + '>' : '');
    } catch (e1) { /* Some clients restrict optional properties. */ }

    var to = '';
    try {
      if (item.to && item.to.length) {
        var names = [];
        for (var i = 0; i < item.to.length; i++) names.push(item.to[i].displayName || item.to[i].emailAddress);
        to = names.join('; ');
      }
    } catch (e2) { /* Optional field. */ }

    var basic = {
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
        addMessage('Current email loaded: ' + basic.subject, 'assistant');
        autoSuggest(basic);
      } else {
        state.currentEmail = basic;
        state.itemLoaded = true;
        setMailStatus('Email loaded with body-access issue', result.error ? result.error.message : 'Outlook did not return the body.');
      }
    });
  }


  function suggestedReply(email) {
    var name = email.from.split('<')[0].replace(/^\s+|\s+$/g, '') || 'Sir/Madam';
    return 'Dear ' + name + ',\n\nThank you for your email. We have noted the information shared. We will review the details and revert with our feedback shortly.\n\nRegards,\nProcurement';
  }

  function autoSuggest(email) {
    addMessage('Auto summary: ' + summarize(email.body), 'assistant');
    addMessage('Suggested action: ' + findActions(email.body)[0], 'assistant');
    addMessage('Suggested reply (review before sending):\n' + suggestedReply(email), 'assistant');
    renderProcurement();
    renderFollowups();
  }

  function xmlText(parent, localName) {
    var all = parent.getElementsByTagName('*');
    for (var i = 0; i < all.length; i++) {
      var n = all[i].nodeName || '';
      if (n === localName || n.substring(n.length - localName.length - 1) === ':' + localName) {
        return all[i].textContent || all[i].text || '';
      }
    }
    return '';
  }

  function classifyMail(subject, isRead) {
    var s = String(subject || '').toLowerCase();
    if (/urgent|approval|approve|payment|overdue|deadline/.test(s)) return 'High';
    if (/rfq|quotation|quote|purchase order|\bpo\b|delivery|tender|bid/.test(s)) return 'Procurement';
    if (!isRead) return 'Unread';
    return 'Normal';
  }

  function setMonitor(title, text) {
    var a = $('monitorTitle'); var b = $('monitorText');
    if (a) a.textContent = title;
    if (b) b.textContent = text;
  }

  function scanMailbox() {
    if (!window.Office || !Office.context || !Office.context.mailbox || typeof Office.context.mailbox.makeEwsRequestAsync !== 'function') {
      setMonitor('Mailbox monitor unavailable', 'EWS mailbox access is not available in this Outlook session. Check that the v0.2.0 ReadWriteMailbox manifest is installed.');
      return;
    }
    setMonitor('Scanning mailbox...', 'Reading the 50 most recent Inbox messages through Exchange.');
    var soap = '<?xml version="1.0" encoding="utf-8"?>' +
      '<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types" xmlns:soap="http://schemas.xmlsoap/soap/envelope/">' +
      '<soap:Header><t:RequestServerVersion Version="Exchange2010_SP2"/></soap:Header>' +
      '<soap:Body><m:FindItem Traversal="Shallow"><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:AdditionalProperties>' +
      '<t:FieldURI FieldURI="item:Subject"/><t:FieldURI FieldURI="message:From"/><t:FieldURI FieldURI="item:DateTimeReceived"/>' +
      '<t:FieldURI FieldURI="message:IsRead"/><t:FieldURI FieldURI="item:Importance"/>' +
      '</t:AdditionalProperties></m:ItemShape>' +
      '<m:IndexedPageItemView MaxEntriesReturned="50" Offset="0" BasePoint="Beginning"/>' +
      '<m:SortOrder><t:FieldOrder Order="Descending"><t:FieldURI FieldURI="item:DateTimeReceived"/></t:FieldOrder></m:SortOrder>' +
      '<m:ParentFolderIds><t:DistinguishedFolderId Id="inbox"/></m:ParentFolderIds>' +
      '</m:FindItem></soap:Body></soap:Envelope>';
    Office.context.mailbox.makeEwsRequestAsync(soap, function (result) {
      if (!result || result.status !== Office.AsyncResultStatus.Succeeded) {
        var msg = (result && result.error && result.error.message) ? result.error.message : 'Exchange did not return mailbox data.';
        setMonitor('Mailbox scan failed', msg);
        $('mailboxResults').className = 'result-panel empty-state';
        $('mailboxResults').textContent = 'Mailbox scan failed: ' + msg;
        return;
      }
      var doc = new DOMParser().parseFromString(result.value, 'text/xml');
      var all = doc.getElementsByTagName('*');
      var messages = [];
      for (var i = 0; i < all.length; i++) {
        var n = all[i].nodeName || '';
        if (n === 'Message' || n.substring(n.length - 8) === ':Message') messages.push(all[i]);
      }
      var unread = 0; var high = 0; var proc = 0;
      var html = '<div class="result-block"><h3>Recent Inbox attention list</h3><ul>';
      var shown = 0;
      for (var j = 0; j < messages.length; j++) {
        var subject = xmlText(messages[j], 'Subject') || '(No subject)';
        var fromName = xmlText(messages[j], 'Name');
        var fromAddr = xmlText(messages[j], 'EmailAddress');
        var received = xmlText(messages[j], 'DateTimeReceived');
        var isRead = String(xmlText(messages[j], 'IsRead')).toLowerCase() === 'true';
        var cls = classifyMail(subject, isRead);
        if (!isRead) unread++;
        if (cls === 'High') high++;
        if (cls === 'Procurement') proc++;
        if (shown < 15) {
          html += '<li><b>' + escapeHtml(cls) + (isRead ? '' : ' / Unread') + ':</b> ' + escapeHtml(subject) +
            '<br><small>' + escapeHtml(fromName || fromAddr || 'Sender unavailable') + (received ? ' - ' + escapeHtml(new Date(received).toLocaleString()) : '') + '</small></li>';
          shown++;
        }
      }
      html += '</ul></div>';
      state.lastScanAt = new Date();
      setMonitor('Mailbox monitor active', 'Scanned ' + messages.length + ' recent Inbox messages at ' + state.lastScanAt.toLocaleTimeString() + '. Unread: ' + unread + ', High: ' + high + ', Procurement: ' + proc + '. Refreshes every 5 minutes while pane is open.');
      $('mailboxResults').className = 'result-panel';
      $('mailboxResults').innerHTML = messages.length ? html : 'No Inbox messages were returned by Exchange.';
    });
  }

  function startMonitoring() {
    scanMailbox();
    if (state.monitorTimer) clearInterval(state.monitorTimer);
    state.monitorTimer = setInterval(scanMailbox, 5 * 60 * 1000);
  }

  function sentences(text) {
    var normalized = String(text || '').replace(/\r/g, '').replace(/([.!?])\s+/g, '$1\n');
    var parts = normalized.split(/\n+/);
    var out = [];
    for (var i = 0; i < parts.length; i++) {
      var s = parts[i].replace(/^\s+|\s+$/g, '');
      if (s.length > 18) out.push(s);
    }
    return out;
  }

  function findActions(text) {
    var lines = sentences(text);
    var cues = /(please|kindly|request|confirm|submit|provide|send|share|arrange|deliver|complete|review|approve|respond|revert|proceed|payment|schedule|within|before|by\s+\d)/i;
    var found = [];
    for (var i = 0; i < lines.length && found.length < 7; i++) {
      if (cues.test(lines[i])) found.push(lines[i]);
    }
    return found.length ? found : ['No clear action sentence was identified by the local rules. Review the full message manually.'];
  }

  function summarize(text) {
    var body = String(text || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
    var parts = sentences(body);
    var picks = parts.slice(0, 3);
    if (!picks.length) return 'There is not enough message text to create a preview summary.';
    return picks.join(' ') + (parts.length > 3 ? ' [Preview limited to the opening points; review the full email.]' : '');
  }

  function procurementData(email) {
    var t = [email.subject, email.body].join('\n');
    var patterns = [
      ['PO / Purchase Order', /\b(?:PO|P\.O\.?|purchase order)\s*(?:no\.?|#|number)?\s*[:\-]?\s*([A-Z0-9\-\/]{3,})/i],
      ['RFQ reference', /\bRFQ\s*(?:no\.?|#|number)?\s*[:\-]?\s*([A-Z0-9\-\/]{3,})/i],
      ['Quoted amount', /\b(?:PKR|Rs\.?|USD|EUR)\s*([\d,]+(?:\.\d{1,2})?)/i],
      ['Delivery period', /\b(?:within|in|after)\s+(\d+\s*(?:working\s*)?(?:days?|weeks?|months?))/i],
      ['Validity', /\b(?:valid(?:ity)?|valid for)\s*(?:for)?\s*(\d+\s*days?)/i]
    ];
    var rows = [];
    for (var i = 0; i < patterns.length; i++) {
      var m = t.match(patterns[i][1]);
      rows.push({ label: patterns[i][0], value: (m && m[1]) ? m[1] : 'Not detected' });
    }
    return rows;
  }

  function runAction(action) {
    if (!state.itemLoaded || !state.currentEmail) {
      addMessage('Please click "Load email" first. I will only use the currently opened message.', 'assistant');
      return;
    }
    var email = state.currentEmail;
    var txt = email.body || '';
    if (action === 'summary') {
      addMessage('Local preview summary (not AI-generated): ' + summarize(txt), 'assistant');
    } else if (action === 'actions') {
      addMessage('Possible action items detected by local text rules:\n\u2022 ' + findActions(txt).join('\n\u2022 '), 'assistant');
    } else if (action === 'reply') {
      var draft = suggestedReply(email);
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
    var rows = procurementData(state.currentEmail);
    var html = '<div class="result-block"><h3>Message</h3><p>' + escapeHtml(state.currentEmail.subject) + '</p></div>' +
      '<div class="result-block"><h3>Detected details</h3><ul>';
    for (var i = 0; i < rows.length; i++) html += '<li><b>' + escapeHtml(rows[i].label) + ':</b> ' + escapeHtml(rows[i].value) + '</li>';
    html += '</ul></div><div class="result-block"><h3>Possible next actions</h3><ul>';
    var actions = findActions(state.currentEmail.body);
    for (var j = 0; j < actions.length; j++) html += '<li>' + escapeHtml(actions[j]) + '</li>';
    html += '</ul></div>';
    $('procurementResults').className = 'result-panel';
    $('procurementResults').innerHTML = html;
  }

  function renderFollowups() {
    if (!state.currentEmail || !state.itemLoaded) {
      $('followupList').className = 'followup-list empty-state';
      $('followupList').textContent = 'Load an email first.';
      $('actionCount').textContent = '0';
      $('dateCount').textContent = '0';
      return;
    }
    var actions = findActions(state.currentEmail.body);
    var dateMatches = (state.currentEmail.body.match(/\b(?:\d{1,2}[\/.-]\d{1,2}[\/.-]\d{2,4}|\d+\s+(?:days?|weeks?|months?))\b/gi) || []);
    $('actionCount').textContent = String(actions.length);
    $('dateCount').textContent = String(dateMatches.length);
    var html = '';
    for (var i = 0; i < actions.length; i++) html += '<div class="followup-item">' + escapeHtml(actions[i]) + '</div>';
    $('followupList').className = 'followup-list';
    $('followupList').innerHTML = html;
  }

  function answerPrompt(prompt) {
    var p = prompt.toLowerCase();
    if (!state.itemLoaded || !state.currentEmail) return 'Load the current email first. This prototype does not search the mailbox or other folders.';
    if (/summar|brief|key point/.test(p)) return 'Local preview summary (not AI-generated): ' + summarize(state.currentEmail.body);
    if (/action|task|pending|follow.?up|commitment/.test(p)) return 'Possible actions detected by local text rules:\n\u2022 ' + findActions(state.currentEmail.body).join('\n\u2022 ');
    if (/procure|quotation|quote|rfq|purchase order|\bpo\b|vendor|supplier|price|delivery/.test(p)) {
      var fields = procurementData(state.currentEmail);
      var lines = [];
      for (var i = 0; i < fields.length; i++) lines.push(fields[i].label + ': ' + fields[i].value);
      return 'Procurement fields detected by local matching rules:\n' + lines.join('\n') + '\n\nPlease verify against the source email.';
    }
    if (/reply|respond|draft/.test(p)) return 'I can prepare a draft for review. Use "Draft a reply" under Quick actions. This prototype cannot send email.';
    return 'I can currently preview the open email, summarize its text, extract possible actions, and detect common procurement references. The AI model and mailbox-wide search are not connected in this first build.';
  }

  function hasClass(el, cls) { return (' ' + el.className + ' ').indexOf(' ' + cls + ' ') >= 0; }
  function addClass(el, cls) { if (!hasClass(el, cls)) el.className += ' ' + cls; }
  function removeClass(el, cls) { el.className = (' ' + el.className + ' ').replace(' ' + cls + ' ', ' ').replace(/^\s+|\s+$/g, ''); }

  function switchView(view) {
    var tabs = document.querySelectorAll('.tab');
    for (var i = 0; i < tabs.length; i++) {
      if (tabs[i].getAttribute('data-view') === view) addClass(tabs[i], 'active'); else removeClass(tabs[i], 'active');
    }
    var views = document.querySelectorAll('.view');
    for (var j = 0; j < views.length; j++) {
      if (views[j].id === 'view-' + view) addClass(views[j], 'active-view'); else removeClass(views[j], 'active-view');
    }
  }

  function markOfficeReady() {
    if (state.officeReady) return;
    state.officeReady = true;
    var label = $('environmentLabel');
    if (label) label.textContent = 'Outlook connected';
    setMailStatus('Outlook ready', 'Auto-loading the open email and starting mailbox monitoring.');
    try {
      if (!state.handlerRegistered && Office.context && Office.context.mailbox && Office.context.mailbox.addHandlerAsync && Office.EventType && Office.EventType.ItemChanged) {
        state.handlerRegistered = true;
        Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () {
          if (Office.context.mailbox.item) loadCurrentOutlookItem();
        });
      }
    } catch (e) { /* Pinning/ItemChanged may be unavailable on older builds. */ }
    if (Office.context && Office.context.mailbox && Office.context.mailbox.item) loadCurrentOutlookItem();
    startMonitoring();
  }

  function init() {
    var tabs = document.querySelectorAll('.tab');
    for (var i = 0; i < tabs.length; i++) {
      (function (btn) {
        btn.addEventListener('click', function () { switchView(btn.getAttribute('data-view')); });
      })(tabs[i]);
    }
    $('loadEmailBtn').addEventListener('click', loadCurrentOutlookItem);
    var scanBtn = $('scanMailboxBtn'); if (scanBtn) scanBtn.addEventListener('click', scanMailbox);
    var actionBtns = document.querySelectorAll('[data-action]');
    for (var j = 0; j < actionBtns.length; j++) {
      (function (btn) {
        btn.addEventListener('click', function () { runAction(btn.getAttribute('data-action')); });
      })(actionBtns[j]);
    }
    $('runProcurementBtn').addEventListener('click', renderProcurement);
    $('extractFollowupsBtn').addEventListener('click', renderFollowups);
    $('chatForm').addEventListener('submit', function (event) {
      if (event.preventDefault) event.preventDefault();
      var value = $('chatInput').value.replace(/^\s+|\s+$/g, '');
      if (!value) return;
      addMessage(value, 'user');
      $('chatInput').value = '';
      addMessage(answerPrompt(value), 'assistant');
    });

    setMailStatus('Assistant ready', 'Click Load email to read the message currently open.');
    if (window.Office) {
      if (Office.onReady) {
        Office.onReady(function (info) {
          if (info && info.host === Office.HostType.Outlook) markOfficeReady();
          else if (Office.context && Office.context.mailbox) markOfficeReady();
        });
      }
      /* Older Outlook/Office.js builds use Office.initialize instead of onReady. */
      var previousInitialize = Office.initialize;
      Office.initialize = function (reason) {
        if (typeof previousInitialize === 'function') previousInitialize(reason);
        markOfficeReady();
      };
    } else {
      var label = $('environmentLabel');
      if (label) label.textContent = 'Browser demo';
      setMailStatus('Browser demo mode', 'Office.js is not available. This preview uses sample data only.');
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
