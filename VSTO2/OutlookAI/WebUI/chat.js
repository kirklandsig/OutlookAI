/* ============================================================
   OutlookAI Chat - WebView2 surface controller (Phase 2)
   Public API (all on window.outlookai):
     appendUserMessage(text)
     appendAssistantMessage(messageId, initialText)
     appendTextDelta(messageId, delta)
     finalizeAssistantMessage(messageId, opts)
      appendToolCallCard(callId, name, argsJson)
      updateToolCallCard(callId, ok, summary, resultJson)
      onFileSaved(messageId, fileInfo)
      onExportError(messageId, error)
      appendAuditRow(text)
     showError(message)
     setComposerEnabled(enabled, isStopVisible)
     clear()
     applyTheme(themeName)              // "light" | "dark" | "high-contrast"
     setContextStrip({subject, recipients, thread})
   Host -> JS:
     C# calls these via WebView2.ExecuteScriptAsync("outlookai.X(...)").
   JS -> Host:
     window.chrome.webview.postMessage(JSON.stringify({type:..., payload:...}))
      Message types: 'send', 'stop', 'clear', 'copy', 'toolCardClicked',
                     'open_file', 'reveal_in_explorer', 'export_pdf'
   ============================================================ */

(function() {
  'use strict';

  // -- DOM refs ----------------------------------------------------
  var $messages = document.getElementById('messages');
  var $input = document.getElementById('composerInput');
  var $btnSend = document.getElementById('btnSend');
  var $btnStop = document.getElementById('btnStop');
  var $btnClear = document.getElementById('btnClear');
  var $btnCopy = document.getElementById('btnCopy');
  var $reasoning = document.getElementById('reasoningSelect');
  var $ctxSubject = document.getElementById('ctxSubject');
  var $ctxRecipients = document.getElementById('ctxRecipients');
  var $ctxThread = document.getElementById('ctxThread');
  var $quickActions = document.getElementById('quickActions');
  var $actions = document.getElementById('inboxActions');
  var $mic = document.getElementById('btnMic');
  var $reply = document.getElementById('btnReplyAi');
  var $replyAll = document.getElementById('btnReplyAllAi');
  var $status = document.getElementById('inboxStatus');
  var canReply = false;
  var $suggestions = document.getElementById('suggestions');
  var $title = document.getElementById('workspaceTitle');
  var $hint = document.getElementById('composeHint');

  // -- Bridge to host ----------------------------------------------
  function postToHost(obj) {
    try {
      if (window.chrome && window.chrome.webview && window.chrome.webview.postMessage) {
        window.chrome.webview.postMessage(JSON.stringify(obj));
      } else {
        // Dev fallback: log to console.
        console.log('[hostPost]', obj);
      }
    } catch (err) {
      console.error('postToHost failed', err);
    }
  }

  function fallbackEscapeHtml(s) {
    return String(s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function escapeAttr(s) {
    return fallbackEscapeHtml(s);
  }

  function cssEscape(s) {
    if (window.CSS && typeof window.CSS.escape === 'function') {
      return window.CSS.escape(String(s));
    }
    return String(s).replace(/(["\\\]\[])/g, '\\$1');
  }

  function renderMarkdown(src) {
    if (window.markdown && typeof window.markdown.render === 'function') {
      return window.markdown.render(src);
    }
    if (!src) return '';
    return '<p>' + fallbackEscapeHtml(src).replace(/\n/g, '<br>') + '</p>';
  }

  // -- DOM-builder helpers ----------------------------------------
  function elt(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text !== undefined && text !== null) e.textContent = text;
    return e;
  }

  function formatBytes(bytes) {
    var n = Number(bytes);
    if (!isFinite(n) || n < 0) return '';
    if (n < 1024) return Math.round(n) + ' B';
    if (n < 1024 * 1024) return (n / 1024).toFixed(1) + ' KB';
    if (n < 1024 * 1024 * 1024) return (n / 1024 / 1024).toFixed(1) + ' MB';
    return (n / 1024 / 1024 / 1024).toFixed(1) + ' GB';
  }

  function formatLabel(format) {
    switch (String(format || '').toLowerCase()) {
      case 'xlsx': return 'Excel Workbook';
      case 'pdf': return 'PDF Document';
      default: return format ? String(format).toUpperCase() : 'File';
    }
  }

  function filenameFromPath(path) {
    var value = String(path || '');
    var slash = Math.max(value.lastIndexOf('\\'), value.lastIndexOf('/'));
    return slash >= 0 ? value.substring(slash + 1) : value;
  }

  function postFileAction(type, path) {
    if (!path) return;
    postToHost({
      type: type,
      payload: { path: path }
    });
  }

  function findAssistantMessage(messageId) {
    if (messageId !== undefined && messageId !== null && messageId !== '') {
      var selector = '[data-message-id="' + cssEscape(messageId) + '"]';
      var matched = null;
      try { matched = document.querySelector(selector); } catch (e) { matched = null; }
      if (matched) return matched;
    }

    var messages = document.querySelectorAll('.msg-assistant');
    return messages.length ? messages[messages.length - 1] : null;
  }

  function appendFileCardToMessage(messageId, fileInfo) {
    if (!fileInfo || !fileInfo.path) return;

    var msgEl = findAssistantMessage(messageId);
    if (!msgEl) return;

    var attach = msgEl.querySelector('.msg-attachments');
    if (!attach) {
      attach = elt('div', 'msg-attachments');
      msgEl.appendChild(attach);
    }

    var filePath = String(fileInfo.path);
    var filename = fileInfo.filename || filenameFromPath(filePath) || 'Saved file';
    var format = String(fileInfo.format || '').toLowerCase();
    var bytes = formatBytes(fileInfo.bytes);
    var label = formatLabel(fileInfo.format);
    var sub = bytes ? (bytes + ' \u00B7 ' + label) : label;

    var card = elt('div', 'file-card');
    card.setAttribute('data-format', escapeAttr(format));

    card.appendChild(elt('div', 'file-card-icon'));

    var meta = elt('div', 'file-card-meta');
    var name = elt('div', 'file-card-name', filename);
    name.title = filename;
    meta.appendChild(name);
    meta.appendChild(elt('div', 'file-card-sub', sub));
    card.appendChild(meta);

    var actions = elt('div', 'file-card-actions');
    var open = elt('button', 'file-card-btn', 'Open');
    open.type = 'button';
    open.addEventListener('click', function() {
      postFileAction('open_file', filePath);
    });

    var reveal = elt('button', 'file-card-btn', 'Show in folder');
    reveal.type = 'button';
    reveal.addEventListener('click', function() {
      postFileAction('reveal_in_explorer', filePath);
    });

    actions.appendChild(open);
    actions.appendChild(reveal);
    card.appendChild(actions);

    attach.appendChild(card);
    scrollToBottom();
  }

  var retryableExportErrorCodes = [
    'file_locked',
    'webview2_missing',
    'path_timeout',
    'pdf_render_timeout'
  ];

  function exportErrorCode(err) {
    try {
      if (!err || typeof err === 'string') return '';
      if (err.error && typeof err.error === 'object') return String(err.error.code || '');
      return String(err.error || '');
    } catch (e) {
      return '';
    }
  }

  function isRetryableExportError(err) {
    return retryableExportErrorCodes.indexOf(exportErrorCode(err)) >= 0;
  }

  function renderInlineErrorCard(messageId, err) {
    var msgEl = findAssistantMessage(messageId);
    if (!msgEl) return false;

    var retryMessageId = messageId;
    if (msgEl.dataset && msgEl.dataset.messageId) {
      retryMessageId = msgEl.dataset.messageId;
    }

    var attach = msgEl.querySelector('.msg-attachments');
    if (!attach) {
      attach = elt('div', 'msg-attachments');
      msgEl.appendChild(attach);
    }

    var card = elt('div', 'error-card');
    card.appendChild(elt('div', 'error-card-icon'));

    var body = elt('div', 'error-card-body');
    body.appendChild(elt('div', 'error-card-title', 'Export failed'));
    var detail = elt('div', 'error-card-detail');
    detail.textContent = exportErrorMessage(err);
    body.appendChild(detail);

    var code = exportErrorCode(err);
    var actions = elt('div', 'error-card-actions');
    var hasActions = false;

    if (isRetryableExportError(err) && retryMessageId !== undefined && retryMessageId !== null && retryMessageId !== '') {
      var retryEntry = assistantMessages[retryMessageId];
      if (retryEntry && retryEntry.exportButton) {
        var retry = elt('button', 'error-card-btn', 'Retry');
        retry.type = 'button';
        retry.addEventListener('click', function() {
          handleExportPdf(retryMessageId);
        });
        actions.appendChild(retry);
        hasActions = true;
      }
    }

    if (code === 'webview2_missing') {
      var install = elt('a', 'error-card-link', 'Install WebView2 Runtime');
      install.href = 'https://developer.microsoft.com/microsoft-edge/webview2/';
      install.target = '_blank';
      install.rel = 'noopener noreferrer';
      actions.appendChild(install);
      hasActions = true;
    }

    if (hasActions) body.appendChild(actions);
    card.appendChild(body);
    attach.appendChild(card);

    resetExportButton(retryMessageId);
    scrollToBottom();
    return true;
  }

  function renderToolResultIfHandled(messageId, resultJson) {
    if (!resultJson) return false;
    try {
      var obj = (typeof resultJson === 'string') ? JSON.parse(resultJson) : resultJson;
      if (obj && obj.result_type === 'file_saved') {
        appendFileCardToMessage(obj.message_id || obj.messageId || messageId, obj);
        return true;
      }
    } catch (e) { /* fall through to existing path */ }
    return false;
  }

  function normalizePdfExportToolError(resultJson) {
    if (!resultJson) return null;
    try {
      var obj = (typeof resultJson === 'string') ? JSON.parse(resultJson) : resultJson;
      if (!obj || !obj.error || typeof obj.error !== 'object') return null;
      return {
        error: obj.error.code || 'pdf_render_failed',
        detail: obj.error.message || obj.error.detail || 'Unknown export error.'
      };
    } catch (e) {
      return null;
    }
  }

  function exportErrorMessage(error) {
    var fallback = 'Unknown export error.';
    try {
      if (!error) return fallback;
      if (typeof error === 'string') return error || fallback;
      if (error.error && typeof error.error === 'object') {
        return String(error.error.message || error.error.detail || error.error.code || fallback);
      }
      var detail = error.detail || error.message || error.error;
      if (detail) return String(detail);
      return fallback;
    } catch (e) {
      return fallback;
    }
  }

  function scrollToBottom() {
    $messages.scrollTop = $messages.scrollHeight;
  }

  function deriveFilenameHint(markdown) {
    var text = String(markdown || '');
    var lines = text.split(/\r?\n/);
    for (var i = 0; i < lines.length; i++) {
      var m = /^#{1,3}\s+(.+?)\s*$/.exec(lines[i]);
      if (m && m[1]) {
        var heading = m[1].trim();
        heading = heading.replace(/\s+#+\s*$/, '').trim();
        if (heading) return heading.substring(0, 60);
      }
    }
    return 'OutlookAI Report';
  }

  function createExportPdfButton(messageId) {
    var btn = elt('button', 'msg-action msg-action-pdf', 'PDF');
    btn.type = 'button';
    btn.title = 'Save message as PDF';
    btn.setAttribute('aria-label', 'Save message as PDF');
    btn.disabled = true;
    btn.dataset.defaultText = btn.textContent;
    btn.addEventListener('click', function() {
      handleExportPdf(messageId);
    });
    return btn;
  }

  function setExportButtonPending(messageId, pending) {
    var entry = assistantMessages[messageId];
    var btn = entry && entry.exportButton;
    if (!btn) return;
    btn.disabled = true;
    btn.dataset.exportPending = pending ? '1' : '0';
    if (pending) btn.textContent = 'Saving...';
  }

  function resetExportButton(messageId) {
    var entry = assistantMessages[messageId];
    var btn = entry && entry.exportButton;
    if (!btn) return;
    btn.dataset.exportPending = '0';
    btn.textContent = btn.dataset.defaultText || 'PDF';
    btn.disabled = !(entry && entry.complete);
  }

  function handleExportPdf(messageId) {
    var entry = assistantMessages[messageId];
    var msgEl = entry && entry.container;
    if (!msgEl && messageId !== undefined && messageId !== null && messageId !== '') {
      try { msgEl = document.querySelector('[data-message-id="' + cssEscape(messageId) + '"]'); } catch (e) { msgEl = null; }
    }
    if (!entry || !msgEl || !entry.complete) return;
    if (entry.exportButton && entry.exportButton.dataset.exportPending === '1') return;

    var markdown = entry.raw;
    if (markdown === undefined || markdown === null || markdown === '') {
      markdown = entry.content ? entry.content.innerText : '';
    }
    markdown = String(markdown || '');

    setExportButtonPending(messageId, true);
    postToHost({
      type: 'export_pdf',
      payload: {
        message_id: messageId,
        filename_hint: deriveFilenameHint(markdown),
        content_markdown: markdown
      }
    });
  }

  var assistantMessages = {}; // id -> { container, content, raw }
  var toolCards = {};         // callId -> element

  // -- Public API --------------------------------------------------
  var api = {
    appendUserMessage: function(text) {
      $suggestions.open = false;
      var node = elt('div', 'msg msg-user');
      var content = elt('div', 'msg-content');
      content.innerHTML = renderMarkdown(text);
      node.appendChild(content);
      $messages.appendChild(node);
      scrollToBottom();
    },

    appendAssistantMessage: function(id, initialText) {
      var node = elt('div', 'msg msg-assistant');
      node.dataset.messageId = id;
      node.dataset.state = 'streaming';
      node.classList.add('is-streaming');
      var exportButton = createExportPdfButton(id);
      node.appendChild(exportButton);
      var content = elt('div', 'msg-content');
      content.innerHTML = renderMarkdown(initialText || '');
      node.appendChild(content);
      $messages.appendChild(node);
      assistantMessages[id] = {
        container: node,
        content: content,
        raw: initialText || '',
        complete: false,
        exportButton: exportButton
      };
      scrollToBottom();
    },

    appendTextDelta: function(id, delta) {
      var entry = assistantMessages[id];
      if (!entry) {
        api.appendAssistantMessage(id, delta);
        return;
      }
      entry.raw += delta;
      // For streaming, render the running text as markdown. This is
      // cheap enough for typical email-length replies.
      entry.content.innerHTML = renderMarkdown(entry.raw);
      scrollToBottom();
    },

    finalizeAssistantMessage: function(id, opts) {
      var entry = assistantMessages[id];
      if (!entry) return;
      opts = opts || {};
      entry.complete = true;
      entry.container.dataset.state = 'complete';
      entry.container.classList.remove('is-streaming');
      if (opts.stopped) entry.container.classList.add('msg-stopped');
      if (opts.error) entry.container.classList.add('msg-error');
      if (opts.canInsert && !opts.error && !opts.stopped && !entry.insertButton) {
        var insert = elt('button', 'btn insert-reply');
        insert.type = 'button';
        // Names who gets it: the chat may have been about another email before.
        var to = opts.replyGoesTo || '';
        insert.textContent = $actions.hidden ? 'Insert into message' : 'Insert into reply' +
          (to ? ' to ' + (to.length > 28 ? to.slice(0, 27) + '\u2026' : to) : '');
        insert.title = $actions.hidden ? 'Insert above your draft' :
          'Insert in the open reply or open a reply to the original sender';
        insert.addEventListener('click', function() {
          if (!$input.disabled) postToHost({ type: 'insertReply', payload: { id: id } });
        });
        entry.insertButton = insert;
        entry.container.appendChild(insert);
      }
      resetExportButton(id);
      scrollToBottom();
    },

    replyInserted: function(id) {
      var entry = assistantMessages[id];
      if (!entry || !entry.insertButton) return;
      entry.insertButton.disabled = true;
      entry.insertButton.textContent = 'Inserted';
    },

    // Compact "working on it" status line. Replaces the previous verbose
    // expandable tool cards (the chat got too cluttered - user feedback).
    // Each tool call shows as a single italic line like
    //   ... Searching messages
    //   ... Reading message
    //   ... Listing folders
    // When the tool completes, the line is REMOVED entirely (we don't
    // need a permanent record - the model uses the result to produce
    // the actual assistant text, which is what the user reads).
    //
    // Friendly verbs per tool name. Anything not in the map falls back
    // to "Working on it..." so unknown future tools still render fine.
    appendToolCallCard: function(callId, name, argsJson) {
      var verb = ({
        outlook_get_current_compose_state: 'Reading compose context',
        outlook_get_current_selection:     'Reading current selection',
        outlook_list_folders:              'Listing folders',
        outlook_search_messages:           'Searching messages',
        outlook_read_message:              'Reading message',
        outlook_read_messages:             'Reading messages',
        outlook_count_messages:            'Counting messages',
        outlook_aggregate_messages:        'Gathering statistics',
        outlook_export_excel:              'Creating Excel file',
        outlook_export_search_results:     'Creating Excel file',
        outlook_export_pdf:                'Creating PDF',
        outlook_list_recent_threads_with:  'Listing recent threads',
        outlook_search_calendar:           'Checking the calendar',
        outlook_read_appointment:          'Reading appointment',
        outlook_find_free_time:            'Looking for free time',
        outlook_new_appointment:           'Opening an appointment',
        outlook_create_draft:              'Creating draft',
        outlook_mark_as_read:              'Marking as read',
        outlook_flag_message:              'Flagging message',
        outlook_set_category:              'Setting category',
      })[name] || 'Working on it';

      var row = elt('div', 'tool-status');
      row.dataset.callId = callId;
      row.dataset.toolName = String(name || '');
      row.dataset.verb = verb;
      row.dataset.startedAt = String(Date.now());
      row.textContent = '\u2026 ' + verb;
      $messages.appendChild(row);

      // Live time counter. Updates the status line every second with the
      // elapsed seconds so the user can see the tool is making progress
      // rather than guessing whether Outlook has frozen. Counter math
      // uses Date.now() - startedAt so the displayed value is always
      // wall-clock-correct even if setInterval is throttled when the
      // WebView2 loses focus.
      var tick = function() {
        if (!row.parentNode) { return; }
        var ms = Date.now() - parseInt(row.dataset.startedAt, 10);
        var secs = Math.max(0, Math.floor(ms / 1000));
        if (secs > 0) {
          row.textContent = '\u2026 ' + verb + ' (' + secs + 's)';
        }
      };
      var tickId = setInterval(function() {
        if (!row.parentNode) { clearInterval(tickId); return; }
        tick();
      }, 1000);
      row.dataset.tickId = String(tickId);

      // Force an immediate refresh when the WebView2 regains focus.
      // WebView2 throttles setInterval while hidden; without this, the
      // counter appears to lag (or to "reset" perceptually) until the
      // next tick after focus returns.
      var visHandler = function() {
        if (document.visibilityState === 'visible') tick();
      };
      document.addEventListener('visibilitychange', visHandler);
      window.addEventListener('focus', visHandler);
      row.dataset.hasVisHandler = '1';
      row._oai_visHandler = visHandler;

      toolCards[callId] = row;
      scrollToBottom();
    },

    updateToolCallCard: function(callId, ok, summary, resultJson) {
      var row = toolCards[callId];
      if (!row) return;
      // Stop the live time counter.
      var tickId = parseInt(row.dataset.tickId || '0', 10);
      if (tickId) clearInterval(tickId);
      // Drop the visibility-change handler (one was attached per row).
      if (row._oai_visHandler) {
        try {
          document.removeEventListener('visibilitychange', row._oai_visHandler);
          window.removeEventListener('focus', row._oai_visHandler);
        } catch (e) { /* best-effort */ }
        row._oai_visHandler = null;
      }
      // On completion, drop the status line. Errors stick around as a
      // muted single-line error so the user sees that something failed
      // without the full JSON dump.
      if (ok) {
        renderToolResultIfHandled(callId, resultJson);
        if (row.parentNode) row.parentNode.removeChild(row);
      } else {
        var pdfExportError = row.dataset.toolName === 'outlook_export_pdf' ? normalizePdfExportToolError(resultJson) : null;
        if (pdfExportError && renderInlineErrorCard(null, pdfExportError)) {
          if (row.parentNode) row.parentNode.removeChild(row);
        } else {
          row.classList.add('tool-status-err');
          row.textContent = '\u26A0 ' + (summary || 'tool error');
        }
      }
      delete toolCards[callId];
      scrollToBottom();
    },

    appendAuditRow: function(text) {
      var row = elt('div', 'audit-row');
      var time = elt('span', 'audit-time', new Date().toLocaleTimeString());
      row.appendChild(time);
      row.appendChild(document.createTextNode(text));
      $messages.appendChild(row);
      scrollToBottom();
    },

    onFileSaved: function(messageId, fileInfo) {
      appendFileCardToMessage(messageId, fileInfo);
      resetExportButton(messageId);
    },

    onExportError: function(messageId, error) {
      if (!renderInlineErrorCard(messageId, error)) {
        resetExportButton(messageId);
        api.showError(exportErrorMessage(error));
      }
    },

    handleExportPdf: handleExportPdf,

    showError: function(message) {
      var node = elt('div', 'msg msg-assistant msg-error');
      var content = elt('div', 'msg-content');
      content.textContent = message || 'An error occurred.';
      node.appendChild(content);
      $messages.appendChild(node);
      scrollToBottom();
    },

    enableInboxActions: function() {
      $title.textContent = 'Inbox assistant';
      $mic.hidden = false;
      $hint.hidden = true;
      $actions.hidden = false;
      $input.placeholder = 'Ask a question or dictate reply instructions…';
      $reply.disabled = $replyAll.disabled = !canReply;
    },

    inboxStatus: function(state, message, words) {
      var listening = state === 'recording';
      var busy = state === 'busy';
      if (words) $input.value = ($input.value.trim() + ' ' + words).trim();
      if (state === 'done') $input.value = '';
      $status.textContent = message;
      $mic.setAttribute('aria-pressed', String(listening));
      $mic.title = listening ? 'Stop dictation' : 'Start dictation';
      $mic.setAttribute('aria-label', $mic.title);
      window.outlookai.setComposerEnabled(!listening && !busy, busy);
      $mic.disabled = busy;
      $reply.disabled = $replyAll.disabled = busy || !canReply;
    },

    setComposerEnabled: function(enabled, isStopVisible) {
      $input.disabled = !enabled;
      $btnSend.disabled = !enabled;
      $btnSend.hidden = !!isStopVisible;
      $btnStop.hidden = !isStopVisible;
      // Not while an answer is written: its rest would bring the message back.
      $btnClear.disabled = !enabled;
      $btnCopy.disabled = false; // always allow copy
      if (!$actions.hidden) {
        $mic.disabled = !enabled;
        $reply.disabled = $replyAll.disabled = !enabled || !canReply;
      }
      if (enabled) $input.focus();
    },

    clear: function() {
      // Stop any live tool-status time counters and unbind any
      // visibility-change handlers before tossing their DOM.
      for (var cid in toolCards) {
        try {
          var row = toolCards[cid];
          var tickId = row && parseInt(row.dataset && row.dataset.tickId || '0', 10);
          if (tickId) clearInterval(tickId);
          if (row && row._oai_visHandler) {
            try {
              document.removeEventListener('visibilitychange', row._oai_visHandler);
              window.removeEventListener('focus', row._oai_visHandler);
            } catch (e) { /* best-effort */ }
            row._oai_visHandler = null;
          }
        } catch (e) { /* best-effort */ }
      }
      $messages.innerHTML = '';
      $suggestions.open = true;
      assistantMessages = {};
      toolCards = {};
    },

    applyTheme: function(themeName) {
      var allowed = ['light', 'dark', 'high-contrast'];
      var theme = allowed.indexOf(themeName) >= 0 ? themeName : 'light';
      document.body.classList.remove('theme-light', 'theme-dark', 'theme-high-contrast');
      document.body.classList.add('theme-' + theme);
    },

    setContextStrip: function(ctx) {
      ctx = ctx || {};
      // Phase 3a: support two shapes of context.
      //   Inbox shape:    { folder, unread_count, total_count, selection? }
      //   Compose shape:  { subject, recipients, thread }
      // Disambiguate by checking for ctx.folder.
      if (ctx.folder !== undefined) {
        canReply = !!ctx.selection && ctx.selection.count === 1;
        $replyAll.hidden = !!ctx.inlineReply;
        $reply.querySelector('span').textContent = ctx.inlineReply ? 'Draft in current reply' : 'Reply with AI';
        $reply.title = ctx.inlineReply ? 'Insert above your text and keep the current recipients' :
          'Open a reply for review in Outlook';
        $title.textContent = ctx.inlineReply ? 'Reply assistant' : 'Inbox assistant';
        $reply.disabled = $replyAll.disabled = $mic.disabled || !canReply;
        var unread = (ctx.unread_count != null) ? (' (' + ctx.unread_count + ' unread)') : '';
        $ctxSubject.textContent = ctx.folder + unread;
        if (ctx.selection && ctx.selection.count > 0) {
          if (ctx.selection.count === 1) {
            $ctxSubject.textContent = ctx.selection.subject || 'No subject';
            $ctxRecipients.textContent = ctx.selection.from || ctx.folder;
          } else {
            $ctxRecipients.textContent = 'Selected: ' + ctx.selection.count + ' messages';
          }
        } else {
          $ctxRecipients.textContent = '';
        }
        $ctxThread.textContent = canReply ? ctx.folder + unread : '';
        $ctxSubject.title = $ctxSubject.textContent;
        $ctxRecipients.title = $ctxRecipients.textContent;
        return;
      }
      // Compose shape (Phase 2 behaviour unchanged).
      $ctxSubject.textContent = ctx.subject ? ('Re: ' + ctx.subject) : 'New email';
      var recipients = (ctx.recipients || []).join(', ');
      $ctxRecipients.textContent = recipients ? ('To: ' + recipients) : '';
      $ctxThread.textContent = ctx.thread || '';
    },

    /**
     * Render the row of quick-action chips above the composer. Each chip
     * is { label, prompt }. Clicking a chip pre-fills the textarea with
     * the prompt and (by default) immediately sends - the Phase 3a
     * InboxCopilot behavior.
     *
     * Phase 4: callers can pass options = { autoSubmit: false } to
     * disable auto-send and prefill only, so the user can edit
     * [placeholders] in the template before sending. The Reports pane
     * uses this mode.
     *
     * Calling with [] empties the row.
     */
    setQuickActions: function(chips, options) {
      if (!$quickActions) return;
      var autoSubmit = !(options && options.autoSubmit === false);
      $suggestions.hidden = !chips || !chips.length;
      if (!autoSubmit) {
        $title.textContent = 'Inbox reports';
        $ctxSubject.textContent = 'Build a report';
        $ctxRecipients.textContent = 'Choose a template, then edit the request.';
        document.getElementById('suggestionTitle').textContent = 'Report templates';
        $input.placeholder = 'Describe the report you need…';
        $hint.hidden = true;
      }
      while ($quickActions.firstChild) $quickActions.removeChild($quickActions.firstChild);
      (chips || []).forEach(function(chip) {
        var btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'qa-chip';
        btn.textContent = chip.label.replace(/^[^a-zA-Z0-9]+\s+/, '');
        btn.title = chip.prompt;
        btn.addEventListener('click', function() {
          if ($input.disabled) return;
          $input.value = chip.prompt;
          if (autoSubmit) {
            sendInput();
          } else {
            // Prefill-only: focus the input and move the caret to the
            // end so the user can immediately edit the [placeholders].
            try { $input.focus(); } catch (e) { /* best-effort */ }
            try {
              var len = $input.value.length;
              if ($input.setSelectionRange) $input.setSelectionRange(len, len);
            } catch (e) { /* best-effort */ }
          }
        });
        $quickActions.appendChild(btn);
      });
    },

    /**
     * Populate the reasoning-effort dropdown based on the model the host
     * is currently configured for. C# computes the list via
     * Config.ReasoningEffortsForModel and pushes it here. Always keeps
     * a leading "(from Settings)" option mapped to value="".
     *
     *  opts   - array of strings, e.g. ['Auto','Low','Medium','High','XHigh']
     *           ('Auto' = let the model use its default reasoning).
     *  selected - optional. Pre-selects the matching option (case-insensitive).
     *             Pass '' to keep the current pick when it is still offered
     *             (options are re-pushed when Settings changes the model).
     */
    setReasoningOptions: function(opts, selected) {
      var previous = $reasoning.value;
      while ($reasoning.firstChild) $reasoning.removeChild($reasoning.firstChild);
      var def = document.createElement('option');
      def.value = '';
      def.textContent = 'Default effort';
      $reasoning.appendChild(def);
      (opts || []).forEach(function(name) {
        var el = document.createElement('option');
        el.value = name;
        el.textContent = name;
        $reasoning.appendChild(el);
      });
      var wanted = selected || previous;
      if (wanted) {
        for (var i = 0; i < $reasoning.options.length; i++) {
          if ($reasoning.options[i].value.toLowerCase() === String(wanted).toLowerCase()) {
            $reasoning.selectedIndex = i;
            break;
          }
        }
      }
    },

    // Used by C# during dev to verify the bridge is live before
    // pushing real messages. Returns a string from JS that C# can
    // assert on with await ExecuteScriptAsync("outlookai.ping()").
    ping: function() { return 'pong'; }
  };

  window.outlookai = window.outlookai || {};
  for (var apiName in api) {
    if (Object.prototype.hasOwnProperty.call(api, apiName)) {
      window.outlookai[apiName] = api[apiName];
    }
  }

  // -- Composer event wiring --------------------------------------
  function sendInput() {
    // Guard against double-send when a previous turn is still running.
    // The host disables $input + $btnSend when a turn is in flight, but
    // a fast Enter or a race between WebMessageReceived and the C# side
    // re-enabling the composer can still let a second submission through
    // and produce two concurrent tool-status rows.
    if ($input.disabled || $btnSend.disabled) return;
    var text = $input.value.trim();
    if (!text) return;
    $input.value = '';
    postToHost({
      type: 'send',
      payload: {
        text: text,
        reasoning: $reasoning.value || null
      }
    });
  }

  function inboxAction(type) {
    $mic.disabled = $reply.disabled = $replyAll.disabled = true;
    $input.disabled = $btnSend.disabled = true;
    postToHost({ type: type, payload: { text: $input.value.trim(), reasoning: $reasoning.value || null } });
  }
  $mic.addEventListener('click', function() { inboxAction('dictate'); });
  $reply.addEventListener('click', function() { inboxAction('replyAi'); });
  $replyAll.addEventListener('click', function() { inboxAction('replyAllAi'); });
  $btnSend.addEventListener('click', sendInput);
  $btnStop.addEventListener('click', function() {
    postToHost({ type: 'stop' });
  });
  $btnClear.addEventListener('click', function() {
    postToHost({ type: 'clear' });
  });
  $btnCopy.addEventListener('click', function() {
    postToHost({ type: 'copy' });
  });

  // Enter sends, Shift+Enter inserts a newline (standard chat UX).
  $input.addEventListener('keydown', function(e) {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      sendInput();
    }
  });

  // Tell the host we're ready so it can push the initial context strip
  // + apply the theme before the first user message.
  postToHost({ type: 'ready' });
})();
