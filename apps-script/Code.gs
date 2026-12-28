/**
 * HanisMail Gmail relay — version 2.0
 *
 * This file is intentionally dependency-free so it can be pasted directly into
 * script.google.com. Deploy it as a web app and use the resulting /exec URL in
 * HanisMail. One deployment belongs to one Google account.
 *
 * The browser uses JSONP (GET) for compatibility with Apps Script web apps.
 * doPost is included for server-side clients and for testing with curl.
 */

var HANISMAIL_VERSION = '2.0.1';
var HANISMAIL_MAX_PAGE = 50;

function doGet(e) {
  var params = (e && e.parameter) || {};
  return handleRequest(params, params.callback);
}

function doPost(e) {
  var params = {};
  var key;

  if (e && e.parameter) {
    for (key in e.parameter) {
      if (Object.prototype.hasOwnProperty.call(e.parameter, key)) {
        params[key] = e.parameter[key];
      }
    }
  }

  if (e && e.postData && e.postData.contents) {
    try {
      var body = JSON.parse(e.postData.contents);
      for (key in body) {
        if (Object.prototype.hasOwnProperty.call(body, key)) {
          params[key] = body[key];
        }
      }
    } catch (error) {
      return respond({ ok: false, error: 'Invalid JSON request body.', code: 'INVALID_REQUEST' }, params.callback);
    }
  }

  return handleRequest(params, params.callback);
}

function handleRequest(params, callback) {
  var result;
  try {
    if (!params || !params.action) {
      throw new Error('Missing action. Try action=profile.');
    }

    var data;
    switch (params.action) {
      case 'ping':
        data = { ok: true, version: HANISMAIL_VERSION };
        break;
      case 'profile':
        data = {
          email: activeEmail(),
          version: HANISMAIL_VERSION,
          timezone: Session.getScriptTimeZone()
        };
        break;
      case 'counts':
        data = getCounts();
        break;
      case 'list':
        data = listThreads(params);
        break;
      case 'get':
        data = params.draftId ? getDraft(params.draftId) : getThread(params.threadId);
        break;
      case 'send':
        data = sendMail(params);
        break;
      case 'modify':
        data = modifyThread(params);
        break;
      case 'saveDraft':
      case 'createDraft':
        data = saveDraft(params);
        break;
      case 'updateDraft':
        data = saveDraft(params, true);
        break;
      case 'sendDraft':
        data = sendDraft(params);
        break;
      case 'discardDraft':
        data = discardDraft(params);
        break;
      default:
        throw new Error('Unknown action: ' + params.action);
    }
    result = { ok: true, data: data, version: HANISMAIL_VERSION };
  } catch (error) {
    result = {
      ok: false,
      error: errorMessage(error),
      code: errorCode(error),
      version: HANISMAIL_VERSION
    };
  }
  return respond(result, callback);
}

function respond(result, callback) {
  var callbackName = validCallback(callback);
  var json = JSON.stringify(result).replace(/</g, '\\u003c');

  if (callback && !callbackName) {
    json = JSON.stringify({ ok: false, error: 'Invalid JSONP callback.', code: 'INVALID_CALLBACK' });
    callbackName = '';
  }

  var output = callbackName ? callbackName + '(' + json + ');' : json;
  return ContentService.createTextOutput(output).setMimeType(
    callbackName ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON
  );
}

function validCallback(value) {
  var callback = String(value || '');
  return /^[A-Za-z_$][0-9A-Za-z_$]*(?:\.[A-Za-z_$][0-9A-Za-z_$]*)*$/.test(callback) ? callback : '';
}

function errorMessage(error) {
  var message = error && error.message ? error.message : String(error || 'Unknown error');
  return message.replace(/[\r\n]+/g, ' ').slice(0, 500);
}

function errorCode(error) {
  var message = errorMessage(error).toLowerCase();
  if (/authoriz|permission|scope|login|sign in/.test(message)) return 'AUTH_REQUIRED';
  if (/not found|does not exist|invalid.*id/.test(message)) return 'NOT_FOUND';
  if (/required|invalid|unknown action|missing/.test(message)) return 'INVALID_REQUEST';
  return 'RELAY_ERROR';
}

function activeEmail() {
  var email = '';
  // For a web app deployed "Execute as: Me", the effective user is the
  // deploying Google account and is more reliable than the caller identity.
  try {
    if (typeof Session.getEffectiveUser === 'function') {
      var effectiveUser = Session.getEffectiveUser();
      email = effectiveUser ? effectiveUser.getEmail() : '';
    }
  } catch (error) {
    email = '';
  }
  if (!email) {
    try {
      var user = Session.getActiveUser();
      email = user ? user.getEmail() : '';
    } catch (error) {
      email = '';
    }
  }
  if (!email) {
    try {
      var aliases = GmailApp.getAliases();
      if (aliases && aliases.length) {
        var alias = aliases[0];
        email = typeof alias === 'string' ? alias : alias.getEmail();
      }
    } catch (error) {
      email = '';
    }
  }
  return email || 'Google account';
}

function asInteger(value, fallback, minimum, maximum) {
  var number = parseInt(value, 10);
  if (isNaN(number)) number = fallback;
  return Math.max(minimum, Math.min(maximum, number));
}

function required(value, name) {
  var text = String(value || '').trim();
  if (!text) throw new Error(name + ' is required.');
  return text;
}

function booleanValue(value) {
  // Query parameters arrive as strings; "false" must not be truthy here.
  return value === true || String(value || '').toLowerCase() === 'true' || String(value) === '1';
}

function getCounts() {
  var queries = {
    unreadInbox: 'is:unread in:inbox',
    inbox: 'in:inbox -is:draft',
    starred: 'is:starred -in:trash -in:spam -is:draft',
    drafts: 'is:draft',
    spam: 'in:spam'
  };
  var counts = {};
  for (var name in queries) {
    if (!Object.prototype.hasOwnProperty.call(queries, name)) continue;
    try {
      // GmailApp search is capped by Google; the UI labels large counts as 99+.
      counts[name] = GmailApp.search(queries[name], 0, 100).length;
    } catch (error) {
      counts[name] = 0;
    }
  }
  // Drafts are listed with getDrafts(), so use that same source for the badge.
  try {
    counts.drafts = GmailApp.getDrafts().length;
  } catch (error) {
    counts.drafts = 0;
  }
  counts.countedUpTo = 100;
  return counts;
}

function folderScope(folder) {
  switch (folder) {
    case 'inbox': return 'in:inbox -is:draft';
    case 'starred': return 'is:starred -in:trash -in:spam -is:draft';
    case 'sent': return 'in:sent -is:draft';
    case 'spam': return 'in:spam';
    case 'trash': return 'in:trash';
    case 'archive': return '-in:inbox -in:trash -in:spam -in:sent -is:draft';
    case 'all': return '-in:trash -in:spam -is:draft';
    default: throw new Error('Unknown folder: ' + folder);
  }
}

function listThreads(params) {
  var folder = String(params.folder || 'inbox');
  var start = asInteger(params.start, 0, 0, 1000000);
  var max = asInteger(params.max, 25, 1, HANISMAIL_MAX_PAGE);
  var query = String(params.q || '').trim();

  if (folder === 'drafts') return listDrafts(query, start, max);

  var scope = folderScope(folder);
  var search = query ? scope + ' ' + query : scope;
  var threads = GmailApp.search(search, start, max);
  var rows = threads.map(function (thread) {
    return threadRow(thread, folder);
  });

  return {
    threads: rows,
    start: start,
    max: max,
    hasMore: threads.length === max,
    nextStart: start + threads.length
  };
}

function listDrafts(query, start, max) {
  var needle = query.toLocaleLowerCase();
  var drafts = GmailApp.getDrafts().filter(function (draft) {
    if (!needle) return true;
    try {
      var message = draft.getMessage();
      var plain = safeCall(message, 'getPlainBody', '');
      var html = safeCall(message, 'getBody', '');
      var haystack = [
        safeCall(message, 'getSubject', ''), safeCall(message, 'getTo', ''),
        plain || htmlToText(html)
      ].join(' ').toLocaleLowerCase();
      return haystack.indexOf(needle) !== -1;
    } catch (error) {
      return false;
    }
  });
  var page = drafts.slice(start, start + max);
  return {
    threads: page.map(draftRow),
    start: start,
    max: max,
    hasMore: drafts.length > start + max,
    nextStart: start + page.length,
    total: drafts.length
  };
}

function senderParts(value) {
  var raw = String(value || '').trim();
  var match = raw.match(/<([^>]+)>/);
  var email = match ? match[1] : raw;
  var name = raw.replace(/\s*<[^>]+>/g, '').replace(/^['"]|['"]$/g, '').trim();
  return { fromEmail: email, fromName: name || email.split('@')[0] || 'Unknown sender' };
}

function safeCall(object, method, fallback) {
  try {
    if (!object || typeof object[method] !== 'function') return fallback;
    var value = object[method]();
    return value === null || typeof value === 'undefined' ? fallback : value;
  } catch (error) {
    return fallback;
  }
}

function messageLabels(message) {
  var labels = safeCall(message, 'getLabels', []);
  return Array.isArray(labels) ? labels.map(String) : [];
}

function inferFolder(thread, message) {
  var labels = messageLabels(message).join(' ').toUpperCase();
  if (safeCall(thread, 'isInTrash', false) || /\bTRASH\b/.test(labels)) return 'trash';
  if (safeCall(thread, 'isInSpam', false) || /\bSPAM\b/.test(labels)) return 'spam';
  if (safeCall(message, 'isDraft', false) || /\bDRAFT\b/.test(labels)) return 'drafts';
  if (safeCall(thread, 'isInInbox', false) || /\bINBOX\b/.test(labels)) return 'inbox';
  if (/\bSENT\b/.test(labels)) return 'sent';
  return 'archive';
}

function plainSnippet(message) {
  var text = safeCall(message, 'getPlainBody', '');
  if (!text) text = htmlToText(safeCall(message, 'getBody', ''));
  return String(text || '').replace(/\s+/g, ' ').trim().slice(0, 220);
}

function threadRow(thread, requestedFolder) {
  var messages = thread.getMessages();
  if (!messages.length) throw new Error('Thread has no messages.');
  var last = messages[messages.length - 1];
  var sender = senderParts(safeCall(last, 'getFrom', ''));
  var folder = inferFolder(thread, last);
  // A starred view is a filter, not a Gmail folder. Keep the real folder so
  // archive/spam actions still work when a starred message is opened.
  if (requestedFolder === 'starred' || requestedFolder === 'all') {
    requestedFolder = folder;
  }

  return {
    id: thread.getId(),
    threadId: thread.getId(),
    kind: 'thread',
    folder: requestedFolder || folder,
    actualFolder: folder,
    subject: safeCall(last, 'getSubject', '') || thread.getFirstMessageSubject() || '(no subject)',
    fromName: sender.fromName,
    fromEmail: sender.fromEmail,
    to: safeCall(last, 'getTo', ''),
    snippet: plainSnippet(last),
    date: safeCall(last, 'getDate', new Date()).getTime(),
    unread: messages.some(function (message) { return safeCall(message, 'isUnread', false); }),
    starred: messages.some(function (message) { return safeCall(message, 'isStarred', false); }),
    total: messages.length,
    labels: messageLabels(last)
  };
}

function draftRow(draft) {
  var message = draft.getMessage();
  var sender = senderParts(safeCall(message, 'getFrom', ''));
  var threadId = '';
  try {
    var thread = message.getThread();
    threadId = thread ? thread.getId() : '';
  } catch (error) {
    // Some drafts do not have a thread until they are sent.
  }
  return {
    id: 'draft-' + draft.getId(),
    threadId: threadId,
    draftId: draft.getId(),
    kind: 'draft',
    folder: 'drafts',
    actualFolder: 'drafts',
    subject: safeCall(message, 'getSubject', '') || '(no subject)',
    fromName: sender.fromName || activeEmail(),
    fromEmail: sender.fromEmail || activeEmail(),
    to: safeCall(message, 'getTo', ''),
    snippet: plainSnippet(message),
    date: safeCall(message, 'getDate', new Date()).getTime(),
    unread: false,
    starred: false,
    total: 1
  };
}

function messageRow(message) {
  var sender = senderParts(safeCall(message, 'getFrom', ''));
  var body = safeCall(message, 'getBody', '');
  var plain = safeCall(message, 'getPlainBody', '');
  return {
    id: message.getId(),
    subject: safeCall(message, 'getSubject', ''),
    fromName: sender.fromName,
    fromEmail: sender.fromEmail,
    to: safeCall(message, 'getTo', ''),
    cc: safeCall(message, 'getCc', ''),
    bcc: safeCall(message, 'getBcc', ''),
    date: safeCall(message, 'getDate', new Date()).getTime(),
    body: body,
    plainBody: plain || htmlToText(body),
    unread: safeCall(message, 'isUnread', false),
    starred: safeCall(message, 'isStarred', false),
    labels: messageLabels(message)
  };
}

function getThread(id) {
  var threadId = required(id, 'threadId');
  var thread = GmailApp.getThreadById(threadId);
  if (!thread) throw new Error('Thread not found.');
  return {
    threadId: thread.getId(),
    subject: thread.getFirstMessageSubject(),
    messages: thread.getMessages().map(messageRow)
  };
}

function findDraft(id) {
  var draftId = required(id, 'draftId');
  // GmailApp.getDraft is the direct lookup. The iteration fallback also works
  // with older Apps Script runtimes where that convenience method is absent.
  try {
    if (typeof GmailApp.getDraft === 'function') {
      var direct = GmailApp.getDraft(draftId);
      if (direct) return direct;
    }
  } catch (error) {
    // Fall through to the portable lookup below.
  }
  var drafts = GmailApp.getDrafts();
  for (var i = 0; i < drafts.length; i++) {
    if (String(drafts[i].getId()) === draftId) return drafts[i];
  }
  throw new Error('Draft not found. It may have been sent or discarded.');
}

function getDraft(id) {
  var draft = findDraft(id);
  var message = draft.getMessage();
  var row = messageRow(message);
  row.draftId = draft.getId();
  row.kind = 'draft';
  try {
    row.threadId = message.getThread().getId();
  } catch (error) {
    row.threadId = '';
  }
  return row;
}

function htmlToText(html) {
  var text = String(html || '')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|tr|h[1-6])>/gi, '\n')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#0?39;/gi, "'")
    .replace(/&#(\d+);/g, function (match, code) {
      return String.fromCharCode(parseInt(code, 10));
    })
    .replace(/[ \t\r\f\v]+/g, ' ')
    .replace(/ *\n */g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
  return text;
}

function textToHtml(text) {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\r?\n/g, '<br>');
}

function mailOptions(params, html) {
  var options = {};
  if (params.cc) options.cc = String(params.cc);
  if (params.bcc) options.bcc = String(params.bcc);
  if (html) options.htmlBody = html;
  if (params.from && String(params.from).indexOf('@') !== -1) options.from = String(params.from);
  return options;
}

function sendMail(params) {
  var to = String(params.to || '').trim();
  if (!to) throw new Error('To is required.');
  var subject = String(params.subject || '').trim() || '(no subject)';
  var html = String(params.body || '');
  var text = htmlToText(html) || String(params.plainBody || '').trim() || ' ';
  var options = mailOptions(params, html);
  var mode = String(params.mode || 'new');

  if (mode === 'reply' && params.threadId) {
    var thread = GmailApp.getThreadById(String(params.threadId));
    if (!thread) throw new Error('Thread not found.');
    var messages = thread.getMessages();
    var message = messages[messages.length - 1];
    if (params.messageId) {
      for (var i = 0; i < messages.length; i++) {
        if (String(messages[i].getId()) === String(params.messageId)) {
          message = messages[i];
          break;
        }
      }
    }
    message.reply(text, options);
    return { sent: true, threadId: thread.getId() };
  }

  GmailApp.sendEmail(to, subject, text, options);
  return { sent: true, threadId: '' };
}

function modifyThread(params) {
  var thread = GmailApp.getThreadById(required(params.threadId, 'threadId'));
  if (!thread) throw new Error('Thread not found.');
  var op = String(params.op || '');

  switch (op) {
    case 'archive': thread.moveToArchive(); break;
    case 'inbox':
    case 'notSpam':
    case 'restore': thread.moveToInbox(); break;
    case 'spam': thread.moveToSpam(); break;
    case 'trash': thread.moveToTrash(); break;
    case 'read': thread.markRead(); break;
    case 'unread': thread.markUnread(); break;
    case 'star': setStar(thread, true); break;
    case 'unstar': setStar(thread, false); break;
    default: throw new Error('Unknown operation: ' + op);
  }
  return { done: true, op: op, threadId: thread.getId() };
}

function setStar(thread, starred) {
  thread.getMessages().forEach(function (message) {
    var isStarred = safeCall(message, 'isStarred', false);
    if (starred && !isStarred) message.star();
    if (!starred && isStarred) message.unstar();
  });
}

function saveDraft(params, mustExist) {
  var existing = params.draftId ? findDraft(params.draftId) : null;
  if (mustExist && !existing) throw new Error('Draft not found.');

  var message = existing ? existing.getMessage() : null;
  var to = String(params.to || '').trim() || (message ? safeCall(message, 'getTo', '') : '');
  var subject = String(params.subject || '').trim() || (message ? safeCall(message, 'getSubject', '') : '') || '(no subject)';
  var html = String(params.body || '');
  var text = htmlToText(html) || String(params.plainBody || '').trim() || ' ';
  var options = mailOptions(params, html);
  var draft;

  if (existing) {
    draft = existing.update(to, subject, text, options) || existing;
  } else if (String(params.mode || '') === 'reply' && params.threadId) {
    // createDraftReply keeps a reply draft attached to the original thread,
    // unlike GmailApp.createDraft which starts a separate conversation.
    var thread = GmailApp.getThreadById(String(params.threadId));
    if (!thread) throw new Error('Thread not found.');
    var messages = thread.getMessages();
    var messageToReply = messages[messages.length - 1];
    if (params.messageId) {
      for (var i = 0; i < messages.length; i++) {
        if (String(messages[i].getId()) === String(params.messageId)) {
          messageToReply = messages[i];
          break;
        }
      }
    }
    draft = booleanValue(params.replyAll)
      ? messageToReply.createDraftReplyAll(text, options)
      : messageToReply.createDraftReply(text, options);
  } else {
    draft = GmailApp.createDraft(to, subject, text, options);
  }
  return { saved: true, draftId: draft.getId() };
}

function sendDraft(params) {
  var draft = findDraft(params.draftId);
  var id = draft.getId();
  if (params.to || params.subject || params.body || params.plainBody || params.cc || params.bcc) {
    var result = saveDraft(params, true);
    draft = findDraft(result.draftId);
    id = draft.getId();
  }
  draft.send();
  return { sent: true, draftId: id };
}

function discardDraft(params) {
  var draft = findDraft(params.draftId);
  var id = draft.getId();
  // GmailDraft uses deleteDraft(), not discard().
  draft.deleteDraft();
  return { discarded: true, draftId: id };
}
