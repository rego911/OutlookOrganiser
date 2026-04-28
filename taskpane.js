/* global Office */
'use strict';

// ── Urgency levels ───────────────────────────────────────────────────────────

const URGENCY = {
  CRITICAL: 'critical',
  HIGH:     'high',
  MEDIUM:   'medium',
  LOW:      'low',
};

const URGENCY_DISPLAY = {
  critical: { label: 'Critical',  color: '#c50f1f', bg: '#fde7e9', icon: '🔴', order: 0 },
  high:     { label: 'High',      color: '#ca5010', bg: '#fff4ce', icon: '🟠', order: 1 },
  medium:   { label: 'Medium',    color: '#8a6400', bg: '#fffacc', icon: '🟡', order: 2 },
  low:      { label: 'Low',       color: '#107c10', bg: '#dff6dd', icon: '🟢', order: 3 },
};

// ── Scoring signals ──────────────────────────────────────────────────────────

// Deadline/time patterns — scored individually
const DEADLINE_PATTERNS = [
  { re: /\btoday\b/i,                                          label: 'Due today',      pts: 4 },
  { re: /\beod\b|\bcob\b|\bend of day\b|\bclose of business\b/i, label: 'Due EOD',       pts: 4 },
  { re: /\basap\b|\bas soon as possible\b/i,                   label: 'ASAP',           pts: 3 },
  { re: /\btomorrow\b/i,                                       label: 'Due tomorrow',   pts: 3 },
  { re: /\bby\s+(?:this\s+)?(?:monday|tuesday|wednesday|thursday|friday)\b/i, label: 'Due this week', pts: 2 },
  { re: /\bdeadline\b/i,                                       label: 'Has deadline',   pts: 2 },
  { re: /\bdue\s+(?:on\s+)?(?:date\b|\w)/i,                   label: 'Has due date',   pts: 1 },
  { re: /\bby\s+\d{1,2}[\/\-]\d{1,2}/i,                       label: 'Has deadline',   pts: 2 },
  { re: /\bby\s+(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i, label: 'Has deadline', pts: 2 },
];

// Urgency keywords — flat lists
const CRITICAL_KW = [
  'urgent', 'urgently', 'critical', 'emergency', 'immediately', 'asap',
  'action required', 'response required', 'time-sensitive', 'time sensitive',
  'high priority', 'must respond', 'needs immediate',
];

const HIGH_KW = [
  'important', 'priority', 'deadline', 'overdue', 'blocked', 'blocking',
  'waiting on you', 'needed urgently', 'by tomorrow',
];

// Sender seniority signals (checked against displayName + emailAddress)
const SENIORITY_RE = [
  /\b(?:ceo|cto|cfo|coo|ciso)\b/i,
  /\bvp\b|\bvice[\s-]?president\b/i,
  /\bdirector\b/i,
  /\bhead\s+of\b/i,
  /\bmanager\b/i,
  /\bpartner\b/i,
  /\bpresident\b/i,
  /\bprincipal\b/i,
  /\bchief\b/i,
  /\bexecutive\b/i,
];

// Client/external signals in body
const CLIENT_KW = [
  'invoice', 'contract', 'proposal', 'quote', 'agreement', 'statement of work',
  'sow', 'purchase order', 'payment', 'client', 'customer',
];

// ── Action sentence patterns ─────────────────────────────────────────────────

// Sentence-level patterns that indicate a task is being requested
const ACTION_RE = [
  /\bplease\b/i,
  /\bcan you\b/i,
  /\bcould you\b/i,
  /\bwould you\b/i,
  /\bi need you to\b/i,
  /\byou(?:'re| are) (?:asked|requested|required) to\b/i,
  /\bkindly\b/i,
  /\baction(?:\s+required|:)/i,
  /\bresponse (?:needed|required)\b/i,
  /\bwaiting (?:on|for) you\b/i,
  /\byou need to\b/i,
];

// Imperative verbs at sentence start that signal a task (common in emails)
const IMPERATIVE_VERBS = [
  'review', 'approve', 'sign', 'send', 'provide', 'confirm', 'update', 'complete',
  'submit', 'respond', 'reply', 'check', 'verify', 'forward', 'prepare', 'schedule',
  'arrange', 'fix', 'resolve', 'attach', 'share', 'upload', 'download', 'fill',
  'complete', 'finalize', 'finalise', 'look into', 'look at', 'handle',
];

const IMPERATIVE_RE = new RegExp(
  '^(?:' + IMPERATIVE_VERBS.join('|') + ')\\b',
  'i'
);

// Phrases that look like action sentences but are just pleasantries / noise
const NOISE_RE = [
  /^please find (?:attached|below|the)/i,
  /^please (?:note|be (?:advised|aware)|see below)/i,
  /^please (?:don'?t )?hesitate to\b/i,
  /^please (?:feel free|let me know if)/i,
  /^please (?:ignore this|disregard)/i,
  /^(?:hi|hello|hey|dear|regards|thanks|thank you|sincerely|kind regards|best regards|cheers)/i,
  /^(?:sent from|get outlook)/i,
  /^this (?:email|message) (?:is|was|contains)/i,
  /unsubscribe/i,
];

// ── Office initialisation ────────────────────────────────────────────────────

Office.onReady(function (info) {
  if (info.host === Office.HostType.Outlook) {
    document.getElementById('scan-btn').addEventListener('click', scanEmail);
    document.getElementById('scan-again-btn').addEventListener('click', function () {
      resetUI();
      scanEmail();
    });
  }
});

// ── Main flow ────────────────────────────────────────────────────────────────

function scanEmail() {
  showLoading();

  var item = Office.context.mailbox.item;

  var meta = {
    subject:   item.subject || '(No subject)',
    from:      item.from ? (item.from.displayName || item.from.emailAddress || 'Unknown') : 'Unknown',
    fromEmail: item.from ? (item.from.emailAddress || '') : '',
    date:      item.dateTimeCreated ? new Date(item.dateTimeCreated) : new Date(),
  };

  item.body.getAsync(Office.CoercionType.Text, function (result) {
    if (result.status === Office.AsyncResultStatus.Succeeded) {
      var body = result.value || '';
      var tasks = buildTaskList(meta, body);
      renderResults(meta, tasks);
    } else {
      showError('Could not read the email body. Please close and reopen the email, then try again.');
    }
  });
}

// ── Task extraction ───────────────────────────────────────────────────────────

function buildTaskList(meta, body) {
  var emailScore = scoreEmail(meta, body);
  var sentences  = extractCandidateSentences(body);

  // If subject itself is an action, include it too
  if (isActionSentence(meta.subject) && sentences.indexOf(meta.subject) === -1) {
    sentences.unshift(meta.subject);
  }

  var tasks = sentences
    .map(function (s) {
      return {
        raw:     s,
        text:    polishTaskText(s),
        urgency: finalUrgency(emailScore, scoreTask(s)),
        signal:  bestSignalLabel(meta, body, s),
      };
    })
    .filter(function (t) { return t.text.length > 8; })
    .filter(dedupeFilter);

  // Sort by urgency order
  tasks.sort(function (a, b) {
    return URGENCY_DISPLAY[a.urgency].order - URGENCY_DISPLAY[b.urgency].order;
  });

  return tasks;
}

// Extract candidate sentences from the email body
function extractCandidateSentences(body) {
  var results = [];

  // Normalise line endings
  var text = body.replace(/\r\n/g, '\n').replace(/\r/g, '\n');

  // Remove common email-footer noise
  text = text
    .replace(/_{3,}[\s\S]*/m, '')         // signature separator ___
    .replace(/-{3,}[\s\S]*/m, '')         // --- separator
    .replace(/^>.*$/gm, '')               // quoted lines
    .replace(/^(?:from|to|cc|bcc|sent|date|subject):\s.*$/gim, ''); // headers

  var lines = text.split('\n');

  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line || line.length < 10) continue;

    // Treat numbered/bulleted list items as their own sentences
    var listMatch = line.match(/^[\d]+[.)]\s+(.{8,})/);
    if (listMatch) {
      if (isActionSentence(listMatch[1])) results.push(listMatch[1].trim());
      continue;
    }

    var bulletMatch = line.match(/^[•\-*]\s+(.{8,})/);
    if (bulletMatch) {
      if (isActionSentence(bulletMatch[1])) results.push(bulletMatch[1].trim());
      continue;
    }

    // Split into sentences and check each
    var sentences = splitSentences(line);
    for (var j = 0; j < sentences.length; j++) {
      var s = sentences[j].trim();
      if (s.length >= 10 && s.length <= 250 && isActionSentence(s)) {
        results.push(s);
      }
    }
  }

  return results;
}

function splitSentences(text) {
  // Simple sentence splitter — split on . ! ? followed by space + capital
  return text.split(/(?<=[.!?])\s+(?=[A-Z"'])/);
}

function isActionSentence(s) {
  if (!s || s.length < 10 || s.length > 300) return false;

  // Reject noise phrases first
  for (var n = 0; n < NOISE_RE.length; n++) {
    if (NOISE_RE[n].test(s)) return false;
  }

  // Accept if it matches action patterns
  for (var a = 0; a < ACTION_RE.length; a++) {
    if (ACTION_RE[a].test(s)) return true;
  }

  // Accept if it starts with an imperative verb
  if (IMPERATIVE_RE.test(s)) return true;

  return false;
}

// ── Urgency scoring ───────────────────────────────────────────────────────────

function scoreEmail(meta, body) {
  var score  = 0;
  var full   = (meta.subject + ' ' + body).toLowerCase();
  var sender = (meta.from + ' ' + meta.fromEmail).toLowerCase();

  // Signal 1: deadline patterns
  var deadlineHit = false;
  for (var d = 0; d < DEADLINE_PATTERNS.length; d++) {
    if (DEADLINE_PATTERNS[d].re.test(full)) {
      score += DEADLINE_PATTERNS[d].pts;
      if (!deadlineHit) deadlineHit = true;
      break; // take highest match only
    }
  }

  // Signal 2: urgency keywords
  for (var c = 0; c < CRITICAL_KW.length; c++) {
    if (full.indexOf(CRITICAL_KW[c]) !== -1) { score += 2; break; }
  }
  for (var h = 0; h < HIGH_KW.length; h++) {
    if (full.indexOf(HIGH_KW[h]) !== -1) { score += 1; break; }
  }

  // Signal 3: sender seniority
  for (var sr = 0; sr < SENIORITY_RE.length; sr++) {
    if (SENIORITY_RE[sr].test(sender)) { score += 3; break; }
  }

  // Client signals
  for (var cl = 0; cl < CLIENT_KW.length; cl++) {
    if (full.indexOf(CLIENT_KW[cl]) !== -1) { score += 2; break; }
  }

  return score;
}

function scoreTask(text) {
  var score = 0;
  var lower = text.toLowerCase();

  for (var d = 0; d < DEADLINE_PATTERNS.length; d++) {
    if (DEADLINE_PATTERNS[d].re.test(lower)) { score += DEADLINE_PATTERNS[d].pts; break; }
  }
  for (var c = 0; c < CRITICAL_KW.length; c++) {
    if (lower.indexOf(CRITICAL_KW[c]) !== -1) { score += 2; break; }
  }
  for (var h = 0; h < HIGH_KW.length; h++) {
    if (lower.indexOf(HIGH_KW[h]) !== -1) { score += 1; break; }
  }

  return score;
}

function finalUrgency(emailScore, taskScore) {
  var total = emailScore + taskScore;
  if (total >= 7) return URGENCY.CRITICAL;
  if (total >= 4) return URGENCY.HIGH;
  if (total >= 2) return URGENCY.MEDIUM;
  return URGENCY.LOW;
}

function bestSignalLabel(meta, body, taskText) {
  var full   = (meta.subject + ' ' + body).toLowerCase();
  var sender = (meta.from + ' ' + meta.fromEmail).toLowerCase();

  for (var d = 0; d < DEADLINE_PATTERNS.length; d++) {
    if (DEADLINE_PATTERNS[d].re.test(full)) return DEADLINE_PATTERNS[d].label;
  }
  for (var c = 0; c < CRITICAL_KW.length; c++) {
    if (full.indexOf(CRITICAL_KW[c]) !== -1) return 'Keyword: "' + CRITICAL_KW[c] + '"';
  }
  for (var sr = 0; sr < SENIORITY_RE.length; sr++) {
    if (SENIORITY_RE[sr].test(sender)) return 'Senior sender';
  }
  for (var cl = 0; cl < CLIENT_KW.length; cl++) {
    if (full.indexOf(CLIENT_KW[cl]) !== -1) return 'Client / external email';
  }
  return 'Action language detected';
}

// ── Text utilities ────────────────────────────────────────────────────────────

function polishTaskText(text) {
  return text
    .replace(/^\s*(?:please|kindly)\s+/i, '')
    .replace(/[.!?]+$/, '')
    .trim()
    .replace(/^(.)/, function (c) { return c.toUpperCase(); });
}

// Remove near-duplicate tasks (Jaccard similarity > 0.75)
function dedupeFilter(task, idx, arr) {
  for (var i = 0; i < idx; i++) {
    if (jaccardSimilarity(arr[i].text, task.text) > 0.75) return false;
  }
  return true;
}

function jaccardSimilarity(a, b) {
  var setA = a.toLowerCase().split(/\s+/);
  var setB = b.toLowerCase().split(/\s+/);
  var intersection = setA.filter(function (w) { return setB.indexOf(w) !== -1; });
  var union = setA.concat(setB.filter(function (w) { return setA.indexOf(w) === -1; }));
  return union.length === 0 ? 0 : intersection.length / union.length;
}

function escapeHtml(str) {
  var div = document.createElement('div');
  div.textContent = str;
  return div.innerHTML;
}

// ── Rendering ────────────────────────────────────────────────────────────────

function renderResults(meta, tasks) {
  hideLoading();
  document.getElementById('scan-btn').classList.add('hidden');

  // Email metadata
  document.getElementById('email-from').textContent    = meta.from;
  document.getElementById('email-subject').textContent = meta.subject;
  document.getElementById('email-date').textContent    = meta.date.toLocaleDateString('en-NZ', {
    weekday: 'short', day: 'numeric', month: 'short', year: 'numeric',
  });

  var resultsEl = document.getElementById('results');
  resultsEl.classList.remove('hidden');

  var container = document.getElementById('tasks-container');
  container.innerHTML = '';

  if (tasks.length === 0) {
    document.getElementById('empty-state').classList.remove('hidden');
    document.getElementById('scan-again-btn').classList.remove('hidden');
    return;
  }

  document.getElementById('task-count').textContent =
    tasks.length + ' task' + (tasks.length !== 1 ? 's' : '') + ' found';

  // Group by urgency level
  var groups = { critical: [], high: [], medium: [], low: [] };
  tasks.forEach(function (t) { groups[t.urgency].push(t); });

  ['critical', 'high', 'medium', 'low'].forEach(function (level) {
    var group = groups[level];
    if (!group.length) return;

    var cfg = URGENCY_DISPLAY[level];
    var section = document.createElement('div');
    section.className = 'urgency-section';

    // Section header
    var header = document.createElement('div');
    header.className = 'urgency-header';
    header.innerHTML =
      '<span class="urgency-badge" style="background:' + cfg.bg + ';color:' + cfg.color + '">' +
        cfg.icon + ' ' + cfg.label +
      '</span>' +
      '<span class="count-chip">' + group.length + '</span>';
    section.appendChild(header);

    // Task cards
    group.forEach(function (task) {
      var card = document.createElement('div');
      card.className = 'task-card';
      card.style.borderLeftColor = cfg.color;
      card.innerHTML =
        '<p class="task-text">' + escapeHtml(task.text) + '</p>' +
        '<p class="task-signal">↳ ' + escapeHtml(task.signal) + '</p>';
      section.appendChild(card);
    });

    container.appendChild(section);
  });

  document.getElementById('scan-again-btn').classList.remove('hidden');
}

// ── UI state helpers ──────────────────────────────────────────────────────────

function showLoading() {
  document.getElementById('loading').classList.remove('hidden');
  document.getElementById('results').classList.add('hidden');
  document.getElementById('empty-state').classList.add('hidden');
  document.getElementById('error-state').classList.add('hidden');
  document.getElementById('scan-btn').classList.add('hidden');
  document.getElementById('scan-again-btn').classList.add('hidden');
}

function hideLoading() {
  document.getElementById('loading').classList.add('hidden');
}

function showError(msg) {
  hideLoading();
  document.getElementById('scan-btn').classList.remove('hidden');
  document.getElementById('error-message').textContent = msg;
  document.getElementById('error-state').classList.remove('hidden');
}

function resetUI() {
  document.getElementById('results').classList.add('hidden');
  document.getElementById('empty-state').classList.add('hidden');
  document.getElementById('error-state').classList.add('hidden');
  document.getElementById('scan-again-btn').classList.add('hidden');
  document.getElementById('tasks-container').innerHTML = '';
}
