/* Mail-Labels – Outlook-Taskpane (v2, mehrnutzerfähig)
 * Oberfläche für Label-Konfiguration und Auto-Labeling. Die Automatisierung läuft in n8n:
 *   - "Mail-Labels API v2 (Mehrnutzer)"         → Registrierung, Labels, Test, Schalter
 *   - "Mail-Klassifizierung zentral" / "PoC"      → labelt neue Mails, wenn der Schalter an ist
 * Anmeldung: Bestätigungscode per Mail → persönlicher API-Key (nur in diesem Postfach gespeichert).
 * Die Mailbox ermittelt der Server aus dem Key; sie wird nicht vom Client übernommen.
 */
(function () {
  'use strict';

  var DEFAULT_URL = 'https://n8n.cpronect.de/webhook/mail-labels';
  var API_KEY_HEADER = 'X-Api-Key';
  var SETTINGS_URL = 'mailLabels.url';
  var SETTINGS_KEY = 'mailLabels.apiKey';
  var SETTINGS_PENDING = 'mailLabels.codeSentAt';
  var SETTINGS_APPLY = 'mailLabels.applyOnTest';     // Beim Testen Label direkt an die Mail setzen   // Zeitpunkt des letzten Code-Versands (überlebt Mailwechsel)
  var CODE_VALID_MS = 15 * 60 * 1000;
  var CODE_SUBJECT_RE = /Best(?:ä|ae)tigungscode\s+([A-Z0-9]{6})\b/i;

  var COLORS = [
    { id: 'Preset0', name: 'Rot', hex: '#e74856' },
    { id: 'Preset1', name: 'Orange', hex: '#ff8c00' },
    { id: 'Preset2', name: 'Braun', hex: '#ab8b5e' },
    { id: 'Preset3', name: 'Gelb', hex: '#fff100' },
    { id: 'Preset4', name: 'Grün', hex: '#47d041' },
    { id: 'Preset5', name: 'Türkis', hex: '#30c6cc' },
    { id: 'Preset6', name: 'Oliv', hex: '#73aa24' },
    { id: 'Preset7', name: 'Blau', hex: '#4cb3ff' },
    { id: 'Preset8', name: 'Lila', hex: '#a066e0' },
    { id: 'Preset9', name: 'Cranberry', hex: '#ee5fb7' },
    { id: 'Preset10', name: 'Stahlblau', hex: '#98b6c8' },
    { id: 'Preset11', name: 'Dunkles Stahlblau', hex: '#4f6b78' },
    { id: 'Preset12', name: 'Grau', hex: '#ababab' },
    { id: 'Preset13', name: 'Dunkelgrau', hex: '#666666' },
    { id: 'Preset14', name: 'Schwarz', hex: '#474747' },
    { id: 'Preset15', name: 'Dunkelrot', hex: '#910a19' },
    { id: 'Preset16', name: 'Dunkelorange', hex: '#ce4b28' },
    { id: 'Preset17', name: 'Dunkelbraun', hex: '#99694c' },
    { id: 'Preset18', name: 'Dunkelgelb', hex: '#b0a923' },
    { id: 'Preset19', name: 'Dunkelgrün', hex: '#027400' },
    { id: 'Preset20', name: 'Dunkeltürkis', hex: '#1e8287' },
    { id: 'Preset21', name: 'Dunkeloliv', hex: '#46651e' },
    { id: 'Preset22', name: 'Dunkelblau', hex: '#2f5596' },
    { id: 'Preset23', name: 'Dunkellila', hex: '#5f3c94' },
    { id: 'Preset24', name: 'Dunkelcranberry', hex: '#9c2c64' }
  ];

  var SYSTEM_CATEGORIES = [
    { name: 'Sonstiges', farbe: 'Preset13' },
    { name: 'Prüfen', farbe: 'Preset3' },
    { name: 'AI-klassifiziert', farbe: 'Preset12' }
  ];
  var RESERVED = SYSTEM_CATEGORIES.map(function (c) { return c.name.toLowerCase(); });

  var state = { labels: [], editing: null, mailbox: '', confirmDeleteId: null, openIds: {}, auto: { on: false, seit: '' }, lastView: 'list' };

  function $(id) { return document.getElementById(id); }

  function el(tag, attrs, children) {
    var node = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (k) {
      if (k === 'text') node.textContent = attrs[k];
      else if (k === 'class') node.className = attrs[k];
      else if (k.indexOf('on') === 0) node.addEventListener(k.slice(2), attrs[k]);
      else node.setAttribute(k, attrs[k]);
    });
    (children || []).forEach(function (c) { if (c) node.appendChild(c); });
    return node;
  }

  function colorHex(id) {
    var c = COLORS.filter(function (x) { return x.id === id; })[0];
    return c ? c.hex : '#cccccc';
  }

  // Inline-SVG-Icons (statische Strings, keine Nutzerdaten)
  var ICONS = {
    edit: '<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><path d="M4 20h4L18.5 9.5a2.1 2.1 0 0 0-4-4L4 16v4z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/><path d="M13.5 6.5l4 4" fill="none" stroke="currentColor" stroke-width="1.8"/></svg>',
    pause: '<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><rect x="6" y="5" width="4" height="14" rx="1" fill="currentColor"/><rect x="14" y="5" width="4" height="14" rx="1" fill="currentColor"/></svg>',
    play: '<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><path d="M7 5l12 7-12 7z" fill="currentColor"/></svg>',
    trash: '<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>'
  };
  function iconButton(icon, label, cls, onclick) {
    var b = el('button', { class: 'iconbtn' + (cls ? ' ' + cls : ''), title: label, 'aria-label': label, type: 'button', onclick: onclick });
    b.innerHTML = ICONS[icon];
    return b;
  }

  function fmtDate(iso) {
    if (!iso) return '';
    var d = new Date(iso);
    if (isNaN(d.getTime())) return '';
    return d.toLocaleDateString('de-DE', { day: '2-digit', month: '2-digit', year: 'numeric' }) + ', ' +
      d.toLocaleTimeString('de-DE', { hour: '2-digit', minute: '2-digit' }) + ' Uhr';
  }

  // ---------- Status ----------
  var statusTimer = null;
  function showStatus(msg, type, sticky) {
    var s = $('status');
    s.textContent = msg;
    s.className = 'status ' + (type || 'info');
    clearTimeout(statusTimer);
    if (!sticky) statusTimer = setTimeout(function () { s.className = 'status hidden'; }, 4500);
  }
  function hideStatus() { $('status').className = 'status hidden'; }

  // ---------- Einstellungen (pro Postfach, roamt mit) ----------
  function getSetting(k) { return Office.context.roamingSettings.get(k); }
  function persist(values) {
    return new Promise(function (resolve, reject) {
      Object.keys(values).forEach(function (k) {
        if (values[k] === null) Office.context.roamingSettings.remove(k);
        else Office.context.roamingSettings.set(k, values[k]);
      });
      Office.context.roamingSettings.saveAsync(function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(new Error(r.error && r.error.message));
      });
    });
  }
  function apiUrl() { return getSetting(SETTINGS_URL) || DEFAULT_URL; }
  function apiKey() { return getSetting(SETTINGS_KEY) || ''; }

  // ---------- API zu n8n ----------
  function request(action, payload, withKey) {
    var headers = { 'Content-Type': 'application/json' };
    if (withKey) headers[API_KEY_HEADER] = apiKey();
    var body = Object.assign({ action: action }, payload || {});
    return fetch(apiUrl(), { method: 'POST', headers: headers, body: JSON.stringify(body) })
      .then(function (res) {
        return res.text().then(function (txt) {
          var data = null;
          try { data = txt ? JSON.parse(txt) : null; } catch (e) { data = null; }
          if (res.status === 404) throw new Error('Webhook nicht gefunden – ist der n8n-Workflow aktiv?');
          if (res.status === 401 && withKey) {
            var err = new Error((data && data.error) || 'Schlüssel ungültig. Bitte neu verbinden.');
            err.auth = true;
            throw err;
          }
          if (!res.ok || !data || data.ok === false) {
            throw new Error((data && data.error) || ('Fehler ' + res.status + ' von n8n.'));
          }
          return data;
        });
      }, function () {
        throw new Error('n8n nicht erreichbar (Netzwerk oder CORS).');
      });
  }

  function api(action, payload) {
    if (!apiKey()) {
      showView('connect');
      return Promise.reject(new Error('Bitte zuerst verbinden.'));
    }
    return request(action, payload, true).catch(function (e) {
      if (e.auth) {
        var o = {};
        o[SETTINGS_KEY] = null;
        persist(o).catch(function () {});
        showView('connect');
      }
      throw e;
    });
  }

  // ---------- Outlook-Kategorien (Master-Liste) ----------
  function getMasterCategories() {
    return new Promise(function (resolve) {
      var mc = Office.context.mailbox.masterCategories;
      if (!mc) return resolve(null);
      mc.getAsync(function (r) { resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : null); });
    });
  }
  // Legt fehlende Outlook-Kategorien an und korrigiert falsche Farben.
  // Office.js kann eine Kategorie nicht umfärben: deshalb löschen + neu anlegen.
  // Mails mit dieser Kategorie behalten sie und zeigen danach die neue Farbe.
  function masterOp(method, arg) {
    return new Promise(function (resolve) {
      Office.context.mailbox.masterCategories[method + 'Async'](arg, function (r) {
        resolve(r.status === Office.AsyncResultStatus.Succeeded);
      });
    });
  }
  function ensureCategories(items) {
    return getMasterCategories().then(function (existing) {
      if (!existing) return false;
      var byName = {};
      existing.forEach(function (c) { byName[c.displayName.toLowerCase()] = c; });
      var seen = {};
      var missing = [], wrong = [];
      items.forEach(function (i) {
        var key = i.name.toLowerCase();
        if (seen[key]) return;
        seen[key] = true;
        var c = byName[key];
        if (!c) missing.push({ displayName: i.name, color: i.farbe });
        else if (c.color !== i.farbe) wrong.push({ old: c.displayName, displayName: i.name, color: i.farbe });
      });
      var p = Promise.resolve(true);
      if (wrong.length) {
        p = masterOp('remove', wrong.map(function (w) { return w.old; })).then(function () {
          return masterOp('add', wrong.map(function (w) { return { displayName: w.displayName, color: w.color }; }));
        });
      }
      return p.then(function () { return missing.length ? masterOp('add', missing) : true; });
    });
  }

  // ---------- Kategorien an der geöffneten Mail ----------
  function applyOnTest() { return getSetting(SETTINGS_APPLY) === true; }

  function renderTestInfo() {
    $('testInfo').textContent = applyOnTest()
      ? 'Klassifiziert die geöffnete Mail mit deinen Labels und setzt das Label direkt als Kategorie (umschaltbar unter ⚙).'
      : 'Klassifiziert die geöffnete Mail mit deinen aktuellen Labels. Es werden keine Kategorien gesetzt.';
  }

  function itemCategories(item, method, list) {
    return new Promise(function (resolve, reject) {
      if (!item || !item.categories) return reject(new Error('Kategorien werden von diesem Outlook nicht unterstützt.'));
      var cb = function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
        else reject(new Error((r.error && r.error.message) || 'Kategorie konnte nicht gesetzt werden.'));
      };
      if (method === 'get') item.categories.getAsync(cb);
      else item.categories[method + 'Async'](list, cb);
    });
  }

  // Setzt Label (+ Prüfen bei Unsicherheit) + AI-klassifiziert; entfernt vorher andere Mail-Labels-Kategorien dieser Mail.
  function applyLabelToItem(item, tag, confidence) {
    var label = state.labels.filter(function (l) { return l.name === tag; })[0];
    var wanted = [tag];
    if (confidence < 0.6) wanted.push('Prüfen');
    wanted.push('AI-klassifiziert');
    var ours = state.labels.map(function (l) { return l.name; }).concat(RESERVED_NAMES());
    return ensureCategories([{ name: tag, farbe: label ? label.farbe : 'Preset13' }].concat(SYSTEM_CATEGORIES))
      .then(function () { return itemCategories(item, 'get'); })
      .then(function (current) {
        var names = (current || []).map(function (c) { return c.displayName; });
        var remove = names.filter(function (n) { return ours.indexOf(n) !== -1 && wanted.indexOf(n) === -1; });
        var add = wanted.filter(function (n) { return names.indexOf(n) === -1; });
        var p = remove.length ? itemCategories(item, 'remove', remove) : Promise.resolve();
        return p.then(function () { return add.length ? itemCategories(item, 'add', add) : null; })
          .then(function () { return wanted; });
      });
  }
  function RESERVED_NAMES() { return SYSTEM_CATEGORIES.map(function (c) { return c.name; }); }

  // ---------- Views ----------
  var VIEWS = ['list', 'form', 'connect', 'settings', 'info'];
  function showView(name) {
    VIEWS.forEach(function (v) {
      var id = 'view' + v.charAt(0).toUpperCase() + v.slice(1);
      $(id).classList.toggle('hidden', v !== name);
    });
    if (name === 'list' || name === 'form') state.lastView = name;
    if (name === 'connect') {
      $('regMailbox').value = state.mailbox;
      $('setUrl').value = apiUrl();
      renderConnect(false);
    }
    if (name === 'settings') {
      $('applyToggle').checked = applyOnTest();
      $('setMailbox').textContent = state.mailbox;
      $('setUrlShow').textContent = apiUrl();
    }
    $('btnSettings').disabled = !apiKey();
    $('btnInfo').classList.toggle('active', name === 'info');
    $('btnSettings').classList.toggle('active', name === 'settings');
    $('btnInfo').setAttribute('aria-pressed', name === 'info' ? 'true' : 'false');
    $('btnSettings').setAttribute('aria-pressed', name === 'settings' ? 'true' : 'false');
  }

  // ---------- Verbinden ----------
  function sendCode() {
    var url = $('setUrl').value.trim();
    var p = url && url !== apiUrl() ? persist((function () { var o = {}; o[SETTINGS_URL] = url; return o; })()) : Promise.resolve();
    $('btnSendCode').disabled = true;
    $('btnResend').disabled = true;
    p.then(function () {
      return request('register', { mailbox: state.mailbox }, false);
    }).then(function (data) {
      var o = {};
      o[SETTINGS_PENDING] = new Date().toISOString();
      return persist(o).then(function () {
        $('regCode').value = '';
        renderConnect(true);
        showStatus((data.message || 'Code gesendet.') + ' Öffne die Code-Mail und dort wieder Mail-Labels – der Code wird automatisch eingetragen.', 'ok', true);
      });
    }).catch(function (e) {
      showStatus(e.message, 'error', true);
    }).then(function () {
      $('btnSendCode').disabled = false;
      $('btnResend').disabled = false;
    });
  }

  function verifyCode() {
    var code = $('regCode').value.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
    if (code.length !== 6) return showStatus('Der Code hat 6 Zeichen.', 'error');
    $('btnVerify').disabled = true;
    request('verify', { mailbox: state.mailbox, code: code }, false).then(function (data) {
      var o = {};
      o[SETTINGS_KEY] = data.api_key;
      o[SETTINGS_PENDING] = null;
      return persist(o);
    }).then(function () {
      showStatus('Verbunden. Willkommen!', 'ok');
      $('stepVerify').classList.add('hidden');
      $('stepSend').classList.remove('hidden');
      showView('list');
      return loadAll();
    }).catch(function (e) {
      showStatus(e.message, 'error', true);
    }).then(function () { $('btnVerify').disabled = false; });
  }

  // Code aus dem Betreff der geöffneten Mail lesen ("Mail-Labels: Dein Bestätigungscode K7M2QX")
  function codeFromOpenMail() {
    var item = Office.context.mailbox.item;
    var subj = (item && typeof item.subject === 'string') ? item.subject : '';
    var m = subj.match(CODE_SUBJECT_RE);
    return m ? m[1].toUpperCase() : '';
  }

  function pendingSince() {
    var t = Date.parse(getSetting(SETTINGS_PENDING) || '');
    return (isFinite(t) && Date.now() - t < CODE_VALID_MS) ? t : 0;
  }

  // Entscheidet, ob "Code senden" oder "Code eingeben" angezeigt wird.
  // Überlebt das Schließen der Seitenleiste beim Mailwechsel.
  function renderConnect(forceVerify) {
    var since = pendingSince();
    var code = codeFromOpenMail();
    var verify = forceVerify || since > 0 || !!code;
    $('stepSend').classList.toggle('hidden', verify);
    $('stepVerify').classList.toggle('hidden', !verify);
    if (!verify) return;
    if (code) {
      $('regCode').value = code;
      $('codeHint').textContent = 'Code aus dieser Mail übernommen. Jetzt nur noch bestätigen.';
      $('btnVerify').focus();
    } else {
      $('codeHint').textContent = since
        ? 'Code gesendet um ' + new Date(since).toLocaleTimeString('de-DE', { hour: '2-digit', minute: '2-digit' }) + ' Uhr. Öffne die Code-Mail und dort Mail-Labels – der Code wird automatisch eingetragen. Oder tippe ihn ab.'
        : '';
      $('regCode').focus();
    }
  }

  function logout() {
    var o = {};
    o[SETTINGS_KEY] = null;
    persist(o).then(function () {
      state.labels = [];
      showStatus('Abgemeldet. Der Schlüssel ist von diesem Postfach entfernt.', 'info');
      showView('connect');
    });
  }

  // ---------- Laden ----------
  function loadAll(keepStatus) {
    return Promise.all([loadLabels(keepStatus), loadSettings()]);
  }

  function loadLabels(keepStatus) {
    if (!keepStatus) showStatus('Lade Labels …', 'info', true);
    return api('list').then(function (data) {
      state.labels = data.labels || [];
      renderList();
      if (!keepStatus) hideStatus();
      ensureCategories(state.labels.concat(SYSTEM_CATEGORIES));
    }).catch(function (e) { showStatus(e.message, 'error', true); });
  }

  function loadSettings() {
    return api('get_settings').then(function (data) {
      state.auto = { on: data.auto_label === true, seit: data.auto_label_seit || '' };
      renderAuto();
    }).catch(function () { /* Fehler zeigt bereits loadLabels */ });
  }

  // ---------- Auto-Labeling-Schalter ----------
  function renderAuto() {
    $('autoToggle').checked = state.auto.on;
    $('autoState').textContent = state.auto.on
      ? 'An seit ' + fmtDate(state.auto.seit) + '. Neue Mails werden alle 2 Minuten gelabelt.'
      : 'Aus. Neue Mails werden nicht automatisch gelabelt.';
  }

  function toggleAuto() {
    var want = $('autoToggle').checked;
    $('autoToggle').disabled = true;
    api('set_settings', { auto_label: want }).then(function (data) {
      state.auto = { on: data.auto_label === true, seit: data.auto_label_seit || '' };
      renderAuto();
      showStatus(want ? 'Auto-Labeling ist an.' : 'Auto-Labeling ist aus.', 'ok');
    }).catch(function (e) {
      $('autoToggle').checked = !want;
      showStatus(e.message, 'error', true);
    }).then(function () { $('autoToggle').disabled = false; });
  }

  // ---------- Liste ----------
  function descriptionWarning(l) {
    var len = (l.beschreibung || '').trim().length;
    if (len === 0) return 'Keine Beschreibung – das Modell entscheidet nur nach dem Namen.';
    if (len < 40) return 'Sehr kurze Beschreibung – Abgrenzung ergänzen.';
    return '';
  }

  function renderList() {
    var ul = $('labelList');
    ul.innerHTML = '';
    if (!state.labels.length) {
      ul.appendChild(el('li', { class: 'muted', text: 'Noch keine Labels. Lege dein erstes Label an.' }));
      return;
    }
    state.labels.forEach(function (l) {
      var warn = descriptionWarning(l);
      var hasPrompt = !!(l.beschreibung || l.beispiele);
      var details = null;
      if (hasPrompt) {
        details = el('details', { class: 'prompt' }, [
          el('summary', { text: 'Beschreibung anzeigen' }),
          l.beschreibung ? el('div', { class: 'desc', text: l.beschreibung }) : null,
          l.beispiele ? el('div', { class: 'ex' }, [el('b', { text: 'Beispiele: ' }), document.createTextNode(l.beispiele)]) : null
        ]);
        if (state.openIds[l.id]) details.setAttribute('open', '');
        details.addEventListener('toggle', function () {
          state.openIds[l.id] = details.open;
          details.querySelector('summary').textContent = details.open ? 'Beschreibung ausblenden' : 'Beschreibung anzeigen';
        });
        if (state.openIds[l.id]) details.querySelector('summary').textContent = 'Beschreibung ausblenden';
      }

      var li = el('li', { class: l.aktiv ? '' : 'inactive' }, [
        el('div', { class: 'head' }, [
          el('span', { class: 'dot', style: 'background:' + colorHex(l.farbe) }),
          el('span', { class: 'name', text: l.name }),
          l.aktiv ? null : el('span', { class: 'badge', text: 'inaktiv' })
        ]),
        details,
        warn ? el('div', { class: 'warn', text: '⚠ ' + warn }) : null
      ]);

      if (state.confirmDeleteId === l.id) {
        li.appendChild(el('div', { class: 'confirm' }, [
          el('div', { text: 'Label „' + l.name + '“ löschen? Bereits getaggte Mails behalten die Kategorie, neue Mails bekommen dieses Label nicht mehr.' }),
          el('div', { class: 'actions' }, [
            el('button', { class: 'danger', text: 'Ja, löschen', onclick: function () { deleteLabel(l); } }),
            el('button', { text: 'Abbrechen', onclick: function () { state.confirmDeleteId = null; renderList(); } })
          ])
        ]));
      } else {
        li.querySelector('.head').appendChild(el('span', { class: 'actions inline' }, [
          iconButton('edit', 'Bearbeiten', '', function () { openForm(l); }),
          iconButton(l.aktiv ? 'pause' : 'play', l.aktiv ? 'Deaktivieren' : 'Aktivieren', '', function () { toggleActive(l); }),
          iconButton('trash', 'Löschen', 'danger', function () { state.confirmDeleteId = l.id; renderList(); })
        ]));
      }
      ul.appendChild(li);
    });
  }

  function toggleActive(l) {
    var payload = Object.assign({}, l, { aktiv: !l.aktiv });
    api('update', payload).then(function () {
      showStatus('„' + l.name + '“ ' + (payload.aktiv ? 'aktiviert' : 'deaktiviert') + '.', 'ok');
      return loadLabels(true);
    }).catch(function (e) { showStatus(e.message, 'error', true); });
  }

  function deleteLabel(l) {
    state.confirmDeleteId = null;
    api('delete', { id: l.id }).then(function () {
      showStatus('„' + l.name + '“ gelöscht.', 'ok');
      return loadLabels(true);
    }).catch(function (e) { showStatus(e.message, 'error', true); renderList(); });
  }

  // ---------- Formular ----------
  function fillColors() {
    var grid = $('fFarbe');
    COLORS.forEach(function (c) {
      var b = el('button', { type: 'button', class: 'swatch', role: 'radio', 'aria-checked': 'false', title: c.name, 'aria-label': c.name, 'data-id': c.id, style: 'background:' + c.hex });
      b.addEventListener('click', function () { setColor(c.id); });
      grid.appendChild(b);
    });
  }
  function getColor() { return $('fFarbe').getAttribute('data-value') || 'Preset7'; }
  function setColor(id) {
    $('fFarbe').setAttribute('data-value', id);
    Array.prototype.forEach.call($('fFarbe').querySelectorAll('.swatch'), function (b) {
      var on = b.getAttribute('data-id') === id;
      b.classList.toggle('selected', on);
      b.setAttribute('aria-checked', on ? 'true' : 'false');
    });
    var c = COLORS.filter(function (x) { return x.id === id; })[0];
    $('colorName').textContent = c ? c.name : '';
  }

  function updateQuality() {
    var d = $('fBeschreibung').value.trim();
    var b = $('fBeispiele').value.trim();
    var q = $('qualityHint');
    var hasNegation = /\b(nicht|kein|keine|ausgenommen|außer)\b/i.test(d);
    if (d.length < 40) {
      q.className = 'quality weak';
      q.textContent = 'Zu knapp: Beschreibe, woran man eine solche Mail erkennt.';
    } else if (!hasNegation || !b) {
      q.className = 'quality medium';
      q.textContent = 'Ok. Besser wird es mit ' +
        (!hasNegation ? 'einer Abgrenzung („NICHT darunter fällt …“)' : '') +
        (!hasNegation && !b ? ' und ' : '') +
        (!b ? 'typischen Begriffen/Beispielen' : '') + '.';
    } else {
      q.className = 'quality good';
      q.textContent = 'Gute Beschreibung: Erkennungsmerkmale, Abgrenzung und Beispiele vorhanden.';
    }
  }

  function openForm(label) {
    state.editing = label || null;
    hideStatus();
    $('formTitle').textContent = label ? 'Label bearbeiten' : 'Neues Label';
    $('fName').value = label ? label.name : '';
    $('fBeschreibung').value = label ? label.beschreibung : '';
    $('fBeispiele').value = label ? label.beispiele : '';
    setColor(label ? label.farbe : 'Preset7');
    $('fAktiv').checked = label ? label.aktiv : true;
    $('renameNote').classList.add('hidden');
    updateQuality();
    showView('form');
    $('fName').focus();
  }

  function saveForm() {
    var name = $('fName').value.trim();
    var data = {
      name: name,
      beschreibung: $('fBeschreibung').value.trim(),
      beispiele: $('fBeispiele').value.trim(),
      farbe: getColor(),
      aktiv: $('fAktiv').checked
    };
    if (!name) return showStatus('Name darf nicht leer sein.', 'error');
    if (RESERVED.indexOf(name.toLowerCase()) !== -1) return showStatus('„' + name + '“ ist ein Systemlabel.', 'error');
    var dup = state.labels.some(function (l) {
      return l.name.toLowerCase() === name.toLowerCase() && (!state.editing || l.id !== state.editing.id);
    });
    if (dup) return showStatus('Ein Label mit diesem Namen gibt es schon.', 'error');

    var isEdit = !!state.editing;
    var renamed = isEdit && state.editing.name !== name;
    if (isEdit) data.id = state.editing.id;

    $('btnSave').disabled = true;
    api(isEdit ? 'update' : 'create', data).then(function () {
      return ensureCategories([{ name: name, farbe: data.farbe }]);
    }).then(function () {
      var msg = isEdit ? 'Label gespeichert.' : 'Label angelegt.';
      if (renamed) msg += ' Alte Mails behalten die Kategorie „' + state.editing.name + '“.';
      showStatus(msg, 'ok');
      state.editing = null;
      showView('list');
      return loadLabels(true);
    }).catch(function (e) {
      showStatus(e.message, 'error', true);
    }).then(function () { $('btnSave').disabled = false; });
  }

  // ---------- Test an der geöffneten Mail ----------
  function readBodyText(item) {
    return new Promise(function (resolve) {
      item.body.getAsync(Office.CoercionType.Text, function (r) {
        resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : '');
      });
    });
  }

  function runTest() {
    var item = Office.context.mailbox.item;
    var box = $('testResult');
    if (!item) { showStatus('Keine Mail geöffnet.', 'error'); return; }
    $('btnTest').disabled = true;
    box.className = '';
    box.textContent = 'Klassifiziere …';
    readBodyText(item).then(function (text) {
      return api('test', {
        subject: item.subject || '',
        sender: (item.from && item.from.emailAddress) || '',
        body: (text || '').slice(0, 6000)
      });
    }).then(function (data) {
      var r = data.result || {};
      var label = state.labels.filter(function (l) { return l.name === r.tag; })[0];
      var conf = Math.round((r.confidence || 0) * 100);
      box.innerHTML = '';
      box.appendChild(el('div', { class: 'tag' }, [
        el('span', { class: 'dot', style: 'background:' + colorHex(label ? label.farbe : 'Preset13') }),
        el('span', { text: r.tag || '–' }),
        el('span', { class: 'badge', text: conf + ' %' })
      ]));
      if (conf < 60) box.appendChild(el('div', { class: 'warn small', text: 'Unsicher – würde zusätzlich „Prüfen“ bekommen.' }));
      box.appendChild(el('div', { class: 'muted small', text: r.reason || '' }));
      box.appendChild(el('div', { class: 'muted small', text: 'KI-gestützt, kann falsch sein.' }));
      if (applyOnTest() && r.tag) {
        var applied = el('div', { class: 'small applied', text: 'Setze Kategorie …' });
        box.appendChild(applied);
        return applyLabelToItem(item, r.tag, r.confidence || 0).then(function (cats) {
          applied.className = 'small applied ok';
          applied.textContent = '✓ In Outlook gesetzt: ' + cats.join(', ');
        }, function (e) {
          applied.className = 'small applied err';
          applied.textContent = '✗ Kategorie nicht gesetzt: ' + e.message;
        });
      }
    }).catch(function (e) {
      box.textContent = '';
      showStatus(e.message, 'error', true);
    }).then(function () { $('btnTest').disabled = false; });
  }

  // ---------- Init ----------
  function init() {
    state.mailbox = (Office.context.mailbox.userProfile.emailAddress || '').toLowerCase();
    $('mailbox').textContent = state.mailbox;
    fillColors();

    $('btnNew').addEventListener('click', function () { openForm(null); });
    $('btnCancel').addEventListener('click', function () { state.editing = null; showView('list'); });
    $('btnSave').addEventListener('click', saveForm);
    $('btnTest').addEventListener('click', runTest);
    $('autoToggle').addEventListener('change', toggleAuto);
    $('fBeschreibung').addEventListener('input', updateQuality);
    $('fBeispiele').addEventListener('input', updateQuality);
    $('fName').addEventListener('input', function () {
      var renamed = state.editing && $('fName').value.trim() !== state.editing.name;
      $('renameNote').classList.toggle('hidden', !renamed);
    });

    $('applyToggle').addEventListener('change', function () {
      var on = $('applyToggle').checked;
      var o = {}; o[SETTINGS_APPLY] = on;
      persist(o).then(function () {
        renderTestInfo();
        showStatus(on ? 'Beim Testen wird das Label jetzt direkt gesetzt.' : 'Beim Testen wird nichts mehr gesetzt.', 'ok');
      }).catch(function (e) { $('applyToggle').checked = !on; showStatus(e.message, 'error', true); });
    });
    renderTestInfo();

    $('btnSendCode').addEventListener('click', sendCode);
    $('btnResend').addEventListener('click', sendCode);
    $('btnVerify').addEventListener('click', verifyCode);
    $('regCode').addEventListener('keydown', function (e) { if (e.key === 'Enter') verifyCode(); });

    // i und Zahnrad schalten um: zweiter Klick springt zurück zur Hauptansicht
    function home() { showView(apiKey() ? 'list' : 'connect'); }
    function isOpen(v) { return !$('view' + v).classList.contains('hidden'); }
    $('btnInfo').addEventListener('click', function () { if (isOpen('Info')) home(); else showView('info'); });
    $('btnBackFromInfo').addEventListener('click', function () { showView(apiKey() ? 'list' : 'connect'); });
    $('btnSettings').addEventListener('click', function () { if (isOpen('Settings')) home(); else showView('settings'); });
    $('btnBackFromSettings').addEventListener('click', function () { showView('list'); });
    $('btnLogout').addEventListener('click', logout);
    $('btnReconnect').addEventListener('click', function () {
      var o = {};
      o[SETTINGS_PENDING] = null;
      persist(o).then(function () { showView('connect'); });
    });

    if (Office.context.mailbox.addHandlerAsync) {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () {
        $('testResult').className = 'hidden';
        if (!apiKey() && !$('viewConnect').classList.contains('hidden')) renderConnect(false);
      });
    }

    if (!apiKey()) {
      showView('connect');
    } else {
      showView('list');
      loadAll();
    }
  }

  Office.onReady(function (info) {
    if (info.host === Office.HostType.Outlook) init();
  });
})();
