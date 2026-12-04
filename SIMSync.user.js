
// ==UserScript==
// @name         SIMSync - Daily Update & Submission
// @namespace    amazon-internal-tools
// @version      1.4.1
// @description  SIMSync with integrated multi-model queue, automatic Anduril mapping, verified SIM comments and SharePoint compliance logging.
// @match        https://anduril.cors.amazon.dev/v5*
// @match        https://issues.amazon.com/issues/*
// @updateURL    https://raw.githubusercontent.com/Sachin09-stack/SIMSync/main/SIMSync.user.js
// @downloadURL  https://raw.githubusercontent.com/Sachin09-stack/SIMSync/main/SIMSync.user.js
// @run-at       document-idle
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_deleteValue
// @grant        GM_xmlhttpRequest
// @connect      amazon.sharepoint.com
// ==/UserScript==

(() => {
  'use strict';

  const KEY = 'simsyncPendingComment';
  const DAILY_KEY = 'simsyncDailyState_v2';
  const LEGACY_DAILY_KEY = 'simsyncDailyState';
  const QUEUE_KEY = 'simsyncDailyModelQueue_v2';

  const REMINDER_TIME = '16:30';
  const ID = 'simsync-widget';

  const SP_SITE = 'https://amazon.sharepoint.com/sites/SIMSync-SharePointConnectionTest';
  const SP_SUBMISSION_LIST = 'SIMSync%20-%20SharePoint%20Connection%20Test';
  const SP_ROSTER_LIST = 'SIMSync%20Associate%20Roster';

  const isAnduril = location.hostname === 'anduril.cors.amazon.dev';
  const isIssues = location.hostname === 'issues.amazon.com';

  // The SAVED list is displayed on this exact Anduril page.
  const QUEUE_HOME_PATH = '/v5/task';

  let panel = null;
  let bubble = null;
  let reviewBubble = null;
  let reviewClosed = false;
  let currentTask = {};
  let queueLoading = false;
  let queueAdvancing = false;

  const $ = (selector, root = document) => root.querySelector(selector);
  const clean = value => String(value ?? '').trim();

  // ---------------------------------------------------------
  // COMMON HELPERS
  // ---------------------------------------------------------

  function element(tag, attrs = {}, text = '') {
    const el = document.createElement(tag);

    Object.entries(attrs).forEach(([key, value]) => {
      if (key === 'className') el.className = value;
      else el.setAttribute(key, value);
    });

    if (text !== '') el.textContent = text;
    return el;
  }

  function dateKey() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  function istDateKey(value = new Date()) {
    const parts = new Intl.DateTimeFormat('en-GB', {
      timeZone: 'Asia/Kolkata',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit'
    }).formatToParts(value);

    const get = type => parts.find(part => part.type === type)?.value || '';
    return `${get('year')}-${get('month')}-${get('day')}`;
  }

  function formatDate(value) {
    const d = value ? new Date(value + 'T00:00:00') : new Date();
    return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
  }

  function getSimId(url) {
    const match = clean(url).match(/\/issues\/([A-Za-z0-9_-]+)/i);
    return match ? match[1] : '';
  }

  function setStatus(message) {
    const status = $('#simsync-status');
    if (status) status.textContent = message;
  }

  function queueStatus(message) {
    const status = $('#simsync-queue-status');
    if (status) status.textContent = message;
  }

  function isQueueHome() {
    return isAnduril && location.pathname === QUEUE_HOME_PATH;
  }

  // ---------------------------------------------------------
  // QUEUE STORAGE AND PROGRESS
  // ---------------------------------------------------------

  function getQueue() {
    const queue = GM_getValue(QUEUE_KEY, null);
    return queue && typeof queue === 'object' ? queue : null;
  }

  function saveQueue(queue) {
    queue.updatedAt = Date.now();
    GM_setValue(QUEUE_KEY, queue);
    renderQueue();
  }

  function getNextQueueItem(queue = getQueue()) {
    if (!queue?.active || !Array.isArray(queue.items)) return null;

    return queue.items.find(item =>
      item.status !== 'completed'
    ) || null;
  }

  function getQueueItem(simId) {
    const queue = getQueue();
    return queue?.items?.find(item => item.simId === simId) || null;
  }

  function queueItemForCurrentTask() {
    const queue = getQueue();
    if (!queue?.active || !queue.items?.length) return null;

    const taskSimId = getSimId(currentTask.sim_link);
    const targetSimId = taskSimId || queue.currentSimId;

    if (!targetSimId) return null;

    return queue.items.find(item =>
      item.simId === targetSimId &&
      item.status !== 'completed'
    ) || null;
  }

  function updateQueueItem(simId, changes) {
    const queue = getQueue();
    if (!queue?.items) return false;

    const item = queue.items.find(entry => entry.simId === simId);
    if (!item) return false;

    Object.assign(item, changes);
    saveQueue(queue);
    return true;
  }

  function completeQueueItem(simId) {
    const queue = getQueue();
    if (!queue?.items) return;

    const item = queue.items.find(entry => entry.simId === simId);
    if (!item) return;

    item.status = 'completed';
    item.completedAt = new Date().toISOString();
    item.message = 'SIM comment verified and SharePoint logging completed.';

    const allCompleted = queue.items.every(
      entry => entry.status === 'completed'
    );

    if (allCompleted) {
      queue.active = false;
      queue.completed = true;
      queue.currentSimId = '';

      GM_setValue(DAILY_KEY, {
        date: dateKey(),
        completed: true,
        reminderShown: true
      });
    }

    saveQueue(queue);
    updateBubble();
  }

  function stopQueue() {
    const queue = getQueue();

    if (!queue?.active) {
      queueStatus('There is no active queue.');
      return;
    }

    if (!confirm('Stop the current queue? Completed models will remain completed.')) {
      return;
    }

    queue.active = false;
    queue.stopped = true;
    queue.stoppedAt = new Date().toISOString();

    queue.items.forEach(item => {
      if (item.status === 'in_progress') {
        item.status = 'pending';
      }
    });

    saveQueue(queue);
    queueStatus('Queue stopped. Completed models have been retained.');
  }

  // ---------------------------------------------------------
  // READ SAVED MODELS FROM ANDURIL
  // ---------------------------------------------------------


function readSavedModels() {
  const rows = [
    ...document.querySelectorAll('tr[data-selection-item="item"]')
  ];

  const models = [];

  rows.forEach(row => {
    const cells = [...row.querySelectorAll('td')];

    const simIdCell = clean(cells[0]?.innerText);
    const associateLogin = clean(cells[3]?.innerText);
    const status = clean(cells[4]?.innerText);
    const modelName = clean(cells[15]?.innerText);

    // Extract the SIM ID even when the cell contains extra text
    // such as "D591389108 Transferred".
   const simIdMatch = simIdCell.match(/([A-Z]\d+)/i);
    const simId = simIdMatch ? simIdMatch[0] : '';

    if (!simId) return;

    const linkElement = cells[14]?.querySelector('a[href]');
    const simLinkText = clean(cells[14]?.innerText);

    const simLink = linkElement?.href ||
      (simLinkText.match(/https:\/\/issues\.amazon\.com\/issues\/[A-Za-z0-9_-]+/i) || [])[0] ||
      `https://issues.amazon.com/issues/${simId}`;

    models.push({
      simId,
      associateLogin,
      status,
      simLink,
      modelName: modelName || simId
    });
  });

  // Remove duplicate SIM IDs.
  return [...new Map(models.map(item => [item.simId, item])).values()];
}


  function clickSavedTab() {
    const tab =
      $('button[data-testid="SAVED"]') ||
      [...document.querySelectorAll('button')].find(button =>
        clean(button.innerText).toUpperCase() === 'SAVED'
      );

    if (tab && tab.getAttribute('aria-selected') !== 'true') {
      tab.click();
    }
  }


function openQueueItem(item) {
  if (!item) return false;

  const rows = [
    ...document.querySelectorAll('tr[data-selection-item="item"]')
  ];

  // Match the SIM ID at the beginning of the first cell,
  // even if Anduril adds "Transferred" after it.
  const row = rows.find(candidate => {
    const firstCell = clean(
      candidate.querySelectorAll('td')[0]?.innerText
    );

    const match = firstCell.match(/([A-Z]\d+)/i);
    return match && match[1].toUpperCase() === item.simId.toUpperCase();
  });

  if (!row) return false;

  const clickable =
    row.querySelector('td strong.hover-pointer') ||
    row.querySelector('td strong') ||
    row.querySelector('td a');

  if (!clickable) return false;

  const queue = getQueue();
  if (!queue?.active) return false;

  const storedItem = queue.items.find(
    entry => entry.simId === item.simId
  );

  if (!storedItem) return false;

  storedItem.status = 'in_progress';
  storedItem.message = 'Opening model...';

  queue.currentSimId = item.simId;
  queue.currentModelName = item.modelName;

  GM_setValue(QUEUE_KEY, queue);
  renderQueue();

  clickable.click();

  return true;
}


  async function loadSavedModels() {
    if (queueLoading) return;

    if (!isQueueHome()) {
      queueStatus('Open the Anduril task page to load SAVED models.');
      return;
    }

    queueLoading = true;
    queueStatus('Loading SAVED models...');
    const list = $('#simsync-queue-list');

    if (list) list.replaceChildren();

    clickSavedTab();

    // Allow the SAVED table to finish rendering.
    await new Promise(resolve => setTimeout(resolve, 1800));

    const models = readSavedModels().filter(model =>
      model.status.toUpperCase().includes('SAVED')
    );

    if (!models.length) {
      queueStatus(
        'No SAVED models were detected. Confirm the SAVED tab is selected and the table has loaded.'
      );
      queueLoading = false;
      return;
    }

    const target = $('#simsync-queue-list');
    if (!target) {
      queueLoading = false;
      return;
    }

    target.replaceChildren();

    models.forEach(model => {
      const label = element('label', { className: 'simsync-queue-choice' });
      const checkbox = element('input', { type: 'checkbox' });

      checkbox.dataset.model = JSON.stringify(model);

      const copy = element('span');
      copy.append(
        element('strong', {}, model.modelName),
        element('small', {}, `${model.simId} · ${model.associateLogin || 'Associate not shown'}`)
      );

      label.append(checkbox, copy);
      target.append(label);
    });

    queueStatus(
      `${models.length} SAVED model(s) loaded. Select the models you worked on today.`
    );

    queueLoading = false;
  }

  async function startQueue() {
    if (!isQueueHome()) {
      queueStatus('Open the Anduril task page before starting the queue.');
      return;
    }

    const selected = [
      ...document.querySelectorAll('#simsync-queue-list input[type="checkbox"]:checked')
    ];

    const items = selected.map(input => {
      try {
        return {
          ...JSON.parse(input.dataset.model),
          status: 'pending',
          message: 'Waiting',
          completedAt: null
        };
      } catch {
        return null;
      }
    }).filter(Boolean);

    if (!items.length) {
      alert('Please select at least one SAVED model.');
      return;
    }

    const existing = getQueue();

    if (existing?.active) {
      if (!confirm('A queue is already active. Replace it with this new selection?')) {
        return;
      }
    }

    // Register every selected SIM as Pending before opening the first model.
    queueStatus(`Registering ${items.length} selected model(s) in SharePoint...`);

    try {
      const registration = await registerQueueItemsToSharePoint(items);
      queueStatus(
        `${items.length} selected model(s) registered. ${registration.created} new Pending record(s) created. Starting queue...`
      );
    } catch (error) {
      queueStatus(
        `Queue not started because SharePoint registration failed: ${error.message}. Please retry Start selected. No SIM comments were posted.`
      );
      alert(`SIMSync could not register the selected models in SharePoint. The queue has not started.

${error.message}`);
      return;
    }

    const queue = {
      active: true,
      completed: false,
      stopped: false,
      startedAt: new Date().toISOString(),
      updatedAt: Date.now(),
      currentSimId: '',
      items
    };

    GM_setValue(QUEUE_KEY, queue);
    renderQueue();

    queueStatus(`${items.length} model(s) selected. Preparing the first model...`);

    setTimeout(() => {
      clickSavedTab();

      setTimeout(() => {
        const first = getNextQueueItem();

        if (!first || !openQueueItem(first)) {
          queueStatus(
            'The first selected model could not be opened. Refresh SAVED models and try again.'
          );
        }
      }, 1600);
    }, 250);
  }

  function resumeQueueFromHome() {
    if (!isQueueHome() || queueAdvancing) return;

    const queue = getQueue();
    if (!queue?.active) return;

    const nextItem = getNextQueueItem(queue);
    if (!nextItem) return;

    // Do not repeatedly click the model if it is already opening.
    if (
      queue.currentSimId === nextItem.simId &&
      nextItem.status === 'in_progress'
    ) {
      return;
    }

    queueAdvancing = true;
    clickSavedTab();

    setTimeout(() => {
      const opened = openQueueItem(nextItem);

      if (!opened) {
        queueStatus(
          `Could not find ${nextItem.modelName} in the SAVED table. Reload SAVED models and check whether it is still available.`
        );
      }

      queueAdvancing = false;
    }, 1600);
  }

  function advanceQueueFromTaskPage() {
    if (!isAnduril || isQueueHome() || queueAdvancing) return;

    const queue = getQueue();
    if (!queue?.active || !queue.currentSimId) return;

    const current = queue.items.find(item =>
      item.simId === queue.currentSimId
    );

    if (!current || current.status !== 'completed') return;

    const next = getNextQueueItem(queue);

    if (!next) return;

    queueAdvancing = true;

    // Return to the correct Anduril task page to load the next SAVED model.
    location.href = 'https://anduril.cors.amazon.dev/v5/task';
  }

  function renderQueue() {
    const list = $('#simsync-queue-progress');
    const summary = $('#simsync-queue-summary');

    if (!list || !summary) return;

    const queue = getQueue();
    list.replaceChildren();

    if (!queue?.items?.length) {
      summary.textContent = 'No queue started yet.';
      return;
    }

    const completed = queue.items.filter(
      item => item.status === 'completed'
    ).length;

    const total = queue.items.length;
    const remaining = total - completed;

    summary.textContent = queue.active
      ? `${completed} of ${total} completed · ${remaining} remaining`
      : queue.completed
        ? `All ${total} models completed`
        : queue.stopped
          ? `${completed} of ${total} completed · Queue stopped`
          : `${completed} of ${total} completed`;

    queue.items.forEach(item => {
      const row = element('div', { className: 'simsync-queue-progress-row' });

      const details = element('div', { className: 'simsync-queue-progress-copy' });
      details.append(
        element('strong', {}, item.modelName || item.simId),
        element('small', {}, `${item.simId} · ${item.message || item.status}`)
      );

      const badge = element(
        'span',
        { className: `simsync-queue-badge ${item.status || 'pending'}` },
        item.status === 'completed'
          ? 'Completed'
          : item.status === 'in_progress'
            ? 'In progress'
            : 'Pending'
      );

      row.append(details, badge);
      list.append(row);
    });
  }

  // ---------------------------------------------------------
  // SHAREPOINT REQUEST HELPER
  // ---------------------------------------------------------

  function spRequest(method, url, headers = {}, data = null) {
    return new Promise((resolve, reject) => {
      GM_xmlhttpRequest({
        method,
        url,
        headers: {
          Accept: 'application/json;odata=verbose',
          ...headers
        },
        data: data ? JSON.stringify(data) : null,
        withCredentials: true,

        onload: response => {
          if (response.status < 200 || response.status >= 300) {
            reject(new Error(`SharePoint returned HTTP ${response.status}.`));
            return;
          }

          try {
            resolve(response.responseText ? JSON.parse(response.responseText) : {});
          } catch {
            reject(new Error('SharePoint returned an unreadable response.'));
          }
        },

        onerror: () => reject(
          new Error('Could not connect to SharePoint. Check your Amazon sign-in and try again.')
        ),

        ontimeout: () => reject(
          new Error('SharePoint request timed out. Please retry.')
        )
      });
    });
  }

  // ---------------------------------------------------------
  // SHAREPOINT QUEUE REGISTRATION AND COMPLETION
  // One record per associate + IST date + SIM ID
  // ---------------------------------------------------------

  async function getSharePointAssociate() {
    const userData = await spRequest(
      'GET',
      `${SP_SITE}/_api/web/currentuser?$select=Title,LoginName,Email`
    );

    const currentUser = userData?.d;

    if (!currentUser?.Email) {
      throw new Error('Could not identify your signed-in Amazon email in SharePoint.');
    }

    const rosterData = await spRequest(
      'GET',
      `${SP_SITE}/_api/web/lists/getbytitle('${SP_ROSTER_LIST}')/items?$select=AssociateLogin,AssociateEmail,ManagerEmail,Active&$top=5000`
    );

    const roster = rosterData?.d?.results || [];

    const associate = roster.find(item =>
      clean(item.AssociateEmail).toLowerCase() ===
      clean(currentUser.Email).toLowerCase()
    );

    if (!associate) {
      throw new Error('Your email was not found in the SIMSync Associate Roster.');
    }

    if (!associate.AssociateLogin) {
      throw new Error('Your roster entry is missing AssociateLogin.');
    }

    return associate;
  }

  async function getSharePointWriteInfo() {
    const digestData = await spRequest(
      'POST',
      `${SP_SITE}/_api/contextinfo`
    );

    const digest = digestData?.d?.GetContextWebInformation?.FormDigestValue;

    if (!digest) {
      throw new Error('Could not obtain the SharePoint request verification token.');
    }

    const listData = await spRequest(
      'GET',
      `${SP_SITE}/_api/web/lists/getbytitle('${SP_SUBMISSION_LIST}')?$select=ListItemEntityTypeFullName`
    );

    const entityType = listData?.d?.ListItemEntityTypeFullName;

    if (!entityType) {
      throw new Error('Could not identify the SharePoint list format.');
    }

    return { digest, entityType };
  }

  function isSameSharePointDay(record, todayIST) {
    return !!record.SubmissionDate &&
      istDateKey(new Date(record.SubmissionDate)) === todayIST;
  }

  function findSharePointSimRecord(records, associateLogin, todayIST, simId) {
    return records.find(record =>
      clean(record.AssociateLogin).toLowerCase() === clean(associateLogin).toLowerCase() &&
      isSameSharePointDay(record, todayIST) &&
      clean(record.SIMID).toUpperCase() === clean(simId).toUpperCase()
    );
  }

  async function registerQueueItemsToSharePoint(items) {
    if (!Array.isArray(items) || !items.length) {
      throw new Error('No selected queue models were provided.');
    }

    const now = new Date();
    const nowISO = now.toISOString();
    const todayIST = istDateKey(now);
    const associate = await getSharePointAssociate();

    const recordsData = await spRequest(
      'GET',
      `${SP_SITE}/_api/web/lists/getbytitle('${SP_SUBMISSION_LIST}')/items?$select=Id,Title,AssociateLogin,SubmissionDate,SIMID,SubmissionStatus&$top=5000`
    );

    const records = recordsData?.d?.results || [];
    const { digest, entityType } = await getSharePointWriteInfo();
    let createdCount = 0;

    for (const item of items) {
      const simId = clean(item.simId);

      if (!simId) {
        throw new Error('A selected model is missing its SIM ID.');
      }

      const existing = findSharePointSimRecord(
        records,
        associate.AssociateLogin,
        todayIST,
        simId
      );

      // Never reset an existing Pending or Submitted record.
      if (existing) continue;

      const recordKey = `${associate.AssociateLogin}|${todayIST}|${simId}`;

      const payload = {
        __metadata: { type: entityType },
        Title: recordKey,
        AssociateLogin: associate.AssociateLogin,
        AssociateEmail: associate.AssociateEmail,
        ManagerEmail: associate.ManagerEmail || '',
        SubmissionDate: nowISO,
        SubmissionTime: nowISO,
        SubmissionStatus: 'Pending',
        SIMID: simId,
        ModelName: clean(item.modelName) || simId,
        SIMLink: clean(item.simLink) || `https://issues.amazon.com/issues/${simId}`
      };

      await spRequest(
        'POST',
        `${SP_SITE}/_api/web/lists/getbytitle('${SP_SUBMISSION_LIST}')/items`,
        {
          'Content-Type': 'application/json;odata=verbose',
          'X-RequestDigest': digest
        },
        payload
      );

      records.push({
        AssociateLogin: associate.AssociateLogin,
        SubmissionDate: nowISO,
        SIMID: simId,
        SubmissionStatus: 'Pending'
      });

      createdCount++;
    }

    return {
      success: true,
      created: createdCount,
      total: items.length
    };
  }

  async function logVerifiedSimToSharePoint(pending) {
    if (!pending) {
      return { success: true, skipped: true };
    }

    const isQueueItem = !!pending.queueSimId;

    // Standalone Model Submission comments are not part of the queue tracker.
    if (pending.mode !== 'daily' && !isQueueItem) {
      return { success: true, skipped: true };
    }

    const now = new Date();
    const nowISO = now.toISOString();
    const todayIST = istDateKey(now);
    const simId = clean(pending.queueSimId) || getSimId(pending.url);
    const modelName = clean(pending.queueModelName) || clean(pending.modelName) || simId;
    const simLink = clean(pending.queueSimLink) || clean(pending.simLink) || clean(pending.url) ||
      `https://issues.amazon.com/issues/${simId}`;

    if (!simId) {
      throw new Error('Could not identify the SIM ID from the SIM link.');
    }

    const associate = await getSharePointAssociate();

    const recordsData = await spRequest(
      'GET',
      `${SP_SITE}/_api/web/lists/getbytitle('${SP_SUBMISSION_LIST}')/items?$select=Id,Title,AssociateLogin,SubmissionDate,SIMID,SubmissionStatus&$top=5000`
    );

    const records = recordsData?.d?.results || [];
    const existing = findSharePointSimRecord(
      records,
      associate.AssociateLogin,
      todayIST,
      simId
    );

    if (existing) {
      const currentStatus = clean(
        existing.SubmissionStatus?.Value ?? existing.SubmissionStatus
      ).toLowerCase();

      const { digest, entityType } = await getSharePointWriteInfo();

      if (currentStatus === 'submitted') {
        // Backfill model details on existing Submitted records as well.
        const metadataPayload = {
          __metadata: { type: entityType },
          ModelName: modelName,
          SIMLink: simLink
        };

        await spRequest(
          'POST',
          `${SP_SITE}/_api/web/lists/getbytitle('${SP_SUBMISSION_LIST}')/items(${existing.Id})`,
          {
            'Content-Type': 'application/json;odata=verbose',
            'X-RequestDigest': digest,
            'X-HTTP-Method': 'MERGE',
            'IF-MATCH': '*'
          },
          metadataPayload
        );

        return {
          success: true,
          duplicate: true,
          message: 'This SIM was already Submitted; model details were refreshed in SharePoint.'
        };
      }

      const updatePayload = {
        __metadata: { type: entityType },
        SubmissionStatus: 'Submitted',
        SubmissionTime: nowISO,
        ModelName: modelName,
        SIMLink: simLink
      };

      await spRequest(
        'POST',
        `${SP_SITE}/_api/web/lists/getbytitle('${SP_SUBMISSION_LIST}')/items(${existing.Id})`,
        {
          'Content-Type': 'application/json;odata=verbose',
          'X-RequestDigest': digest,
          'X-HTTP-Method': 'MERGE',
          'IF-MATCH': '*'
        },
        updatePayload
      );

      return {
        success: true,
        duplicate: false,
        message: 'SharePoint record updated to Submitted.'
      };
    }

    // A queue item must already have a Pending record from Start Queue.
    if (isQueueItem) {
      throw new Error(
        `No Pending SharePoint record was found for ${simId} today. Please contact your SIMSync owner before retrying.`
      );
    }

    // Preserve the existing standalone Daily Update logging behaviour.
    const { digest, entityType } = await getSharePointWriteInfo();
    const recordKey = `${associate.AssociateLogin}|${todayIST}|${simId}`;

    const payload = {
      __metadata: { type: entityType },
      Title: recordKey,
      AssociateLogin: associate.AssociateLogin,
      AssociateEmail: associate.AssociateEmail,
      ManagerEmail: associate.ManagerEmail || '',
      SubmissionDate: nowISO,
      SubmissionTime: nowISO,
      SubmissionStatus: 'Submitted',
      SIMID: simId,
      ModelName: modelName,
      SIMLink: simLink
    };

    await spRequest(
      'POST',
      `${SP_SITE}/_api/web/lists/getbytitle('${SP_SUBMISSION_LIST}')/items`,
      {
        'Content-Type': 'application/json;odata=verbose',
        'X-RequestDigest': digest
      },
      payload
    );

    return {
      success: true,
      duplicate: false,
      message: 'Daily update logged in SharePoint.'
    };
  }

  // ---------------------------------------------------------
  // VERIFY COMMENT IN SIM ACTIVITY
  // ---------------------------------------------------------

  function normalizeCommentText(value) {
    return clean(value).replace(/\s+/g, ' ');
  }

  function getSimActivityText() {
    const clone = document.body.cloneNode(true);

    clone.querySelectorAll(
      'textarea,input,[contenteditable="true"]'
    ).forEach(node => node.remove());

    return normalizeCommentText(clone.innerText || clone.textContent || '');
  }

  function waitForCommentInActivity(commentText, timeoutMs = 60000) {
    return new Promise(resolve => {
      const expected = normalizeCommentText(commentText);

      if (!expected) {
        resolve(false);
        return;
      }

      const started = Date.now();

      const check = () => {
        if (getSimActivityText().includes(expected)) {
          resolve(true);
          return true;
        }

        if (Date.now() - started >= timeoutMs) {
          resolve(false);
          return true;
        }

        return false;
      };

      if (check()) return;

      const timer = setInterval(() => {
        if (check()) clearInterval(timer);
      }, 750);
    });
  }

  // ---------------------------------------------------------
  // FINALIZE VERIFIED COMMENT
  // ---------------------------------------------------------

  async function finalizeVerifiedComment(pending, statusCallback) {
    try {
      let result = { success: true, skipped: true };

      if (pending.mode === 'daily' || pending.queueSimId) {
        statusCallback(
          pending.mode === 'daily'
            ? 'Comment verified in SIM activity. Updating your SharePoint record...'
            : 'Model Submission verified in SIM activity. Updating your SharePoint record...'
        );

        result = await logVerifiedSimToSharePoint(pending);
      }

      if (pending.queueSimId) {
        completeQueueItem(pending.queueSimId);
      } else if (pending.mode === 'daily') {
        GM_setValue(DAILY_KEY, {
          date: dateKey(),
          completed: true,
          reminderShown: true
        });
      }

      GM_deleteValue(KEY);

      if (bubble) updateBubble();

      const queue = getQueue();
      const remaining = queue?.active
        ? queue.items.filter(item => item.status !== 'completed').length
        : 0;

      const completionText = pending.mode === 'submission'
        ? 'Model Submission verified successfully.'
        : 'Daily SIM Update verified successfully.';

      statusCallback(
        result.duplicate
          ? `SIM comment verified. This SIM was already marked Submitted in SharePoint.${remaining ? ` ${remaining} model(s) remain in the queue.` : ''}`
          : `${completionText}${result.skipped ? '' : ' SharePoint marked it Submitted.'}${remaining ? ` ${remaining} model(s) remain in the queue.` : pending.queueSimId ? ' All selected models are complete!' : ''}`
      );

      return true;
    } catch (error) {
      pending.confirmed = true;
      pending.confirmedAt = pending.confirmedAt || new Date().toISOString();

      GM_setValue(KEY, pending);

      statusCallback(
        `Your SIM comment is confirmed, but SharePoint logging failed: ${error.message} Click the verification button again to retry logging. Do not repost the comment.`
      );

      return false;
    }
  }

  // ---------------------------------------------------------
  // COMMENT SUBMISSION HANDLER
  // ---------------------------------------------------------

  async function handlePendingComment(statusCallback, postButton) {
    const pending = GM_getValue(KEY, null);

    if (!pending?.text) {
      statusCallback('No pending SIMSync comment was found.');
      return;
    }

    if (pending.confirmed) {
      if (postButton) postButton.disabled = true;
      await finalizeVerifiedComment(pending, statusCallback);
      if (postButton) postButton.disabled = false;
      return;
    }

    if (pending.postTriggered) {
      statusCallback(
        'Checking SIM activity for your previously submitted comment. Please wait...'
      );

      if (postButton) postButton.disabled = true;

      const found = await waitForCommentInActivity(
        pending.submittedText || pending.text
      );

      if (found) {
        pending.confirmed = true;
        pending.confirmedAt = new Date().toISOString();
        GM_setValue(KEY, pending);
        await finalizeVerifiedComment(pending, statusCallback);
      } else {
        statusCallback(
          'The comment was not detected in SIM activity yet. Check the SIM manually, then retry verification. SIMSync will not submit it a second time.'
        );
      }

      if (postButton) postButton.disabled = false;
      return;
    }

    const editor = findEditor();

    if (!editor) {
      statusCallback('Comment editor not found. Open the comment box or click Edit, then retry.');
      return;
    }

    const text = editor.isContentEditable ? editor.textContent : editor.value;

    if (!clean(text)) {
      statusCallback('The comment editor is empty.');
      return;
    }

    // Keep the manual confirmation before every new comment submission.
    if (!confirm('Are you sure you want to submit this comment to the SIM issue?')) {
      return;
    }

    const scope = editor.closest('form') || document;
    const buttons = [
      ...scope.querySelectorAll('button,input[type="submit"],input[type="button"]')
    ];

    const submit = buttons.find(button =>
      clean(button.innerText || button.value).toLowerCase() === 'comment'
    );

    if (!submit) {
      statusCallback(
        'Could not identify the Comment button. Your text remains in the editor; submit it manually.'
      );
      return;
    }

    pending.submittedText = clean(text);
    pending.postTriggered = true;
    pending.postTriggeredAt = new Date().toISOString();

    GM_setValue(KEY, pending);

    if (postButton) postButton.disabled = true;

    statusCallback(
      'Comment submission triggered. Waiting for it to appear in SIM activity...'
    );

    submit.click();

    const found = await waitForCommentInActivity(pending.submittedText);

    if (!found) {
      statusCallback(
        'The comment has not appeared in SIM activity yet. Check the SIM manually. Retry verification when ready; SIMSync will not submit it again.'
      );

      if (postButton) postButton.disabled = false;
      return;
    }

    pending.confirmed = true;
    pending.confirmedAt = new Date().toISOString();

    GM_setValue(KEY, pending);
    await finalizeVerifiedComment(pending, statusCallback);

    if (postButton) postButton.disabled = false;
  }

  // ---------------------------------------------------------
  // READ TASK DETAILS FROM ANDURIL
  // ---------------------------------------------------------

  function readTaskFromUrl() {
    try {
      const path = new URL(location.href).pathname;
      const marker = '/v5/';
      const index = path.indexOf(marker);

      if (index === -1) return {};

      let encoded = path.substring(index + marker.length);

      if (!encoded || encoded === 'task' || encoded === 'workstream') {
        return {};
      }

      encoded = decodeURIComponent(encoded);

      if (!encoded.startsWith('{')) return {};

      const parsed = JSON.parse(encoded);
      return parsed && typeof parsed === 'object' ? parsed : {};
    } catch {
      return {};
    }
  }

  function findByLabel(label) {
    const normalize = value =>
      clean(value).replace(/:$/, '').toLowerCase();

    const wanted = normalize(label);

    for (const lab of document.querySelectorAll('label')) {
      if (normalize(lab.textContent) !== wanted) continue;

      if (lab.htmlFor) {
        const target = document.getElementById(lab.htmlFor);
        if (target) return target;
      }

      const parent = lab.parentElement;
      const direct = parent?.querySelector(
        'input:not([type="hidden"]),textarea,a'
      );

      if (direct) return direct;

      let next = lab.nextElementSibling;

      for (let i = 0; next && i < 4; i++, next = next.nextElementSibling) {
        const found = next.matches?.('input,textarea,a')
          ? next
          : next.querySelector?.('input,textarea,a');

        if (found) return found;
      }
    }

    for (const input of document.querySelectorAll(
      'input:not([type="hidden"]),textarea'
    )) {
      const parentText = normalize(input.parentElement?.parentElement?.textContent);
      if (parentText.startsWith(wanted)) return input;
    }

    for (const node of document.querySelectorAll('div,span,p,dt,th')) {
      if (normalize(node.textContent) !== wanted) continue;

      const candidate = node.parentElement?.querySelector(
        'input:not([type="hidden"]),textarea,a'
      );

      if (candidate) return candidate;

      if (node.nextElementSibling) return node.nextElementSibling;
    }

    return null;
  }

  function valueFromElement(el) {
    if (!el) return '';
    if ('value' in el && clean(el.value)) return clean(el.value);
    if (el.href) return clean(el.href);

    const link = el.querySelector?.('a[href]');
    if (link?.href) return clean(link.href);

    return clean(el.textContent);
  }

  function readVisibleTask() {
    const result = {};

    const fields = {
      model_name: ['Model Name', 'Rule Name'],
      sim_link: ['Sim Link', 'SIM Link'],
      artemis_sop_link: ['Artemis SOP Link', 'SOP Link'],
      artemis_cpc_class_link: ['Artemis CPC Class Link', 'CPC Class Link', 'Class Link'],
      model_status: ['Model Status', 'Model Stage'],
      model_type: ['Model Type'],
      inflow_type: ['Inflow Type', 'Purpose'],
      number_of_labels: ['Number of Labels', 'Number of ASINs'],
      noisy_label_count: ['Noisy Label Count'],
      number_of_noise_iterations: ['Number of Noise Iterations'],
      artemis_accuracy: ['Artemis Accuracy', 'Accuracy'],
      keyword_class_coverage: ['Keyword Class Coverage'],
      keyword_class_accuracy: ['Keyword Class Accuracy'],
      cp_central_sample_size: ['CP Central Sample Size'],
      artemis_coverage: ['Artemis Coverage']
    };

    for (const [key, labels] of Object.entries(fields)) {
      for (const label of labels) {
        const found = findByLabel(label);
        const value = valueFromElement(found);

        if (value) {
          result[key] = value;
          break;
        }
      }
    }

    return result;
  }

  function readTaskFromText() {
    const text = document.body?.innerText || '';
    const result = {};

    const model = text.match(
      /Model\s*Name\s*:?\s*([A-Za-z0-9][A-Za-z0-9_.&-]*)/i
    );

    const sim = text.match(
      /https:\/\/issues\.amazon\.com\/issues\/[A-Za-z0-9_-]+/i
    );

    if (model) result.model_name = model[1];
    if (sim) result.sim_link = sim[0];

    return result;
  }

  function getTaskDetails() {
    const urlData = readTaskFromUrl();
    const visibleData = readVisibleTask();
    const textData = readTaskFromText();

    const combined = {
      ...textData,
      ...visibleData,
      ...urlData
    };

    const modelName =
      clean(urlData.model_name) ||
      clean(visibleData.model_name) ||
      clean(textData.model_name);

    const simLink =
      clean(urlData.sim_link) ||
      clean(visibleData.sim_link) ||
      clean(textData.sim_link);

    const sopLink =
      clean(urlData.artemis_sop_link) ||
      clean(visibleData.artemis_sop_link);

    const classLink =
      clean(urlData.artemis_cpc_class_link) ||
      clean(visibleData.artemis_cpc_class_link);

    const threadMatch = sopLink.match(/[?&]threadId=([^&]+)/i);

    combined.model_name = modelName;
    combined.sim_link = simLink;
    combined.artemis_sop_link = sopLink;
    combined.artemis_cpc_class_link = classLink;
    combined.thread_id = threadMatch
      ? decodeURIComponent(threadMatch[1])
      : '';

    combined.case_id =
      clean(urlData.case_id) ||
      clean(urlData.anduril_work_item) ||
      clean(visibleData.case_id);

    return combined;
  }

  // ---------------------------------------------------------
  // AUTOMATIC FIELD MAPPING
  // ---------------------------------------------------------

  function refreshTask() {
    currentTask = isAnduril ? getTaskDetails() : {};

    const model = $('#simsync-model');
    const rule = $('#simsync-rule');
    const sim = $('#simsync-sim');

    if (model) model.value = currentTask.model_name || '';
    if (rule) rule.value = currentTask.model_name || '';
    if (sim) sim.value = currentTask.sim_link || '';

    const sop = $('#simsync-sop');
    const cls = $('#simsync-class');
    const thread = $('#simsync-thread');

    if (sop) sop.value = currentTask.artemis_sop_link || '';
    if (cls) cls.value = currentTask.artemis_cpc_class_link || '';
    if (thread) thread.value = currentTask.thread_id || '';

    const sourceFields = [
      ['simsync-coverage', currentTask.artemis_coverage],
      ['simsync-total-asins', currentTask.cp_central_sample_size],
      ['simsync-previous-coverage', currentTask.keyword_class_coverage],
      ['simsync-previous-accuracy', currentTask.keyword_class_accuracy],
      ['simsync-artemis-coverage', currentTask.artemis_coverage]
    ];

    sourceFields.forEach(([id, value]) => {
      const field = $('#' + id);
      if (field && clean(value)) field.value = clean(value);
    });

    updateTaskStatus();
  }

  function updateTaskStatus() {
    const status = $('#simsync-task-status');
    if (!status) return;

    const mode = $('#simsync-mode')?.value || 'daily';

    const requiredFields = [
      ['Rule Name', currentTask.model_name],
      ['SIM Link', currentTask.sim_link]
    ];

    if (mode === 'submission') {
      requiredFields.push(
        ['Artemis SOP Link', currentTask.artemis_sop_link],
        ['CPC Class Link', currentTask.artemis_cpc_class_link],
        ['Thread ID', currentTask.thread_id]
      );
    }

    const missing = requiredFields.filter(([, value]) => !clean(value));
    status.replaceChildren();

    if (!missing.length) {
      status.style.display = 'none';
      return;
    }

    status.style.display = 'block';
    status.append(element('div', {}, 'Missing task details:'));

    missing.forEach(([label]) => {
      status.append(element('div', {}, `• ${label}`));
    });
  }

  // ---------------------------------------------------------
  // COMMENT TEMPLATES
  // ---------------------------------------------------------

  function dailyComment(d) {
    return [
      `Date: ${d.date}`,
      `• Model Name: ${d.model}`,
      `• Model Stage: ${d.stage}`,
      `• No of ASINs Labelled: ${d.asins}`,
      `• Noisy Label Count: ${d.noisy}`,
      `• Noise Iterations: ${d.iterations}`,
      `• Steps performed in the day: ${d.steps}`,
      `• Callouts taken: ${d.callouts}`,
      `• Challenges/Blockers: ${d.blockers}`
    ].join('\n');
  }

  function submissionComment(d) {
    return [
      'SUBMISSION:',
      '',
      `Date: ${d.date}`,
      `Rule_name : ${d.rule}`,
      `Status: ${d.status}`,
      `Accuracy: ${d.accuracy}`,
      '',
      'SOP Data',
      '---------',
      `• Intent Used: ${d.intent}`,
      `• Purpose: ${d.purpose}`,
      `• Class Link: ${d.classLink}`,
      `• SOP Link: ${d.sopLink}`,
      `•threadId=${d.thread}`,
      `• Number of ASINs labelled on Artemis: ${d.asins}`,
      `• Total Number of Noisy labels fixed: ${d.noisy}`,
      `• Number of iterations taken: ${d.iterations}`,
      `• % of example Asin's passing in class: ${d.examplePassing}`,
      '',
      'Coverage details',
      `• Coverage: ${d.coverage}`,
      `• Scrub ID: ${d.scrubId}`,
      '',
      'Audit data',
      `• Total number of ASINs: ${d.totalAsins}`,
      `• True Positive: ${d.truePositive}`,
      `• UTC: ${d.utc}`,
      `• Invalid: ${d.invalid}`,
      `• False Positive: ${d.falsePositive}`,
      '',
      'Coverage Analysis Data',
      `• Previous Rule Coverage: ${d.previousCoverage}`,
      `• Previous Rule Accuracy: ${d.previousAccuracy}`,
      `• Artemis Rule Coverage: ${d.artemisCoverage}`,
      `• Artemis Rule Accuracy: ${d.artemisAccuracy}`
    ].join('\n');
  }

  // ---------------------------------------------------------
  // STYLES
  // ---------------------------------------------------------

  function addStyles() {
    if ($('#simsync-styles')) return;

    const style = element('style', { id: 'simsync-styles' });

    style.textContent = `
      #${ID}-bubble {
        position:fixed;right:22px;bottom:22px;z-index:2147483647;
        width:50px;height:50px;border:2px solid white;border-radius:50%;
        background:linear-gradient(145deg,#263b55,#101d30);color:#ff9900;
        cursor:grab;box-shadow:0 7px 22px #07142655;
        display:flex;align-items:center;justify-content:center;touch-action:none;
      }
      #${ID}-bubble svg{width:31px;height:31px;pointer-events:none}
      #simsync-dot {
        position:absolute;top:0;right:0;width:15px;height:15px;border-radius:50%;
        background:#ef3038;border:2px solid white;z-index:10;
      }
      #${ID}-panel {
        position:fixed;left:22px;top:22px;z-index:2147483646;
        width:410px;max-width:calc(100vw - 20px);max-height:82vh;
        overflow:auto;padding:16px;background:white;color:#172b45;
        border:1px solid #d6deea;border-radius:18px;
        box-shadow:0 14px 42px #07142638;font:13px Arial,sans-serif;
      }
      #${ID}-panel *{box-sizing:border-box}
      #${ID}-header {
  display:flex;justify-content:space-between;align-items:center;
  min-height:46px;margin:-16px -16px 12px;padding:8px 12px;
  background:#FF9900;color:#232F3E;
  border-radius:17px 17px 0 0;cursor:grab;user-select:none;
}
      #${ID}-header h3{
  margin:0;
  font-size:19px;
  font-weight:700;
  color:#232F3E;
}
      #${ID}-header .brand-divider{display:inline-block;width:3px;height:18px;background:#ff9900;margin:0 8px;vertical-align:middle}
     #${ID}-header .header-controls {
  display:flex;
  align-items:center;
  gap:5px;
}
#${ID}-header button {
  display:inline-flex;
  align-items:center;
  justify-content:center;
  width:27px;
  height:27px;
  margin:0;
  padding:0;
  border:1px solid #ffffff40;
  border-radius:6px;
  background:#ffffff15;
  color:#000000;
  font-size:17px;
  font-weight:normal;
  line-height:1;
  cursor:pointer;
}
      #${ID}-panel label{display:block;margin:9px 0 4px;font-weight:bold}
      #${ID}-panel input,#${ID}-panel textarea,#${ID}-panel select {
        width:100%;padding:9px;border:1px solid #cbd5e1;border-radius:7px;
        font:13px Arial,sans-serif;background:white;color:#172b45;
      }
      #${ID}-panel textarea{min-height:52px;resize:vertical}
      #${ID}-panel button {
        margin:8px 5px 0 0;padding:9px 11px;border:0;border-radius:7px;
        background:#ff9900;color:#17202a;font-weight:bold;cursor:pointer;
      }
      #${ID}-panel button.secondary{background:#edf1f6;color:#24364d}
      #${ID}-panel button.dark{background:#172b45;color:white}
      #simsync-reminder {
        display:flex;gap:12px;margin:0 0 14px;padding:13px;
        border:1px solid #ffd09a;border-left:4px solid #ff9900;border-radius:10px;
        background:#fff8ef;color:#172b45;
      }
      #simsync-reminder strong{display:block;margin-bottom:5px;color:#a84b00}
      #simsync-reminder span{display:block;font-size:12px;line-height:1.5;color:#526174}
      #${ID}-quick-actions{display:grid;gap:9px;margin:0 0 12px}
      #${ID}-panel button.action-button {
        display:flex;align-items:center;gap:12px;width:100%;margin:0;padding:13px;
        text-align:left;background:white;color:#172b45;border:1.5px solid #cbd5e1;
        border-radius:11px;font-size:14px;
      }
      #${ID}-panel button.action-button.active{border-color:#f8991d;background:#fff7eb}
      #${ID}-panel button.action-button .action-icon{font-size:21px;width:28px}
      #${ID}-panel button.action-button .action-copy{flex:1}
      #${ID}-panel button.action-button small{display:block;margin-top:3px;color:#64748b;font-weight:normal;font-size:11px}
      #simsync-task-status{margin:8px 0;padding:8px;border-radius:7px;background:#fff1f2;border:1px solid #fecaca;color:#b91c1c}
      #simsync-task-status:empty{display:none}
      #simsync-status{margin:9px 0;padding:8px;border-radius:7px;background:#f1f5f9;color:#394653;white-space:pre-wrap;line-height:1.45}
      #${ID}-panel .section{margin-top:12px;padding-top:9px;border-top:1px solid #e2e8f0;font-weight:bold;color:#243b59}
      #simsync-preview{min-height:220px;font-family:monospace}
      #simsync-queue-box{margin:12px 0;padding:12px;border:1px solid #d6deea;border-radius:11px;background:#f8fafc}
      #simsync-queue-box h4{margin:0 0 5px;font-size:14px;color:#172b45}
      #simsync-queue-box p{margin:0 0 8px;color:#64748b;font-size:12px;line-height:1.45}
      #simsync-queue-status{margin:8px 0;padding:8px;background:#edf1f6;border-radius:7px;line-height:1.45}
      #simsync-queue-list{max-height:190px;overflow:auto}
      .simsync-queue-choice{display:flex!important;align-items:center;gap:9px;padding:8px;margin:0!important;border-bottom:1px solid #e2e8f0;cursor:pointer;font-weight:normal!important}
      .simsync-queue-choice input{width:auto!important;margin:0}
      .simsync-queue-choice span{min-width:0;flex:1}
      .simsync-queue-choice strong{display:block;overflow-wrap:anywhere}
      .simsync-queue-choice small{display:block;margin-top:3px;color:#64748b;font-weight:normal}
      #simsync-queue-summary{margin:10px 0 5px;font-weight:bold;color:#243b59}
      .simsync-queue-progress-row{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:8px 0;border-top:1px solid #e2e8f0}
      .simsync-queue-progress-copy{min-width:0;flex:1}
      .simsync-queue-progress-copy strong{display:block;overflow-wrap:anywhere}
      .simsync-queue-progress-copy small{display:block;margin-top:3px;color:#64748b;line-height:1.4}
      .simsync-queue-badge{white-space:nowrap;padding:4px 7px;border-radius:20px;background:#e2e8f0;font-size:10px;font-weight:bold}
      .simsync-queue-badge.completed{background:#dcfce7;color:#166534}
      .simsync-queue-badge.in_progress{background:#ffedd5;color:#9a3412}
      #simsync-toast {
        position:fixed;right:22px;bottom:98px;z-index:2147483647;width:290px;
        padding:12px;border-radius:10px;background:#172b45;color:white;
        box-shadow:0 4px 18px #0004;font:13px Arial,sans-serif;line-height:1.5;
      }
      #simsync-review{box-sizing:border-box}
      #simsync-review-header {
        display:flex;align-items:center;justify-content:space-between;gap:10px;
        margin:-13px -13px 10px;padding:11px 13px;
        background:#FF9900;color:#232F3E;
        border-radius:9px 9px 0 0;cursor:grab;user-select:none;
      }
      #simsync-review-header h3{margin:0;font-size:15px}
      #simsync-review-controls{display:flex;gap:5px}
      #simsync-review-controls button {
        width:27px;height:27px;margin:0;padding:0;border:1px solid #ffffff40;
        border-radius:6px;background:#ffffff15;color:#000000;font-size:17px;cursor:pointer;
      }
      #simsync-review-bubble {
        position:fixed;right:22px;bottom:22px;z-index:2147483647;
        width:48px;height:48px;border:2px solid white;border-radius:50%;
        background:linear-gradient(145deg,#263b55,#101d30);color:#ff9900;
        font-size:21px;font-weight:bold;cursor:pointer;
        display:flex;align-items:center;justify-content:center;
      }
#${ID}-panel #${ID}-header .header-controls button {
  display:inline-flex !important;
  align-items:center !important;
  justify-content:center !important;
  width:27px !important;
  height:27px !important;
  margin:0 !important;
  padding:0 !important;
  border:1px solid #ffffff40 !important;
  border-radius:6px !important;
  background:#ffffff15 !important;
  color:#000000 !important;
  font-size:17px !important;
  font-weight:normal !important;
  line-height:1 !important;
  cursor:pointer !important;
}
    `;

    document.head.append(style);
  }

  // ---------------------------------------------------------
  // PANEL POSITIONING AND DRAGGING
  // ---------------------------------------------------------

  function positionPanelAboveBubble() {
    if (!bubble || !panel || !bubble.isConnected || !panel.isConnected) return;
    if (panel.style.display === 'none') return;

    const rect = bubble.getBoundingClientRect();
    const width = panel.offsetWidth;
    const height = panel.offsetHeight;
    const padding = 10;

    let left = rect.left + rect.width / 2 - width / 2;
    left = Math.max(padding, Math.min(window.innerWidth - width - padding, left));

    let top = rect.top - height - 12;
    top = Math.max(padding, top);

    // If there is insufficient room above, position the panel below the bubble.
    if (rect.top - height - 12 < padding) {
      top = Math.min(
        window.innerHeight - height - padding,
        rect.bottom + 12
      );
    }

    panel.style.left = `${left}px`;
    panel.style.top = `${top}px`;
    panel.style.right = 'auto';
    panel.style.bottom = 'auto';
  }

  function makeDraggable(el, handle = el, onMove = null) {
    let active = false;
    let moved = false;
    let startX = 0;
    let startY = 0;
    let left = 0;
    let top = 0;

    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0) return;
      if (event.target.closest('button') && event.target !== handle) return;

      active = true;
      moved = false;
      startX = event.clientX;
      startY = event.clientY;

      const rect = el.getBoundingClientRect();
      left = rect.left;
      top = rect.top;

      el.style.left = `${left}px`;
      el.style.top = `${top}px`;
      el.style.right = 'auto';
      el.style.bottom = 'auto';

      handle.setPointerCapture(event.pointerId);
    });

    handle.addEventListener('pointermove', event => {
      if (!active) return;

      const dx = event.clientX - startX;
      const dy = event.clientY - startY;

      if (Math.abs(dx) > 4 || Math.abs(dy) > 4) moved = true;

      el.style.left = `${Math.max(0, Math.min(window.innerWidth - el.offsetWidth, left + dx))}px`;
      el.style.top = `${Math.max(0, Math.min(window.innerHeight - el.offsetHeight, top + dy))}px`;

      if (typeof onMove === 'function') onMove();
    });

    handle.addEventListener('pointerup', () => {
      if (!active) return;
      active = false;
      if (moved) el.dataset.simsyncDragged = 'true';
    });

    handle.addEventListener('pointercancel', () => {
      active = false;
    });
  }

  // ---------------------------------------------------------
  // FORM HELPERS
  // ---------------------------------------------------------

  function addField(container, label, value = '', type = 'text', id = '') {
    const wrap = element('div');
    const lab = element('label', {}, label);

    const input = type === 'textarea'
      ? element('textarea')
      : element('input', { type });

    if (id) input.id = id;
    input.value = clean(value);

    wrap.append(lab, input);
    container.append(wrap);

    return input;
  }

  function section(container, title) {
    container.append(element('div', { className: 'section' }, title));
  }

  function addButton(container, label, callback, cls = '') {
    const button = element('button', {
      type: 'button',
      className: cls
    }, label);

    button.addEventListener('click', callback);
    container.append(button);

    return button;
  }

  // ---------------------------------------------------------
  // DAILY UPDATE FORM
  // ---------------------------------------------------------

  function renderDaily(container) {
    container.innerHTML = '';
    const d = getTaskDetails();

    addField(container, 'Rule Name / Model Name', d.model_name, 'text', 'simsync-model');
    addField(container, 'SIM Link', d.sim_link, 'text', 'simsync-sim');

    const date = addField(container, 'Date', dateKey(), 'date');
    const stage = addField(container, 'Model Stage', d.model_status || '');
    const asins = addField(container, 'No. of ASINs Labelled', d.number_of_labels || '');
    const noisy = addField(container, 'Noisy Label Count', d.noisy_label_count || '');
    const iterations = addField(container, 'Noise Iterations', d.number_of_noise_iterations || '');

    const stepsWrap = element('div');
    const stepsLabel = element('label', {}, 'Steps performed in the day');
    const steps = element('select', { id: 'simsync-steps' });

    [
      { value: '', label: 'Select activity' },
      { value: 'SOP Creation', label: 'SOP Creation' },
      { value: 'Labeling', label: 'Labeling' },
      { value: 'Labeling and Noisy labels', label: 'Labeling and Noisy labels' },
      { value: 'AMS Audit', label: 'AMS Audit' }
    ].forEach(option => {
      steps.append(element('option', { value: option.value }, option.label));
    });

    stepsWrap.append(stepsLabel, steps);
    container.append(stepsWrap);

    const callouts = addField(container, 'Callouts taken', '', 'textarea');
    const blockers = addField(container, 'Challenges/Blockers', '', 'textarea');

    container.dataset.mode = 'daily';

    container._getData = () => ({
      date: formatDate(date.value),
      model: clean($('#simsync-model')?.value) || 'NA',
      sim: clean($('#simsync-sim')?.value),
      stage: stage.value.trim() || 'NA',
      asins: asins.value.trim() || 'NA',
      noisy: noisy.value.trim() || 'NA',
      iterations: iterations.value.trim() || 'NA',
      steps: steps.value.trim() || 'NA',
      callouts: callouts.value.trim() || 'NA',
      blockers: blockers.value.trim() || 'NA'
    });
  }

  // ---------------------------------------------------------
  // MODEL SUBMISSION FORM
  // ---------------------------------------------------------

  function renderSubmission(container) {
    container.innerHTML = '';
    const d = getTaskDetails();

    section(container, 'Submission Details');

    addField(container, 'Rule Name / Model Name', d.model_name, 'text', 'simsync-rule');
    addField(container, 'SIM Link', d.sim_link, 'text', 'simsync-sim');

    const date = addField(container, 'Date', dateKey(), 'date');
    const status = addField(container, 'Status', d.model_status || 'Completed');
    const accuracy = addField(
      container,
      'Accuracy',
      d.artemis_accuracy ? `${d.artemis_accuracy}%` : ''
    );

    section(container, 'SOP Data');

    const intent = addField(container, 'Intent Used', d.model_type || '');
    const purpose = addField(container, 'Purpose', d.inflow_type || '');

    addField(container, 'Artemis CPC Class Link', d.artemis_cpc_class_link, 'text', 'simsync-class');
    addField(container, 'Artemis SOP Link', d.artemis_sop_link, 'text', 'simsync-sop');
    addField(container, 'Thread ID', d.thread_id, 'text', 'simsync-thread');

    const asins = addField(container, 'Number of ASINs labelled on Artemis', d.number_of_labels || '');
    const noisy = addField(container, 'Total Number of Noisy labels fixed', d.noisy_label_count || '');
    const iterations = addField(container, 'Number of iterations taken', d.number_of_noise_iterations || '');
    const examplePassing = addField(container, "% of example Asin's passing in class", '');

    section(container, 'Coverage Details');

    const coverage = addField(container, 'Coverage', d.artemis_coverage || '', 'text', 'simsync-coverage');
    const scrubId = addField(container, 'Scrub ID', '');

    section(container, 'Audit Data');

    const totalAsins = addField(container, 'Total number of ASINs', d.cp_central_sample_size || '', 'number', 'simsync-total-asins');
    const truePositive = addField(container, 'True Positive', '', 'number', 'simsync-true-positive');
    const utc = addField(container, 'UTC', '');
    const invalid = addField(container, 'Invalid', '');
    const falsePositive = addField(container, 'False Positive', '', 'number', 'simsync-false-positive');

    section(container, 'Coverage Analysis Data');

    const previousCoverage = addField(container, 'Previous Rule Coverage', d.keyword_class_coverage || '', 'text', 'simsync-previous-coverage');
    const previousAccuracy = addField(container, 'Previous Rule Accuracy', d.keyword_class_accuracy || '', 'text', 'simsync-previous-accuracy');
    const artemisCoverage = addField(container, 'Artemis Rule Coverage', d.artemis_coverage || '', 'text', 'simsync-artemis-coverage');
    const artemisAccuracy = addField(
      container,
      'Artemis Rule Accuracy',
      d.artemis_accuracy ? `${d.artemis_accuracy}%` : ''
    );

    const recalculateAudit = changed => {
      const total = Number(totalAsins.value);

      if (!Number.isFinite(total) || total < 0 || totalAsins.value.trim() === '') return;

      if (changed === 'tp' && truePositive.value.trim() !== '') {
        const tp = Number(truePositive.value);
        falsePositive.value =
          Number.isFinite(tp) && tp >= 0 && tp <= total ? String(total - tp) : '';
      } else if (changed === 'fp' && falsePositive.value.trim() !== '') {
        const fp = Number(falsePositive.value);
        truePositive.value =
          Number.isFinite(fp) && fp >= 0 && fp <= total ? String(total - fp) : '';
      }
    };

    truePositive.addEventListener('input', () => recalculateAudit('tp'));
    falsePositive.addEventListener('input', () => recalculateAudit('fp'));

    totalAsins.addEventListener('input', () => {
      if (truePositive.value.trim() !== '') recalculateAudit('tp');
      else if (falsePositive.value.trim() !== '') recalculateAudit('fp');
    });

    container.dataset.mode = 'submission';

    container._getData = () => ({
      date: formatDate(date.value),
      rule: clean($('#simsync-rule')?.value) || 'NA',
      sim: clean($('#simsync-sim')?.value),
      status: status.value.trim() || 'Completed',
      accuracy: accuracy.value.trim() || 'NA',
      intent: intent.value.trim() || 'NA',
      purpose: purpose.value.trim() || 'NA',
      classLink: clean($('#simsync-class')?.value) || 'NA',
      sopLink: clean($('#simsync-sop')?.value) || 'NA',
      thread: clean($('#simsync-thread')?.value) || 'NA',
      asins: asins.value.trim() || 'NA',
      noisy: noisy.value.trim() || 'NA',
      iterations: iterations.value.trim() || 'NA',
      examplePassing: examplePassing.value.trim() || 'NA',
      coverage: coverage.value.trim() || 'NA',
      scrubId: scrubId.value.trim() || 'NA',
      totalAsins: totalAsins.value.trim() || 'NA',
      truePositive: truePositive.value.trim() || 'NA',
      utc: utc.value.trim() || 'NA',
      invalid: invalid.value.trim() || 'NA',
      falsePositive: falsePositive.value.trim() || 'NA',
      previousCoverage: previousCoverage.value.trim() || 'NA',
      previousAccuracy: previousAccuracy.value.trim() || 'NA',
      artemisCoverage: artemisCoverage.value.trim() || 'NA',
      artemisAccuracy: artemisAccuracy.value.trim() || 'NA'
    });
  }

  // ---------------------------------------------------------
  // FORM SWITCHING, PREVIEW AND COPY
  // ---------------------------------------------------------

  function renderMode() {
    const mode = $('#simsync-mode')?.value;
    const area = $('#simsync-form');

    if (!area) return;

    if (mode === 'submission') renderSubmission(area);
    else renderDaily(area);

    refreshTask();

    const preview = $('#simsync-preview');
    if (preview) preview.value = '';

    positionPanelAboveBubble();
  }

  function getComment() {
    const area = $('#simsync-form');
    if (!area?._getData) return '';

    const data = area._getData();

    return area.dataset.mode === 'submission'
      ? submissionComment(data)
      : dailyComment(data);
  }

  function previewComment() {
    const preview = $('#simsync-preview');
    if (!preview) return;

    preview.value = getComment();
    setStatus('Preview generated. Review the comment before opening the SIM.');
  }

  async function copyComment() {
    const preview = $('#simsync-preview');
    if (!preview) return;

    if (!preview.value) previewComment();

    try {
      await navigator.clipboard.writeText(preview.value);
      setStatus('Comment copied to clipboard.');
    } catch {
      preview.focus();
      preview.select();
      document.execCommand('copy');
      setStatus('Select and copy the preview if clipboard access is blocked.');
    }
  }

  // ---------------------------------------------------------
  // OPEN SIM
  // ---------------------------------------------------------

  function openSim() {
    const area = $('#simsync-form');
    const data = area?._getData?.();

    if (!data) return;

    const url = data.sim;

    if (!/^https:\/\/issues\.amazon\.com\/issues\/[A-Za-z0-9_-]+(?:[/?#].*)?$/.test(url || '')) {
      alert('SIM Link was not detected. Refresh task details or check the SIM Link field.');
      return;
    }

    const text = getComment();

    const queueItem = queueItemForCurrentTask();

    GM_setValue(KEY, {
      text,
      url,
      mode: area.dataset.mode,
      date: dateKey(),
      createdAt: Date.now(),
      postTriggered: false,
      confirmed: false,
      queueSimId: queueItem?.simId || '',
      queueModelName: queueItem?.modelName || currentTask.model_name || '',
      queueSimLink: queueItem?.simLink || currentTask.sim_link || url || ''
    });

    const tab = window.open(url, '_blank');

    setStatus(tab
      ? 'SIM opened. Switch to the SIM tab and review the comment.'
      : 'Popup blocked. Allow popups for Anduril and try again.');
  }

  // ---------------------------------------------------------
  // SIM COMMENT EDITOR
  // ---------------------------------------------------------

  function findEditor() {
    return (
      document.querySelector('textarea[placeholder="Compose a new comment..."]') ||
      document.querySelector('textarea#comment') ||
      document.querySelector('textarea[name="comment"]') ||
      document.querySelector('textarea[id*="comment" i]') ||
      document.querySelector('[contenteditable="true"][role="textbox"]')
    );
  }

  function setEditorValue(editor, value) {
    editor.focus();

    if (editor.isContentEditable) {
      editor.textContent = value;

      editor.dispatchEvent(new InputEvent('input', {
        bubbles: true,
        inputType: 'insertText',
        data: value
      }));

      return;
    }

    const setter = Object.getOwnPropertyDescriptor(
      HTMLTextAreaElement.prototype,
      'value'
    )?.set;

    if (setter && editor instanceof HTMLTextAreaElement) setter.call(editor, value);
    else editor.value = value;

    editor.dispatchEvent(new Event('input', { bubbles: true }));
    editor.dispatchEvent(new Event('change', { bubbles: true }));
  }

  function fillSimEditor() {
    const pending = GM_getValue(KEY, null);

    if (!pending?.text) {
      alert('No pending comment found. Prepare the comment from Anduril first.');
      return;
    }

    const editor = findEditor();

    if (!editor) {
      setStatus('SIM comment editor not found. Open the comment box or click Edit, then retry.');
      return;
    }

    if (pending.postTriggered || pending.confirmed) {
      setStatus('This comment has already been submitted or is awaiting verification. Use the verification button.');
      return;
    }

    setEditorValue(editor, pending.text);
    editor.scrollIntoView({ behavior: 'smooth', block: 'center' });

    setStatus('Comment filled. Review it in the SIM editor before posting.');

    const postButton = $('#simsync-post');
    if (postButton) postButton.disabled = false;
  }

  function postComment() {
    handlePendingComment(setStatus, $('#simsync-post'));
  }

  // ---------------------------------------------------------
  // SIM PAGE REVIEW WIDGET
  // ---------------------------------------------------------

  function createSimPageWidget() {
    const pending = GM_getValue(KEY, null);

    if (!pending?.text) return;

    if (location.href.split(/[?#]/)[0] !== pending.url.split(/[?#]/)[0]) return;
    if ($('#simsync-review') || reviewClosed) return;

    addStyles();

    const box = element('section', { id: 'simsync-review' });

    box.style.cssText = `
      position:fixed;right:20px;bottom:20px;z-index:2147483646;
      width:340px;max-width:calc(100vw - 24px);padding:13px;
      border-radius:10px;background:white;color:#17202a;
      border:1px solid #aab2bd;box-shadow:0 8px 25px #0004;
      font:13px Arial,sans-serif;
    `;

    const header = element('div', { id: 'simsync-review-header' });
    const heading = element('h3', {}, 'Review SIM Comment');
    const controls = element('div', { id: 'simsync-review-controls' });

    const minimize = element('button', {
      type: 'button',
      title: 'Minimize',
      'aria-label': 'Minimize Review SIM Comment'
    }, '—');

    minimize.onclick = event => {
      event.stopPropagation();
      box.style.display = 'none';
      if (reviewBubble) reviewBubble.style.display = 'flex';
    };

    const close = element('button', {
      type: 'button',
      title: 'Close',
      'aria-label': 'Close Review SIM Comment'
    }, '×');

    close.onclick = event => {
      event.stopPropagation();
      reviewClosed = true;
      box.remove();
      if (reviewBubble) {
        reviewBubble.remove();
        reviewBubble = null;
      }
    };

    controls.append(minimize, close);
    header.append(heading, controls);

    const preview = element('textarea');
    preview.readOnly = true;
    preview.value = pending.text;
    preview.style.cssText = 'width:100%;height:180px;margin:8px 0;padding:8px;box-sizing:border-box;';

    const status = element('div', {}, pending.confirmed
      ? 'Comment already verified. You can retry SharePoint logging.'
      : pending.postTriggered
        ? 'Previous submission was triggered. Click the button to check SIM activity.'
        : 'Fill the editor, review the text, then submit.'
    );

    status.style.cssText = 'margin:7px 0;white-space:pre-wrap;line-height:1.45;';

    const fill = element('button', {}, 'Fill SIM comment box');
    const post = element('button', {}, 'Post comment now');
    const cancel = element('button', {}, 'Cancel');

    fill.onclick = () => {
      const latest = GM_getValue(KEY, null);

      if (latest?.postTriggered || latest?.confirmed) {
        status.textContent = 'This comment has already been submitted or is awaiting verification.';
        return;
      }

      const editor = findEditor();

      if (!editor) {
        status.textContent = 'Comment editor not found. Open the comment box or click Edit, then retry.';
        return;
      }

      setEditorValue(editor, pending.text);
      post.disabled = false;
      status.textContent = 'Text filled. Review the editor, then click Post comment now.';
      editor.scrollIntoView({ behavior: 'smooth', block: 'center' });
    };

    post.textContent = pending.confirmed
      ? 'Retry SharePoint logging'
      : pending.postTriggered
        ? 'Verify comment / Retry logging'
        : 'Post comment now';

    post.onclick = async () => {
      post.disabled = true;

      await handlePendingComment(message => {
        status.textContent = message;

        const latest = GM_getValue(KEY, null);

        if (latest?.confirmed) post.textContent = 'Retry SharePoint logging';
        else if (latest?.postTriggered) post.textContent = 'Verify comment / Retry logging';
      }, post);

      const latest = GM_getValue(KEY, null);

      if (!latest) {
        post.disabled = true;
        post.textContent = 'Completed';
      } else {
        post.disabled = false;
      }
    };

    cancel.onclick = () => {
      const latest = GM_getValue(KEY, null);

      if (latest?.postTriggered || latest?.confirmed) {
        const proceed = confirm(
          'A comment submission has already been triggered. Closing this widget will discard pending verification and unfinished SharePoint logging. Are you sure?'
        );

        if (!proceed) return;
      }

      GM_deleteValue(KEY);
      reviewClosed = true;
      box.remove();

      if (reviewBubble) {
        reviewBubble.remove();
        reviewBubble = null;
      }
    };

    box.append(header, preview, status, fill, post, cancel);
    document.body.append(box);

    if (!reviewBubble || !reviewBubble.isConnected) {
      reviewBubble = element('button', {
        id: 'simsync-review-bubble',
        type: 'button',
        title: 'Reopen Review SIM Comment',
        'aria-label': 'Reopen Review SIM Comment'
      }, '✎');

      reviewBubble.style.display = 'none';

      reviewBubble.onclick = () => {
        if (!box.isConnected) return;
        box.style.display = 'block';
        reviewBubble.style.display = 'none';
      };

      document.body.append(reviewBubble);
    }
  }

  // ---------------------------------------------------------
  // DAILY REMINDER
  // ---------------------------------------------------------

  function dailyState() {
    let state = GM_getValue(DAILY_KEY, null);

    if (!state) {
      const legacy = GM_getValue(LEGACY_DAILY_KEY, null);

      state = legacy && legacy.date === dateKey()
        ? {
            date: dateKey(),
            completed: !!legacy.completed,
            reminderShown: false
          }
        : {
            date: dateKey(),
            completed: false,
            reminderShown: false
          };

      GM_setValue(DAILY_KEY, state);
    }

    if (state.date !== dateKey()) {
      state = {
        date: dateKey(),
        completed: false,
        reminderShown: false
      };

      GM_setValue(DAILY_KEY, state);
    }

    return state;
  }

  function updateBubble() {
    if (!bubble) return;

    const state = dailyState();
    const dot = $('#simsync-dot');
    const reminder = $('#simsync-reminder');

    if (dot) dot.style.display = state.completed ? 'none' : 'block';

    if (reminder) {
      reminder.style.display = 'flex';
      reminder.style.background = state.completed ? '#effaf3' : '#fff8ef';
      reminder.style.borderColor = state.completed ? '#a7dfb5' : '#ffd09a';
      reminder.style.borderLeftColor = state.completed ? '#16a34a' : '#ff9900';

      const title = $('#simsync-reminder-title');
      const message = $('#simsync-reminder-text');

      if (title) {
        title.textContent = state.completed
          ? 'Daily SIM update completed'
          : 'Your daily SIM update is pending';

        title.style.color = state.completed ? '#18733b' : '#a84b00';
      }

      if (message) {
        message.textContent = state.completed
          ? 'Great work! Your daily update has been submitted.'
          : 'Please remember to update your SIM before the end of the day.';
      }
    }
  }

  function showReminder() {
    const state = dailyState();
    if (state.completed || state.reminderShown) return;

    GM_setValue(DAILY_KEY, { ...state, reminderShown: true });

    const existing = $('#simsync-toast');
    if (existing) existing.remove();

    const toast = element('div', { id: 'simsync-toast' });

    toast.append(
      element('strong', {}, 'Daily SIM Update Reminder'),
      element('div', {}, 'Please complete your Daily SIM Update for today.')
    );

    const open = element('button', {}, 'Open SIMSync');

    open.style.cssText = 'margin-top:9px;padding:7px 10px;background:#ff9900;color:#172b45;border:0;border-radius:6px;font-weight:bold;cursor:pointer;';

    open.onclick = () => {
      if (panel && bubble && panel.isConnected && bubble.isConnected) {
        panel.style.display = 'block';
        positionPanelAboveBubble();
      }
      toast.remove();
    };

    const dismiss = element('button', {}, 'Dismiss');
    dismiss.style.cssText = 'margin:9px 0 0 7px;padding:7px 10px;background:white;color:#172b45;border:1px solid #cbd5e1;border-radius:6px;cursor:pointer;';
    dismiss.onclick = () => toast.remove();

    toast.append(open, dismiss);
    document.body.append(toast);

    updateBubble();
  }

  function checkReminder() {
    if (!isAnduril) return;

    const state = dailyState();
    if (state.completed || state.reminderShown) return;

    const now = new Date();
    const [hours, minutes] = REMINDER_TIME.split(':').map(Number);

    const reached =
      now.getHours() > hours ||
      (now.getHours() === hours && now.getMinutes() >= minutes);

    if (reached) showReminder();
  }

  // ---------------------------------------------------------
  // INTEGRATED QUEUE SECTION
  // ---------------------------------------------------------

  function createQueueSection() {
    const box = element('section', { id: 'simsync-queue-box' });

    box.append(
      element('h4', {}, 'Daily Model Queue'),
      element(
        'p',
        {},
        'Load SAVED models, select the models you worked on today, and process them one at a time.'
      )
    );

    const status = element(
      'div',
      { id: 'simsync-queue-status' },
      'Open the Anduril task page and load your SAVED models.'
    );

    const list = element('div', { id: 'simsync-queue-list' });

    const buttons = element('div');
    buttons.style.cssText = 'display:flex;flex-wrap:wrap;gap:5px;margin-top:8px;';

    const load = element('button', { type: 'button' }, 'Load SAVED models');
    const start = element('button', { type: 'button' }, 'Start selected');
    const stop = element('button', { type: 'button', className: 'dark' }, 'Stop queue');

    load.onclick = loadSavedModels;
    start.onclick = startQueue;
    stop.onclick = stopQueue;

    buttons.append(load, start, stop);

    const summary = element('div', { id: 'simsync-queue-summary' });
    const progress = element('div', { id: 'simsync-queue-progress' });

    box.append(status, list, buttons, summary, progress);

    return box;
  }

  // ---------------------------------------------------------
  // MAIN ANDURIL WIDGET
  // ---------------------------------------------------------

  function createMainWidget() {
    if ($('#' + ID + '-panel')) return;

    addStyles();

    bubble = element('button', {
      id: ID + '-bubble',
      type: 'button',
      'aria-label': 'Open SIMSync'
    });

    bubble.innerHTML = `
      <svg viewBox="0 0 32 32" fill="none" aria-hidden="true">
        <path d="M11 6.5h-2.2A2.8 2.8 0 0 0 6 9.3v17A2.7 2.7 0 0 0 8.7 29h14.6a2.7 2.7 0 0 0 2.7-2.7v-17a2.8 2.8 0 0 0-2.8-2.8H21"
          stroke="#ff9900" stroke-width="2.2" stroke-linecap="round"/>
        <path d="M12 4.5h8v5h-8z" fill="#ff9900"/>
        <path d="m10 16 2 2 4-4M18.5 16H23M10 23l2 2 4-4M18.5 23H23"
          stroke="#ff9900" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>
      <span id="simsync-dot"></span>
    `;

    panel = element('section', { id: ID + '-panel' });
    panel.style.display = 'none';

    const header = element('div', { id: ID + '-header' });
    const brand = element('h3');

    brand.textContent = 'SIMSync';

    const controls = element('div', { className: 'header-controls' });

    const minimize = element('button', {
      type: 'button',
      'aria-label': 'Minimize SIMSync',
      title: 'Minimize'
    }, '—');

    minimize.addEventListener('pointerdown', event => event.stopPropagation());

    minimize.onclick = event => {
      event.stopPropagation();
      panel.style.display = 'none';
      bubble.focus();
    };

    const close = element('button', {
      type: 'button',
      'aria-label': 'Close SIMSync',
      title: 'Close SIMSync'
    }, '×');

    close.addEventListener('pointerdown', event => event.stopPropagation());

    close.onclick = event => {
      event.stopPropagation();
      panel.remove();
      bubble.remove();
      panel = null;
      bubble = null;
    };

    controls.append(minimize, close);
    header.append(brand, controls);
    panel.append(header);

    const reminder = element('div', { id: 'simsync-reminder' });

    reminder.append(
      element('div', {}, '🔔'),
      element('div')
    );

    const reminderCopy = reminder.lastElementChild;

    reminderCopy.append(
      element('strong', { id: 'simsync-reminder-title' }, 'SIM update pending!'),
      element('span', { id: 'simsync-reminder-text' }, 'Don’t forget to update your SIM today.')
    );

    panel.append(reminder);

    // Queue is part of the existing SIMSync panel.
    panel.append(createQueueSection());

    const actions = element('div', { id: 'simsync-quick-actions' });
    panel.append(actions);

    const mode = element('select', { id: 'simsync-mode' });

    mode.append(
      element('option', { value: 'daily' }, 'Daily SIM Update'),
      element('option', { value: 'submission' }, 'Model Submission')
    );

    mode.style.display = 'none';
    panel.append(mode);

    const dailyAction = element('button', {
      type: 'button',
      className: 'action-button active'
    });

    dailyAction.innerHTML = `
      <span class="action-icon">▦</span>
      <span class="action-copy">Daily SIM Update<small>Record your daily progress and blockers</small></span>
      <span>›</span>
    `;

    dailyAction.onclick = () => {
      mode.value = 'daily';
      renderMode();
      updateActionState();
    };

    const submissionAction = element('button', {
      type: 'button',
      className: 'action-button'
    });

    submissionAction.innerHTML = `
      <span class="action-icon">⬡</span>
      <span class="action-copy">Model Submission<small>Prepare a model submission comment</small></span>
      <span>›</span>
    `;

    submissionAction.onclick = () => {
      mode.value = 'submission';
      renderMode();
      updateActionState();
    };

    actions.append(dailyAction, submissionAction);

    function updateActionState() {
      dailyAction.classList.toggle('active', mode.value === 'daily');
      submissionAction.classList.toggle('active', mode.value === 'submission');
    }

    const taskStatus = element('div', { id: 'simsync-task-status' });
    taskStatus.style.display = 'none';
    panel.append(taskStatus);

    const refresh = element('button', {
      type: 'button',
      className: 'secondary'
    }, 'Refresh task details');

    refresh.onclick = () => {
      refreshTask();
      renderMode();
      setStatus('Task details refreshed.');
    };

    panel.append(refresh);

    const form = element('div', { id: 'simsync-form' });
    panel.append(form);

    addButton(panel, 'Preview comment', previewComment);
    addButton(panel, 'Copy comment', copyComment, 'secondary');
    addButton(panel, 'Open SIM', openSim, 'secondary');

    const preview = element('textarea', {
      id: 'simsync-preview',
      readonly: 'true'
    });

    preview.placeholder = 'Comment preview appears here.';
    panel.append(preview);

    panel.append(
      element(
        'div',
        { id: 'simsync-status' },
        'Choose an action, review the fields, and generate a preview.'
      )
    );

    panel.append(
      element(
        'div',
        {},
        'The comment is prepared for your review. Posting requires your confirmation.'
      )
    );

    document.body.append(bubble, panel);

    bubble.onclick = () => {
      if (bubble.dataset.simsyncDragged === 'true') {
        delete bubble.dataset.simsyncDragged;
        return;
      }

      if (panel.style.display === 'none') {
        panel.style.display = 'block';
        refreshTask();
        renderQueue();
        positionPanelAboveBubble();
      } else {
        panel.style.display = 'none';
      }
    };

    mode.onchange = () => {
      renderMode();
      updateActionState();
    };

    makeDraggable(bubble, bubble, positionPanelAboveBubble);
    makeDraggable(panel, header);

    renderMode();
    refreshTask();
    renderQueue();
    updateBubble();

    window.addEventListener('resize', positionPanelAboveBubble);
  }

  // ---------------------------------------------------------
  // INITIALIZATION
  // ---------------------------------------------------------

  function initialize() {
    if (!document.body) {
      setTimeout(initialize, 500);
      return;
    }

    if (isAnduril) {
      createMainWidget();

      [1000, 2500, 4500, 7000].forEach(delay => {
        setTimeout(() => {
          if (!$('#simsync-form')) return;
          refreshTask();
        }, delay);
      });

      let lastTaskSignature = '';

      const observer = new MutationObserver(() => {
        if (!$('#' + ID + '-panel')) return;

        const latest = getTaskDetails();

        const signature = [
          latest.model_name,
          latest.sim_link,
          latest.artemis_sop_link,
          latest.artemis_cpc_class_link
        ].join('|');

        if (signature !== lastTaskSignature) {
          lastTaskSignature = signature;
          currentTask = latest;
          refreshTask();
        }
      });

      observer.observe(document.documentElement, {
        childList: true,
        subtree: true
      });

      // Keep queue state and progress visible in the integrated panel.
      setInterval(() => {
        renderQueue();

        if (isQueueHome()) {
          const queue = getQueue();

          if (queue?.active && !queueAdvancing) {
            const next = getNextQueueItem(queue);

            if (
              next &&
              !(queue.currentSimId === next.simId && next.status === 'in_progress')
            ) {
              resumeQueueFromHome();
            }
          }
        } else {
          advanceQueueFromTaskPage();
        }
      }, 2000);
    }

    if (isIssues) {
      createSimPageWidget();

      const observer = new MutationObserver(() => {
        if (!reviewClosed && !$('#simsync-review')) {
          createSimPageWidget();
        }
      });

      observer.observe(document.documentElement, {
        childList: true,
        subtree: true
      });
    }

    if (isAnduril) {
      updateBubble();
      checkReminder();

      setInterval(checkReminder, 30 * 1000);
      setInterval(updateBubble, 30 * 1000);
    }
  }

  initialize();

})();
