// ==UserScript==
// @name         SIMSync - Daily Update & Submission
// @namespace    amazon-internal-tools
// @version      1.0.2
// @description  SIMSync with automatic Anduril mapping, daily reminders, verified SIM comments and SharePoint compliance logging.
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
  const REMINDER_TIME = '16:30';
  const ID = 'simsync-widget';

  // SharePoint Compliance Monitor configuration
  const SP_SITE = 'https://amazon.sharepoint.com/sites/SIMSync-SharePointConnectionTest';
  const SP_SUBMISSION_LIST = 'SIMSync%20-%20SharePoint%20Connection%20Test';
  const SP_ROSTER_LIST = 'SIMSync%20Associate%20Roster';

  const isAnduril = location.hostname === 'anduril.cors.amazon.dev';
  const isIssues = location.hostname === 'issues.amazon.com';

  let panel, bubble;
  let reviewBubble = null;
  let reviewClosed = false;
  let currentTask = {};

  // ---------------------------------------------------------
  // COMMON HELPERS
  // ---------------------------------------------------------

  const $ = (selector, root = document) => root.querySelector(selector);
  const clean = value => String(value ?? '').trim();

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

  function element(tag, attrs = {}, text = '') {
    const el = document.createElement(tag);

    Object.entries(attrs).forEach(([key, value]) => {
      if (key === 'className') el.className = value;
      else el.setAttribute(key, value);
    });

    if (text) el.textContent = text;
    return el;
  }

  function setStatus(message) {
    const el = $('#simsync-status');
    if (el) el.textContent = message;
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
            resolve(response.responseText
              ? JSON.parse(response.responseText)
              : {});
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
  // SHAREPOINT DAILY UPDATE LOGGER
  // ---------------------------------------------------------

  async function logDailyUpdateToSharePoint(pending) {
    if (!pending || pending.mode !== 'daily') {
      return { success: true, skipped: true };
    }

    const now = new Date();
    const nowISO = now.toISOString();
    const todayIST = istDateKey(now);

    // Identify the signed-in associate.
    const userData = await spRequest(
      'GET',
      `${SP_SITE}/_api/web/currentuser?$select=Title,LoginName,Email`
    );

    const currentUser = userData?.d;

    if (!currentUser?.Email) {
      throw new Error('Could not identify your signed-in Amazon email in SharePoint.');
    }

    // Match the signed-in associate against the roster.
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
      throw new Error('Your email was not found in the SIMSync Associate Roster. Please contact your roster owner.');
    }

    if (!associate.AssociateLogin) {
      throw new Error('Your roster entry is missing AssociateLogin.');
    }

    // Check whether today's record already exists.
    const recordsData = await spRequest(
      'GET',
      `${SP_SITE}/_api/web/lists/getbytitle('${SP_SUBMISSION_LIST}')/items?$select=Id,Title,AssociateLogin,SubmissionDate&$top=5000`
    );

    const records = recordsData?.d?.results || [];

    const alreadyLogged = records.some(record => {
      if (
        clean(record.AssociateLogin).toLowerCase() !==
        clean(associate.AssociateLogin).toLowerCase()
      ) {
        return false;
      }

      if (!record.SubmissionDate) return false;

      return istDateKey(new Date(record.SubmissionDate)) === todayIST;
    });

    if (alreadyLogged) {
      return {
        success: true,
        duplicate: true,
        message: 'A SharePoint record already exists for today.'
      };
    }

    // Get SharePoint request digest.
    const digestData = await spRequest(
      'POST',
      `${SP_SITE}/_api/contextinfo`
    );

    const digest =
      digestData?.d?.GetContextWebInformation?.FormDigestValue;

    if (!digest) {
      throw new Error('Could not obtain the SharePoint request verification token.');
    }

    // Get the SharePoint list item entity type.
    const listData = await spRequest(
      'GET',
      `${SP_SITE}/_api/web/lists/getbytitle('${SP_SUBMISSION_LIST}')?$select=ListItemEntityTypeFullName`
    );

    const entityType = listData?.d?.ListItemEntityTypeFullName;

    if (!entityType) {
      throw new Error('Could not identify the SharePoint list format.');
    }

    // Extract SIM ID from the SIM URL.
    const simMatch = clean(pending.url).match(
      /\/issues\/([A-Za-z0-9_-]+)/i
    );

    const simId = simMatch ? simMatch[1] : 'NA';

    // One logical record per associate per IST date.
    const recordKey = `${associate.AssociateLogin}|${todayIST}`;

    const payload = {
      __metadata: { type: entityType },
      Title: recordKey,
      AssociateLogin: associate.AssociateLogin,
      AssociateEmail: associate.AssociateEmail,
      ManagerEmail: associate.ManagerEmail || '',
      SubmissionDate: nowISO,
      SubmissionTime: nowISO,
      SubmissionStatus: 'Submitted',
      SIMID: simId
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
  // VERIFY THAT THE COMMENT APPEARS IN SIM ACTIVITY
  // ---------------------------------------------------------

  function normalizeCommentText(value) {
    return clean(value).replace(/\s+/g, ' ');
  }

  function getSimActivityText() {
    const clone = document.body.cloneNode(true);

    // Remove editable areas so the unsent editor text cannot count
    // as proof that the comment was posted.
    clone.querySelectorAll(
      'textarea,input,[contenteditable="true"]'
    ).forEach(node => node.remove());

    return normalizeCommentText(
      clone.innerText || clone.textContent || ''
    );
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
  // FINALIZE A VERIFIED COMMENT
  // ---------------------------------------------------------

  async function finalizeVerifiedComment(pending, statusCallback) {
    if (pending.mode === 'daily') {
      try {
        statusCallback('Comment verified in SIM activity. Logging your daily update to SharePoint...');

        const result = await logDailyUpdateToSharePoint(pending);

        GM_setValue(DAILY_KEY, {
          date: dateKey(),
          completed: true,
          reminderShown: true
        });

        GM_deleteValue(KEY);

        if (bubble) updateBubble();

        statusCallback(
          result.duplicate
            ? 'Daily SIM update verified. Today’s SharePoint record already exists, so no duplicate was created.'
            : 'Success! Your SIM comment is verified and your daily update is logged in SharePoint.'
        );

        return true;
      } catch (error) {
        // Preserve the confirmed comment so SharePoint logging can be retried
        // without posting the SIM comment a second time.
        pending.confirmed = true;
        pending.confirmedAt = pending.confirmedAt || new Date().toISOString();
        GM_setValue(KEY, pending);

        statusCallback(
          `Your SIM comment is confirmed, but SharePoint logging failed: ${error.message} Click "Post comment now" again to retry the SharePoint log. Do not repost the comment.`
        );

        return false;
      }
    }

    // Model Submission comments are not part of daily compliance logging.
    GM_deleteValue(KEY);
    statusCallback('Your Model Submission comment is verified in SIM activity.');
    return true;
  }

  // ---------------------------------------------------------
  // SHARED COMMENT SUBMISSION HANDLER
  // ---------------------------------------------------------

  async function handlePendingComment(statusCallback, postButton) {
    let pending = GM_getValue(KEY, null);

    if (!pending?.text) {
      statusCallback('No pending SIMSync comment was found.');
      return;
    }

    // If already confirmed, retry only the SharePoint logging.
    // Never click Comment again in this situation.
    if (pending.confirmed) {
      if (postButton) postButton.disabled = true;

      await finalizeVerifiedComment(pending, statusCallback);

      if (postButton) postButton.disabled = false;
      return;
    }

    // A previous click may have triggered submission, but verification
    // may have timed out. Retry verification only; do not repost.
    if (pending.postTriggered) {
      statusCallback('Checking SIM activity for your previously submitted comment. Please wait...');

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
        statusCallback('The comment was not detected in SIM activity yet. Please check the SIM activity manually. Click this button again to retry verification; SIMSync will not submit it a second time.');
      }

      if (postButton) postButton.disabled = false;
      return;
    }

    const editor = findEditor();

    if (!editor) {
      statusCallback('Comment editor not found. Open the comment box or click Edit, then retry.');
      return;
    }

    const text = editor.isContentEditable
      ? editor.textContent
      : editor.value;

    if (!clean(text)) {
      statusCallback('The comment editor is empty.');
      return;
    }

    if (!confirm('Are you sure you want to submit this comment to the SIM issue?')) {
      return;
    }

    const scope = editor.closest('form') || document;

    const buttons = [
      ...scope.querySelectorAll(
        'button,input[type="submit"],input[type="button"]'
      )
    ];

    const submit = buttons.find(button =>
      clean(button.innerText || button.value).toLowerCase() === 'comment'
    );

    if (!submit) {
      statusCallback('Could not identify the Comment button. Your text remains in the editor; submit it manually.');
      return;
    }

    // Save the exact text and mark the click before triggering submission.
    // This prevents a second click from creating a duplicate SIM comment.
    pending.submittedText = clean(text);
    pending.postTriggered = true;
    pending.postTriggeredAt = new Date().toISOString();
    GM_setValue(KEY, pending);

    if (postButton) postButton.disabled = true;

    statusCallback('Comment submission triggered. Waiting for it to appear in SIM activity...');

    submit.click();

    const found = await waitForCommentInActivity(
      pending.submittedText
    );

    if (!found) {
      statusCallback('The comment has not appeared in SIM activity yet. Please check the SIM manually. Click "Post comment now" again to retry verification; SIMSync will not submit it again.');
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
  // READ THE SELECTED TASK FROM ANDURIL
  // ---------------------------------------------------------

  function readTaskFromUrl() {
    try {
      const path = new URL(location.href).pathname;
      const marker = '/v5/';
      const index = path.indexOf(marker);
      if (index === -1) return {};

      let encoded = path.substring(index + marker.length);
      if (!encoded || encoded === 'task' || encoded === 'workstream') return {};

      encoded = decodeURIComponent(encoded);
      if (!encoded.startsWith('{')) return {};

      const parsed = JSON.parse(encoded);
      return parsed && typeof parsed === 'object' ? parsed : {};
    } catch (error) {
      console.debug('[SIMSync] URL task parsing:', error);
      return {};
    }
  }

  function findByLabel(label) {
    const normalize = value => clean(value).replace(/:$/, '').toLowerCase();
    const wanted = normalize(label);

    for (const lab of document.querySelectorAll('label')) {
      if (normalize(lab.textContent) !== wanted) continue;

      if (lab.htmlFor) {
        const target = document.getElementById(lab.htmlFor);
        if (target) return target;
      }

      const parent = lab.parentElement;
      const direct = parent?.querySelector('input:not([type="hidden"]), textarea, a');
      if (direct) return direct;

      let next = lab.nextElementSibling;
      for (let i = 0; next && i < 4; i++, next = next.nextElementSibling) {
        const found = next.matches?.('input,textarea,a')
          ? next
          : next.querySelector?.('input,textarea,a');
        if (found) return found;
      }
    }

    for (const input of document.querySelectorAll('input:not([type="hidden"]), textarea')) {
      const parentText = normalize(input.parentElement?.parentElement?.textContent);
      if (parentText.startsWith(wanted)) return input;
    }

    for (const node of document.querySelectorAll('div, span, p, dt, th')) {
      if (normalize(node.textContent) !== wanted) continue;
      const parent = node.parentElement;
      if (!parent) continue;

      const candidate = parent.querySelector('input:not([type="hidden"]),textarea,a');
      if (candidate) return candidate;

      const sibling = node.nextElementSibling;
      if (sibling) return sibling;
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

    const combined = { ...textData, ...visibleData, ...urlData };

    const modelName =
      clean(urlData.model_name) ||
      clean(visibleData.model_name) ||
      clean(textData.model_name);

    const simLink =
      clean(urlData.sim_link) ||
      clean(visibleData.sim_link) ||
      clean(textData.sim_link);

    const sopLink = clean(urlData.artemis_sop_link) || clean(visibleData.artemis_sop_link);
    const classLink = clean(urlData.artemis_cpc_class_link) || clean(visibleData.artemis_cpc_class_link);
    const threadMatch = sopLink.match(/[?&]threadId=([^&]+)/i);

    combined.model_name = modelName;
    combined.sim_link = simLink;
    combined.artemis_sop_link = sopLink;
    combined.artemis_cpc_class_link = classLink;
    combined.thread_id = threadMatch ? decodeURIComponent(threadMatch[1]) : '';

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
    const d = currentTask;

    const requiredFields = [
      ['Rule Name', d.model_name],
      ['SIM Link', d.sim_link]
    ];

    if (mode === 'submission') {
      requiredFields.push(
        ['Artemis SOP Link', d.artemis_sop_link],
        ['CPC Class Link', d.artemis_cpc_class_link],
        ['Thread ID', d.thread_id]
      );
    }

    const missing = requiredFields.filter(([, value]) => !clean(value));
    status.replaceChildren();

    if (!missing.length) {
      status.style.display = 'none';
      return;
    }

    status.style.display = 'block';

    const heading = element('div', {}, 'Missing task details:');
    heading.style.cssText = 'font-weight:bold;margin-bottom:4px;color:#b91c1c;';
    status.append(heading);

    missing.forEach(([label]) => {
      const item = element('div', {}, `• ${label}`);
      item.style.cssText = 'color:#b91c1c;line-height:1.5;';
      status.append(item);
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
        width:50px;height:50px;border:2px solid rgba(255,255,255,.95);
        border-radius:50%;background:linear-gradient(145deg,#263b55,#101d30);
        color:#ff9900;cursor:grab;box-shadow:0 7px 22px #07142655,inset 0 1px 0 #ffffff25;
        display:flex;align-items:center;justify-content:center;
        transition:transform .18s ease,box-shadow .18s ease;touch-action:none;
      }
      #${ID}-bubble:hover{transform:translateY(-2px);box-shadow:0 10px 26px #07142666}
      #${ID}-bubble svg{width:31px;height:31px;display:block;pointer-events:none}
      #simsync-dot {
        position:absolute;top:0;right:0;width:15px;height:15px;border-radius:50%;
        background:#ef3038;border:2px solid #fff;z-index:10;display:block;
        box-shadow:0 0 0 3px rgba(239,48,56,.16);animation:simsyncPulse 1.8s infinite;
      }
      @keyframes simsyncPulse {
        0%{box-shadow:0 0 0 0 rgba(239,48,56,.35)}
        70%{box-shadow:0 0 0 7px rgba(239,48,56,0)}
        100%{box-shadow:0 0 0 0 rgba(239,48,56,0)}
      }
      #${ID}-panel {
        position:fixed;left:22px;top:22px;z-index:2147483646;
        width:390px;max-width:calc(100vw - 20px);max-height:80vh;
        overflow:auto;padding:16px;background:#fff;color:#172b45;
        border:1px solid #d6deea;border-radius:18px;
        box-shadow:0 14px 42px #07142638;font:13px Arial,sans-serif;
      }
      #${ID}-panel *{box-sizing:border-box}
      #${ID}-header {
        display:flex;justify-content:space-between;align-items:center;
        min-height:46px;margin:-16px -16px 12px;padding:8px 12px;
        background:linear-gradient(110deg,#101d30,#263b55);color:white;
        border-radius:17px 17px 0 0;cursor:grab;user-select:none;
      }
      #${ID}-header h3{margin:0;font-size:16px;line-height:1.2;letter-spacing:.1px;font-weight:700}
      #${ID}-header .brand-divider{display:inline-block;width:3px;height:18px;background:#ff9900;margin:0 8px;vertical-align:middle;border-radius:2px}
      #${ID}-header .header-controls{display:flex;align-items:center;gap:5px}
      #${ID}-header button {
        display:inline-flex;align-items:center;justify-content:center;width:27px;height:27px;
        margin:0;padding:0;border:1px solid #ffffff35;border-radius:7px;
        background:#ffffff12;color:white;font-size:17px;line-height:1;cursor:pointer;
      }
      #${ID}-header button:hover{background:#ffffff2b}
      #${ID}-header button.close-button{font-size:20px}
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
        display:flex;align-items:flex-start;gap:12px;margin:0 0 14px;padding:13px 14px;
        border:1px solid #ffd09a;border-left:4px solid #ff9900;border-radius:10px;
        background:#fff8ef;color:#172b45;box-shadow:0 2px 5px rgba(20,40,70,.05);
      }
      #simsync-reminder .reminder-icon {
        width:34px;height:34px;flex:0 0 34px;display:flex;align-items:center;
        justify-content:center;border-radius:50%;background:#ffead1;font-size:18px;
      }
      #simsync-reminder strong{display:block;font-size:14px;line-height:1.35;margin:1px 0 5px;color:#a84b00}
      #simsync-reminder span{display:block;font-size:12px;line-height:1.5;color:#526174}
      #${ID}-quick-actions{display:grid;grid-template-columns:1fr;gap:9px;margin:0 0 12px}
      #${ID}-panel button.action-button {
        display:flex;align-items:center;gap:12px;width:100%;margin:0;padding:13px 14px;
        text-align:left;background:#fff;color:#172b45;border:1.5px solid #cbd5e1;
        border-radius:11px;font-size:14px;box-shadow:0 1px 2px #10233a0a;
      }
      #${ID}-panel button.action-button:hover{border-color:#f8991d;background:#fffaf3}
      #${ID}-panel button.action-button.active{border-color:#f8991d;background:#fff7eb;box-shadow:0 0 0 2px #ff99001c}
      #${ID}-panel button.action-button .action-icon{font-size:21px;width:28px;text-align:center}
      #${ID}-panel button.action-button .action-copy{flex:1}
      #${ID}-panel button.action-button small{display:block;margin-top:3px;color:#64748b;font-weight:400;font-size:11px}
      #${ID}-panel button.action-button .chevron{font-size:22px;color:#243b59}
      #simsync-task-status{margin:8px 0;padding:8px;border-radius:7px;background:#fff1f2;border:1px solid #fecaca;white-space:normal}
      #simsync-task-status:empty{display:none}
      #simsync-status{margin:9px 0;padding:8px;border-radius:7px;background:#f1f5f9;color:#394653;white-space:pre-wrap;line-height:1.45}
      #${ID}-panel .section{margin-top:12px;padding-top:9px;border-top:1px solid #e2e8f0;font-weight:bold;color:#243b59}
      #simsync-preview{min-height:220px;font-family:monospace}
      #simsync-toast {
        position:fixed;right:22px;bottom:98px;z-index:2147483647;width:290px;
        padding:12px;border-radius:10px;background:#172b45;color:white;
        box-shadow:0 4px 18px #0004;font:13px Arial,sans-serif;line-height:1.5;
      }
      #simsync-review{box-sizing:border-box}
      #simsync-review-header {
        display:flex;align-items:center;justify-content:space-between;gap:10px;
        margin:-13px -13px 10px;padding:11px 13px;
        background:linear-gradient(110deg,#101d30,#263b55);color:white;
        border-radius:9px 9px 0 0;cursor:grab;user-select:none;
      }
      #simsync-review-header h3{margin:0;font-size:15px}
      #simsync-review-controls{display:flex;align-items:center;gap:5px}
      #simsync-review-controls button {
        width:27px;height:27px;margin:0;padding:0;border:1px solid #ffffff40;
        border-radius:6px;background:#ffffff15;color:white;font-size:17px;cursor:pointer;
      }
      #simsync-review-controls button:hover{background:#ffffff35}
      #simsync-review-bubble {
        position:fixed;right:22px;bottom:22px;z-index:2147483647;
        width:48px;height:48px;border:2px solid white;border-radius:50%;
        background:linear-gradient(145deg,#263b55,#101d30);color:#ff9900;
        font-size:21px;font-weight:bold;cursor:pointer;box-shadow:0 7px 22px #07142655;
        display:flex;align-items:center;justify-content:center;
      }
    `;

    document.head.append(style);
  }

  // ---------------------------------------------------------
  // BUBBLE-ANCHORED PANEL POSITIONING
  // ---------------------------------------------------------

  function positionPanelAboveBubble() {
    if (!bubble || !panel || !bubble.isConnected || !panel.isConnected) return;
    if (panel.style.display === 'none') return;

    const rect = bubble.getBoundingClientRect();
    const panelWidth = panel.offsetWidth;
    const panelHeight = panel.offsetHeight;
    const padding = 10;
    const gap = 12;

    let left = rect.left + rect.width / 2 - panelWidth / 2;
    left = Math.max(padding, Math.min(window.innerWidth - panelWidth - padding, left));

    let top = rect.top - panelHeight - gap;
    top = Math.max(padding, top);

    panel.style.left = left + 'px';
    panel.style.top = top + 'px';
    panel.style.right = 'auto';
    panel.style.bottom = 'auto';
  }

  // ---------------------------------------------------------
  // DRAGGING
  // ---------------------------------------------------------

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

      el.style.left = left + 'px';
      el.style.top = top + 'px';
      el.style.right = 'auto';
      el.style.bottom = 'auto';

      handle.setPointerCapture(event.pointerId);
    });

    handle.addEventListener('pointermove', event => {
      if (!active) return;

      const dx = event.clientX - startX;
      const dy = event.clientY - startY;

      if (Math.abs(dx) > 4 || Math.abs(dy) > 4) moved = true;

      const newLeft = Math.max(0, Math.min(window.innerWidth - el.offsetWidth, left + dx));
      const newTop = Math.max(0, Math.min(window.innerHeight - el.offsetHeight, top + dy));

      el.style.left = newLeft + 'px';
      el.style.top = newTop + 'px';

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
      { value: 'Labeling and Noisy labels', label: 'Labeling and Noisy labels' }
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
    const accuracy = addField(container, 'Accuracy', d.artemis_accuracy ? `${d.artemis_accuracy}%` : '');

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
    const artemisAccuracy = addField(container, 'Artemis Rule Accuracy', d.artemis_accuracy ? `${d.artemis_accuracy}%` : '');

    const recalculateAudit = changed => {
      const total = Number(totalAsins.value);
      if (!Number.isFinite(total) || total < 0 || totalAsins.value.trim() === '') return;

      if (changed === 'tp' && truePositive.value.trim() !== '') {
        const tp = Number(truePositive.value);
        falsePositive.value = Number.isFinite(tp) && tp >= 0 && tp <= total
          ? String(total - tp)
          : '';
      } else if (changed === 'fp' && falsePositive.value.trim() !== '') {
        const fp = Number(falsePositive.value);
        truePositive.value = Number.isFinite(fp) && fp >= 0 && fp <= total
          ? String(total - fp)
          : '';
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
    $('#simsync-preview').value = '';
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
    $('#simsync-preview').value = getComment();
    setStatus('Preview generated. Review the comment before opening the SIM.');
  }

  async function copyComment() {
    const preview = $('#simsync-preview');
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
      alert('SIM Link was not detected. Refresh the task details or check the SIM Link field.');
      return;
    }

    const text = getComment();

    GM_setValue(KEY, {
      text,
      url,
      mode: area.dataset.mode,
      date: dateKey(),
      createdAt: Date.now(),
      postTriggered: false,
      confirmed: false
    });

    const tab = window.open(url, '_blank');

    setStatus(tab
      ? 'SIM opened. Switch to the SIM tab and fill the comment editor.'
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

    if (setter && editor instanceof HTMLTextAreaElement) {
      setter.call(editor, value);
    } else {
      editor.value = value;
    }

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

    // Do not overwrite the editor if this comment was already submitted.
    if (pending.postTriggered || pending.confirmed) {
      setStatus('This comment has already been submitted or is awaiting verification. Use Post comment now to check its status.');
      return;
    }

    setEditorValue(editor, pending.text);

    editor.scrollIntoView({
      behavior: 'smooth',
      block: 'center'
    });

    setStatus('Comment filled. Review it in the SIM editor before posting.');

    const postButton = $('#simsync-post');
    if (postButton) postButton.disabled = false;
  }

  // Retained for compatibility with the existing SIMSync interface.
  // Both posting routes now use the same safe verification handler.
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

    const controls = element('div', {
      id: 'simsync-review-controls'
    });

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

    preview.style.cssText =
      'width:100%;height:180px;margin:8px 0;padding:8px;box-sizing:border-box;';

    const status = element(
      'div',
      {},
      pending.confirmed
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
        status.textContent =
          'This comment has already been submitted or is awaiting verification. Use Post comment now to check its status.';
        return;
      }

      const editor = findEditor();

      if (!editor) {
        status.textContent =
          'Comment editor not found. Open the comment box or click Edit, then retry.';
        return;
      }

      setEditorValue(editor, pending.text);
      post.disabled = false;

      status.textContent =
        'Text filled. Review the editor, then click Post comment now.';

      editor.scrollIntoView({
        behavior: 'smooth',
        block: 'center'
      });
    };

    post.textContent = pending.confirmed
      ? 'Retry SharePoint logging'
      : pending.postTriggered
        ? 'Verify comment / Retry logging'
        : 'Post comment now';

    post.disabled = false;

    post.onclick = async () => {
      post.disabled = true;

      await handlePendingComment(
        message => {
          status.textContent = message;

          const latest = GM_getValue(KEY, null);

          if (latest?.confirmed) {
            post.textContent = 'Retry SharePoint logging';
          } else if (latest?.postTriggered) {
            post.textContent = 'Verify comment / Retry logging';
          }
        },
        post
      );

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
          'A comment submission has already been triggered. Closing this widget will discard the pending verification and any unfinished SharePoint logging. Are you sure?'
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

    box.append(
      header,
      preview,
      status,
      fill,
      post,
      cancel
    );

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

    if (dot) {
      dot.style.display = state.completed ? 'none' : 'block';
    }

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

    GM_setValue(DAILY_KEY, {
      ...state,
      reminderShown: true
    });

    const existing = $('#simsync-toast');
    if (existing) existing.remove();

    const toast = element('div', { id: 'simsync-toast' });

    toast.append(
      element('strong', {}, 'Daily SIM Update Reminder'),
      element('div', {}, 'Please complete your Daily SIM Update for today.')
    );

    const open = element('button', {}, 'Open SIMSync');

    open.style.cssText =
      'margin-top:9px;padding:7px 10px;background:#ff9900;color:#172b45;border:0;border-radius:6px;font-weight:bold;cursor:pointer;';

    open.onclick = () => {
      if (panel && bubble && panel.isConnected && bubble.isConnected) {
        panel.style.display = 'block';
        positionPanelAboveBubble();
      }

      toast.remove();
    };

    const dismiss = element('button', {}, 'Dismiss');

    dismiss.style.cssText =
      'margin:9px 0 0 7px;padding:7px 10px;background:#ffffff;color:#172b45;border:1px solid #cbd5e1;border-radius:6px;cursor:pointer;';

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

    brand.innerHTML = 'Amazon <span class="brand-divider"></span> SIMSync';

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
      className: 'close-button',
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
      element('div', { className: 'reminder-icon' }, '🔔'),
      element('div')
    );

    const reminderCopy = reminder.lastElementChild;

    reminderCopy.append(
      element('strong', { id: 'simsync-reminder-title' }, 'SIM update pending!'),
      element('span', { id: 'simsync-reminder-text' }, 'Don’t forget to update your SIM today.')
    );

    panel.append(reminder);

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
      <span class="chevron">›</span>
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
      <span class="chevron">›</span>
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
      element('div', { id: 'simsync-status' },
        'Choose an action, review the fields, and generate a preview.')
    );

    panel.append(
      element('div', {},
        'The comment is prepared for your review. Posting requires your confirmation.')
    );

    document.body.append(bubble, panel);

    bubble.onclick = () => {
      if (bubble.dataset.simsyncDragged === 'true') {
        delete bubble.dataset.simsyncDragged;
        return;
      }

      const opening = panel.style.display === 'none';

      if (opening) {
        panel.style.display = 'block';
        refreshTask();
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
    updateBubble();

    window.addEventListener('resize', positionPanelAboveBubble);
  }

  // ---------------------------------------------------------
  // INITIALIZATION AND RETRIES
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
