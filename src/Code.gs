/**
 * Daily Pre-Meeting Brief & Follow-Up Reminder
 *
 * Scans today's Google Calendar meetings, gathers the latest Gmail touchpoints,
 * related Google Drive files (Slides, Sheets, Docs), and open/pending action items,
 * and delivers a concise morning prep brief via Email and/or Google Chat.
 *
 * Designed for customer-facing teams juggling back-to-back customer calls.
 */

const CONFIG = {
  // Domains belonging to your own organization (used to identify external customer attendees)
  INTERNAL_DOMAINS: ['yourcompany.com'],

  // Set to true if you also want briefs for internal-only meetings
  INCLUDE_INTERNAL_MEETINGS: false,

  // How many days back to look for recent email threads and Drive files
  LOOKBACK_DAYS: 21,

  // Limits per meeting to keep the brief scannable
  MAX_EMAILS_PER_MEETING: 3,
  MAX_FILES_PER_MEETING: 5,

  // Hour of day (0-23, in script timezone) for the automated daily trigger
  DAILY_BRIEF_HOUR: 7,

  // Delivery channels
  SEND_EMAIL: true,

  // Optional: Gemini model used when GEMINI_API_KEY is configured in Script Properties
  GEMINI_MODEL: 'gemini-3.8-flash',
};

/**
 * Main entry point. Run manually to test, or schedule via setupDailyTrigger().
 */
function sendDailyMeetingBrief() {
  const userEmail = Session.getActiveUser().getEmail();
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'EEEE, MMM d, yyyy');

  const meetings = getTodaysMeetings_(userEmail);
  if (meetings.length === 0) {
    Logger.log('No qualifying meetings found for today (' + todayStr + ').');
    return;
  }

  const props = PropertiesService.getScriptProperties();
  const geminiApiKey = props.getProperty('GEMINI_API_KEY') || '';
  const chatWebhookUrl = props.getProperty('CHAT_WEBHOOK_URL') || '';

  const briefs = meetings.map(function (meeting) {
    const emails = findLatestEmailTouchpoints_(meeting);
    const files = findRelatedDriveFiles_(meeting);
    const insights = geminiApiKey
      ? generateGeminiInsights_(meeting, emails, files, geminiApiKey)
      : extractRuleBasedInsights_(meeting, emails, userEmail);

    return {
      meeting: meeting,
      emails: emails,
      files: files,
      insights: insights,
    };
  });

  if (CONFIG.SEND_EMAIL) {
    const htmlBody = buildHtmlEmail_(briefs, todayStr);
    const subject =
      'Daily Meeting Brief (' +
      briefs.length +
      ' ' +
      (briefs.length === 1 ? 'meeting' : 'meetings') +
      ') - ' +
      todayStr;

    GmailApp.sendEmail(userEmail, subject, 'Open this email in an HTML-capable client to view your Daily Meeting Brief.', {
      htmlBody: htmlBody,
      name: 'Daily Meeting Brief',
    });
    Logger.log('Sent Daily Meeting Brief email to ' + userEmail);
  }

  if (chatWebhookUrl) {
    sendToGoogleChat_(briefs, todayStr, chatWebhookUrl);
    Logger.log('Sent Daily Meeting Brief to Google Chat webhook.');
  }
}

/**
 * Creates a daily time-driven trigger to run sendDailyMeetingBrief() every weekday morning.
 */
function setupDailyTrigger() {
  removeTriggers();
  ScriptApp.newTrigger('sendDailyMeetingBrief')
    .timeBased()
    .everyDays(1)
    .atHour(CONFIG.DAILY_BRIEF_HOUR)
    .create();
  Logger.log('Daily trigger created for ~' + CONFIG.DAILY_BRIEF_HOUR + ':00.');
}

/**
 * Removes all triggers created by this script.
 */
function removeTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'sendDailyMeetingBrief') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

/* ==========================================================================
 * 1. Calendar Discovery
 * ========================================================================== */

function getTodaysMeetings_(userEmail) {
  const now = new Date();
  const startOfDay = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0);
  const endOfDay = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59);
  const tz = Session.getScriptTimeZone();

  const events = CalendarApp.getDefaultCalendar().getEvents(startOfDay, endOfDay);
  const results = [];

  events.forEach(function (event) {
    if (event.isAllDayEvent()) return;
    if (event.getMyStatus() === CalendarApp.GuestStatus.NO) return;

    const guests = event.getGuestList(true);
    if (guests.length <= 1) return; // Skip solo focus blocks

    const externalGuests = [];
    const internalGuests = [];
    const externalDomains = {};

    guests.forEach(function (guest) {
      const email = (guest.getEmail() || '').toLowerCase();
      if (!email || email === userEmail.toLowerCase()) return;
      if (email.indexOf('resource.calendar.google.com') !== -1) return;

      const domain = email.split('@')[1] || '';
      const info = {
        name: guest.getName() || email.split('@')[0],
        email: email,
        domain: domain,
      };

      if (isInternalDomain_(domain)) {
        internalGuests.push(info);
      } else {
        externalGuests.push(info);
        if (domain && !isGenericEmailDomain_(domain)) {
          externalDomains[domain] = true;
        }
      }
    });

    if (!CONFIG.INCLUDE_INTERNAL_MEETINGS && externalGuests.length === 0) {
      return;
    }

    const domainList = Object.keys(externalDomains);
    const accountName = inferAccountName_(event.getTitle(), domainList);

    results.push({
      title: event.getTitle(),
      startTime: Utilities.formatDate(event.getStartTime(), tz, 'h:mm a'),
      endTime: Utilities.formatDate(event.getEndTime(), tz, 'h:mm a'),
      description: (event.getDescription() || '').replace(/<[^>]+>/g, ' ').trim().slice(0, 400),
      location: event.getLocation() || '',
      externalGuests: externalGuests,
      internalGuests: internalGuests,
      externalDomains: domainList,
      accountName: accountName,
    });
  });

  return results;
}

function isInternalDomain_(domain) {
  return CONFIG.INTERNAL_DOMAINS.some(function (d) {
    return domain === d.toLowerCase();
  });
}

function isGenericEmailDomain_(domain) {
  const generic = ['gmail.com', 'googlemail.com', 'outlook.com', 'hotmail.com', 'yahoo.com', 'icloud.com'];
  return generic.indexOf(domain) !== -1;
}

function inferAccountName_(title, externalDomains) {
  if (externalDomains.length > 0) {
    const raw = externalDomains[0].split('.')[0];
    return raw.charAt(0).toUpperCase() + raw.slice(1);
  }
  return title.split(/[-|:]/)[0].trim();
}

/* ==========================================================================
 * 2. Gmail Latest Touchpoints
 * ========================================================================== */

function findLatestEmailTouchpoints_(meeting) {
  const queryParts = [];

  if (meeting.externalDomains.length > 0) {
    meeting.externalDomains.forEach(function (domain) {
      queryParts.push('from:@' + domain + ' OR to:@' + domain);
    });
  } else if (meeting.externalGuests.length > 0) {
    meeting.externalGuests.slice(0, 4).forEach(function (g) {
      queryParts.push('from:' + g.email + ' OR to:' + g.email);
    });
  } else {
    queryParts.push('"' + escapeQuery_(meeting.accountName) + '"');
  }

  const query = '(' + queryParts.join(' OR ') + ') newer_than:' + CONFIG.LOOKBACK_DAYS + 'd';
  const threads = GmailApp.search(query, 0, CONFIG.MAX_EMAILS_PER_MEETING);
  const tz = Session.getScriptTimeZone();

  return threads.map(function (thread) {
    const messages = thread.getMessages();
    const lastMsg = messages[messages.length - 1];
    const bodyPreview = (lastMsg.getPlainBody() || '')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 240);

    return {
      subject: thread.getFirstMessageSubject() || '(No subject)',
      lastSender: lastMsg.getFrom(),
      lastDate: Utilities.formatDate(lastMsg.getDate(), tz, 'MMM d'),
      messageCount: messages.length,
      snippet: bodyPreview,
      url: thread.getPermalink(),
    };
  });
}

/* ==========================================================================
 * 3. Google Drive Related Files (Slides, Sheets, Docs)
 * ========================================================================== */

function findRelatedDriveFiles_(meeting) {
  const keywords = buildDriveKeywords_(meeting);
  if (keywords.length === 0) return [];

  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - CONFIG.LOOKBACK_DAYS * 3);
  const cutoffIso = cutoff.toISOString();

  const supportedMimes = [
    'application/vnd.google-apps.presentation', // Slides
    'application/vnd.google-apps.spreadsheet',  // Sheets
    'application/vnd.google-apps.document',     // Docs
  ];

  const mimeClause = supportedMimes
    .map(function (m) {
      return "mimeType = '" + m + "'";
    })
    .join(' or ');

  const titleClause = keywords
    .map(function (kw) {
      return "title contains '" + escapeDriveLiteral_(kw) + "'";
    })
    .join(' or ');

  const query =
    'trashed = false and (' +
    mimeClause +
    ') and (' +
    titleClause +
    ") and modifiedDate > '" +
    cutoffIso +
    "'";

  const files = [];
  const tz = Session.getScriptTimeZone();

  try {
    const iter = DriveApp.searchFiles(query);
    while (iter.hasNext() && files.length < CONFIG.MAX_FILES_PER_MEETING) {
      const file = iter.next();
      files.push({
        name: file.getName(),
        typeLabel: getDriveTypeLabel_(file.getMimeType()),
        lastUpdated: Utilities.formatDate(file.getLastUpdated(), tz, 'MMM d'),
        url: file.getUrl(),
      });
    }
  } catch (err) {
    Logger.log('Drive search warning for ' + meeting.title + ': ' + err.message);
  }

  return files;
}

function buildDriveKeywords_(meeting) {
  const candidates = [];
  if (meeting.accountName && meeting.accountName.length >= 3) {
    candidates.push(meeting.accountName);
  }
  meeting.externalDomains.forEach(function (d) {
    const base = d.split('.')[0];
    if (base && base.length >= 3 && candidates.indexOf(base) === -1) {
      candidates.push(base);
    }
  });
  return candidates.slice(0, 3);
}

function getDriveTypeLabel_(mimeType) {
  if (mimeType === 'application/vnd.google-apps.presentation') return 'Slides';
  if (mimeType === 'application/vnd.google-apps.spreadsheet') return 'Sheets';
  if (mimeType === 'application/vnd.google-apps.document') return 'Docs';
  return 'File';
}

/* ==========================================================================
 * 4. Action Items & Prep Insights (Gemini AI + Rule-Based Fallback)
 * ========================================================================== */

function extractRuleBasedInsights_(meeting, emails, userEmail) {
  const actions = [];
  const actionRegex = /(action item|follow[\s-]?up|next step|pending|please send|can you|todo|by friday|by monday|deadline)/i;

  emails.forEach(function (email) {
    const fromLower = (email.lastSender || '').toLowerCase();
    const isFromExternal = fromLower.indexOf(userEmail.toLowerCase()) === -1;

    if (isFromExternal) {
      actions.push('Reply/follow up on "' + email.subject + '" (last message from external on ' + email.lastDate + ').');
    }
    if (actionRegex.test(email.snippet)) {
      actions.push('Check open commitment mentioned in "' + email.subject + '".');
    }
  });

  if (actions.length === 0) {
    actions.push('No urgent open email threads detected — review the agenda and confirm next steps.');
  }

  const summary =
    emails.length > 0
      ? 'Latest touchpoint was "' + emails[0].subject + '" on ' + emails[0].lastDate + '.'
      : 'No recent email threads found in the last ' + CONFIG.LOOKBACK_DAYS + ' days.';

  return {
    summary: summary,
    actionItems: actions.slice(0, 4),
    poweredByAi: false,
  };
}

function generateGeminiInsights_(meeting, emails, files, apiKey) {
  const prompt = [
    'You are a concise executive prep assistant for customer-facing teams.',
    'Given the meeting details, recent email snippets, and related Drive files below, return JSON ONLY with keys:',
    '  "summary": a 1-2 sentence prep overview,',
    '  "actionItems": an array of up to 4 short, concrete open/pending action items or prep reminders.',
    '',
    'Meeting: ' + meeting.title + ' (' + meeting.startTime + ' - ' + meeting.endTime + ')',
    'Account: ' + meeting.accountName,
    'External attendees: ' +
      meeting.externalGuests
        .map(function (g) {
          return g.name + ' <' + g.email + '>';
        })
        .join(', '),
    'Recent Emails: ' + JSON.stringify(emails),
    'Related Drive Files: ' + JSON.stringify(files),
  ].join('\n');

  const url =
    'https://generativelanguage.googleapis.com/v1beta/models/' +
    CONFIG.GEMINI_MODEL +
    ':generateContent?key=' +
    encodeURIComponent(apiKey);

  try {
    const response = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { responseMimeType: 'application/json' },
      }),
      muteHttpExceptions: true,
    });

    if (response.getResponseCode() !== 200) {
      Logger.log('Gemini API returned ' + response.getResponseCode() + '; falling back to rule-based insights.');
      return extractRuleBasedInsights_(meeting, emails, Session.getActiveUser().getEmail());
    }

    const data = JSON.parse(response.getContentText());
    const text = data.candidates[0].content.parts[0].text;
    const parsed = JSON.parse(text);

    return {
      summary: parsed.summary || 'Ready for your upcoming meeting.',
      actionItems: Array.isArray(parsed.actionItems) ? parsed.actionItems.slice(0, 4) : [],
      poweredByAi: true,
    };
  } catch (err) {
    Logger.log('Gemini API error: ' + err.message);
    return extractRuleBasedInsights_(meeting, emails, Session.getActiveUser().getEmail());
  }
}

/* ==========================================================================
 * 5. Delivery: HTML Email & Optional Google Chat Webhook
 * ========================================================================== */

function buildHtmlEmail_(briefs, todayStr) {
  const cards = briefs
    .map(function (b) {
      const m = b.meeting;
      const attendeesHtml =
        m.externalGuests.length > 0
          ? m.externalGuests
              .map(function (g) {
                return escapeHtml_(g.name) + ' <span style="color:#5f6368;">(' + escapeHtml_(g.email) + ')</span>';
              })
              .join(', ')
          : 'Internal meeting';

      const actionsHtml = b.insights.actionItems
        .map(function (item) {
          return '<li style="margin-bottom:4px;">' + escapeHtml_(item) + '</li>';
        })
        .join('');

      const emailsHtml =
        b.emails.length > 0
          ? b.emails
              .map(function (e) {
                return (
                  '<li style="margin-bottom:6px;">' +
                  '<a href="' + e.url + '" style="color:#1a73e8;text-decoration:none;font-weight:600;">' +
                  escapeHtml_(e.subject) +
                  '</a>' +
                  ' <span style="color:#5f6368;font-size:12px;">(' + escapeHtml_(e.lastDate) + ')</span><br/>' +
                  '<span style="color:#3c4043;font-size:12px;">' + escapeHtml_(e.snippet) + '...</span>' +
                  '</li>'
                );
              })
              .join('')
          : '<li style="color:#5f6368;">No recent email touchpoints found.</li>';

      const filesHtml =
        b.files.length > 0
          ? b.files
              .map(function (f) {
                return (
                  '<li style="margin-bottom:4px;">' +
                  '<span style="background:#e8f0fe;color:#1967d2;padding:2px 6px;border-radius:4px;font-size:11px;font-weight:600;">' +
                  escapeHtml_(f.typeLabel) +
                  '</span> ' +
                  '<a href="' + f.url + '" style="color:#1a73e8;text-decoration:none;">' +
                  escapeHtml_(f.name) +
                  '</a>' +
                  ' <span style="color:#5f6368;font-size:12px;">(updated ' + escapeHtml_(f.lastUpdated) + ')</span>' +
                  '</li>'
                );
              })
              .join('')
          : '<li style="color:#5f6368;">No matching Slides, Sheets, or Docs found.</li>';

      return (
        '<div style="border:1px solid #dadce0;border-radius:10px;padding:18px;margin-bottom:18px;background:#ffffff;">' +
        '<div style="font-size:12px;font-weight:600;color:#1a73e8;text-transform:uppercase;letter-spacing:0.5px;">' +
        escapeHtml_(m.startTime) + ' – ' + escapeHtml_(m.endTime) + ' &bull; ' + escapeHtml_(m.accountName) +
        '</div>' +
        '<h2 style="margin:6px 0 8px 0;font-size:18px;color:#202124;">' + escapeHtml_(m.title) + '</h2>' +
        '<div style="font-size:13px;color:#3c4043;margin-bottom:12px;"><strong>Attendees:</strong> ' + attendeesHtml + '</div>' +
        '<div style="background:#f8f9fa;border-left:4px solid #1a73e8;padding:10px 12px;border-radius:4px;margin-bottom:12px;font-size:13px;">' +
        '<strong>Prep Overview:</strong> ' + escapeHtml_(b.insights.summary) +
        '</div>' +
        '<div style="font-size:13px;margin-bottom:10px;"><strong>Open / Pending Actions:</strong><ul style="margin:6px 0 0 18px;padding:0;">' +
        actionsHtml +
        '</ul></div>' +
        '<div style="font-size:13px;margin-bottom:10px;"><strong>Latest Email Touchpoints:</strong><ul style="margin:6px 0 0 18px;padding:0;">' +
        emailsHtml +
        '</ul></div>' +
        '<div style="font-size:13px;"><strong>Related Slides, Sheets &amp; Docs:</strong><ul style="margin:6px 0 0 18px;padding:0;">' +
        filesHtml +
        '</ul></div>' +
        '</div>'
      );
    })
    .join('');

  return (
    '<div style="font-family:Google Sans,Roboto,Arial,sans-serif;max-width:680px;margin:0 auto;color:#202124;padding:12px;">' +
    '<h1 style="font-size:22px;margin-bottom:4px;">Daily Pre-Meeting Brief</h1>' +
    '<p style="color:#5f6368;margin-top:0;margin-bottom:20px;">' +
    escapeHtml_(todayStr) + ' &bull; ' + briefs.length + ' upcoming ' + (briefs.length === 1 ? 'meeting' : 'meetings') +
    '</p>' +
    cards +
    '<p style="font-size:11px;color:#80868b;text-align:center;margin-top:24px;">Generated automatically by Daily Pre-Meeting Brief (Google Apps Script)</p>' +
    '</div>'
  );
}

function sendToGoogleChat_(briefs, todayStr, webhookUrl) {
  const lines = ['*Daily Pre-Meeting Brief — ' + todayStr + '* (' + briefs.length + ' meetings)\n'];

  briefs.forEach(function (b, idx) {
    const m = b.meeting;
    lines.push('*' + (idx + 1) + '. ' + m.startTime + ' – ' + m.endTime + ' | ' + m.title + '*');
    lines.push('• _Prep:_ ' + b.insights.summary);
    if (b.insights.actionItems.length > 0) {
      lines.push('• _Open Actions:_ ' + b.insights.actionItems[0]);
    }
    if (b.files.length > 0) {
      lines.push('• _Top Doc:_ <' + b.files[0].url + '|' + b.files[0].name + '> (' + b.files[0].typeLabel + ')');
    }
    lines.push('');
  });

  UrlFetchApp.fetch(webhookUrl, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ text: lines.join('\n') }),
    muteHttpExceptions: true,
  });
}

/* ==========================================================================
 * Utility Helpers
 * ========================================================================== */

function escapeQuery_(str) {
  return (str || '').replace(/"/g, '');
}

function escapeDriveLiteral_(str) {
  return (str || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}

function escapeHtml_(str) {
  return (str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
