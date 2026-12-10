/**
 * Monthly Competition & Challenge Scout
 * Crawls 11 target challenge pages + performs a grounded web search via Gemini API,
 * checks Google Calendar for duplicates, creates paired Prep + Live Competition blocks in CT,
 * and sends a monthly email summary via Gmail.
 */

const CONFIG = {
  TIMEZONE: 'America/Chicago',
  URLS: [
    { name: 'MEWC / Excel Esports (Main Schedule)', url: 'https://excel-esports.com/' },
    { name: 'MEWC / Excel Esports (USA Championship)', url: 'https://excel-esports.com/united-states/' },
    { name: 'Unstop (Competitions Directory)', url: 'https://unstop.com/competitions' },
    { name: 'Unstop (All Opportunities)', url: 'https://unstop.com/all-opportunities' },
    { name: 'Brabble.ai (Online Case Competitions)', url: 'https://brabble.ai/case-competitions/online' },
    { name: 'InnoCentive (Active Challenges)', url: 'https://www.innocentive.com/challenges/' },
    { name: 'Wazoku / InnoCentive Portal', url: 'https://www.wazoku.com/innocentive/' },
    { name: 'HeroX (Crowdsourcing Projects)', url: 'https://www.herox.com/crowdsourcing-projects' },
    { name: 'INTA Open Innovation Challenge', url: 'https://www.inta.org/inta-events/open-innovation-challenge/' },
    { name: 'Techstars Startup Weekend', url: 'https://www.techstars.com/communities/startup-weekend' },
    { name: 'Techstars Global Events Calendar', url: 'https://www.techstars.com/events' }
  ]
};

/**
 * Main entry point — run manually to test, or attach to a monthly time-driven trigger.
 */
function runMonthlyChallengeScout() {
  const scriptProperties = PropertiesService.getScriptProperties();
  const apiKey = scriptProperties.getProperty('LSCA Gemini API Key');
  if (!apiKey) {
    throw new Error('Missing GEMINI_API_KEY. Add it in Project Settings > Script Properties.');
  }

  const todayStr = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const currentMonth = todayStr.substring(0, 7);
  if (scriptProperties.getProperty('LAST_RUN_MONTH') === currentMonth) {
    Logger.log(`Aborted: Challenge Scout already ran for ${currentMonth}.`);
    return;
  }

  Logger.log(`Starting Challenge Scout run on ${todayStr}...`);

  // 1. Fetch readable text from the target URLs
  const crawledPages = CONFIG.URLS.map(site => {
    const text = fetchCleanText(site.url);
    Logger.log(`Fetched ${site.name}: ${text.length} chars`);
    return `=== SOURCE: ${site.name} (${site.url}) ===\n${text}\n`;
  }).join('\n');

  // 2. Ask Gemini (with Google Search grounding) to extract & discover qualifying events
  const events = extractQualifyingEvents(apiKey, crawledPages, todayStr);
  scriptProperties.setProperty('LAST_RUN_MONTH', currentMonth);
  Logger.log(`Gemini identified ${events.length} qualifying event(s).`);

  if (!events || events.length === 0) {
    Logger.log('No new qualifying events found.');
    sendMonthlySummaryEmail(todayStr, [], []);
    return;
  }

  // 3. Load existing calendar events up to at least 12 months or the furthest event date returned
  const calendar = CalendarApp.getDefaultCalendar();
  const now = new Date();
  let checkEnd = new Date(now.getTime() + 365 * 24 * 60 * 60 * 1000);
  events.forEach(ev => {
    [ev.end_date, ev.start_date, ev.prep_date].forEach(dateStr => {
      if (dateStr) {
        const parsed = parseCtDateOnly(dateStr);
        // Add 2 days to cover all-day exclusive end dates and timezone offsets
        const bufferedEnd = new Date(parsed.getTime() + 2 * 24 * 60 * 60 * 1000);
        if (!isNaN(bufferedEnd.getTime()) && bufferedEnd.getTime() > checkEnd.getTime()) {
          checkEnd = bufferedEnd;
        }
      }
    });
  });
  const existingEvents = calendar.getEvents(now, checkEnd);
  const existingTitles = existingEvents.map(e => e.getTitle().toLowerCase());

  // 4. Schedule paired blocks for each non-duplicate event
  const scheduledEvents = [];
  const skippedEvents = [];
  events.forEach(ev => {
    const liveTitle = `[COMPETITION] ${ev.event_name} (${ev.platform})`;
    const prepTitle = `[PREP / REGISTER] ${ev.event_name} (${ev.platform})`;

    // Duplicate check: skip if exact prefix+name or core event name is already on calendar
    const isDuplicate = existingTitles.some(t =>
      t.includes(ev.event_name.toLowerCase()) ||
      t === liveTitle.toLowerCase() ||
      t === prepTitle.toLowerCase()
    );

    if (isDuplicate) {
      skippedEvents.push(ev);
      Logger.log(`SKIPPED (Already Scheduled): ${ev.event_name}`);
      return;
    }

    schedulePairedBlocks(calendar, ev, prepTitle, liveTitle);
    scheduledEvents.push(ev);
    Logger.log(`SCHEDULED: ${ev.event_name}`);
  });

  Logger.log(`Finished. Created paired blocks for ${scheduledEvents.length} new event(s).`);
  sendMonthlySummaryEmail(todayStr, scheduledEvents, skippedEvents);
}

/**
 * Sends a monthly email summary and replies in the same thread with an HTML digest.
 */
function sendMonthlySummaryEmail(todayStr, scheduledEvents, skippedEvents) {
  const recipient = Session.getEffectiveUser().getEmail();
  if (!recipient) {
    Logger.log('Skipped email summary: could not determine recipient email.');
    return;
  }

  const subject = `Monthly Challenge Scout Summary (${todayStr}) - ${scheduledEvents.length} Scheduled`;
  const lines = [
    `Monthly Challenge Scout Run Date: ${todayStr} (${CONFIG.TIMEZONE})`,
    `Newly Scheduled: ${scheduledEvents.length}`,
    `Skipped (Already on Calendar): ${skippedEvents.length}`,
    ''
  ];

  if (scheduledEvents.length > 0) {
    lines.push('=== NEWLY SCHEDULED EVENTS ===');
    scheduledEvents.forEach(ev => {
      lines.push(`- ${ev.event_name} (${ev.platform})`);
      lines.push(`  Prep Alert: ${ev.prep_date} | Start: ${ev.start_date}`);
      lines.push(`  URL: ${ev.url}`);
      lines.push(`  Summary: ${ev.summary || 'N/A'}`);
      lines.push('');
    });
  } else {
    lines.push('No new qualifying events were scheduled during this run.');
    lines.push('');
  }

  if (skippedEvents.length > 0) {
    lines.push('=== SKIPPED (ALREADY SCHEDULED) ===');
    skippedEvents.forEach(ev => {
      lines.push(`- ${ev.event_name} (${ev.platform})`);
    });
  }

  const plainBody = lines.join('\n');
  // Send via createDraft().send() so we get the sent GmailMessage and its thread immediately
  const sentMessage = GmailApp.createDraft(recipient, subject, plainBody).send();
  const htmlBody = buildHtmlDigest(todayStr, scheduledEvents, skippedEvents);
  sentMessage.getThread().reply(plainBody, { htmlBody: htmlBody });

  Logger.log(`Sent monthly summary email and HTML digest reply to ${recipient}.`);
}

/**
 * Builds an HTML-formatted digest of scheduled and skipped events.
 */
function buildHtmlDigest(todayStr, scheduledEvents, skippedEvents) {
  const scheduledHtml = scheduledEvents.length > 0
    ? scheduledEvents.map(ev => {
        const safeUrl = escapeHtml(ev.url || '');
        const urlMarkup = safeUrl
          ? `<a href="${safeUrl}" style="color:#1a73e8;text-decoration:none;">${safeUrl}</a>`
          : 'N/A';
        return `
          <div style="border:1px solid #dadce0;border-radius:8px;padding:14px 16px;margin-bottom:12px;background:#ffffff;">
            <div style="font-size:16px;font-weight:600;color:#202124;margin-bottom:6px;">
              ${escapeHtml(ev.event_name)} <span style="font-weight:400;color:#5f6368;">(${escapeHtml(ev.platform)})</span>
            </div>
            <div style="font-size:13px;color:#3c4043;margin-bottom:6px;">
              <strong>Prep Alert:</strong> ${escapeHtml(ev.prep_date)} &nbsp;|&nbsp; <strong>Start:</strong> ${escapeHtml(ev.start_date)}
            </div>
            <div style="font-size:13px;margin-bottom:8px;word-break:break-all;">
              <strong>URL:</strong> ${urlMarkup}
            </div>
            <div style="font-size:13px;color:#3c4043;line-height:1.45;">
              <strong>Summary:</strong> ${escapeHtml(ev.summary || 'N/A')}
            </div>
          </div>`;
      }).join('')
    : '<p style="color:#5f6368;font-size:14px;">No new qualifying events were scheduled during this run.</p>';

  const skippedHtml = skippedEvents.length > 0
    ? `
      <h3 style="font-size:15px;color:#202124;margin:20px 0 8px;">Skipped (Already Scheduled)</h3>
      <ul style="margin:0;padding-left:20px;color:#3c4043;font-size:13px;line-height:1.6;">
        ${skippedEvents.map(ev => `<li>${escapeHtml(ev.event_name)} (${escapeHtml(ev.platform)})</li>`).join('')}
      </ul>`
    : '';

  return `
    <div style="font-family:Arial,Helvetica,sans-serif;max-width:680px;margin:0 auto;color:#202124;">
      <h2 style="font-size:18px;margin:0 0 8px;color:#202124;">Monthly Challenge Scout Digest</h2>
      <p style="font-size:13px;color:#5f6368;margin:0 0 16px;">
        Run Date: ${escapeHtml(todayStr)} (${escapeHtml(CONFIG.TIMEZONE)}) &nbsp;|&nbsp;
        Newly Scheduled: <strong>${scheduledEvents.length}</strong> &nbsp;|&nbsp;
        Skipped: <strong>${skippedEvents.length}</strong>
      </p>
      <h3 style="font-size:15px;color:#202124;margin:0 0 10px;">Newly Scheduled Events</h3>
      ${scheduledHtml}
      ${skippedHtml}
    </div>`;
}

/**
 * Escapes special HTML characters for safe email rendering.
 */
function escapeHtml(value) {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Fetches HTML from a URL and strips scripts/styles/tags into plain text.
 */
function fetchCleanText(url) {
  try {
    const response = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; GoogleAppsScript)' }
    });
    if (response.getResponseCode() !== 200) {
      return `[Unable to fetch directly — HTTP ${response.getResponseCode()}. Use Google Search to check this platform.]`;
    }
    let html = response.getContentText();
    html = html.replace(/<script[\s\S]*?<\/script>/gi, ' ')
               .replace(/<style[\s\S]*?<\/style>/gi, ' ')
               .replace(/<[^>]+>/g, ' ')
               .replace(/\s+/g, ' ')
               .trim();
    return html.substring(0, 12000); // Cap per-site text so all 11 URLs fit comfortably in the prompt
  } catch (err) {
    return `[Fetch error: ${err.message}. Use Google Search to check this platform.]`;
  }
}

/**
 * Calls the Gemini API with Google Search grounding to parse crawled pages AND discover
 * additional matching competitions across the broader web.
 */
function extractQualifyingEvents(apiKey, crawledPages, todayStr) {
  const BASE_URL = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent';

  const prompt = `
Today's date is ${todayStr} (Central Time, America/Chicago).

Analyze the crawled website content below AND actively use Google Search to check those 7 platforms (especially dynamic listings on Unstop, HeroX, InnoCentive, Brabble.ai, MEWC, INTA, Techstars) plus discover any other active or upcoming competitions on the broader web.

In addition to your standard web discovery searches, explicitly execute targeted Google Search queries covering these exact platform patterns—especially for JavaScript-rendered sites like Unstop and HeroX where UrlFetchApp cannot execute client-side scripts, and multi-round schedules like MEWC:
- site:excel-esports.com "Road to Las Vegas" OR "Schedule" OR "Battle" OR "USA Excel Championship" OR "Qualification Round"
- site:fmworldcup.com "Financial Modeling World Cup" OR "MEWC" schedule
- site:unstop.com/competitions "Everyone can apply" OR "Working Professionals" ("case" OR "strategy" OR "product")
- site:brabble.ai "case" OR "strategy" "online"
- site:innocentive.com/challenges "Award" OR "Closing date"
- site:herox.com/crowdsourcing-projects "Open for Submissions"
- site:inta.org "Open Innovation Challenge"
- site:techstars.com "Startup Weekend" ("online" OR "virtual")

Strictly filter for events that meet ALL criteria:
1. Open to independent adult entrants (NO university or corporate enrollment requirement and NO youth or upper age limit).
2. 100% virtual/online participation.
3. Focused on logical reasoning, quantitative modeling, business strategy, or early-stage startup pitching.
4. Start date and registration deadline are strictly in the future (after ${todayStr}).

Return ONLY a valid JSON array (no markdown fences, no commentary) where each object has these exact keys:
- "event_name": string (clean official name of the competition)
- "platform": string (e.g., "MEWC", "Unstop", "HeroX", etc.)
- "url": string (direct registration or event URL)
- "prep_date": string ("YYYY-MM-DD" — 21 days before start_date or registration_deadline, whichever is earlier; if that date is on or before ${todayStr}, use tomorrow's date)
- "start_date": string ("YYYY-MM-DD")
- "start_time_ct": string ("HH:MM" in 24-hour Central Time, or "" if specific hours are not published)
- "end_date": string ("YYYY-MM-DD" — same as start_date for single-day events, or final day for multi-day sprints)
- "end_time_ct": string ("HH:MM" in 24-hour Central Time, or "" if specific hours are not published)
- "is_all_day": boolean (true if exact start/end hours are not published)
- "summary": string (entry eligibility, prize pool if listed, and key submission rules)

CRAWLED CONTENT:
${crawledPages}
`;

  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    tools: [{ google_search: {} }], // Enables live web search beyond the fetched pages
    generationConfig: {
      temperature: 0.1,
      maxOutputTokens: 16384
    }
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-goog-api-key': apiKey
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  let res;
  try {
    res = UrlFetchApp.fetch(BASE_URL, options);
  } catch (err) {
    throw new Error(`Gemini API request failed: ${err.message}`);
  }

  const code = res.getResponseCode();
  if (code !== 200) {
    let errMsg = res.getContentText();
    try {
      const errJson = JSON.parse(errMsg);
      if (errJson.error && errJson.error.message) {
        errMsg = errJson.error.message;
      }
    } catch (e) {}
    throw new Error(`Gemini API Error (${code}): ${errMsg}`);
  }

  const json = JSON.parse(res.getContentText());

  if (json.error) {
    throw new Error(`Gemini API Error: ${json.error.message}`);
  }

  const candidate = json.candidates && json.candidates[0];
  const parts = candidate && candidate.content && candidate.content.parts ? candidate.content.parts : [];
  const rawText = parts.filter(p => p.text && !p.thought).map(p => p.text).join('') || '[]';
  const cleanedJson = rawText.replace(/```json/gi, '').replace(/```/g, '').trim();

  try {
    return JSON.parse(cleanedJson);
  } catch (e) {
    const finishReason = candidate && candidate.finishReason ? candidate.finishReason : 'unknown';
    Logger.log(`Failed to parse Gemini JSON output (finishReason: ${finishReason}): ${rawText}`);
    return [];
  }
}

/**
 * Creates Event 1 (9:00-10:00 AM CT Prep/Register alert) and Event 2 (Live Competition block).
 */
function schedulePairedBlocks(calendar, ev, prepTitle, liveTitle) {
  // Event 1: Advance Prep & Registration Alert (9:00 AM - 10:00 AM CT)
  const prepStart = parseCtDateTime(ev.prep_date, '09:00');
  const prepEnd = parseCtDateTime(ev.prep_date, '10:00');
  const prepDesc = `Registration & Prep Alert for ${ev.event_name}\n\nURL: ${ev.url}\n\nDetails & Rules:\n${ev.summary}`;

  const prepEvent = calendar.createEvent(prepTitle, prepStart, prepEnd, {
    description: prepDesc,
    location: ev.url
  });
  prepEvent.setColor(CalendarApp.EventColor.GRAY);

  // Event 2: Live Competition Block
  const liveDesc = `Live Competition Portal: ${ev.url}\n\nSummary & Submission Rules:\n${ev.summary}`;

  if (ev.is_all_day || !ev.start_time_ct) {
    const startDay = parseCtDateOnly(ev.start_date);
    // Google Calendar all-day end dates are exclusive, so add 1 day to end_date
    const endDayInclusive = parseCtDateOnly(ev.end_date || ev.start_date);
    const endDayExclusive = new Date(endDayInclusive.getTime() + 24 * 60 * 60 * 1000);
    const liveEvent = calendar.createAllDayEvent(liveTitle, startDay, endDayExclusive, {
      description: liveDesc,
      location: ev.url
    });
    liveEvent.setColor(CalendarApp.EventColor.GRAY);
  } else {
    const liveStart = parseCtDateTime(ev.start_date, ev.start_time_ct);
    const liveEnd = parseCtDateTime(ev.end_date || ev.start_date, ev.end_time_ct || ev.start_time_ct);
    // Fallback to +2 hours if end time equals start time
    if (liveEnd.getTime() <= liveStart.getTime()) {
      liveEnd.setHours(liveStart.getHours() + 2);
    }
    const liveEvent = calendar.createEvent(liveTitle, liveStart, liveEnd, {
      description: liveDesc,
      location: ev.url
    });
    liveEvent.setColor(CalendarApp.EventColor.GRAY);
  }
}

function parseCtDateTime(dateStr, timeStr) {
  // Constructs an ISO string with explicit Central Time offset handling via Utilities
  const [year, month, day] = dateStr.split('-').map(Number);
  const [hour, minute] = timeStr.split(':').map(Number);
  const d = new Date(year, month - 1, day, hour, minute, 0);
  const formatted = Utilities.formatDate(d, CONFIG.TIMEZONE, "yyyy-MM-dd'T'HH:mm:ssXXX");
  return new Date(formatted);
}

function parseCtDateOnly(dateStr) {
  const [year, month, day] = dateStr.split('-').map(Number);
  return new Date(year, month - 1, day, 12, 0, 0);
}

/**
 * Clears the LAST_RUN_MONTH lock so runMonthlyChallengeScout() can be re-run manually during testing.
 */
function resetLastRunMonth() {
  PropertiesService.getScriptProperties().deleteProperty('LAST_RUN_MONTH');
  Logger.log('Cleared LAST_RUN_MONTH. You can now re-run runMonthlyChallengeScout().');
}

/**
 * Sends a sample email thread (plain-text summary + HTML digest reply) for previewing formatting
 * without calling the Gemini API or creating calendar events.
 */
function testSendMonthlySummaryEmail() {
  const todayStr = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const sampleScheduled = [
    {
      event_name: 'MEWC Qualification Round Sample',
      platform: 'MEWC',
      url: 'https://excel-esports.com/',
      prep_date: '2027-01-10',
      start_date: '2027-01-31',
      summary: 'Open to independent adult entrants worldwide. 100% virtual Excel modeling battle; $10,000 prize pool.'
    },
    {
      event_name: 'Global Strategy Case Sprint',
      platform: 'Unstop',
      url: 'https://unstop.com/competitions',
      prep_date: '2027-01-15',
      start_date: '2027-02-05',
      summary: 'Open to working professionals and independent participants. Submit a 5-slide strategy deck online.'
    }
  ];
  const sampleSkipped = [
    {
      event_name: 'Open Innovation Crowdsourcing Sprint',
      platform: 'HeroX'
    }
  ];

  sendMonthlySummaryEmail(todayStr, sampleScheduled, sampleSkipped);
  console.log('Sample monthly summary email and HTML digest reply sent.');
}

/**
 * Installs a recurring monthly trigger for runMonthlyChallengeScout() on the 1st of every month
 * between 8:00 AM and 9:00 AM Central Time.
 */
// ⚠️ Deletes existing runMonthlyChallengeScout triggers to avoid duplicate runs -
// verify you don't need any of them (e.g., one on another schedule).
function installTriggers() {
  const handler = 'runMonthlyChallengeScout';
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === handler)
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger(handler)
    .timeBased()
    .onMonthDay(1)
    .atHour(8)
    .inTimezone(CONFIG.TIMEZONE)
    .create();

  console.log('Installed monthly trigger for runMonthlyChallengeScout (1st of month, 8-9 AM CT).');
}
