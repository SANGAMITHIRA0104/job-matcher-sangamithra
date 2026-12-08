#!/usr/bin/env node
'use strict';

/**
 * Daily job matcher.
 *
 * 1. Searches LinkedIn's public job pages (last 48 hours) for the configured roles/locations.
 * 2. Falls back to the Apify LinkedIn scraper when direct LinkedIn is rate-limited.
 * 3. Discovers more postings through an Apify Google web search (career sites + LinkedIn).
 * 4. Opens each new job, reads its schema.org JobPosting data.
 * 5. Scores it against profile.json using the 70/15/10/5 rule.
 * 6. Appends new rows to data/jobs.xlsx and data/jobs.csv.
 *
 * Usage:
 *   node index.js
 *   node index.js --dry-run
 *   node index.js --max-details=10
 *
 * Environment:
 *   JOB_SOURCE=both|linkedin|web|apify
 *   APIFY_TOKEN=apify_api_...
 */

const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const ROOT = __dirname;
const config = JSON.parse(fs.readFileSync(path.join(ROOT, 'config.json'), 'utf8'));
const profile = JSON.parse(fs.readFileSync(path.join(ROOT, 'profile.json'), 'utf8'));

if (process.env.POSTED_WITHIN_HOURS) {
  config.postedWithinHours = Number(process.env.POSTED_WITHIN_HOURS);
}

const args = process.argv.slice(2);
const DRY_RUN = args.includes('--dry-run');
const maxArg = args.find((a) => a.startsWith('--max-details='));
const MAX_DETAILS = maxArg ? Number(maxArg.split('=')[1]) : Infinity;
const DETAIL_LIMIT = Number.isFinite(MAX_DETAILS)
  ? MAX_DETAILS
  : Number(config.maxDetailsPerRun) || 60;

const NOW = new Date();
const PROFILE_SKILLS = new Set(profile.skills);
const CANDIDATE_YEARS = Number(profile.yearsExperience) || 0;

// Hard wall-clock budget for the whole fetch phase. GitHub Actions cancels a
// job after its timeout, which loses all progress; stopping early lets the run
// still write the Excel, save seen IDs and send Telegram.
const RUN_BUDGET_MINUTES = Math.max(
  1,
  Number(process.env.RUN_BUDGET_MINUTES || config.runBudgetMinutes || 20),
);
const RUN_DEADLINE = NOW.getTime() + RUN_BUDGET_MINUTES * 60000;
let budgetWarned = false;

function timeLeftMs() {
  return Math.max(0, RUN_DEADLINE - Date.now());
}

function outOfTime(stage) {
  if (Date.now() < RUN_DEADLINE) return false;
  if (!budgetWarned) {
    budgetWarned = true;
    log(
      `Run budget (${RUN_BUDGET_MINUTES} min) reached${stage ? ` during ${stage}` : ''}; ` +
        'stopping new work so the run can finish and save state.',
    );
  }
  return true;
}

// Accept both the old string form and the new list form.
const PREFERRED_LOCATIONS = (
  Array.isArray(profile.preferredLocation)
    ? profile.preferredLocation
    : String(profile.preferredLocation || '').split(',')
)
  .map((value) => normalizeLocation(value))
  .map((value) => (value === 'bangalore' ? 'bengaluru' : value))
  .filter(Boolean);

if (!PREFERRED_LOCATIONS.length) {
  PREFERRED_LOCATIONS.push('chennai', 'coimbatore', 'madurai', 'bengaluru', 'tamil nadu');
}

const PATHS = {
  xlsx: path.join(ROOT, config.output.xlsx),
  csv: path.join(ROOT, config.output.csv),
  seen: path.join(ROOT, config.output.seen),
  logs: path.join(ROOT, config.output.logs),
};

for (const p of [path.dirname(PATHS.xlsx), path.dirname(PATHS.csv), path.dirname(PATHS.seen), PATHS.logs]) {
  fs.mkdirSync(p, { recursive: true });
}

/* ------------------------------------------------------------------ */
/* Logging                                                             */
/* ------------------------------------------------------------------ */

function log(...parts) {
  const line = `[${new Date().toISOString()}] ${parts.join(' ')}`;
  console.log(line);
  try {
    fs.appendFileSync(path.join(PATHS.logs, `${NOW.toISOString().slice(0, 10)}.log`), line + '\r\n');
  } catch (_) {
    /* logging must never break the run */
  }
}

/* ------------------------------------------------------------------ */
/* Small utilities                                                     */
/* ------------------------------------------------------------------ */

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function clean(value) {
  return String(value || '')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&nbsp;/g, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function stripHtml(html) {
  return String(html || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|li|ul|ol|div|h\d)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&nbsp;/g, ' ')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n\s*\n+/g, '\n')
    .trim();
}

function csvCell(value) {
  const text = String(value == null ? '' : value);
  return /[",\n\r]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

function parseCsv(text) {
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else if (ch !== '\r') {
      field += ch;
    }
  }

  if (field.length || row.length) {
    row.push(field);
    rows.push(row);
  }

  return rows;
}

/* ------------------------------------------------------------------ */
/* HTTP                                                                */
/* ------------------------------------------------------------------ */

const USER_AGENTS = [
  'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
  'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36',
  'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
];

async function fetchText(url, { tries = 3, referer = 'https://www.linkedin.com/jobs/' } = {}) {
  for (let attempt = 0; attempt < tries; attempt++) {
    if (outOfTime('LinkedIn requests')) return null;
    try {
      const response = await fetch(url, {
        headers: {
          'user-agent': USER_AGENTS[Math.floor(Math.random() * USER_AGENTS.length)],
          'accept-language': 'en-US,en;q=0.9',
          accept: 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
          referer,
        },
        signal: AbortSignal.timeout(Math.max(4000, Math.min(15000, timeLeftMs()))),
      });

      if (response.status === 429 || response.status === 999 || response.status >= 500) {
        const wait = 2500 * Math.pow(2, attempt);
        log(`HTTP ${response.status} - waiting ${wait}ms (${url.slice(0, 90)})`);
        await sleep(wait);
        continue;
      }

      if (!response.ok) {
        log(`HTTP ${response.status} - skipping ${url.slice(0, 90)}`);
        return null;
      }

      return await response.text();
    } catch (error) {
      log(`Request error (${error.message}) - attempt ${attempt + 1}`);
      await sleep(1500 * (attempt + 1));
    }
  }
  return null;
}

async function fetchJson(url, { tries = 3, referer = '' } = {}) {
  for (let attempt = 0; attempt < tries; attempt++) {
    if (outOfTime('JSON requests')) return null;
    try {
      const headers = {
        accept: 'application/json',
        'user-agent': USER_AGENTS[Math.floor(Math.random() * USER_AGENTS.length)],
      };
      if (referer) headers.referer = referer;

      const response = await fetch(url, {
        headers,
        signal: AbortSignal.timeout(Math.max(4000, Math.min(15000, timeLeftMs()))),
      });

      if (response.status === 429 || response.status >= 500) {
        const wait = 2000 * Math.pow(2, attempt);
        log(`HTTP ${response.status} - waiting ${wait}ms (${url.slice(0, 90)})`);
        await sleep(wait);
        continue;
      }

      if (!response.ok) {
        log(`HTTP ${response.status} - skipping ${url.slice(0, 90)}`);
        return null;
      }

      return await response.json();
    } catch (error) {
      log(`Request error (${error.message}) - attempt ${attempt + 1}`);
      await sleep(1500 * (attempt + 1));
    }
  }
  return null;
}

/* ------------------------------------------------------------------ */
/* LinkedIn search + job detail                                        */
/* ------------------------------------------------------------------ */

const ROLE_RE =
  /(\bsap\b|\babap\b|\bc4c\b|business\s+by\s*design|\bbyd\b|cloud\s+for\s+customer|\berp\b|production\s+support|application\s+support|incident\s+management|servicenow|service\s+now|packaged\s+application)/i;
const TITLE_EXCLUDE =
  /(intern|trainee|architect|principal|director|manager|salesforce|\bsales\b|java|python|\.net|c#|c\+\+|golang|devops|\bsre\b|\bqa\b|test\s+engineer|technician|firmware|embedded|data\s+engineer|machine\s+learning|\bai\b|\bml\b|vice\s*president|\bvp\b|\bavp\b)/i;

// A job must mention at least one real SAP skill. Generic words such as
// "application support" or "incident management" alone must not pass, otherwise
// non-SAP support roles score 100 and fill the Excel.
const CORE_RE =
  /(\bsap\b|\babap\b|\bc4c\b|business\s+by\s*design|\bbyd\b|cloud\s+for\s+customer)/i;

function parseCards(html, { remote = false } = {}) {
  const cards = [];
  const cardRe = /<li>\s*([\s\S]*?)<\/li>/g;
  let match;
  while ((match = cardRe.exec(html))) {
    const block = match[1];
    const id = (block.match(/urn:li:jobPosting:(\d+)/) || [])[1];
    if (!id) continue;

    const title = (block.match(/base-search-card__title[^>]*>\s*([\s\S]*?)\s*<\/h3>/) || [])[1] || '';
    const company = (block.match(/base-search-card__subtitle[\s\S]*?>\s*([\s\S]*?)\s*<\/a>/) || [])[1] || '';
    const location = (block.match(/job-search-card__location[^>]*>\s*([\s\S]*?)\s*<\/span>/) || [])[1] || '';
    const time = block.match(/<time[^>]*datetime="([^"]+)"[^>]*>\s*([\s\S]*?)\s*<\/time>/) || [];
    const href = block.match(/href="([^"]*linkedin\.com\/jobs\/view\/[^"?]+)/);
    const link = href
      ? href[1].startsWith('/')
        ? `https://www.linkedin.com${href[1]}`
        : href[1]
      : '';

    cards.push({
      id,
      title: clean(title),
      company: clean(company),
      location: clean(location),
      postedText: clean(time[2] || ''),
      postedDate: time[1] || '',
      link,
      source: 'LinkedIn',
      remote,
    });
  }
  return cards;
}

async function searchAll() {
  const found = new Map();
  let consecutiveFailures = 0;
  const pagesPerQuery = Math.max(1, Number(config.linkedinPagesPerQuery) || 2);
  const cutoff = NOW.getTime() - config.postedWithinHours * 3600000;

  const queries = config.locations.map((location) => ({ location, remote: false }));
  if (config.remoteSearch && isRemotePreferred()) {
    queries.push({ location: config.remoteLocation || 'India', remote: true });
  }

  outer: for (const role of config.roles) {
    for (const query of queries) {
      for (let page = 0; page < pagesPerQuery; page++) {
        if (outOfTime('LinkedIn search')) break outer;
        // The guest endpoint returns 10 cards per request and is far less
        // aggressively throttled than the public /jobs/search HTML page.
        const url =
          'https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search?keywords=' +
          encodeURIComponent(role) +
          '&location=' +
          encodeURIComponent(query.location) +
          '&f_TPR=r' +
          Math.round(config.postedWithinHours * 3600) +
          (query.remote ? '&f_WT=2' : '') +
          '&start=' +
          page * 10;

        const label = `${role} / ${query.location}${query.remote ? ' (remote)' : ''}`;
        const html = await fetchText(url, { referer: 'https://www.linkedin.com/jobs/' });
        if (!html) {
          consecutiveFailures++;
          log(`Search failed: ${label} (start ${page * 10})`);
          if (consecutiveFailures >= 3) {
            log(
              'LinkedIn is throttling this IP (429/999). Stopping direct LinkedIn for this run. ' +
                'The Apify LinkedIn scraper or the web-search source can cover it.',
            );
            break outer;
          }
          break;
        }

        consecutiveFailures = 0;
        const cards = parseCards(html, { remote: query.remote });
        let added = 0;
        for (const card of cards) {
          if (!found.has(card.id)) {
            found.set(card.id, card);
            added++;
          }
        }

        const newest = cards
          .map((card) => new Date(card.postedDate).getTime())
          .filter((time) => !Number.isNaN(time))
          .sort((a, b) => b - a)[0];

        log(`Search ${label} p${page + 1}: ${cards.length} cards, ${added} new`);

        if (cards.length < 10) break;
        if (newest && newest < cutoff) break;
        await sleep(config.searchDelayMs || config.requestDelayMs);
      }

      await sleep(config.searchDelayMs || config.requestDelayMs);
    }
  }

  return [...found.values()];
}

function extractJobPosting(html) {
  const scriptRe =
    /<script[^>]*type=["']application\/ld\+json[^"']*["'][^>]*>([\s\S]*?)<\/script>/gi;

  for (const match of html.matchAll(scriptRe)) {
    try {
      const parsed = JSON.parse(match[1]);
      const nodes = Array.isArray(parsed)
        ? parsed
        : Array.isArray(parsed['@graph'])
          ? parsed['@graph']
          : [parsed];

      for (const node of nodes) {
        if (!node) continue;
        if (node['@type'] === 'JobPosting') return node;
        if (Array.isArray(node['@type']) && node['@type'].includes('JobPosting')) return node;
      }
    } catch (_) {
      /* ignore malformed blocks */
    }
  }
  return null;
}

function parseRelativeDate(text) {
  const value = String(text || '').toLowerCase();
  const match = value.match(/(\d+)\s*(minute|hour|day|week|month)s?\s+ago/);
  if (!match) return '';
  const units = {
    minute: 60000,
    hour: 3600000,
    day: 86400000,
    week: 604800000,
    month: 2592000000,
  };
  return new Date(NOW.getTime() - Number(match[1]) * units[match[2]]).toISOString();
}

function htmlText(value) {
  return clean(String(value || '').replace(/<[^>]+>/g, ' '));
}

// LinkedIn returns HTTP 999 for /jobs/view pages, but the guest jobPosting API
// still serves the full detail markup. Parse the top card plus description.
function parseLinkedInGuestDetail(html, card, id) {
  const pick = (re) => {
    const match = html.match(re);
    return match ? htmlText(match[1]) : '';
  };

  const title =
    pick(/<h1[^>]*class=["'][^"']*top-?card[^"']*["'][^>]*>([\s\S]*?)<\/h1>/i) ||
    pick(/<h2[^>]*class=["'][^"']*top-?card[^"']*["'][^>]*>([\s\S]*?)<\/h2>/i) ||
    pick(/<h1[^>]*>([\s\S]*?)<\/h1>/i) ||
    card.title;
  const company =
    pick(/class=["'][^"']*topcard__org-name-link[^"']*["'][^>]*>([\s\S]*?)<\/a>/i) ||
    card.company;
  const location =
    pick(/class=["'][^"']*topcard__flavor--bullet[^"']*["'][^>]*>([\s\S]*?)<\/span>/i) ||
    pick(/class=["'][^"']*topcard__flavor[^"']*["'][^>]*>([\s\S]*?)<\/span>/i) ||
    card.location;
  const postedText =
    pick(/class=["'][^"']*posted-time-ago__text[^"']*["'][^>]*>([\s\S]*?)<\/span>/i) ||
    card.postedText;

  const descriptionMatch = html.match(
    /<div[^>]*class=["'][^"']*(?:description__text|show-more-less-html__markup)[^"']*["'][^>]*>([\s\S]*?)<\/div>/i,
  );
  const description = stripHtml(descriptionMatch ? descriptionMatch[1] : '');

  const criteria = {};
  const criteriaRe =
    /description__job-criteria-subheader[^>]*>([\s\S]*?)<\/h3>[\s\S]*?description__job-criteria-text[^>]*>([\s\S]*?)<\/span>/gi;
  for (const match of html.matchAll(criteriaRe)) {
    criteria[htmlText(match[1]).toLowerCase()] = htmlText(match[2]);
  }

  let apply = 'Unknown';
  if (/apply-link-offsite/i.test(html)) apply = 'No';
  else if (/apply-link-onsite|easy\s*apply/i.test(html)) apply = 'Yes';

  const salaryMatch = html.match(
    /class=["'][^"']*compensation__salary[^"']*["'][^>]*>([\s\S]*?)<\/span>/i,
  );

  return {
    ...card,
    id,
    title: title || card.title,
    company: company || card.company,
    companyLinkedIn: '',
    description,
    datePosted: card.postedDate || parseRelativeDate(postedText),
    postedText,
    validThrough: '',
    employmentType: criteria['employment type'] || '',
    experienceMonths: null,
    salary: null,
    cardSalary: salaryMatch ? htmlText(salaryMatch[1]) : card.cardSalary,
    jobLocation: location || card.location,
    apply,
    source: card.source || 'LinkedIn',
  };
}

async function fetchLinkedInDetail(card) {
  const fromLink = String(card.link || '').match(/\/jobs\/view\/(?:[^/?#]+-)?(\d{6,})/);
  const fromId = String(card.id || '').match(/^(\d{6,})$/);
  const id = (fromLink && fromLink[1]) || (fromId && fromId[1]);
  if (!id) return null;

  const html = await fetchText(
    `https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/${id}`,
    { tries: 2, referer: 'https://www.linkedin.com/jobs/' },
  );
  if (!html) return null;

  const detail = parseLinkedInGuestDetail(html, card, id);
  return detail && detail.description ? detail : null;
}

async function fetchGreenhouseDetail(card) {
  const match = card.link.match(/greenhouse\.io\/([^/]+)\/jobs\/(\d+)/i);
  if (!match) return null;

  const [, board, jobId] = match;
  const data = await fetchJson(
    `https://boards-api.greenhouse.io/v1/boards/${encodeURIComponent(board)}/jobs/${encodeURIComponent(jobId)}?questions=false`,
    { tries: 2 },
  );
  if (!data || !data.title) return null;

  return {
    ...card,
    title: clean(data.title),
    company: clean(data.company_name || board.replace(/[-_]/g, ' ')),
    companyLinkedIn: '',
    description: stripHtml(data.content || ''),
    datePosted: data.first_published || data.updated_at || card.postedDate,
    validThrough: data.application_deadline || '',
    employmentType: '',
    experienceMonths: null,
    salary: null,
    jobLocation: clean((data.location && data.location.name) || card.location),
    apply: 'No',
    link: data.absolute_url || card.link,
    source: card.source || 'Web search',
  };
}

async function fetchDetail(card) {
  if (outOfTime('job detail fetch')) return null;
  if (/greenhouse\.io\/[^/]+\/jobs\/\d+/i.test(card.link)) {
    const greenhouse = await fetchGreenhouseDetail(card);
    if (greenhouse) return greenhouse;
  }

  // LinkedIn /jobs/view pages return HTTP 999. The guest API serves the same
  // detail (title, company, location, description) and is far less blocked.
  if (
    /linkedin\.com\/jobs\//i.test(card.link || '') ||
    /^\d{6,}$/.test(String(card.id || ''))
  ) {
    const linkedin = await fetchLinkedInDetail(card);
    if (linkedin) return linkedin;
    log(`LinkedIn detail unavailable: ${card.company} - ${card.title}`);
    // /jobs/view returns HTTP 999 for guest requests, so trying it only wastes
    // the time budget.
    return null;
  }

  const html = await fetchText(card.link, { tries: 2 });
  if (!html) return null;

  const posting = extractJobPosting(html);
  if (!posting) {
    log(`No JobPosting JSON-LD: ${card.company} - ${card.title}`);
    return null;
  }

  let apply = 'Unknown';
  if (/apply-link-offsite/i.test(html)) apply = 'No';
  else if (/apply-link-onsite|easy\s*apply/i.test(html)) apply = 'Yes';

  const locationNode = Array.isArray(posting.jobLocation)
    ? posting.jobLocation[0]
    : posting.jobLocation;
  const address = locationNode && locationNode.address;
  const locationText = Array.isArray(address)
    ? address
        .map((entry) => entry && (entry.addressLocality || entry.addressRegion))
        .filter(Boolean)
        .join(', ')
    : address
      ? [address.addressLocality, address.addressRegion].filter(Boolean).join(', ')
      : '';

  return {
    ...card,
    title: clean(posting.title || card.title),
    company: clean((posting.hiringOrganization && posting.hiringOrganization.name) || card.company),
    companyLinkedIn: (posting.hiringOrganization && posting.hiringOrganization.sameAs) || '',
    description: stripHtml(posting.description || ''),
    datePosted: posting.datePosted || card.postedDate,
    validThrough: posting.validThrough || '',
    employmentType: posting.employmentType || '',
    experienceMonths:
      posting.experienceRequirements && posting.experienceRequirements.monthsOfExperience,
    salary: posting.baseSalary || null,
    jobLocation: locationText || card.location,
    apply,
  };
}

/* ------------------------------------------------------------------ */
/* Skills + scoring                                                    */
/* ------------------------------------------------------------------ */

const SKILLS = [
  ['SAP', /\bsap\b/i, 2],
  ['SAP Basics', /sap\s+(?:basic|basics|fundamentals)/i, 1],
  ['SAP C4C', /\bsap\s*c4c\b|\bc4c\b|cloud\s+for\s+customer/i, 3],
  ['SAP Business ByDesign', /business\s+by\s*design|\bbyd\b|\bsap\s*byd\b/i, 3],
  ['SAP ABAP', /\babap\b/i, 3],
  ['SAP ERP', /\berp\b|sap\s*(?:ecc|s\/4hana|s4hana)/i, 2],
  ['SAP CRM', /\bsap\s*crm\b|\bcrm\b/i, 1.5],
  ['SAP Logon', /sap\s*logon|\bsap\s*gui\b/i, 1],
  ['Production Support', /production\s*support|application\s*support|\bapp\s*support\b|packaged\s+application/i, 3],
  ['Incident Management', /incident\s*(?:management|lifecycle|triage)|\bincidents?\b/i, 3],
  ['Root Cause Analysis', /root[\s-]*cause|\brca\b/i, 2.5],
  ['Defect Resolution', /defect\s*(?:resolution|management|fix)|\bbug\s*fix/i, 2],
  ['Queue Management', /queue\s*(?:management|monitoring)|\bticket\s*queue\b/i, 1.5],
  ['Application Monitoring', /application\s*monitor|system\s*monitor|monitoring/i, 1.5],
  ['Health Checks', /health\s*check/i, 1.5],
  ['Critical Incident Management', /critical\s*incident|severity\s*1|\bsev\s*1\b|\bp1\b/i, 1.5],
  ['SLA Compliance', /\bsla\b|service\s*level\s*agreement/i, 2],
  ['Ticket Lifecycle', /ticket\s*(?:lifecycle|management|triage)|\btickets?\b/i, 2],
  ['Escalation Management', /escalation/i, 1.5],
  ['ServiceNow', /servicenow|service\s*now/i, 2],
  ['ITIL', /\bitil\b/i, 1.5],
  ['Technical Troubleshooting', /troubleshoot|debugging|\bdebug\b/i, 2],
  ['Technical Analysis', /technical\s*(?:analysis|investigation)/i, 1],
  ['Stakeholder Communication', /stakeholder|end\s*user/i, 1],
  ['Cross-functional Collaboration', /cross[\s-]*functional|collaborat/i, 0.5],
  ['Knowledge Management', /knowledge\s*(?:management|base)|\bkb\b/i, 0.5],
  ['Continuous Improvement', /continuous\s*improvement|service\s*improvement/i, 0.5],
  ['Change Management', /change\s*management/i, 1],
  ['Testing', /\btesting\b|\buat\b/i, 0.5],
  ['SQL', /\bsql\b/i, 1],
  ['Linux', /linux|unix/i, 0.5],
  ['Database', /\bdatabase\b|\bddic\b|data\s*dictionary/i, 1],
  ['Data Dictionary', /data\s*dictionary|\bddic\b/i, 1],
  ['Internal Tables', /internal\s*tables?/i, 0.5],
  ['Enhancements', /enhancement/i, 0.5],
  ['Agile/Scrum', /agile|scrum/i, 0.5],
  ['Jira', /\bjira\b/i, 0.5],
  ['Microsoft Excel', /excel|spreadsheet/i, 0.5],
].map(([name, re, weight]) => ({ name, re, weight }));

function requiredYears(job) {
  if (job.experienceMonths) return Number(job.experienceMonths) / 12;
  const text = String(job.cardExperience || job.description || '').replace(/\s+/g, ' ');

  // Prefer numbers tied to "experience". A bare "10 years" is often the age of
  // the company or a product, not the candidate requirement.
  const patterns = [
    /(?:experience|exp)\s*(?:of|:)?\s*(\d+(?:\.\d+)?)\s*(?:-|to)\s*(\d+(?:\.\d+)?)\s*\+?\s*(?:years|yrs)/i,
    /(\d+(?:\.\d+)?)\s*(?:-|to)\s*(\d+(?:\.\d+)?)\s*\+?\s*(?:years|yrs)\s*(?:of\s+)?(?:relevant\s+|professional\s+|total\s+|hands[-\s]?on\s+)?(?:experience|exp)/i,
    /(?:minimum|min|at\s+least)\s*(?:of\s+)?(\d+(?:\.\d+)?)\s*\+?\s*(?:years|yrs)/i,
    /(?:experience|exp)\s*(?:of|:)?\s*(\d+(?:\.\d+)?)\s*\+?\s*(?:years|yrs)/i,
    /(\d+(?:\.\d+)?)\s*\+?\s*(?:years|yrs)\s*(?:of\s+)?(?:relevant\s+|professional\s+|total\s+|hands[-\s]?on\s+)?(?:experience|exp)/i,
    /(\d+(?:\.\d+)?)\s*\+?\s*(?:years|yrs)/i,
  ];

  for (const pattern of patterns) {
    const match = text.match(pattern);
    if (!match) continue;
    const years = Number(match[1]);
    if (!Number.isFinite(years) || years > 30) continue;
    return years;
  }

  return null;
}

function experienceText(job) {
  if (job.cardExperience) {
    return job.cardExperience.replace(/\bYrs\b/gi, 'years');
  }

  const text = job.description || '';

  let match = text.match(/(\d+)\s*(?:-|to)\s*(\d+)\s*(?:\+)?\s*(?:years|yrs)/i);
  if (match) return `${match[1]}-${match[2]} years`;

  if (job.experienceMonths) {
    return `${Math.round(Number(job.experienceMonths) / 12)}+ years`;
  }

  match = text.match(/(\d+)\s*\+?\s*(?:years|yrs)/i);
  if (match) return `${match[1]}+ years`;

  return 'Not specified';
}

function salaryText(job) {
  if (job.cardSalary) return job.cardSalary;

  if (job.salary && job.salary.value) {
    const value = job.salary.value;
    if (value.minValue && value.maxValue) {
      return `Rs. ${value.minValue / 100000}-${value.maxValue / 100000} LPA`;
    }
    if (value.value) return `Rs. ${value.value / 100000} LPA`;
  }

  const text = job.description || '';
  const match =
    text.match(/(?:Rs\.?|INR)\s*[\d,.]+\s*(?:-|to)?\s*[\d,.]*\s*(?:lpa|lakhs?|lacs?)?/i) ||
    text.match(/[\d.]+\s*(?:-|to)\s*[\d.]+\s*(?:lpa|lakhs?)/i) ||
    text.match(/[\d.]+\s*(?:lpa|lakhs?)/i);

  return match ? match[0].trim() : '';
}

function normalizeLocation(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[^a-z0-9 ]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function isRemotePreferred() {
  return PREFERRED_LOCATIONS.includes('remote');
}

// True for cards that name no city, e.g. "India", "Remote", "Remote, India".
function isCountryOnlyLocation(location) {
  const text = normalizeLocation(location);
  if (!text) return false;
  if (/\bremote\b|\banywhere\b|work from home/.test(text)) return true;
  const generic = new Set(['india', 'in']);
  return text.split(' ').every((word) => generic.has(word));
}

function preferredLocationMatches(location) {
  const text = normalizeLocation(location);
  if (!text) return false;

  return PREFERRED_LOCATIONS.some((preferred) => {
    if (preferred === 'remote') {
      return /\bremote\b|\banywhere\b|\bwork from home\b/.test(text);
    }
    if (preferred === 'bengaluru') {
      return /\bbengaluru\b|\bbangalore\b/.test(text);
    }
    if (preferred === 'tamil nadu') {
      return /\btamil nadu\b/.test(text);
    }
    return text.includes(preferred);
  });
}

function workMode(job) {
  const text = `${job.description || ''} ${job.title || ''}`;
  const location = `${job.jobLocation || job.location || ''}`;

  // Cards from the LinkedIn remote pass (f_WT=2) are remote even when the
  // card still prints a city such as "Pune Division, Maharashtra, India".
  if (job.remote && isRemotePreferred()) return 'Remote';

  if (
    /work\s*mode\s*[:\-]?\s*hybrid|hybrid\s*(work|working|model|mode|environment)|hybrid\s*\(/i.test(
      text,
    ) ||
    /\bhybrid\b/i.test(location)
  ) {
    return 'Hybrid';
  }

  if (
    /fully\s*remote|100%\s*remote|work\s*from\s*home|work\s*mode\s*[:\-]?\s*remote|remote\s*(position|role|job|work|working|opportunity)|remote\s*first/i.test(
      text,
    ) ||
    /\bremote\b|\banywhere\b/i.test(location)
  ) {
    return 'Remote';
  }

  return 'Onsite';
}

function locationScore(job) {
  const location = job.jobLocation || job.location || '';
  const mode = workMode(job);

  if (isRemotePreferred() && mode === 'Remote') return 100;
  if (isRemotePreferred() && mode === 'Hybrid') return 95;

  if (preferredLocationMatches(location)) {
    // State-level match is slightly weaker than a named city.
    const isStateOnly =
      /\btamil nadu\b/i.test(location) && !/\b(?:chennai|coimbatore|madurai)\b/i.test(location);
    return isStateOnly ? 95 : 100;
  }

  return 60;
}

function hasPreferredLocation(location, job = {}, { allowIndiaCandidate = true } = {}) {
  if (preferredLocationMatches(location)) return true;

  if (isRemotePreferred()) {
    const mode = workMode(job);
    if (mode === 'Remote' || mode === 'Hybrid') return true;

    // Remote jobs often list only "India" on the search card. Let those through
    // as candidates; the final filter checks the description for remote/hybrid.
    // Only country-only/remote cards qualify, not a specific non-preferred city
    // such as "Pune, Maharashtra, India".
    if (allowIndiaCandidate && isCountryOnlyLocation(location)) return true;
  }

  return false;
}

function scoreJob(job) {
  const haystack = `${job.description} ${job.title}`;
  const detected = SKILLS.filter((skill) => skill.re.test(haystack)).sort((a, b) => b.weight - a.weight);

  const required = detected.slice(0, 10);
  const matched = required.filter((skill) => PROFILE_SKILLS.has(skill.name));
  const gaps = required.filter((skill) => !PROFILE_SKILLS.has(skill.name));

  const totalWeight = detected.reduce((sum, skill) => sum + skill.weight, 0);
  const matchedWeight = detected.reduce(
    (sum, skill) => sum + (PROFILE_SKILLS.has(skill.name) ? skill.weight : 0),
    0,
  );
  // Full credit when every detected skill is on the resume. Previously a job
  // with many unrelated technologies could score low even when all of its SAP
  // skills matched.
  const skillScore = totalWeight ? (matchedWeight / totalWeight) * 100 : 50;

  const years = requiredYears(job);
  let experienceScore;
  const gap = years == null ? 0 : years - CANDIDATE_YEARS;
  if (years == null) experienceScore = 70;
  else if (gap <= 0) experienceScore = 100;
  else if (gap <= 1) experienceScore = 95;
  else if (gap <= 2) experienceScore = 80;
  else experienceScore = Math.max(10, 80 - (gap - 2) * 20);

  const locationPct = locationScore(job);
  const educationScore = 100;

  const weights = config.weights;
  const score = Math.round(
    weights.skills * skillScore +
      weights.experience * experienceScore +
      weights.location * locationPct +
      weights.education * educationScore,
  );

  const priority =
    score >= 85 && (years == null || years <= CANDIDATE_YEARS + 1.1)
      ? 'High'
      : score >= 65
        ? 'Medium'
        : 'Low';

  return {
    required: required.map((skill) => skill.name),
    matched: matched.map((skill) => skill.name),
    gaps: gaps.map((skill) => skill.name),
    top3: gaps.slice(0, 3).map((skill) => skill.name),
    score,
    priority,
    years,
    experienceText: experienceText(job),
    salary: salaryText(job),
    mode: workMode(job),
    locationPct,
  };
}

/* ------------------------------------------------------------------ */
/* Filters                                                             */
/* ------------------------------------------------------------------ */

function isRelevantCard(card) {
  if (!card.id || !card.link) return false;
  if (!ROLE_RE.test(card.title)) return false;
  if (TITLE_EXCLUDE.test(card.title)) return false;
  if (!hasPreferredLocation(card.location, card)) return false;

  if (card.postedDate) {
    const posted = new Date(card.postedDate);
    if (!Number.isNaN(posted.getTime())) {
      const ageHours = (NOW - posted) / 3600000;
      if (ageHours > config.postedWithinHours + 24) return false;
    }
  }

  return true;
}

function fingerprint(card) {
  return `${card.company.toLowerCase()}|${card.title
    .toLowerCase()
    .replace(/irc\d+/g, '')
    .replace(/[^a-z0-9 ]/g, ' ')
    .replace(/\b(senior|sr|lead|ii|iii|iv|i)\b/g, '')
    .replace(/\s+/g, ' ')
    .trim()}`;
}

/* ------------------------------------------------------------------ */
/* Excel + CSV                                                         */
/* ------------------------------------------------------------------ */

const HEADERS = [
  'Company Name',
  'Job Title',
  'Match Score (0-100)',
  'Location',
  'Remote/Hybrid/Onsite',
  'Employment Type',
  'Experience Required',
  'Salary (if available)',
  'Required Skills',
  'Matching Skills',
  'Skill Gaps',
  'Top 3 Missing Skills',
  'Contact Person',
  'Email',
  'LinkedIn',
  'Recruiter Profile',
  'Application URL',
  'Easy Apply (Yes/No)',
  'Visa Sponsorship',
  'Job Posted Time',
  'Hours Since Posted',
  'Reason for Match (max 20 words)',
  'Application Priority',
  'Job ID',
  'First Seen',
  'Source',
];

const COLUMN_WIDTHS = {
  'Company Name': 24,
  'Job Title': 42,
  'Match Score (0-100)': 12,
  Location: 30,
  'Remote/Hybrid/Onsite': 14,
  'Employment Type': 14,
  'Experience Required': 16,
  'Salary (if available)': 16,
  'Required Skills': 55,
  'Matching Skills': 55,
  'Skill Gaps': 45,
  'Top 3 Missing Skills': 32,
  'Contact Person': 18,
  Email: 24,
  LinkedIn: 42,
  'Recruiter Profile': 30,
  'Application URL': 55,
  'Easy Apply (Yes/No)': 12,
  'Visa Sponsorship': 12,
  'Job Posted Time': 20,
  'Hours Since Posted': 10,
  'Reason for Match (max 20 words)': 55,
  'Application Priority': 12,
  'Job ID': 14,
  'First Seen': 20,
  Source: 10,
};

function buildRow(job) {
  const scored = scoreJob(job);
  const posted = new Date(job.datePosted || Date.now());
  const postedIst = Number.isNaN(posted.getTime())
    ? ''
    : `${posted.toLocaleString('sv-SE', { timeZone: 'Asia/Kolkata' }).slice(0, 16)} IST`;
  const hours = Number.isNaN(posted.getTime())
    ? ''
    : Math.max(0, Math.round((NOW - posted) / 3600000));

  const reason = `${scored.matched.slice(0, 2).join('/') || 'SAP'} match; ${CANDIDATE_YEARS} yrs experience; ${
    (job.jobLocation || job.location).split(',')[0]
  } location; relevant backend stack.`
    .split(' ')
    .slice(0, 20)
    .join(' ');

  return {
    id: job.id,
    values: [
      job.company,
      job.title,
      scored.score,
      job.jobLocation || job.location,
      scored.mode,
      job.employmentType === 'CONTRACTOR' ? 'Contract' : 'Full-time',
      scored.experienceText,
      scored.salary,
      scored.required.join('; '),
      scored.matched.join('; '),
      scored.gaps.join('; '),
      scored.top3.join('; '),
      '',
      '',
      job.companyLinkedIn || '',
      '',
      job.link,
      job.apply || 'Unknown',
      'No',
      postedIst,
      hours,
      reason,
      scored.priority,
      job.id,
      NOW.toISOString(),
      job.source,
    ],
    priority: scored.priority,
  };
}

async function appendToExcel(rows, targetPath = PATHS.xlsx) {
  const workbook = new ExcelJS.Workbook();
  let sheet;

  if (fs.existsSync(targetPath)) {
    try {
      await workbook.xlsx.readFile(targetPath);
      sheet = workbook.getWorksheet('Jobs');
    } catch (error) {
      log(`Could not read existing Excel (${error.message}); creating a new file`);
    }
  }

  if (!sheet) {
    sheet = workbook.addWorksheet('Jobs');
    sheet.addRow(HEADERS);
    sheet.columns = HEADERS.map((header) => ({
      header,
      key: header,
      width: COLUMN_WIDTHS[header] || 18,
    }));
    sheet.views = [{ state: 'frozen', ySplit: 1 }];
    sheet.autoFilter = { from: 'A1', to: `${String.fromCharCode(64 + HEADERS.length)}1` };

    const headerRow = sheet.getRow(1);
    headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
    headerRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    headerRow.height = 34;
  }

  const idColumn = HEADERS.indexOf('Job ID') + 1;
  const existing = new Set();
  sheet.eachRow((row, index) => {
    if (index === 1) return;
    const value = row.getCell(idColumn).value;
    if (value) existing.add(String(value));
  });

  let added = 0;
  for (const item of rows) {
    if (existing.has(String(item.id))) continue;

    const row = sheet.addRow(item.values);
    const urlIndex = HEADERS.indexOf('Application URL') + 1;
    const urlCell = row.getCell(urlIndex);
    const url = item.values[urlIndex - 1];
    urlCell.value = { text: url, hyperlink: url };
    urlCell.font = { color: { argb: 'FF0563C1' }, underline: true };

    const priorityIndex = HEADERS.indexOf('Application Priority') + 1;
    const priorityCell = row.getCell(priorityIndex);
    priorityCell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: {
        argb:
          item.priority === 'High'
            ? 'FFFFC7CE'
            : item.priority === 'Medium'
              ? 'FFFFEB9C'
              : 'FFC6EFCE',
      },
    };
    priorityCell.font = { bold: true };

    const scoreIndex = HEADERS.indexOf('Match Score (0-100)') + 1;
    row.getCell(scoreIndex).font = { bold: true };

    for (const header of ['Required Skills', 'Matching Skills', 'Skill Gaps', 'Reason for Match (max 20 words)']) {
      row.getCell(HEADERS.indexOf(header) + 1).alignment = { wrapText: true, vertical: 'top' };
    }

    row.height = 58;
    existing.add(String(item.id));
    added++;
  }

  if (!added) {
    log('Excel: no new rows');
    return 0;
  }

  const temp = `${targetPath}.tmp`;
  await workbook.xlsx.writeFile(temp);

  try {
    fs.renameSync(temp, targetPath);
  } catch (error) {
    const fallback = targetPath.replace(/\.xlsx$/i, `-${NOW.toISOString().slice(0, 10)}.xlsx`);
    fs.renameSync(temp, fallback);
    log(`Excel file was locked (${error.message}); wrote ${fallback}`);
  }

  log(`Excel: appended ${added} rows to ${targetPath}`);
  return added;
}

function appendToCsv(rows) {
  if (!rows.length) return;

  const exists = fs.existsSync(PATHS.csv);
  const lines = [];
  const existing = new Set();

  if (exists) {
    const text = fs.readFileSync(PATHS.csv, 'utf8').replace(/^\uFEFF/, '');
    const records = parseCsv(text);
    const header = records.shift() || [];
    const idIndex = header.indexOf('Job ID');
    if (idIndex >= 0) {
      for (const record of records) {
        if (record[idIndex]) existing.add(record[idIndex]);
      }
    }
  } else {
    lines.push(HEADERS.map(csvCell).join(','));
  }

  let added = 0;
  for (const item of rows) {
    if (existing.has(String(item.id))) continue;
    lines.push(item.values.map(csvCell).join(','));
    existing.add(String(item.id));
    added++;
  }

  if (!added) {
    log('CSV: no new rows');
    return;
  }

  fs.appendFileSync(PATHS.csv, lines.join('\r\n') + '\r\n', 'utf8');
  log(`CSV: appended ${added} rows to ${PATHS.csv}`);
}

function cellValue(value) {
  if (value && typeof value === 'object') {
    if (value.text != null) return value.text;
    if (value.hyperlink != null) return value.hyperlink;
    if (value.result != null) return value.result;
  }
  return value == null ? '' : value;
}

function parseIstDate(text) {
  const match = String(text || '').match(/(\d{4}-\d{2}-\d{2})[ T](\d{2}:\d{2})/);
  if (!match) return null;
  const date = new Date(`${match[1]}T${match[2]}:00+05:30`);
  return Number.isNaN(date.getTime()) ? null : date;
}

/**
 * Builds today's Telegram workbook from the master sheet: every job posted
 * inside the configured window, not only the rows added by this run.
 */
async function writeDailySnapshot() {
  if (!fs.existsSync(PATHS.xlsx)) return null;

  const master = new ExcelJS.Workbook();
  await master.xlsx.readFile(PATHS.xlsx);
  const source = master.getWorksheet('Jobs');
  if (!source) return null;

  const cutoff = NOW.getTime() - config.postedWithinHours * 3600000;
  const rows = [];

  source.eachRow((row, index) => {
    if (index === 1) return;

    const values = HEADERS.map((_, column) => cellValue(row.getCell(column + 1).value));
    const posted = parseIstDate(values[19]);
    const firstSeen = new Date(values[24]);
    const anchor = posted || (Number.isNaN(firstSeen.getTime()) ? null : firstSeen);
    if (!anchor || anchor.getTime() < cutoff) return;

    if (posted) values[20] = Math.max(0, Math.round((NOW - posted.getTime()) / 3600000));
    rows.push({ values, priority: values[22], id: String(values[23] || '') });
  });

  if (!rows.length) return null;
  rows.sort((a, b) => Number(b.values[2]) - Number(a.values[2]));

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Jobs');
  sheet.addRow(HEADERS);
  sheet.columns = HEADERS.map((header) => ({
    header,
    key: header,
    width: COLUMN_WIDTHS[header] || 18,
  }));
  sheet.views = [{ state: 'frozen', ySplit: 1 }];
  sheet.autoFilter = { from: 'A1', to: `${String.fromCharCode(64 + HEADERS.length)}1` };

  const headerRow = sheet.getRow(1);
  headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
  headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
  headerRow.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  headerRow.height = 34;

  for (const item of rows) {
    const row = sheet.addRow(item.values);

    const urlIndex = HEADERS.indexOf('Application URL') + 1;
    const urlCell = row.getCell(urlIndex);
    const url = item.values[urlIndex - 1];
    if (url) {
      urlCell.value = { text: url, hyperlink: url };
      urlCell.font = { color: { argb: 'FF0563C1' }, underline: true };
    }

    const priorityCell = row.getCell(HEADERS.indexOf('Application Priority') + 1);
    priorityCell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: {
        argb:
          item.priority === 'High'
            ? 'FFFFC7CE'
            : item.priority === 'Medium'
              ? 'FFFFEB9C'
              : 'FFC6EFCE',
      },
    };
    priorityCell.font = { bold: true };

    row.getCell(HEADERS.indexOf('Match Score (0-100)') + 1).font = { bold: true };

    for (const header of [
      'Required Skills',
      'Matching Skills',
      'Skill Gaps',
      'Reason for Match (max 20 words)',
    ]) {
      row.getCell(HEADERS.indexOf(header) + 1).alignment = {
        wrapText: true,
        vertical: 'top',
      };
    }

    row.height = 58;
  }

  const dailyDir = path.join(ROOT, 'data', 'daily');
  fs.mkdirSync(dailyDir, { recursive: true });
  const istDate = NOW.toLocaleDateString('en-CA', { timeZone: 'Asia/Kolkata' });
  const target = path.join(dailyDir, `jobs-${istDate}.xlsx`);
  await workbook.xlsx.writeFile(target);
  log(`Excel: wrote ${rows.length} rows (last ${config.postedWithinHours}h) to ${target}`);
  return { path: target, count: rows.length };
}

/* ------------------------------------------------------------------ */
/* Seen cache                                                          */
/* ------------------------------------------------------------------ */

function loadSeen() {
  try {
    return JSON.parse(fs.readFileSync(PATHS.seen, 'utf8'));
  } catch (_) {
    return {};
  }
}

function saveSeen(seen) {
  const cutoff = Date.now() - 120 * 24 * 3600 * 1000;
  const pruned = {};
  for (const [id, timestamp] of Object.entries(seen)) {
    if (new Date(timestamp).getTime() >= cutoff) pruned[id] = timestamp;
  }
  fs.writeFileSync(PATHS.seen, JSON.stringify(pruned, null, 2), 'utf8');
}

/* ------------------------------------------------------------------ */
/* Concurrency helper                                                  */
/* ------------------------------------------------------------------ */

async function mapPool(items, worker, limit) {
  const results = new Array(items.length);
  let index = 0;

  async function run() {
    while (index < items.length) {
      if (outOfTime('job detail fetch')) break;
      const current = index++;
      results[current] = await worker(items[current], current);
    }
  }

  await Promise.all(Array.from({ length: Math.max(1, limit) }, run));
  return results;
}

async function searchLinkedIn(seen) {
  const cards = await searchAll();
  log(`LinkedIn cards found: ${cards.length}`);

  const relevant = cards.filter(isRelevantCard);
  log(`LinkedIn relevant after title/location filter: ${relevant.length}`);

  const fingerprints = new Set();
  const unique = [];
  for (const card of relevant) {
    const key = fingerprint(card);
    if (fingerprints.has(key)) continue;
    fingerprints.add(key);
    unique.push(card);
  }
  log(`LinkedIn unique after company/title dedupe: ${unique.length}`);

  const fresh = unique.filter((card) => !seen[card.id]).slice(0, DETAIL_LIMIT);
  log(`LinkedIn new jobs to inspect: ${fresh.length}`);

  const details = await mapPool(
    fresh,
    async (card) => {
      const detail = await fetchDetail(card);
      await sleep(config.requestDelayMs);
      return detail;
    },
    config.concurrency,
  );

  return details.filter(Boolean);
}

/* ------------------------------------------------------------------ */
/* Apify sources (LinkedIn scraper + Google web search)                */
/* ------------------------------------------------------------------ */

function apifyToken() {
  return String(process.env.APIFY_TOKEN || (config.apify && config.apify.token) || '').trim();
}

function apifyEnabled() {
  return Boolean(apifyToken());
}

async function apifyRequest(pathAndQuery, options = {}) {
  const token = apifyToken();
  const separator = pathAndQuery.includes('?') ? '&' : '?';
  const url = `https://api.apify.com/v2${pathAndQuery}${separator}token=${encodeURIComponent(token)}`;

  const response = await fetch(url, {
    method: options.method || 'GET',
    headers: options.body ? { 'content-type': 'application/json' } : undefined,
    body: options.body,
    signal: AbortSignal.timeout(60000),
  });

  if (!response.ok) {
    const text = await response.text().catch(() => '');
    throw new Error(`Apify HTTP ${response.status} ${text.slice(0, 180)}`);
  }

  return response.json();
}

async function runApifyActor(actorId, input) {
  if (!apifyEnabled()) {
    log(`APIFY_TOKEN is not set; skipping Apify actor ${actorId}`);
    return [];
  }

  if (outOfTime(`Apify actor ${actorId}`)) return [];

  // The API expects `username~actor-name`; the Store uses `username/actor-name`.
  const actorPath = actorId.includes('~') ? actorId : actorId.replace('/', '~');
  const maxCharge = Number(config.apify && config.apify.maxChargeUsdPerRun) || 1.5;
  const started = await apifyRequest(`/acts/${actorPath}/runs?maxTotalChargeUsd=${maxCharge}`, {
    method: 'POST',
    body: JSON.stringify(input),
  });
  const run = started.data || started;
  const runId = run.id;
  const datasetId = run.defaultDatasetId;
  log(`Apify ${actorId} started (run ${runId})`);

  const timeoutMs = Math.min(
    Number(config.apify && config.apify.timeoutMs) || 300000,
    Math.max(45000, timeLeftMs()),
  );
  const pollMs = Number(config.apify && config.apify.pollMs) || 5000;
  const deadline = Date.now() + timeoutMs;
  let status = run.status;

  while (Date.now() < deadline) {
    if (status === 'SUCCEEDED') break;
    if (['FAILED', 'ABORTED', 'TIMED-OUT', 'TIMED_OUT'].includes(status)) {
      throw new Error(`Apify run ${runId} ended with status ${status}`);
    }
    await sleep(pollMs);
    const polled = await apifyRequest(`/actor-runs/${runId}`);
    status = (polled.data || polled).status;
  }

  if (status !== 'SUCCEEDED') {
    throw new Error(`Apify run ${runId} did not finish in time (status ${status})`);
  }

  const items = await apifyRequest(`/datasets/${datasetId}/items?clean=true&format=json`);
  log(`Apify ${actorId} returned ${Array.isArray(items) ? items.length : 0} items`);
  return Array.isArray(items) ? items : [];
}

function apifyLinkedInJob(item) {
  const id = String(item.jobId || '').trim();
  if (!id) return null;

  const salary = Array.isArray(item.salaryInfo)
    ? item.salaryInfo.filter(Boolean).join(' - ')
    : '';
  const years = Array.isArray(item.yearsOfExperience)
    ? item.yearsOfExperience
        .map((entry) => entry.years)
        .filter(Boolean)
        .join(', ')
    : '';

  return {
    id,
    title: clean(item.jobTitle || ''),
    company: clean(item.companyName || ''),
    location: clean(item.location || ''),
    jobLocation: clean(item.location || ''),
    postedText: item.postedTime || '',
    postedDate: item.publishedAt || '',
    datePosted: item.publishedAt || '',
    validThrough: '',
    description: clean(item.jobDescription || ''),
    employmentType: item.contractType || '',
    experienceMonths: null,
    cardExperience: years || item.experienceLevel || '',
    cardSalary: salary,
    salary: null,
    apply:
      item.applyType === 'EASY_APPLY' ? 'Yes' : item.applyType === 'EXTERNAL' ? 'No' : 'Unknown',
    link: item.jobUrl || item.applyUrl || '',
    companyLinkedIn: item.companyUrl || '',
    source: 'LinkedIn (Apify)',
  };
}

async function searchLinkedInApify(seen) {
  if (!apifyEnabled()) {
    log('APIFY_TOKEN is not set; skipping the Apify LinkedIn scraper');
    return [];
  }

  const apify = config.apify || {};
  let items = [];
  try {
    items = await runApifyActor(apify.linkedinActor || 'cheap_scraper/linkedin-job-scraper', {
      keyword: config.roles,
      locations: config.locations,
      publishedAt: 'r604800',
      saveOnlyUniqueItems: true,
      maxItems: Number(apify.maxItems) || 120,
    });
  } catch (error) {
    log(`Apify LinkedIn scraper failed: ${error.message}`);
    return [];
  }

  const jobs = items
    .map(apifyLinkedInJob)
    .filter(Boolean)
    .filter((job) => !seen[job.id])
    .filter(isRelevantCard)
    .slice(0, DETAIL_LIMIT);

  log(`Apify LinkedIn jobs after filters: ${jobs.length}`);
  return jobs;
}

const WEB_JOB_URL = [
  /linkedin\.com\/jobs\/view\/[^/?#]+/i,
  /greenhouse\.io\/[^/]+\/jobs\/\d+/i,
  /jobs\.lever\.co\/[^/]+\/[0-9a-f-]{16,}/i,
  /jobs\.ashbyhq\.com\/[^/]+\/[0-9a-f-]{16,}/i,
  /myworkdayjobs\.com\/.+\/job\/.+/i,
  /jobs\.smartrecruiters\.com\/[^/]+\/\d+/i,
  /careers\.icims\.com\/jobs\/\d+/i,
  /jobs\.jobvite\.com\/[^/]+\/job\/\d+/i,
  /[^/]+\.recruitee\.com\/o\/[^/]+/i,
  /[^/]+\.teamtailor\.com\/jobs\/\d+/i,
  /[^/]+\.breezy\.hr\/p\/[^/]+/i,
  /apply\.workable\.com\/[^/]+\/j\/[A-Za-z0-9]+/i,
  /[^/]+\.applytojob\.com\/(?:apply|jobs)\//i,
];

const WEB_BLOCKED_URL =
  /(indeed\.|naukri\.|glassdoor\.|ambitionbox\.|shine\.com|timesjobs\.|foundit\.|monster\.|simplyhired\.|placementindia\.)/i;

function isWebJobUrl(url) {
  if (!/^https?:\/\//i.test(url)) return false;
  if (WEB_BLOCKED_URL.test(url)) return false;
  return WEB_JOB_URL.some((pattern) => pattern.test(url));
}

function hashId(value) {
  let hash = 5381;
  for (let index = 0; index < value.length; index++) {
    hash = ((hash << 5) + hash + value.charCodeAt(index)) >>> 0;
  }
  return hash.toString(36);
}

function webCard(result) {
  const url = result.url;
  const linkedinId = (url.match(/\/jobs\/view\/(?:[^/?#]+-)?(\d{6,})/) || [])[1];

  return {
    id: linkedinId || `web-${hashId(url)}`,
    title: clean(result.title || ''),
    company: '',
    location: '',
    postedText: '',
    postedDate: '',
    link: url,
    source: 'Web search',
  };
}

async function searchWebApify(seen) {
  if (!apifyEnabled()) {
    log('APIFY_TOKEN is not set; skipping the Apify web-search source');
    return [];
  }

  const apify = config.apify || {};
  const queries = (apify.webQueries || []).filter(Boolean);
  if (!queries.length) return [];

  let items = [];
  try {
    items = await runApifyActor(apify.googleActor || 'apify/google-search-scraper', {
      queries: queries.join('\n'),
      maxPagesPerQuery: Number(apify.webMaxPagesPerQuery) || 1,
      countryCode: 'in',
      languageCode: 'en',
      maxConcurrency: 2,
      saveHtml: false,
    });
  } catch (error) {
    log(`Apify web search failed: ${error.message}`);
    return [];
  }

  const found = new Map();
  for (const page of items) {
    for (const result of page.organicResults || []) {
      if (!result || !result.url || !isWebJobUrl(result.url)) continue;
      const card = webCard(result);
      if (seen[card.id] || found.has(card.id)) continue;
      found.set(card.id, card);
    }
  }

  const cards = [...found.values()].slice(0, DETAIL_LIMIT);
  log(`Web search job URLs to inspect: ${cards.length}`);

  const details = await mapPool(
    cards,
    async (card) => {
      const detail = await fetchDetail(card);
      await sleep(config.requestDelayMs);
      return detail;
    },
    config.concurrency,
  );

  return details.filter(Boolean);
}

/* ------------------------------------------------------------------ */
/* Main                                                                */
/* ------------------------------------------------------------------ */

async function main() {
  log(`Run started (${DRY_RUN ? 'dry run' : 'live'})`);

  const importArg = args.find((a) => a.startsWith('--import-csv='));
  if (importArg) {
    const csvPath = importArg.slice('--import-csv='.length);
    const text = fs.readFileSync(csvPath, 'utf8').replace(/^\uFEFF/, '');
    const records = parseCsv(text).filter((record) => record.some((cell) => cell.trim()));
    const header = records.shift() || [];
    const column = (name) => header.indexOf(name);
    const pick = (record, name) => {
      const index = column(name);
      return index >= 0 ? record[index] || '' : '';
    };

    const items = [];
    records.forEach((record, index) => {
      const company = pick(record, 'Company Name');
      const title = pick(record, 'Job Title');
      if (!company || !title) return;

      const url = pick(record, 'Application URL');
      const urlId = (url.match(/(\d{6,})\s*$/) || [])[1];
      const id = urlId || `legacy-${index + 1}`;
      const score = Number(pick(record, 'Match Score (0-100)')) || 0;
      const priority = pick(record, 'Application Priority') || (score >= 85 ? 'High' : score >= 65 ? 'Medium' : 'Low');

      const values = HEADERS.map((name) => {
        if (name === 'Job ID') return id;
        if (name === 'First Seen') return NOW.toISOString();
        if (name === 'Source') return 'LinkedIn (legacy)';
        return pick(record, name);
      });

      items.push({ id, values, priority });
    });

    if (DRY_RUN) {
      for (const item of items) {
        log(`IMPORT ${item.values[2]} | ${item.values[0]} | ${item.values[1]}`);
      }
      log(`Import dry run complete (${items.length} rows)`);
      return;
    }

    const added = await appendToExcel(items);
    if (!fs.existsSync(PATHS.csv)) appendToCsv(items);
    const seen = loadSeen();
    for (const item of items) seen[item.id] = NOW.toISOString();
    saveSeen(seen);
    log(`Imported ${items.length} rows (${added} new) from ${csvPath}`);
    return;
  }

  if (args.includes('--fixture')) {
    const jobs = JSON.parse(fs.readFileSync(path.join(ROOT, 'fixtures', 'sample-jobs.json'), 'utf8'));
    const fixtureRows = jobs
      .map((job) => buildRow({ ...job, source: 'Fixture' }))
      .sort((a, b) => b.values[2] - a.values[2]);
    const target = path.join(ROOT, 'data', 'jobs-fixture.xlsx');

    if (DRY_RUN) {
      for (const row of fixtureRows) log(`FIXTURE ${row.values[2]} | ${row.values[0]} | ${row.values[1]}`);
      log('Fixture dry run complete');
      return;
    }

    await appendToExcel(fixtureRows, target);
    log(`Fixture rows written: ${fixtureRows.length} -> ${target}`);
    return;
  }

  const seen = loadSeen();
  const source = String(process.env.JOB_SOURCE || config.source || 'both').toLowerCase();
  const apifyReady = apifyEnabled();
  const minDirect = Number(config.apify && config.apify.minDirectJobsBeforeApify) || 5;
  let details = [];

  if (source === 'linkedin') {
    details = await searchLinkedIn(seen);
    if (apifyReady && details.length < minDirect) {
      log(`Direct LinkedIn returned ${details.length} job(s); adding the Apify LinkedIn scraper`);
      details = details.concat(await searchLinkedInApify(seen));
    }
  } else if (source === 'web' || source === 'websearch') {
    details = await searchWebApify(seen);
  } else if (source === 'apify') {
    details = (await searchLinkedInApify(seen)).concat(await searchWebApify(seen));
  } else {
    details = await searchLinkedIn(seen);
    if (apifyReady && !outOfTime('Apify sources')) {
      // Always add Apify results. Direct LinkedIn is often throttled after a
      // handful of pages, so relying on it alone produces very few rows.
      log(
        `Direct LinkedIn returned ${details.length} job(s); adding Apify LinkedIn + web search`,
      );
      details = details.concat(await searchLinkedInApify(seen));
      if (!outOfTime('Apify web search')) {
        details = details.concat(await searchWebApify(seen));
      }
    } else if (!apifyReady) {
      log('APIFY_TOKEN is not set; using direct LinkedIn only (expect very few rows)');
    }
  }

  const byId = new Map();
  for (const job of details) {
    if (job && !byId.has(job.id)) byId.set(job.id, job);
  }
  details = [...byId.values()];
  log(`Jobs with details: ${details.length}`);

  const rows = [];
  for (const job of details) {
    if (!job) continue;

    if (!ROLE_RE.test(job.title) || TITLE_EXCLUDE.test(job.title)) {
      log(`Skip off-role title: ${job.company} - ${job.title}`);
      continue;
    }

    if (!CORE_RE.test(`${job.title} ${job.description}`)) {
      log(`Skip no SAP skill: ${job.company} - ${job.title}`);
      continue;
    }

    if (!hasPreferredLocation(job.jobLocation || job.location, job, { allowIndiaCandidate: false })) {
      log(`Skip non-preferred location: ${job.company} - ${job.title} (${job.jobLocation || job.location})`);
      continue;
    }

    const posted = new Date(job.datePosted || Date.now());
    if (!Number.isNaN(posted.getTime())) {
      const ageHours = (NOW - posted) / 3600000;
      if (ageHours > config.postedWithinHours) {
        log(`Skip older than ${config.postedWithinHours}h: ${job.company} - ${job.title}`);
        continue;
      }
    }

    if (job.validThrough && new Date(job.validThrough) < NOW) {
      log(`Skip expired: ${job.company} - ${job.title}`);
      continue;
    }

    if ((job.description || '').length < 300) {
      log(`Skip short description: ${job.company} - ${job.title}`);
      continue;
    }

    const years = requiredYears(job);
    const tolerance = Number(config.experienceToleranceYears) || 2;
    if (years != null && years > config.maxExperienceYears) {
      log(`Skip ${years}+ years: ${job.company} - ${job.title}`);
      continue;
    }
    if (years != null && years > CANDIDATE_YEARS + tolerance) {
      log(
        `Skip experience ${years} yrs (candidate ${CANDIDATE_YEARS}): ${job.company} - ${job.title}`,
      );
      continue;
    }

    const row = buildRow(job);
    const score = Number(row.values[2]);
    if (score < config.minMatchScore) {
      log(`Skip low score ${score}: ${job.company} - ${job.title}`);
      continue;
    }

    rows.push(row);
  }

  rows.sort((a, b) => b.values[2] - a.values[2] || a.values[20] - b.values[20]);
  log(`Matched rows: ${rows.length}`);

  if (DRY_RUN) {
    for (const row of rows) {
      log(`DRY ${row.values[2]} | ${row.values[0]} | ${row.values[1]} | ${row.values[3]}`);
    }
    log('Dry run complete - nothing written');
    return;
  }

  await appendToExcel(rows);
  appendToCsv(rows);

  const daily = await writeDailySnapshot();

  for (const job of details) seen[job.id] = NOW.toISOString();
  for (const row of rows) seen[row.id] = NOW.toISOString();
  saveSeen(seen);

  writeRunSummary(rows, daily ? daily.count : rows.length);
  await sendEmail(rows.length);

  log(`Run complete: ${rows.length} new jobs`);
}

function writeRunSummary(rows, windowCount = rows.length) {
  const summary = {
    date: NOW.toISOString(),
    newCount: rows.length,
    windowCount,
    windowHours: config.postedWithinHours,
    top: rows.slice(0, 5).map((row) => ({
      company: row.values[0],
      title: row.values[1],
      score: row.values[2],
      location: row.values[3],
    })),
  };

  try {
    fs.writeFileSync(
      path.join(path.dirname(PATHS.xlsx), 'last-run.json'),
      JSON.stringify(summary, null, 2),
      'utf8',
    );
  } catch (error) {
    log(`Could not write last-run.json: ${error.message}`);
  }
}

async function sendEmail(newCount) {
  const settings = config.email || {};
  if (!settings.enabled) return;

  const host = process.env.SMTP_HOST || settings.host || 'smtp.gmail.com';
  const port = Number(process.env.SMTP_PORT || settings.port || 465);
  const user = process.env.SMTP_USER || settings.user || settings.from;
  const pass = process.env.SMTP_PASS || settings.pass;
  const from = settings.from || user;
  const to = settings.to || user;

  if (!user || !pass || !to) {
    log('Email is enabled but SMTP_USER/SMTP_PASS (or email.to) is missing; skipping email');
    return;
  }

  try {
    const nodemailer = require('nodemailer');
    const transporter = nodemailer.createTransport({
      host,
      port,
      secure: port === 465,
      auth: { user, pass },
    });

    await transporter.sendMail({
      from,
      to,
      subject: `${settings.subjectPrefix || 'Daily job matches'} - ${newCount} new (${NOW
        .toISOString()
        .slice(0, 10)})`,
      text:
        `Attached are the job matches from the latest run (${newCount} new).\n\n` +
        'The Excel file contains the full history, with one row per job and a hyperlink to apply.\n',
      attachments: [
        { filename: `jobs-${NOW.toISOString().slice(0, 10)}.xlsx`, path: PATHS.xlsx },
      ],
    });

    log(`Email sent to ${to}`);
  } catch (error) {
    log(`Email failed: ${error.message}`);
  }
}

main().catch((error) => {
  log('FATAL', error && error.stack ? error.stack : String(error));
  process.exit(1);
});



