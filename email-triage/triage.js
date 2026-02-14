#!/usr/bin/env node

/**
 * Email Triage Tool for Microsoft 365
 *
 * Uses Azure AD client credentials to access mailboxes via Microsoft Graph API.
 * Fetches inbox emails and categorizes them into: urgent, actionable, archivable, advertisement.
 *
 * Usage:
 *   node triage.js                          # Triage all users' inboxes
 *   node triage.js --list-users             # List all users in tenant
 *   node triage.js --user=user@domain.com   # Triage specific user's inbox
 *   node triage.js --filter-from=malcolm    # Only show emails from sender matching "malcolm"
 *   node triage.js --top=50                 # Fetch top 50 emails (default: 100)
 *   node triage.js --json                   # Output raw JSON
 */

import { readFileSync } from 'fs';
import { resolve, dirname } from 'path';
import { fileURLToPath } from 'url';

const __dirname = dirname(fileURLToPath(import.meta.url));

// Load .env manually (no extra dependency needed)
function loadEnv() {
  try {
    const envPath = resolve(__dirname, '.env');
    const lines = readFileSync(envPath, 'utf-8').split('\n');
    for (const line of lines) {
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith('#')) continue;
      const eqIdx = trimmed.indexOf('=');
      if (eqIdx === -1) continue;
      const key = trimmed.slice(0, eqIdx).trim();
      const val = trimmed.slice(eqIdx + 1).trim();
      if (!process.env[key]) process.env[key] = val;
    }
  } catch {
    // .env not found, rely on environment variables
  }
}
loadEnv();

// Parse CLI arguments
function parseArgs() {
  const args = { top: 100 };
  for (const arg of process.argv.slice(2)) {
    if (arg === '--list-users') args.listUsers = true;
    else if (arg === '--json') args.json = true;
    else if (arg.startsWith('--user=')) args.user = arg.slice(7);
    else if (arg.startsWith('--filter-from=')) args.filterFrom = arg.slice(14).toLowerCase();
    else if (arg.startsWith('--top=')) args.top = parseInt(arg.slice(6), 10);
    else if (arg === '--help' || arg === '-h') {
      console.log(`
Email Triage Tool — Microsoft 365 Inbox Assistant

Usage:
  node triage.js                          Triage all users' inboxes
  node triage.js --list-users             List all users in tenant
  node triage.js --user=user@domain.com   Triage specific user's inbox
  node triage.js --filter-from=malcolm    Only show emails from sender matching "malcolm"
  node triage.js --top=50                 Fetch top N emails (default: 100)
  node triage.js --json                   Output raw JSON

Environment (set in .env or export):
  AZURE_TENANT_ID       Azure AD tenant ID
  AZURE_CLIENT_ID       App registration client ID
  AZURE_CLIENT_SECRET   Client secret value
`);
      process.exit(0);
    }
  }
  return args;
}

// ── Microsoft Graph Auth ──

async function getAccessToken() {
  const tenantId = process.env.AZURE_TENANT_ID;
  const clientId = process.env.AZURE_CLIENT_ID;
  const clientSecret = process.env.AZURE_CLIENT_SECRET;

  if (!tenantId || !clientId || !clientSecret) {
    console.error('Missing Azure credentials. Set AZURE_TENANT_ID, AZURE_CLIENT_ID, AZURE_CLIENT_SECRET in .env');
    process.exit(1);
  }

  const url = `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope: 'https://graph.microsoft.com/.default',
    grant_type: 'client_credentials',
  });

  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: body.toString(),
  });

  if (!res.ok) {
    const err = await res.text();
    console.error(`Auth failed (${res.status}): ${err}`);
    process.exit(1);
  }

  const data = await res.json();
  return data.access_token;
}

async function graphGet(token, path) {
  const res = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Graph API ${path} failed (${res.status}): ${err}`);
  }
  return res.json();
}

// ── User Discovery ──

async function listUsers(token) {
  const data = await graphGet(token, '/users?$select=id,displayName,mail,userPrincipalName&$top=100');
  return data.value || [];
}

// ── Email Fetching ──

async function getInbox(token, userId, top = 100) {
  const select = 'id,subject,from,toRecipients,receivedDateTime,isRead,importance,hasAttachments,bodyPreview,categories,flag';
  const orderBy = 'receivedDateTime desc';
  const path = `/users/${userId}/mailFolders/inbox/messages?$select=${select}&$orderby=${orderBy}&$top=${top}`;
  const data = await graphGet(token, path);
  return data.value || [];
}

// ── Email Categorization ──

const URGENT_KEYWORDS = [
  'urgent', 'asap', 'immediately', 'deadline', 'critical', 'emergency',
  'time-sensitive', 'action required', 'overdue', 'past due', 'final notice',
  'expiring', 'expires today', 'last chance', 'respond by', 'due today',
];

const AD_KEYWORDS = [
  'unsubscribe', 'opt out', 'view in browser', 'email preferences',
  'no longer wish', 'promotional', 'special offer', 'limited time',
  'click here to', 'manage your subscription', 'view online version',
  'deal', 'discount', 'free trial', 'webinar invitation',
];

const AD_SENDER_PATTERNS = [
  'noreply', 'no-reply', 'newsletter', 'marketing', 'promotions',
  'notifications@', 'updates@', 'info@', 'hello@', 'team@',
  'news@', 'digest@', 'mailer-daemon',
];

const ARCHIVABLE_INDICATORS = [
  'receipt', 'confirmation', 'welcome to', 'your order', 'shipping notification',
  'password reset', 'verification code', 'security code', 'sign-in',
  'automated message', 'do not reply', 'notification',
];

function categorizeEmail(email) {
  const subject = (email.subject || '').toLowerCase();
  const preview = (email.bodyPreview || '').toLowerCase();
  const fromAddr = (email.from?.emailAddress?.address || '').toLowerCase();
  const fromName = (email.from?.emailAddress?.name || '').toLowerCase();
  const combined = `${subject} ${preview}`;
  const isHighImportance = email.importance === 'high';
  const isFlagged = email.flag?.flagStatus === 'flagged';

  // Score each category
  let urgentScore = 0;
  let adScore = 0;
  let archiveScore = 0;

  // Urgent signals
  if (isHighImportance) urgentScore += 3;
  if (isFlagged) urgentScore += 2;
  for (const kw of URGENT_KEYWORDS) {
    if (combined.includes(kw)) urgentScore += 2;
  }

  // Ad signals
  for (const kw of AD_KEYWORDS) {
    if (combined.includes(kw)) adScore += 2;
  }
  for (const pattern of AD_SENDER_PATTERNS) {
    if (fromAddr.includes(pattern)) adScore += 3;
  }

  // Archivable signals
  if (email.isRead) archiveScore += 1;
  for (const kw of ARCHIVABLE_INDICATORS) {
    if (combined.includes(kw)) archiveScore += 2;
  }

  // Determine primary category
  if (adScore >= 4) return 'advertisement';
  if (urgentScore >= 3) return 'urgent';
  if (archiveScore >= 3) return 'archivable';

  // Unread from a real person = actionable
  if (!email.isRead) return 'actionable';

  // Read email with no special signals
  return 'archivable';
}

// ── Display ──

const COLORS = {
  reset: '\x1b[0m',
  bold: '\x1b[1m',
  dim: '\x1b[2m',
  red: '\x1b[31m',
  green: '\x1b[32m',
  yellow: '\x1b[33m',
  blue: '\x1b[34m',
  magenta: '\x1b[35m',
  cyan: '\x1b[36m',
  white: '\x1b[37m',
  bgRed: '\x1b[41m',
  bgGreen: '\x1b[42m',
  bgYellow: '\x1b[43m',
  bgBlue: '\x1b[44m',
};

const CATEGORY_STYLE = {
  urgent:        { icon: '🔴', label: 'URGENT',        color: COLORS.red },
  actionable:    { icon: '🟡', label: 'ACTIONABLE',    color: COLORS.yellow },
  archivable:    { icon: '🟢', label: 'ARCHIVABLE',    color: COLORS.green },
  advertisement: { icon: '⚪', label: 'ADVERTISEMENT',  color: COLORS.dim },
};

function formatDate(isoStr) {
  const d = new Date(isoStr);
  const now = new Date();
  const diffMs = now - d;
  const diffH = Math.floor(diffMs / (1000 * 60 * 60));
  const diffD = Math.floor(diffMs / (1000 * 60 * 60 * 24));

  if (diffH < 1) return 'just now';
  if (diffH < 24) return `${diffH}h ago`;
  if (diffD < 7) return `${diffD}d ago`;
  return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
}

function printEmail(email, category) {
  const style = CATEGORY_STYLE[category];
  const from = email.from?.emailAddress?.name || email.from?.emailAddress?.address || 'Unknown';
  const date = formatDate(email.receivedDateTime);
  const read = email.isRead ? '' : `${COLORS.bold}[UNREAD]${COLORS.reset} `;
  const attach = email.hasAttachments ? ' 📎' : '';

  console.log(`  ${style.icon} ${style.color}[${style.label}]${COLORS.reset} ${read}${COLORS.bold}${email.subject || '(no subject)'}${COLORS.reset}${attach}`);
  console.log(`     ${COLORS.cyan}From:${COLORS.reset} ${from}  ${COLORS.dim}• ${date}${COLORS.reset}`);
  if (email.bodyPreview) {
    const preview = email.bodyPreview.slice(0, 120).replace(/\n/g, ' ');
    console.log(`     ${COLORS.dim}${preview}${preview.length >= 120 ? '...' : ''}${COLORS.reset}`);
  }
  console.log();
}

function printSummary(categorized) {
  const total = Object.values(categorized).reduce((s, arr) => s + arr.length, 0);
  console.log(`\n${COLORS.bold}═══════════════════════════════════════════════════════════════${COLORS.reset}`);
  console.log(`${COLORS.bold}  INBOX SUMMARY — ${total} emails analyzed${COLORS.reset}`);
  console.log(`${COLORS.bold}═══════════════════════════════════════════════════════════════${COLORS.reset}\n`);

  for (const [cat, emails] of Object.entries(categorized)) {
    const style = CATEGORY_STYLE[cat];
    console.log(`  ${style.icon}  ${style.color}${style.label}: ${emails.length}${COLORS.reset}`);
  }
  console.log();
}

function printRecommendations(categorized) {
  console.log(`${COLORS.bold}─── RECOMMENDATIONS ───${COLORS.reset}\n`);

  if (categorized.urgent.length > 0) {
    console.log(`  ${COLORS.red}⚡ ${categorized.urgent.length} urgent email(s) need your attention NOW${COLORS.reset}`);
  }
  if (categorized.actionable.length > 0) {
    console.log(`  ${COLORS.yellow}📋 ${categorized.actionable.length} unread email(s) to review when you have time${COLORS.reset}`);
  }
  if (categorized.archivable.length > 0) {
    console.log(`  ${COLORS.green}📦 ${categorized.archivable.length} email(s) safe to archive — already read or automated${COLORS.reset}`);
  }
  if (categorized.advertisement.length > 0) {
    console.log(`  ${COLORS.dim}🗑️  ${categorized.advertisement.length} advertisement(s) — consider unsubscribing or bulk-deleting${COLORS.reset}`);
  }
  console.log();
}

// ── Main ──

async function main() {
  const args = parseArgs();

  console.log(`\n${COLORS.bold}${COLORS.cyan}📧 Email Triage Tool — Microsoft 365${COLORS.reset}\n`);
  console.log(`${COLORS.dim}Authenticating with Azure AD...${COLORS.reset}`);

  const token = await getAccessToken();
  console.log(`${COLORS.green}✓ Authenticated${COLORS.reset}\n`);

  // List users mode
  if (args.listUsers) {
    const users = await listUsers(token);
    console.log(`${COLORS.bold}Users in tenant (${users.length}):${COLORS.reset}\n`);
    for (const u of users) {
      console.log(`  • ${COLORS.bold}${u.displayName}${COLORS.reset}`);
      console.log(`    ${COLORS.dim}Email: ${u.mail || 'N/A'}  |  UPN: ${u.userPrincipalName}${COLORS.reset}`);
      console.log(`    ${COLORS.dim}ID: ${u.id}${COLORS.reset}\n`);
    }
    return;
  }

  // Determine which user(s) to triage
  let targetUsers;
  if (args.user) {
    targetUsers = [{ userPrincipalName: args.user, displayName: args.user }];
  } else {
    console.log(`${COLORS.dim}Discovering users in tenant...${COLORS.reset}`);
    targetUsers = await listUsers(token);
    console.log(`${COLORS.green}✓ Found ${targetUsers.length} user(s)${COLORS.reset}\n`);
  }

  for (const user of targetUsers) {
    const userId = user.userPrincipalName || user.id;
    console.log(`${COLORS.bold}${COLORS.magenta}━━━ Inbox: ${user.displayName} (${user.mail || userId}) ━━━${COLORS.reset}\n`);

    let emails;
    try {
      emails = await getInbox(token, userId, args.top);
    } catch (err) {
      console.log(`  ${COLORS.red}✗ Could not access inbox: ${err.message}${COLORS.reset}\n`);
      continue;
    }

    if (emails.length === 0) {
      console.log(`  ${COLORS.dim}Inbox is empty.${COLORS.reset}\n`);
      continue;
    }

    // Apply sender filter if specified
    if (args.filterFrom) {
      emails = emails.filter(e => {
        const addr = (e.from?.emailAddress?.address || '').toLowerCase();
        const name = (e.from?.emailAddress?.name || '').toLowerCase();
        return addr.includes(args.filterFrom) || name.includes(args.filterFrom);
      });
      console.log(`${COLORS.dim}Filtered to ${emails.length} email(s) from "${args.filterFrom}"${COLORS.reset}\n`);
    }

    // Categorize
    const categorized = { urgent: [], actionable: [], archivable: [], advertisement: [] };
    for (const email of emails) {
      const cat = categorizeEmail(email);
      categorized[cat].push(email);
    }

    if (args.json) {
      console.log(JSON.stringify(categorized, null, 2));
      continue;
    }

    // Print summary first
    printSummary(categorized);

    // Print urgent emails first
    if (categorized.urgent.length > 0) {
      console.log(`${COLORS.bold}${COLORS.red}─── URGENT ───${COLORS.reset}\n`);
      for (const e of categorized.urgent) printEmail(e, 'urgent');
    }

    // Then actionable
    if (categorized.actionable.length > 0) {
      console.log(`${COLORS.bold}${COLORS.yellow}─── ACTIONABLE ───${COLORS.reset}\n`);
      for (const e of categorized.actionable) printEmail(e, 'actionable');
    }

    // Emails from Malcolm (special highlight)
    const malcolmEmails = emails.filter(e => {
      const addr = (e.from?.emailAddress?.address || '').toLowerCase();
      const name = (e.from?.emailAddress?.name || '').toLowerCase();
      return addr.includes('malcolm') || name.includes('malcolm');
    });
    if (malcolmEmails.length > 0 && !args.filterFrom) {
      console.log(`${COLORS.bold}${COLORS.magenta}─── FROM MALCOLM ───${COLORS.reset}\n`);
      for (const e of malcolmEmails) {
        const cat = categorizeEmail(e);
        printEmail(e, cat);
      }
    }

    // Archivable (condensed)
    if (categorized.archivable.length > 0) {
      console.log(`${COLORS.bold}${COLORS.green}─── ARCHIVABLE (${categorized.archivable.length}) ───${COLORS.reset}\n`);
      for (const e of categorized.archivable) printEmail(e, 'archivable');
    }

    // Ads (condensed)
    if (categorized.advertisement.length > 0) {
      console.log(`${COLORS.bold}${COLORS.dim}─── ADVERTISEMENTS (${categorized.advertisement.length}) ───${COLORS.reset}\n`);
      for (const e of categorized.advertisement) printEmail(e, 'advertisement');
    }

    printRecommendations(categorized);
  }

  console.log(`${COLORS.bold}${COLORS.cyan}Done! 🎉${COLORS.reset}\n`);
}

main().catch(err => {
  console.error(`${COLORS.red}Error: ${err.message}${COLORS.reset}`);
  process.exit(1);
});
