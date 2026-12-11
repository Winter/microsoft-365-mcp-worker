/** The few HTML pages this Worker serves. No scripts; everything dynamic is escaped. */
import type { ConsentDescription } from '@cloudflare/workers-oauth-provider';
import { CATEGORIES } from './catalog/index.ts';
import type { Config } from './config.ts';
import { escapeHtml, pageHeaders } from './security.ts';
import { ACCESS_CLASSES, ACCESS_DESCRIPTIONS, atLeast, featureOf, PROFILE_INFO, RISK_DESCRIPTIONS, type Access, type Profile, type Risk } from './types.ts';

const STYLE = `
:root { color-scheme: light dark; --bg: #f6f7f9; --card: #fff; --text: #16181d; --muted: #5d6470; --line: #d9dde3; --accent: #0b6bcb; --accent-text: #fff; --warn-bg: #fff4d6; --warn-text: #6b4a00; --err-bg: #fde8e8; --err-text: #8f1d1d; }
@media (prefers-color-scheme: dark) { :root { --bg: #111317; --card: #1a1d23; --text: #eceef2; --muted: #a0a7b4; --line: #2f343d; --accent: #4c9bf0; --accent-text: #08111c; --warn-bg: #3a2f10; --warn-text: #f3d27a; --err-bg: #3d1717; --err-text: #f5b5b5; } }
* { box-sizing: border-box; }
body { margin: 0; padding: 32px 16px; background: var(--bg); color: var(--text); font: 16px/1.5 system-ui, -apple-system, "Segoe UI", Roboto, sans-serif; }
main { max-width: 640px; margin: 0 auto; background: var(--card); border: 1px solid var(--line); border-radius: 12px; padding: 28px; }
h1 { margin: 0 0 4px; font-size: 22px; line-height: 1.25; }
h2 { margin: 22px 0 4px; font-size: 16px; }
p { margin: 12px 0; }
.muted { color: var(--muted); font-size: 14px; }
.note { border-radius: 8px; padding: 10px 12px; font-size: 14px; margin: 14px 0; }
.warn { background: var(--warn-bg); color: var(--warn-text); }
.error { background: var(--err-bg); color: var(--err-text); }
fieldset { border: 1px solid var(--line); border-radius: 8px; padding: 6px 14px 10px; margin: 18px 0; }
legend { padding: 0 6px; font-weight: 600; font-size: 14px; }
.category { padding: 10px 0; }
.category + .category { border-top: 1px solid var(--line); }
.category strong { display: block; }
.category .about { color: var(--muted); font-size: 14px; }
.ticks { display: flex; flex-wrap: wrap; gap: 4px 16px; margin-top: 6px; }
.ticks label { display: inline-flex; gap: 6px; align-items: center; font-size: 14px; white-space: nowrap; }
.ticks label span { color: var(--muted); }
.ticks .risk-high, dt.risk-high { color: var(--warn-text); font-weight: 600; }
.ticks .risk-critical, dt.risk-critical { color: var(--err-text); font-weight: 600; }
dl { margin: 8px 0 0; font-size: 14px; }
dt { font-weight: 600; float: left; clear: left; width: 68px; }
dd { margin: 0 0 4px 76px; color: var(--muted); }
.actions { display: flex; gap: 10px; margin-top: 20px; }
button { font: inherit; padding: 10px 18px; border-radius: 8px; border: 1px solid var(--line); background: transparent; color: inherit; cursor: pointer; }
button.primary { background: var(--accent); border-color: var(--accent); color: var(--accent-text); font-weight: 600; }
code { font: 14px ui-monospace, SFMono-Regular, Menlo, monospace; overflow-wrap: anywhere; }
ul { padding-left: 20px; }
`;

function page(title: string, body: string, status = 200, headers?: Headers): Response {
  const html = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex">
<title>${escapeHtml(title)}</title>
<style>${STYLE}</style>
</head>
<body><main>${body}</main></body>
</html>`;
  return new Response(html, { status, headers: pageHeaders(headers) });
}

export function landingPage(origin: string, profiles: readonly Profile[], redirectUri: string): Response {
  const endpoints = profiles
    .map((profile) => `<h2>${escapeHtml(PROFILE_INFO[profile].title)}</h2>
<p class="muted">${escapeHtml(PROFILE_INFO[profile].about)}</p>
<p><code>${escapeHtml(origin)}${PROFILE_INFO[profile].path}</code></p>`)
    .join('\n');
  return page(
    'Microsoft 365 MCP server',
    `<h1>Microsoft 365 MCP server</h1>
<p>This server is running. Add it to your MCP client with ${profiles.length > 1 ? 'one of these addresses' : 'this address'}:</p>
${endpoints}
<p class="muted">Your client opens a sign-in page where you choose what it may do, then takes you to Microsoft. You sign in with your own work account, and the client works within what that account may do.</p>
<p class="muted">Setting this server up? ${profiles.length > 1 ? 'Each of its Microsoft Entra app registrations' : 'Its Microsoft Entra app registration'} needs this Web redirect URI:</p>
<p><code>${escapeHtml(redirectUri)}</code></p>`,
  );
}

export function messagePage(title: string, message: string, status: number, headers?: Headers): Response {
  return page(title, `<h1>${escapeHtml(title)}</h1><p>${escapeHtml(message)}</p>`, status, headers);
}

export function misconfiguredResponse(request: Request, problems: string[]): Response {
  if ((request.headers.get('Accept') ?? '').includes('text/html')) {
    return page(
      'Setup is not finished',
      `<h1>Setup is not finished</h1>
<p>This server refuses to run until these are fixed:</p>
<ul>${problems.map((problem) => `<li>${escapeHtml(problem)}</li>`).join('')}</ul>
<p class="muted">Set them in the Cloudflare dashboard under Workers &amp; Pages &rarr; this Worker &rarr; Settings &rarr; Variables and Secrets, or fix permissions.json and deploy again.</p>`,
      503,
    );
  }
  return Response.json({ error: 'server_misconfigured', problems }, { status: 503, headers: { 'Cache-Control': 'no-store' } });
}

export type ConsentNotice = 'no_access';

export interface ConsentPageOptions {
  details: ConsentDescription;
  profile: Profile;
  handle: string;
  /** The original authorization query, so a failed attempt can start again cleanly. */
  returnQuery: string;
  config: Config;
  notice?: ConsentNotice;
  headers: Headers;
}

/**
 * The page where the person chooses what this connection may do. Only reading is ticked to
 * start with, whatever the client asked for: anything that changes or sends is opted into here,
 * by the person, per connection.
 */
export function consentPage({ details, profile, handle, returnQuery, config, notice, headers }: ConsentPageOptions): Response {
  const name = escapeHtml(details.clientName);
  const product = PROFILE_INFO[profile].title;
  const offered = config.permissions.features[profile];
  const counts = new Map<string, number>();
  const risks = new Map<string, Risk>();
  for (const entry of config.permissions.tools.values()) {
    if (!entry.enabled || entry.tool.profile !== profile) continue;
    const feature = featureOf(entry.tool);
    counts.set(feature, (counts.get(feature) ?? 0) + 1);
    const highest = risks.get(feature);
    if (!highest || atLeast(entry.tool.risk, highest)) risks.set(feature, entry.tool.risk);
  }
  const offeredRisks = new Set(risks.values());
  const classesInUse = ACCESS_CLASSES.filter((access) => offered.some((feature) => feature.endsWith(`.${access}`)));

  const origin = details.clientDomain
    ? `Published by <strong>${escapeHtml(details.clientDomain)}</strong>.`
    : 'This app registered itself, so its name is not verified.';
  const notices: Record<ConsentNotice, string> = { no_access: 'Tick at least one box.' };

  const rows = CATEGORIES.filter((category) => category.profile === profile)
    .map((category) => {
      const ticks = ACCESS_CLASSES.filter((access) => offered.includes(`${category.name}.${access}`))
        .map((access: Access) => {
          const feature = `${category.name}.${access}`;
          const total = counts.get(feature) ?? 0;
          const risk = risks.get(feature) ?? 'low';
          return `<label><input type="checkbox" name="feature" value="${feature}"${access === 'read' ? ' checked' : ''}> ${access} <span>(${total}, <span class="risk-${risk}">${risk}</span>)</span></label>`;
        })
        .join('');
      if (!ticks) return '';
      return `<div class="category"><strong>${escapeHtml(category.title)}</strong><span class="about">${escapeHtml(category.description)}</span><div class="ticks">${ticks}</div></div>`;
    })
    .join('\n');

  const legend = classesInUse.map((access) => `<dt>${access}</dt><dd>${escapeHtml(ACCESS_DESCRIPTIONS[access])}</dd>`).join('');
  const riskLegend = (['high', 'critical'] as const)
    .filter((risk) => offeredRisks.has(risk))
    .map((risk) => `<dt class="risk-${risk}">${risk}</dt><dd>${escapeHtml(RISK_DESCRIPTIONS[risk])}</dd>`)
    .join('');
  const microsoft =
    config.consentMode === 'incremental'
      ? 'Next you sign in to Microsoft with your own work account. Microsoft may ask you to approve the matching Microsoft 365 permissions.'
      : 'Next you sign in to Microsoft with your own work account.';

  const body = `<h1>Connect ${name} to ${escapeHtml(product)}?</h1>
<p class="muted">${origin} Access will be sent to <strong>${escapeHtml(details.redirectHost)}</strong>.</p>
${details.redirectIsLoopback ? '<p class="note warn"><strong>This sends access to an app on your computer.</strong> Continue only if you just started connecting from it.</p>' : ''}
${profile === 'admin' ? '<p class="note warn"><strong>This is the administrator connection.</strong> Its tools act across your whole organization with your administrator roles. Tick only what you need for the work at hand.</p>' : ''}
${notice ? `<p class="note error" role="alert">${notices[notice]}</p>` : ''}
${offered.length ? '' : '<p class="note warn">This server\'s permissions.json does not enable any tools here, so there is nothing to grant.</p>'}
<form method="post" action="/authorize" autocomplete="off">
<input type="hidden" name="handle" value="${escapeHtml(handle)}">
<input type="hidden" name="return" value="${escapeHtml(returnQuery)}">
<input type="hidden" name="profile" value="${profile}">
<fieldset><legend>What ${name} may do</legend>
${rows}
</fieldset>
<dl>${legend}</dl>
${riskLegend ? `<p class="muted">Risk levels:</p><dl>${riskLegend}</dl>` : ''}
<p class="muted">After each box: how many tools it covers, and the highest risk among them, which is the most harm one of them could do if the assistant used it wrongly. Only what this server's permissions.json enables is offered${config.permissions.readOnly ? ', and READ_ONLY is on' : ''}. To change your choice later, disconnect and connect again.</p>
<p>${microsoft} ${name} then works as you: it can reach only what your account can, within what is ticked above. Continue only if you started connecting it yourself.</p>
<div class="actions">
<button class="primary" type="submit" name="decision" value="approve">Continue to Microsoft</button>
<button type="submit" name="decision" value="deny">Cancel</button>
</div>
</form>`;
  return page(`Connect ${details.clientName} to ${product}`, body, notice ? 400 : 200, headers);
}
