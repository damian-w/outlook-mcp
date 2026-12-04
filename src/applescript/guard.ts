/**
 * Static read-only guard for every AppleScript this server runs.
 *
 * All scripts are fixed text in this repository (user input only ever arrives as `argv`), so the
 * guard checks the exact text that will execute. It rejects:
 *  - commands that change Outlook data or settings (send, delete, move, make, set-a-property …)
 *  - commands that make Outlook contact Exchange or other servers (sync, autodiscover, query …)
 *  - anything that escapes AppleScript (do shell script, run script, other applications, raw «codes»)
 *  - `set` targets that are not script variables. Outlook terms such as `owner` or `subject` would
 *    otherwise turn an innocent-looking assignment into a property write, so every variable must use
 *    the `vName` naming convention.
 *  - `save`, except the single form used to copy an attachment or message to a local file.
 */

const FORBIDDEN_WORDS = [
  // changes data, settings or UI state
  'send',
  'delete',
  'move',
  'duplicate',
  'make',
  'reply',
  'forward',
  'redirect',
  'accept',
  'decline',
  'cancel',
  'purge',
  'empty',
  'import',
  'export',
  'open',
  'close',
  'quit',
  'print',
  'activate',
  'launch',
  'reopen',
  'copy',
  'mark',
  'clear',
  'repair',
  'update',
  'add',
  'permanently',
  'permissions',
  'autoreply',
  'reminders',
  // makes Outlook talk to Exchange or another server
  'sync',
  'autodiscover',
  'query',
  'verify',
  'download',
  'resolve',
  'expand',
  'search',
  'delegate',
  'occurrence',
  'freebusy',
  'oab',
  'image',
  'load',
  // escapes from AppleScript, other apps, files, UI and the network
  'shell',
  'osascript',
  'keystroke',
  'click',
  'do', // do shell script, do script, do JavaScript, do Visual Basic
  'use', // use framework / use scripting additions (AppleScriptObjC)
  'framework',
  'write',
  'eof',
  'mount',
  'volume',
  'clipboard',
  'display',
  'choose',
  'app', // shorthand for `application`
];

const FORBIDDEN_PHRASES = [
  'run script',
  'load script',
  'store script',
  'open location',
  'handle url',
  'system events',
  'do shell',
  'with administrator',
  'ignoring application responses',
  'go to',
  'current application', // AppleScriptObjC bridge
].map((p) => ({ p, re: new RegExp(`\\b${p.split(' ').join('\\s+')}\\b`, 'i') }));

/**
 * AppleScript identifiers ignore case, so `vIew` IS `view`. A v-name equal to one of these
 * dictionary terms (Outlook, Standard Additions, Cocoa Standard Suite) would silently become that
 * term, turning `set vIew to …` into a property write.
 */
const V_TERMS = new Set([
  'value',
  'vcard',
  'verify',
  'version',
  'vertical',
  'via',
  'view',
  'visible',
  'voice',
  'voices',
  'volume',
]);

const VAR = String.raw`v[A-Z][A-Za-z0-9]*`;
const ALLOWED_SET_TARGETS = [
  new RegExp(`^${VAR}$`),
  new RegExp(`^end of ${VAR}(?:'s ${VAR})?$`),
  new RegExp(`^${VAR}'s ${VAR}$`),
  // fields of a local AppleScript date held in a script variable
  new RegExp(`^(?:day|month|year|time) of ${VAR}$`),
  /^AppleScript's text item delimiters$/,
];
const ALLOWED_SAVE = new RegExp(`^save ${VAR} in \\(POSIX file ${VAR}\\)$`);
const ALLOWED_APPS = new Set(['Microsoft Outlook']);

export class ReadOnlyGuardError extends Error {
  constructor(problems: string[]) {
    super(`Script rejected by read-only guard: ${problems.join('; ')}`);
    this.name = 'ReadOnlyGuardError';
  }
}

/**
 * Checks the script text exactly as it will run. Nothing is stripped first: comments and strings
 * are checked like code (so neither can hide anything), and block or `#` comments are refused.
 */
export function findGuardProblems(script: string): string[] {
  const problems: string[] = [];
  const code = script;

  for (const w of FORBIDDEN_WORDS) {
    if (new RegExp(`\\b${w}\\b`, 'i').test(code)) problems.push(`forbidden word "${w}"`);
  }
  for (const { p, re } of FORBIDDEN_PHRASES) {
    if (re.test(code)) problems.push(`forbidden phrase "${p}"`);
  }
  if (code.includes('«') || code.includes('»')) problems.push('raw «event» or «class» codes');
  if (code.includes('(*') || code.includes('*)')) problems.push('block comments are not allowed');
  if (code.includes('#')) problems.push('"#" (comments or otherwise) is not allowed');

  // Every reference to an application must name Outlook literally (no computed names, no ids).
  for (const m of code.matchAll(/\bapplication\b(\s*"([^"]*)")?/gi)) {
    if (!m[1] || !ALLOWED_APPS.has(m[2]!)) {
      problems.push(`application reference "${m[0].trim()}" is not allowed`);
    }
  }
  // Script libraries (`script "Name"`) load code from disk.
  if (/\bscript\s*"/i.test(code)) problems.push('script library references are not allowed');

  for (const m of code.matchAll(/\bv[A-Z][A-Za-z0-9]*\b/g)) {
    if (V_TERMS.has(m[0].toLowerCase())) {
      problems.push(`variable "${m[0]}" is the dictionary term "${m[0].toLowerCase()}"`);
    }
  }

  for (const line of code.split('\n')) {
    const t = line.trim();
    // `run` only as the script's own handler; anywhere else it can launch an app or a script.
    if (/\brun\b/i.test(t) && !/^(?:on run argv|end run)$/.test(t)) {
      problems.push(`"run" outside the run handler: "${t}"`);
    }
    // Every `set … to` on the line, including one-liners such as `if … then set vX to …`.
    const sets = [...t.matchAll(/\bset\s+(.+?)\s+to\b/gi)];
    for (const m of sets) {
      const target = m[1]!;
      if (!ALLOWED_SET_TARGETS.some((re) => re.test(target))) {
        problems.push(`set target "${target}" is not a v-prefixed script variable`);
      }
    }
    if (sets.length === 0 && /\bset\b/i.test(t)) {
      problems.push(`unrecognised set statement "${t}"`);
    }
    if (/\bsave\b/i.test(t) && !ALLOWED_SAVE.test(t)) {
      problems.push(`save statement not in the allowed form: "${t}"`);
    }
    const loop = /^repeat with\s+(\S+)/i.exec(t);
    if (loop && !new RegExp(`^${VAR}$`).test(loop[1]!)) {
      problems.push(`loop variable "${loop[1]}" is not v-prefixed`);
    }
    const prop = /^property\s+(\S+?)\s*:/i.exec(t);
    if (prop && !new RegExp(`^${VAR}$`).test(prop[1]!)) {
      problems.push(`script property "${prop[1]}" is not v-prefixed`);
    }
    const scriptObj = /^script\s+(\S+)/i.exec(t);
    if (scriptObj && !new RegExp(`^${VAR}$`).test(scriptObj[1]!)) {
      problems.push(`script object "${scriptObj[1]}" is not v-prefixed`);
    }
  }
  return [...new Set(problems)];
}

export function assertReadOnly(script: string): void {
  const problems = findGuardProblems(script);
  if (problems.length > 0) throw new ReadOnlyGuardError(problems);
}
