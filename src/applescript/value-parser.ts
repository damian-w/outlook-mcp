/**
 * Parser for AppleScript values printed by `osascript -s s` ("recompilable source" form).
 *
 * Supported: strings, integers, reals, booleans, `missing value`, lists and records with plain
 * identifier keys. Anything else (dates, raw «…» codes, enums) is rejected, because every script in
 * this project converts such values to text or numbers before returning them.
 */

export type ASValue = string | number | boolean | null | ASValue[] | { [key: string]: ASValue };

export class ASParseError extends Error {
  constructor(message: string, position: number) {
    super(`${message} at offset ${position}`);
    this.name = 'ASParseError';
  }
}

export function parseASValue(text: string): ASValue {
  const p = new Parser(text);
  p.skipSpace();
  if (p.done()) return null;
  const value = p.value();
  p.skipSpace();
  if (!p.done()) throw new ASParseError('Unexpected trailing characters', p.pos);
  return value;
}

class Parser {
  pos = 0;
  private readonly s: string;
  constructor(s: string) {
    this.s = s;
  }

  done(): boolean {
    return this.pos >= this.s.length;
  }

  skipSpace(): void {
    while (this.pos < this.s.length && /\s/.test(this.s[this.pos]!)) this.pos++;
  }

  value(): ASValue {
    this.skipSpace();
    const ch = this.s[this.pos];
    if (ch === '"') return this.string();
    if (ch === '{') return this.listOrRecord();
    if (ch === '-' || (ch !== undefined && ch >= '0' && ch <= '9')) return this.number();
    if (this.s.startsWith('true', this.pos)) return this.word('true', true);
    if (this.s.startsWith('false', this.pos)) return this.word('false', false);
    if (this.s.startsWith('missing value', this.pos)) return this.word('missing value', null);
    throw new ASParseError('Unsupported AppleScript value', this.pos);
  }

  private word<T extends ASValue>(w: string, v: T): T {
    this.pos += w.length;
    return v;
  }

  private string(): string {
    // Opening quote already confirmed. Inside a string only \" and \\ are escaped by osascript;
    // tabs, CR and LF appear literally.
    this.pos++;
    let out = '';
    while (this.pos < this.s.length) {
      const ch = this.s[this.pos]!;
      if (ch === '\\') {
        const next = this.s[this.pos + 1];
        if (next === '"' || next === '\\') {
          out += next;
          this.pos += 2;
          continue;
        }
        if (next === 'n') {
          out += '\n';
          this.pos += 2;
          continue;
        }
        if (next === 't') {
          out += '\t';
          this.pos += 2;
          continue;
        }
        if (next === 'r') {
          out += '\r';
          this.pos += 2;
          continue;
        }
        out += ch;
        this.pos++;
        continue;
      }
      if (ch === '"') {
        this.pos++;
        return out;
      }
      out += ch;
      this.pos++;
    }
    throw new ASParseError('Unterminated string', this.pos);
  }

  private number(): number {
    const m = /^-?\d+(?:\.\d+)?(?:E[+-]?\d+)?/i.exec(this.s.slice(this.pos, this.pos + 40));
    if (!m) throw new ASParseError('Invalid number', this.pos);
    this.pos += m[0].length;
    return Number(m[0]);
  }

  private listOrRecord(): ASValue[] | { [key: string]: ASValue } {
    this.pos++; // {
    this.skipSpace();
    if (this.s[this.pos] === '}') {
      this.pos++;
      return [];
    }
    // A record starts with `identifier:`; a list item never does.
    const isRecord = /^[A-Za-z_][A-Za-z0-9_]*:/.test(this.s.slice(this.pos, this.pos + 80));
    if (isRecord) {
      const rec: { [key: string]: ASValue } = Object.create(null);
      for (;;) {
        this.skipSpace();
        const km = /^([A-Za-z_][A-Za-z0-9_]*):/.exec(this.s.slice(this.pos, this.pos + 80));
        if (!km) throw new ASParseError('Invalid record key', this.pos);
        this.pos += km[0].length;
        rec[km[1]!] = this.value();
        if (this.separator()) break;
      }
      return rec;
    }
    const list: ASValue[] = [];
    for (;;) {
      list.push(this.value());
      if (this.separator()) break;
    }
    return list;
  }

  /** Consumes `,` (returns false) or `}` (returns true). */
  private separator(): boolean {
    this.skipSpace();
    const ch = this.s[this.pos];
    if (ch === ',') {
      this.pos++;
      return false;
    }
    if (ch === '}') {
      this.pos++;
      return true;
    }
    throw new ASParseError('Expected , or }', this.pos);
  }
}
