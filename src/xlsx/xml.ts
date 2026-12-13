const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

export function decodeXml(text: string): string {
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, e: string) => {
    if (e[0] === '#') {
      const code = e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return Number.isFinite(code) && code <= 0x10ffff ? String.fromCodePoint(code) : '';
    }
    return ENTITIES[e] ?? '';
  });
}

/** UTF-16 code units XML 1.0 cannot carry: U+0000-U+0008, U+000B, U+000C, U+000E-U+001F, U+FFFE, U+FFFF. */
export function isXmlForbiddenCode(code: number): boolean {
  return code <= 0x08 || code === 0x0b || code === 0x0c || (code >= 0x0e && code <= 0x1f) || code === 0xfffe || code === 0xffff;
}

export function stripXmlForbidden(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i++) if (!isXmlForbiddenCode(text.charCodeAt(i))) out += text[i];
  return out;
}

export function encodeXml(text: string): string {
  // Characters XML 1.0 cannot carry are dropped rather than corrupting the part.
  return stripXmlForbidden(text)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

export function attr(tag: string, name: string): string | undefined {
  const m = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  return m ? decodeXml(m[1] ?? m[2] ?? '') : undefined;
}

const MAIN_NAMESPACES = new Set(['http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main']);

/**
 * The prefix a part gives SpreadsheetML when its root element carries one: Hancom Cell writes `<x:workbook
 * xmlns:x="...">` and `<x:c>`. Undefined for the usual unprefixed parts.
 */
export function mainPrefix(xml: string): string | undefined {
  const root = /<(?![?!])([^\s/>]+)([^>]*)>/.exec(xml);
  const colon = root?.[1].indexOf(':') ?? -1;
  if (!root || colon <= 0) return undefined;
  const prefix = root[1].slice(0, colon);
  return MAIN_NAMESPACES.has(attr(root[2], `xmlns:${prefix}`) ?? '') ? prefix : undefined;
}

const escapedPrefix = (prefix: string) => prefix.replace(/[.]/g, '\\.');

/** Drops the SpreadsheetML prefix from every element name so the readers' unprefixed patterns apply. */
export function withoutPrefix(xml: string, prefix: string): string {
  return xml.replace(new RegExp(`<(/?)${escapedPrefix(prefix)}:`, 'g'), '<$1');
}

/** Puts the prefix on every unprefixed element name: the inverse of withoutPrefix for a part that had no unprefixed element. */
export function withPrefix(xml: string, prefix: string): string {
  return xml.replace(/<(\/?)([A-Za-z_][\w.-]*)(?=[\s/>])/g, `<$1${prefix}:$2`);
}

/** SpreadsheetML without its element prefix, for reading. Unprefixed parts come back unchanged. */
export function plainSpreadsheetMl(xml: string): string;
export function plainSpreadsheetMl(xml: string | undefined): string | undefined;
export function plainSpreadsheetMl(xml: string | undefined): string | undefined {
  const prefix = xml === undefined ? undefined : mainPrefix(xml);
  return prefix ? withoutPrefix(xml!, prefix) : xml;
}

export function xmlTrue(value: string | undefined): boolean {
  return value === '1' || value === 'true';
}

export function unsignedInt(value: string | undefined): number | undefined {
  if (value === undefined || !/^\d+$/.test(value)) return undefined;
  const number = Number(value);
  return Number.isSafeInteger(number) ? number : undefined;
}
