import { attr, unsignedInt, xmlTrue } from './xml';

type Horizontal = 'general' | 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
type Vertical = 'top' | 'center' | 'bottom' | 'justify' | 'distributed';

const HORIZONTAL = new Set<string>(['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'] satisfies Horizontal[]);
const VERTICAL = new Set<string>(['top', 'center', 'bottom', 'justify', 'distributed'] satisfies Vertical[]);

interface FontStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  neutralTheme?: boolean;
}

export interface CellStyle extends FontStyle {
  fill?: string;
  hAlign?: Horizontal;
  vAlign?: Vertical;
}

const INDEXED = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];
const THEME_ORDER = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];

function rgb(value: string | undefined): string | undefined {
  return value && /^(?:[\da-f]{2})?[\da-f]{6}$/i.test(value) ? `#${value.slice(-6).toLowerCase()}` : undefined;
}

function channels(color: string): number[] {
  return [1, 3, 5].map(offset => parseInt(color.slice(offset, offset + 2), 16) / 255);
}

function applyTint(color: string, tint: number): string {
  if (!tint) return color;
  const source = channels(color);
  const high = Math.max(...source), low = Math.min(...source);
  const light = (high + low) / 2;
  const next = tint < 0 ? light * (1 + tint) : light * (1 - tint) + tint;
  // For fixed HSL hue and saturation, every channel's distance from lightness
  // scales by the same factor as the chroma.
  const scale = high === low ? 0 : Math.min(next, 1 - next) / Math.min(light, 1 - light);
  return '#' + source.map(value => Math.round((next + (value - light) * scale) * 255).toString(16).padStart(2, '0')).join('');
}

function themeColors(xml = ''): Array<string | undefined> {
  const scheme = /<(?:[\w.-]+:)?clrScheme\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?clrScheme>/.exec(xml)?.[1] ?? '';
  return THEME_ORDER.map(name => {
    const entry = new RegExp(`<(?:[\\w.-]+:)?${name}\\b[^>]*>([\\s\\S]*?)<\\/(?:[\\w.-]+:)?${name}>`).exec(scheme)?.[1] ?? '';
    const tag = /<(?:[\w.-]+:)?(srgbClr|sysClr)\b[^>]*>/.exec(entry);
    return tag && rgb(attr(tag[0], tag[1] === 'sysClr' ? 'lastClr' : 'val')) || undefined;
  });
}

function fontFlag(xml: string, name: string): boolean {
  const tag = new RegExp(`<${name}\\b[^>]*>`).exec(xml)?.[0];
  const value = tag && attr(tag, 'val');
  return !!tag && value !== 'none' && value !== '0' && value !== 'false';
}

export function parseCellStyles(xml: string | undefined, themeXml?: string): CellStyle[] | undefined {
  if (!xml || !/<styleSheet\b[^>]*>[\s\S]*<\/styleSheet>/.test(xml)) return undefined;
  const theme = themeColors(themeXml);
  const indexed = /<indexedColors\b[^>]*>([\s\S]*?)<\/indexedColors>/.exec(xml)?.[1];
  const palette = indexed === undefined ? INDEXED.map(rgb) : Array.from(indexed.matchAll(/<rgbColor\b[^>]*>/g), m => rgb(attr(m[0], 'rgb')));
  const colorOf = (tag: string | undefined): string | undefined => {
    if (!tag || xmlTrue(attr(tag, 'auto'))) return undefined;
    const index = unsignedInt(attr(tag, 'indexed'));
    const themeIndex = unsignedInt(attr(tag, 'theme'));
    const color = rgb(attr(tag, 'rgb'))
      ?? (index !== undefined && index < 64 ? palette[index] : undefined)
      ?? (themeIndex !== undefined ? theme[themeIndex] : undefined);
    const tint = Number(attr(tag, 'tint'));
    return color && applyTint(color, Number.isFinite(tint) ? Math.max(-1, Math.min(1, tint)) : 0);
  };
  const fontXml = /<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(xml)?.[1] ?? '';
  const fonts = Array.from(fontXml.matchAll(/<font\b[^>]*?(?:\/>|>([\s\S]*?)<\/font>)/g), m => {
    const body = m[1] ?? '';
    const tag = /<color\b[^>]*>/.exec(body)?.[0];
    const color = colorOf(tag);
    const themeIndex = tag && attr(tag, 'theme');
    return { bold: fontFlag(body, 'b'), italic: fontFlag(body, 'i'), underline: fontFlag(body, 'u'), strike: fontFlag(body, 'strike'),
      color, neutralTheme: !!color && (themeIndex === '0' || themeIndex === '1') };
  });
  const fillXml = /<fills\b[^>]*>([\s\S]*?)<\/fills>/.exec(xml)?.[1] ?? '';
  const fills = Array.from(fillXml.matchAll(/<fill\b[^>]*?(?:\/>|>([\s\S]*?)<\/fill>)/g), m => {
    const pattern = /<patternFill\b[^>]*?(?:\/>|>([\s\S]*?)<\/patternFill>)/.exec(m[1] ?? '');
    return pattern && attr(pattern[0].slice(0, pattern[0].indexOf('>') + 1), 'patternType') === 'solid'
      ? colorOf(/<fgColor\b[^>]*>/.exec(pattern[1] ?? '')?.[0]) : undefined;
  });
  const xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '';
  return Array.from(xfs.matchAll(/<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/g), m => {
    const alignment = /<alignment\b[^>]*>/.exec(m[2] ?? '')?.[0] ?? '';
    const h = attr(alignment, 'horizontal'), v = attr(alignment, 'vertical');
    return {
      ...fonts[unsignedInt(attr(m[1], 'fontId')) ?? 0],
      fill: fills[unsignedInt(attr(m[1], 'fillId')) ?? 0],
      hAlign: h && HORIZONTAL.has(h) ? h as Horizontal : undefined,
      vAlign: v && VERTICAL.has(v) ? v as Vertical : undefined,
    };
  });
}

/**
 * Text colour without a fill sits on the theme's own background. 'light' text is below 2:1 against white, 'dark' text
 * below 2:1 against Obsidian's dark background (#1e1e1e); the view drops such a colour only in the theme it would vanish in.
 */
export function textTone(color: string): 'light' | 'dark' | undefined {
  const [r, g, b] = channels(color).map(c => c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
  const luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return luminance > 0.475 ? 'light' : luminance < 0.076 ? 'dark' : undefined;
}

export function displayFontColor(style: CellStyle): string | undefined {
  if (style.fill && !style.color) {
    const [r, g, b] = channels(style.fill).map(c => c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
    return 0.2126 * r + 0.7152 * g + 0.0722 * b >= 0.1791288 ? '#000000' : '#ffffff';
  }
  if (!style.fill && style.color) {
    const values = channels(style.color);
    if (style.neutralTheme || values.every(c => c <= 0.09) || values.every(c => c >= 0.94)) return undefined;
  }
  return style.color;
}
