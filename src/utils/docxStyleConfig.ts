import {
  BorderStyle,
  LineRuleType,
  Paragraph,
  type IStylesOptions,
} from 'docx';

/* ============================================================================
 * KONFIGURASI TERPUSAT TIPOGRAFI, SPASI & 5 WARNA TEMA DOKUMEN WORD (.docx)
 * ============================================================================ */

export const DOCX_FONT = 'Times New Roman';
export const DOCX_SIZE_BODY = 22; // 11 pt (half-points) — seluruh teks isi, subjudul, tabel, soal, TTD, footer
export const DOCX_SIZE_TITLE = 28; // 14 pt (half-points) — khusus judul utama dokumen (Bold)
export const DOCX_TEXT_BLACK = '000000';
export const DOCX_TEXT_MUTED = '374151';

export const DOCX_SPACING = {
  before: 0,
  after: 0,
  line: 240, // Single 1.0 (240 = 1.0x in OOXML)
  lineRule: LineRuleType.AUTO,
} as const;

export const DOCX_CELL_MARGINS = {
  top: 40,
  bottom: 40,
  left: 80,
  right: 80,
} as const;

export const DOCX_DEFAULT_STYLES: IStylesOptions = {
  default: {
    document: {
      run: {
        font: DOCX_FONT,
        size: DOCX_SIZE_BODY,
        color: DOCX_TEXT_BLACK,
      },
      paragraph: {
        spacing: { ...DOCX_SPACING },
      },
    },
  },
};

export type DocThemeColor =
  | 'blue'
  | 'red'
  | 'dark_green'
  | 'black'
  | 'dark_orange';

export interface DocThemePalette {
  id: DocThemeColor;
  label: string;
  primary: string;
  primaryHex: string;
  tint: string;
  tintHex: string;
  border: string;
  borderHex: string;
  textOnPrimary: string;
}

export const DOC_THEME_PALETTES: Record<DocThemeColor, DocThemePalette> = {
  blue: {
    id: 'blue',
    label: 'Biru',
    primary: '1E3A8A',
    primaryHex: '#1E3A8A',
    tint: 'EFF6FF',
    tintHex: '#EFF6FF',
    border: '93C5FD',
    borderHex: '#93C5FD',
    textOnPrimary: 'FFFFFF',
  },
  red: {
    id: 'red',
    label: 'Merah',
    primary: '991B1B',
    primaryHex: '#991B1B',
    tint: 'FEF2F2',
    tintHex: '#FEF2F2',
    border: 'FCA5A5',
    borderHex: '#FCA5A5',
    textOnPrimary: 'FFFFFF',
  },
  dark_green: {
    id: 'dark_green',
    label: 'Hijau Tua',
    primary: '14532D',
    primaryHex: '#14532D',
    tint: 'F0FDF4',
    tintHex: '#F0FDF4',
    border: '86EFAC',
    borderHex: '#86EFAC',
    textOnPrimary: 'FFFFFF',
  },
  black: {
    id: 'black',
    label: 'Hitam',
    primary: '111827',
    primaryHex: '#111827',
    tint: 'F3F4F6',
    tintHex: '#F3F4F6',
    border: '374151',
    borderHex: '#374151',
    textOnPrimary: 'FFFFFF',
  },
  dark_orange: {
    id: 'dark_orange',
    label: 'Dark Orange',
    primary: 'C2410C',
    primaryHex: '#C2410C',
    tint: 'FFF7ED',
    tintHex: '#FFF7ED',
    border: 'FDBA74',
    borderHex: '#FDBA74',
    textOnPrimary: 'FFFFFF',
  },
};

export const DOC_THEME_OPTIONS: readonly DocThemePalette[] = [
  DOC_THEME_PALETTES.blue,
  DOC_THEME_PALETTES.red,
  DOC_THEME_PALETTES.dark_green,
  DOC_THEME_PALETTES.black,
  DOC_THEME_PALETTES.dark_orange,
];

export const DOC_THEME_STORAGE_KEY = 'langit_doc_theme_color';
export const DOC_THEME_CHANGE_EVENT = 'langit-doc-theme-change';

export function isValidDocThemeColor(value: unknown): value is DocThemeColor {
  return (
    typeof value === 'string' &&
    Object.prototype.hasOwnProperty.call(DOC_THEME_PALETTES, value)
  );
}

export function getSavedDocThemeColor(): DocThemeColor {
  try {
    if (
      typeof window !== 'undefined' &&
      typeof window.localStorage !== 'undefined'
    ) {
      const saved = window.localStorage.getItem(DOC_THEME_STORAGE_KEY);
      if (isValidDocThemeColor(saved)) {
        return saved;
      }
    }
  } catch {
    // Ignore storage access errors in restricted environments
  }
  return 'blue';
}

export function saveDocThemeColor(color: DocThemeColor): void {
  if (!isValidDocThemeColor(color)) return;
  try {
    if (
      typeof window !== 'undefined' &&
      typeof window.localStorage !== 'undefined'
    ) {
      window.localStorage.setItem(DOC_THEME_STORAGE_KEY, color);
      window.dispatchEvent(
        new CustomEvent<DocThemeColor>(DOC_THEME_CHANGE_EVENT, {
          detail: color,
        }),
      );
    }
  } catch {
    // Ignore storage write errors in restricted environments
  }
}

export function getDocThemePalette(color?: DocThemeColor): DocThemePalette {
  const resolved = isValidDocThemeColor(color)
    ? color
    : getSavedDocThemeColor();
  return DOC_THEME_PALETTES[resolved];
}

export function makeSpacerParagraph(): Paragraph {
  return new Paragraph({
    spacing: { ...DOCX_SPACING },
    children: [],
  });
}

export function makeThemedBorders(theme: DocThemePalette) {
  return {
    top: { style: BorderStyle.SINGLE, size: 4, color: theme.border },
    bottom: { style: BorderStyle.SINGLE, size: 4, color: theme.border },
    left: { style: BorderStyle.SINGLE, size: 4, color: theme.border },
    right: { style: BorderStyle.SINGLE, size: 4, color: theme.border },
  } as const;
}

export const DOCX_NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
} as const;

export const DOCX_TABLE_NO_BORDERS = {
  ...DOCX_NO_BORDERS,
  insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
} as const;
