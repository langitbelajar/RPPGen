import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DOCX_CELL_MARGINS,
  DOCX_FONT,
  DOCX_SIZE_BODY,
  DOCX_SIZE_TITLE,
  DOCX_SPACING,
  DOC_THEME_OPTIONS,
  DOC_THEME_PALETTES,
  getDocThemePalette,
  getSavedDocThemeColor,
  isValidDocThemeColor,
  type DocThemeColor,
} from './docxStyleConfig';

test('centralized DOCX typography and spacing constants match strict specification', () => {
  assert.equal(DOCX_FONT, 'Times New Roman');
  assert.equal(DOCX_SIZE_BODY, 22);
  assert.equal(DOCX_SIZE_TITLE, 28);
  assert.equal(DOCX_SPACING.before, 0);
  assert.equal(DOCX_SPACING.after, 0);
  assert.equal(DOCX_SPACING.line, 240);
  assert.deepEqual(DOCX_CELL_MARGINS, {
    top: 40,
    bottom: 40,
    left: 80,
    right: 80,
  });
});

test('all 5 document theme palettes define exact primary, tint, and border hex codes', () => {
  assert.equal(DOC_THEME_OPTIONS.length, 5);
  const expected: Record<
    DocThemeColor,
    { label: string; primary: string; tint: string; border: string }
  > = {
    blue: { label: 'Biru', primary: '1E3A8A', tint: 'EFF6FF', border: '93C5FD' },
    red: { label: 'Merah', primary: '991B1B', tint: 'FEF2F2', border: 'FCA5A5' },
    dark_green: {
      label: 'Hijau Tua',
      primary: '14532D',
      tint: 'F0FDF4',
      border: '86EFAC',
    },
    black: { label: 'Hitam', primary: '111827', tint: 'F3F4F6', border: '374151' },
    dark_orange: {
      label: 'Dark Orange',
      primary: 'C2410C',
      tint: 'FFF7ED',
      border: 'FDBA74',
    },
  };

  for (const [id, spec] of Object.entries(expected) as Array<
    [DocThemeColor, (typeof expected)[DocThemeColor]]
  >) {
    const pal = DOC_THEME_PALETTES[id];
    assert.equal(pal.label, spec.label);
    assert.equal(pal.primary, spec.primary);
    assert.equal(pal.primaryHex, `#${spec.primary}`);
    assert.equal(pal.tint, spec.tint);
    assert.equal(pal.tintHex, `#${spec.tint}`);
    assert.equal(pal.border, spec.border);
    assert.equal(pal.borderHex, `#${spec.border}`);
    assert.equal(getDocThemePalette(id).primary, spec.primary);
  }
});

test('theme color validation and Node-safe storage fallback default to blue', () => {
  assert.equal(isValidDocThemeColor('blue'), true);
  assert.equal(isValidDocThemeColor('dark_orange'), true);
  assert.equal(isValidDocThemeColor('purple'), false);
  assert.equal(isValidDocThemeColor(null), false);
  assert.equal(getSavedDocThemeColor(), 'blue');
  assert.equal(getDocThemePalette(undefined).id, 'blue');
});
