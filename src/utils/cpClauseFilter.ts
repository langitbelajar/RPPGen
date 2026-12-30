export interface CpClauseItem {
  id: string;
  elementName: string;
  text: string;
  isProcessElement: boolean;
}

export interface CpElementGroup {
  elementName: string;
  isProcessElement: boolean;
  clauses: CpClauseItem[];
}

export interface RelevantCpResult {
  elements: CpElementGroup[];
  matchedContentIds: string[];
  autoProcessId: string | null;
  matchedIds: string[];
  hasDirectMatch: boolean;
  formattedFocusedCp: string;
}

const STOPWORDS = new Set([
  'dan',
  'atau',
  'yang',
  'dalam',
  'pada',
  'di',
  'ke',
  'dari',
  'untuk',
  'dengan',
  'tentang',
  'serta',
  'kehidupan',
  'sehari-hari',
  'sehari',
  'hari',
  'lingkungan',
  'sekitar',
  'pengenalan',
  'struktur',
  'fungsi',
  'ilmu',
  'bab',
  'tema',
  'unit',
  'zat',
  'penerapan',
  'penerapannya',
]);

interface TopicAliasRule {
  when: readonly string[];
  add: readonly string[];
}

const TOPIC_ALIASES: readonly TopicAliasRule[] = [
  {
    when: [
      'hakikat sains',
      'metode ilmiah',
      'besaran',
      'satuan',
      'pengukuran',
      'mikrometer',
      'jangka sorong',
    ],
    add: ['pengukuran terhadap aspek fisis', 'pengukuran', 'aspek fisis', 'besaran'],
  },
  {
    when: [
      'sel',
      'jaringan',
      'organ',
      'pencernaan',
      'pernapasan',
      'peredaran',
      'ekskresi',
      'reproduksi',
      'koordinasi',
    ],
    add: ['organisasi kehidupan', 'sistem organ', 'sel', 'jaringan', 'organ'],
  },
  {
    when: [
      'unsur',
      'senyawa',
      'campuran',
      'zat dan perubahan',
      'perubahan zat',
      'wujud zat',
      'wujud',
      'reaksi',
      'asam',
      'basa',
    ],
    add: [
      'klasifikasi, sifat, dan perubahan materi',
      'perubahan materi',
      'sifat zat',
      'materi',
      'unsur',
      'senyawa',
      'campuran',
    ],
  },
  {
    when: ['getaran', 'gelombang', 'cahaya', 'bunyi', 'optik'],
    add: ['gelombang', 'getaran', 'cahaya', 'bunyi', 'optik'],
  },
  {
    when: ['listrik', 'magnet', 'kemagnetan', 'kelistrikan'],
    add: ['kemagnetan', 'kelistrikan', 'listrik', 'magnet'],
  },
  {
    when: ['suhu', 'kalor', 'pemuaian'],
    add: ['kalor', 'suhu', 'pemuaian'],
  },
  {
    when: ['tata surya', 'bumi', 'bulan', 'matahari', 'gerhana'],
    add: ['tata surya', 'bumi-bulan-matahari', 'bumi', 'bulan', 'matahari'],
  },
  {
    when: ['ekosistem', 'pencemaran', 'iklim'],
    add: ['interaksi antar makhluk hidup', 'perubahan iklim', 'ekosistem', 'pencemaran'],
  },
  {
    when: ['pewarisan', 'genetika', 'hereditas', 'bioteknologi'],
    add: ['pewarisan sifat', 'bioteknologi', 'hereditas', 'genetika'],
  },
  {
    when: ['aditif', 'adiktif', 'narkoba', 'psikotropika'],
    add: ['zat aditif dan adiktif', 'zat aditif', 'zat adiktif', 'aditif', 'adiktif'],
  },
  {
    when: ['tanah', 'pelapukan', 'kesuburan tanah'],
    add: ['tanah', 'pelapukan', 'kesuburan tanah', 'ekosistem', 'makhluk hidup'],
  },
  {
    when: ['gaya', 'gerak', 'usaha', 'energi', 'pesawat sederhana', 'tekanan'],
    add: ['gerak', 'gaya', 'usaha', 'energi', 'pesawat sederhana', 'tekanan'],
  },
  {
    when: ['pythagoras'],
    add: ['pythagoras', 'teorema pythagoras', 'segitiga siku-siku'],
  },
  {
    when: ['kongruen', 'sebangun', 'kesebangunan', 'kekongruenan'],
    add: ['kongruen', 'sebangun', 'kesebangunan', 'kekongruenan'],
  },
  {
    when: ['sudut', 'garis sejajar'],
    add: ['sudut', 'garis sejajar', 'segitiga'],
  },
  {
    when: ['transformasi'],
    add: ['transformasi', 'refleksi', 'translasi', 'rotasi', 'dilatasi'],
  },
  {
    when: ['relasi', 'pemetaan', 'fungsi linear', 'fungsi kuadrat', 'domain', 'kodomain'],
    add: ['relasi dan fungsi', 'relasi', 'domain', 'kodomain', 'range'],
  },
  {
    when: ['garis lurus', 'persamaan garis', 'gradien', 'spldv', 'plsv', 'persamaan linear'],
    add: [
      'persamaan garis lurus',
      'persamaan linear',
      'sistem persamaan',
      'persamaan garis',
      'spldv',
      'plsv',
    ],
  },
  {
    when: ['pola bilangan'],
    add: ['pola bilangan', 'pola', 'barisan'],
  },
  {
    when: ['statistika', 'peluang', 'data', 'diagram', 'rata-rata', 'median', 'modus'],
    add: ['analisis data', 'peluang', 'statistika', 'diagram', 'data'],
  },
  {
    when: ['lingkaran'],
    add: ['lingkaran', 'luas lingkaran', 'keliling lingkaran'],
  },
  {
    when: [
      'bangun ruang',
      'prisma',
      'tabung',
      'kerucut',
      'bola',
      'limas',
      'kubus',
      'balok',
    ],
    add: [
      'bangun ruang',
      'prisma',
      'tabung',
      'kerucut',
      'bola',
      'limas',
      'lingkaran',
      'luas permukaan',
      'volume',
    ],
  },
];

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function detectProcessElement(elementName: string): boolean {
  return /keterampilan\s+proses|proses\s+sains|keterampilan\s+inkuiri/i.test(
    elementName.trim(),
  );
}

function stripOpeningLead(text: string): string {
  const normalized = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  return normalized
    .replace(
      /^pada\s+akhir\s+fase\s+[a-f]\s*,?\s*[^\n:]{0,180}(?:sebagai\s+berikut\s*:?|:)\s*/i,
      '',
    )
    .replace(
      /^pada\s+akhir\s+fase\s+[a-f]\s*,?\s*[^.\n]{0,180}\.\s*(?=(?:[1-9]|1[0-9])\.\s+[A-ZÀ-ÿ]|\[[A-ZÀ-ÿ])/i,
      '',
    )
    .trim();
}

function stripProcessElementLead(body: string): string {
  return body
    .trim()
    .replace(
      /^(?:murid\s+)?(?:mampu\s+)?menerapkan\s+keterampilan\s+proses\s+yang\s+meliputi\s*:?\s*/i,
      '',
    )
    .replace(
      /^(?:murid\s+)?(?:mampu\s+)?menerapkan\s+pemahaman\s+konsep\s+melalui\s+pendekatan\s+keterampilan\s+proses\s+dengan\s+cara\s*:?\s*/i,
      '',
    )
    .replace(/^keterampilan\s+proses\s+yang\s+meliputi\s*:?\s*/i, '')
    .trim();
}

function normalizeClauseString(raw: string): string {
  let out = raw
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^[-•*]+\s*/, '')
    .replace(/^[;,\s]+/, '')
    .replace(/[;,\s]+$/, '')
    .trim();

  if (!out) return '';

  out = out.replace(/^(?:serta|dan)\s+/i, '').trim();
  if (!out) return '';

  out = out.charAt(0).toUpperCase() + out.slice(1);
  if (!/[.!?]$/.test(out)) {
    out += '.';
  }
  return out;
}

/**
 * Splits a CP element body into individual clauses while NEVER splitting
 * inside parentheses `(...)`:
 * - Splits on `;` when outside `(...)`
 * - Splits on `.` followed by ` Murid` (or ` Mereka`) when outside `(...)`
 * - Preserves explanatory parentheses containing semicolons or multiple sentences
 * - Strips leading "serta "/"dan ", capitalizes first character, and tidies punctuation
 */
export function splitClausesOutsideParens(text: string): string[] {
  const flat = (text ?? '').replace(/\s+/g, ' ').trim();
  if (!flat) return [];

  const rawChunks: string[] = [];
  let depth = 0;
  let start = 0;

  for (let i = 0; i < flat.length; i++) {
    const ch = flat[i];
    if (ch === '(') {
      depth++;
      continue;
    }
    if (ch === ')') {
      depth = Math.max(0, depth - 1);
      continue;
    }

    if (depth === 0) {
      if (ch === ';') {
        rawChunks.push(flat.slice(start, i));
        start = i + 1;
        continue;
      }

      if (ch === '.') {
        const afterDot = flat.slice(i + 1);
        const subjectSentenceMatch = afterDot.match(/^(\s+)(?:Murid|Mereka)\b/);
        if (subjectSentenceMatch) {
          const candidate = flat.slice(start, i + 1);
          if (
            !/(?:\b(?:dll|dst|dkk|mis|no|hal|dr|drs|prof|s\.pd|m\.pd))\.$/i.test(
              candidate,
            )
          ) {
            rawChunks.push(candidate);
            start = i + 1 + subjectSentenceMatch[1].length;
          }
        }
      }
    }
  }

  const tail = flat.slice(start);
  if (tail.trim()) {
    rawChunks.push(tail);
  }

  const seen = new Set<string>();
  const clauses: string[] = [];

  for (const chunk of rawChunks) {
    const cleaned = normalizeClauseString(chunk);
    if (!cleaned) continue;
    const key = cleaned.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      clauses.push(cleaned);
    }
  }

  return clauses;
}

export function parseCpIntoElements(cpText?: string | null): CpElementGroup[] {
  if (typeof cpText !== 'string' || !cpText.trim()) return [];

  const bodyOnly = stripOpeningLead(cpText);
  if (!bodyOnly) return [];

  const lineReady = bodyOnly
    .split('\n')
    .map((line) => line.trim())
    .join('\n')
    .replace(/[ \t]+(?=(?:[1-9]|1[0-9])\.\s+[A-ZÀ-ÿ])/g, '\n')
    .replace(/[ \t]+(?=\[[A-ZÀ-ÿ][^\]]{1,40}\])/g, '\n');

  const lines = lineReady
    .split('\n')
    .map((line) => line.trim())
    .filter(Boolean);

  interface SectionDraft {
    elementName: string;
    bodyLines: string[];
  }

  const drafts: SectionDraft[] = [];
  let active: SectionDraft | null = null;

  const rxNumberedColon = /^(?:[1-9]|1[0-9])\.\s+([^:]{2,65}):\s*(.*)$/;
  const rxNumberedTitleOnly = /^(?:[1-9]|1[0-9])\.\s+([A-ZÀ-ÿ][^.:;]{1,55})$/;
  const rxBracketed = /^\[([A-ZÀ-ÿ][^\]]{1,45})\]\s*:?\s*(.*)$/;

  for (const line of lines) {
    const bracketMatch = line.match(rxBracketed);
    if (bracketMatch) {
      active = {
        elementName: bracketMatch[1].trim(),
        bodyLines: bracketMatch[2].trim() ? [bracketMatch[2].trim()] : [],
      };
      drafts.push(active);
      continue;
    }

    const numColonMatch = line.match(rxNumberedColon);
    if (numColonMatch) {
      active = {
        elementName: numColonMatch[1].trim(),
        bodyLines: numColonMatch[2].trim() ? [numColonMatch[2].trim()] : [],
      };
      drafts.push(active);
      continue;
    }

    const numTitleMatch = line.match(rxNumberedTitleOnly);
    if (numTitleMatch && numTitleMatch[1].split(/\s+/).length <= 6) {
      active = {
        elementName: numTitleMatch[1].trim(),
        bodyLines: [],
      };
      drafts.push(active);
      continue;
    }

    const plainColonMatch: RegExpMatchArray | null =
      !active || drafts.every((d) => d.elementName !== 'Capaian Pembelajaran')
        ? line.match(/^([A-ZÀ-ÿ][A-Za-zÀ-ÿ\s,&/-]{2,45}):\s+(.+)$/)
        : null;

    if (
      plainColonMatch &&
      plainColonMatch[1].split(/\s+/).length <= 5 &&
      !/^pada\s+akhir\s+fase/i.test(plainColonMatch[1])
    ) {
      active = {
        elementName: plainColonMatch[1].trim(),
        bodyLines: [plainColonMatch[2].trim()],
      };
      drafts.push(active);
      continue;
    }

    if (!active) {
      active = {
        elementName: 'Capaian Pembelajaran',
        bodyLines: [],
      };
      drafts.push(active);
    }
    active.bodyLines.push(line);
  }

  const groups: CpElementGroup[] = [];
  drafts.forEach((draft, groupIdx) => {
    const isProcess = detectProcessElement(draft.elementName);
    const rawBody = draft.bodyLines.join(' ').trim();
    const cleanedBody = isProcess ? stripProcessElementLead(rawBody) : rawBody;
    const parsedClauses = splitClausesOutsideParens(cleanedBody);
    if (parsedClauses.length === 0) return;

    groups.push({
      elementName: draft.elementName,
      isProcessElement: isProcess,
      clauses: parsedClauses.map((clauseText, clauseIdx) => ({
        id: `el-${groupIdx}-cl-${clauseIdx}`,
        elementName: draft.elementName,
        text: clauseText,
        isProcessElement: isProcess,
      })),
    });
  });

  return groups;
}

export function buildSelectedCpText(
  elements: CpElementGroup[],
  selectedIds: readonly string[],
): string {
  const chosen = new Set(selectedIds);
  const formattedLines: string[] = [];

  for (const group of elements) {
    const picked = group.clauses.filter((cl) => chosen.has(cl.id));
    if (picked.length === 0) continue;

    const combined = picked.map((cl) => cl.text).join(' ');
    if (group.elementName === 'Capaian Pembelajaran') {
      formattedLines.push(combined);
    } else {
      formattedLines.push(`${group.elementName}: ${combined}`);
    }
  }

  return formattedLines.join('\n').trim();
}

function findProcessByRegexes(
  processClauses: readonly CpClauseItem[],
  patterns: readonly RegExp[],
): CpClauseItem | null {
  for (const pattern of patterns) {
    const found = processClauses.find((clause) => pattern.test(clause.text));
    if (found) return found;
  }
  return null;
}

function matchProcessCategory(
  corpus: string,
  processClauses: readonly CpClauseItem[],
): CpClauseItem | null {
  // 1. Mengevaluasi dan Refleksi
  if (/\b(?:mengevaluasi|refleksi|menghindari|keputusan)\b/i.test(corpus)) {
    const found = findProcessByRegexes(processClauses, [
      /mengevaluasi.*refleksi|refleksi.*mengevaluasi/i,
      /\bmengevaluasi\b|\bmerefleksi\b|\brefleksi\b/i,
    ]);
    if (found) return found;
  }

  // 2. Memproses, Menganalisis Data dan Informasi (IPA) / mengolah informasi / menguji konsep (IPS)
  if (
    /\b(?:menganalisis|gelombang|cahaya|bunyi|gerak|gaya|tekanan|usaha|energi|kalor|suhu|listrik|magnet|pewarisan|tata\s+surya|iklim|materi|sistem\s+organ|mengelaborasi)\b/i.test(
      corpus,
    )
  ) {
    const found = findProcessByRegexes(processClauses, [
      /memproses.*menganalisis\s+data/i,
      /menganalisis\s+data\s+dan\s+informasi/i,
      /mengolah\s+informasi/i,
      /menguji\s+dan\s+menerapkan\s+konsep/i,
    ]);
    if (found) return found;
  }

  // 3. Mempertanyakan dan Memprediksi / menanya... memprediksinya
  if (/\b(?:memprediksi|hipotesis)\b/i.test(corpus)) {
    const found = findProcessByRegexes(processClauses, [
      /mempertanyakan\s+dan\s+memprediksi/i,
      /menanya.*memprediksi|memprediksi/i,
      /\bmempertanyakan\b|\bmenanya\b/i,
    ]);
    if (found) return found;
  }

  // 4. Merencanakan dan Melakukan Penyelidikan
  if (
    /\b(?:pengukuran|mengukur|membuat|bioteknologi|merancang|percobaan)\b/i.test(
      corpus,
    )
  ) {
    const found = findProcessByRegexes(processClauses, [
      /merencanakan\s+dan\s+melakukan\s+penyelidikan/i,
      /merencanakan.*penyelidikan|melakukan\s+penyelidikan/i,
      /mengumpulkan\s+informasi/i,
    ]);
    if (found) return found;
  }

  // 5. Mengamati
  if (
    /\b(?:identifikasi|karakteristik|makhluk\s+hidup|keberagaman|kondisi\s+geografis)\b/i.test(
      corpus,
    )
  ) {
    const found = findProcessByRegexes(processClauses, [/\bmengamati\b/i]);
    if (found) return found;
  }

  // 6. Mengomunikasikan Hasil
  if (/\b(?:mengomunikasikan|menyajikan)\b/i.test(corpus)) {
    const found = findProcessByRegexes(processClauses, [
      /mengomunikasikan\s+hasil/i,
      /\bmengomunikasikan\b/i,
    ]);
    if (found) return found;
  }

  return null;
}

/**
 * Selects EXACTLY ONE Keterampilan Proses clause that best pairs with the
 * matched content clause(s) and chapter title (for IPA, IPS, etc.).
 */
export function selectBestProcessClause(
  processClauses: readonly CpClauseItem[],
  matchedContentText: string,
  chapterTitle: string,
): CpClauseItem | null {
  if (!Array.isArray(processClauses) || processClauses.length === 0) return null;

  const titleLower = (chapterTitle ?? '').toLowerCase();
  const contentLower = (matchedContentText ?? '').toLowerCase();

  // If the chapter title explicitly focuses on investigation/measurement/biotechnology
  // (e.g., "Bab 6: Bioteknologi" or "Bab 1: Pengukuran") without invoking higher-tier
  // analytical terms in the title, prioritize that practical intent first.
  if (
    /\b(?:pengukuran|mengukur|bioteknologi|merancang|percobaan)\b/i.test(titleLower) &&
    !/\b(?:mengevaluasi|refleksi|menghindari|keputusan|pewarisan|gelombang|cahaya|gerak|gaya)\b/i.test(
      titleLower,
    )
  ) {
    const practical = findProcessByRegexes(processClauses, [
      /merencanakan\s+dan\s+melakukan\s+penyelidikan/i,
      /merencanakan.*penyelidikan|melakukan\s+penyelidikan/i,
      /mengumpulkan\s+informasi/i,
    ]);
    if (practical) return practical;
  }

  const combined = `${contentLower} ${titleLower}`.trim();
  const matched = matchProcessCategory(combined, processClauses);
  if (matched) return matched;

  // Fallback: prefer "Memproses, Menganalisis Data dan Informasi" or first process clause
  return (
    findProcessByRegexes(processClauses, [
      /memproses.*menganalisis\s+data/i,
      /menganalisis\s+data\s+dan\s+informasi/i,
      /mengolah\s+informasi/i,
    ]) ?? processClauses[0]
  );
}

function collectChapterTerms(chapterTitle: string): string[] {
  const cleanedTitle = chapterTitle
    .trim()
    .replace(
      /^(?:bab|tema|unit|wulangan|chapter|topik|bagian)\s+(?:[0-9]+|[ivxlcdm]+)\s*[:.\-–—]?\s*/i,
      '',
    )
    .toLowerCase();

  if (!cleanedTitle) return [];

  const tokens = cleanedTitle
    .replace(/[^a-z0-9à-ÿ\s-]/gi, ' ')
    .split(/\s+/)
    .map((token) => token.replace(/^-+|-+$/g, ''))
    .filter((token) => token.length >= 2 && !STOPWORDS.has(token));

  const termSet = new Set<string>(tokens);

  for (const rule of TOPIC_ALIASES) {
    const matchesRule = rule.when.some((trigger) => {
      if (trigger.includes(' ')) {
        return cleanedTitle.includes(trigger);
      }
      if (trigger.length <= 4) {
        return new RegExp(`(?<![a-z0-9])${escapeRegExp(trigger)}(?![a-z0-9])`, 'i').test(
          cleanedTitle,
        );
      }
      return cleanedTitle.includes(trigger);
    });

    if (matchesRule) {
      for (const extra of rule.add) {
        termSet.add(extra.toLowerCase());
      }
    }
  }

  return Array.from(termSet);
}

function matchesTerm(clauseLower: string, term: string): boolean {
  const normalized = term.trim().toLowerCase();
  if (!normalized) return false;
  if (normalized.includes(' ') || normalized.includes('-') || normalized.length >= 6) {
    return clauseLower.includes(normalized);
  }
  return new RegExp(`(?<![a-z0-9])${escapeRegExp(normalized)}(?![a-z0-9])`, 'i').test(
    clauseLower,
  );
}

export function extractRelevantCpForChapter(
  cpText?: string | null,
  chapterTitle?: string | null,
): RelevantCpResult {
  const rawCp = typeof cpText === 'string' ? cpText.trim() : '';
  const elements = parseCpIntoElements(rawCp);
  const title = typeof chapterTitle === 'string' ? chapterTitle.trim() : '';

  if (elements.length === 0 || !title) {
    return {
      elements,
      matchedContentIds: [],
      autoProcessId: null,
      matchedIds: [],
      hasDirectMatch: false,
      formattedFocusedCp: rawCp,
    };
  }

  const terms = collectChapterTerms(title);
  if (terms.length === 0) {
    return {
      elements,
      matchedContentIds: [],
      autoProcessId: null,
      matchedIds: [],
      hasDirectMatch: false,
      formattedFocusedCp: rawCp,
    };
  }

  const matchedContentIds: string[] = [];
  const matchedContentTexts: string[] = [];

  for (const group of elements) {
    if (group.isProcessElement) continue;
    for (const clause of group.clauses) {
      const lower = clause.text.toLowerCase();
      if (terms.some((term) => matchesTerm(lower, term))) {
        matchedContentIds.push(clause.id);
        matchedContentTexts.push(clause.text);
      }
    }
  }

  if (matchedContentIds.length === 0) {
    return {
      elements,
      matchedContentIds: [],
      autoProcessId: null,
      matchedIds: [],
      hasDirectMatch: false,
      formattedFocusedCp: rawCp,
    };
  }

  const processClauses = elements
    .filter((group) => group.isProcessElement)
    .flatMap((group) => group.clauses);

  const bestProcess =
    processClauses.length > 0
      ? selectBestProcessClause(
          processClauses,
          matchedContentTexts.join(' '),
          title,
        )
      : null;

  const autoProcessId = bestProcess?.id ?? null;
  const matchedIds = autoProcessId
    ? [...matchedContentIds, autoProcessId]
    : [...matchedContentIds];

  const formattedFocusedCp = buildSelectedCpText(elements, matchedIds);
  return {
    elements,
    matchedContentIds,
    autoProcessId,
    matchedIds,
    hasDirectMatch: true,
    formattedFocusedCp: formattedFocusedCp || rawCp,
  };
}
