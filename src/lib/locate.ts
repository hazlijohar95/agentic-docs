/** A rectangle in page units (PDF points), measured from the page's top-left corner. */
export interface Box {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface TextRun extends Box {
  text: string;
}

export interface Match {
  boxes: Box[];
  /** Vertical centre of the first run, used to tell which printed line this is. */
  y: number;
}

interface Glyph {
  char: string;
  run: number;
  /** Position of the character inside its run, from 0 to the run's length. */
  offset: number;
  /** Whether white space or a gap separates this character from the previous one. */
  startsWord: boolean;
}

/** The text layer of one page, prepared for quote lookup. */
export interface PageText {
  runs: TextRun[];
  glyphs: Glyph[];
  joined: string;
}

const fold = (text: string) => text.normalize("NFKC").toLowerCase();

export function buildPageText(runs: TextRun[]): PageText {
  const glyphs: Glyph[] = [];
  let previous: TextRun | undefined;
  runs.forEach((run, runIndex) => {
    let startsWord = !previous || !touches(previous, run);
    let offset = 0;
    for (const raw of run.text) {
      if (/\s/.test(raw)) {
        startsWord = true;
      } else {
        // One printed ligature can fold to several characters.
        for (const char of fold(raw).replace(/\s/g, "")) {
          glyphs.push({ char, run: runIndex, offset, startsWord });
          startsWord = false;
        }
      }
      offset += raw.length;
    }
    if (run.text.trim()) previous = run;
  });
  return { runs, glyphs, joined: glyphs.map((glyph) => glyph.char).join("") };
}

/** Whether two runs are printed as one word, as PDF writers often split words into runs. */
function touches(left: TextRun, right: TextRun): boolean {
  const sameLine = Math.abs(left.y + left.height / 2 - (right.y + right.height / 2)) < Math.min(left.height, right.height) / 2;
  const gap = right.x - (left.x + left.width);
  return sameLine && Math.abs(gap) < Math.min(left.height, right.height) * 0.15;
}

/** Finds every place where the quote is printed as whole words, ignoring case and spacing. */
export function findQuote(page: PageText, quote: string): Match[] {
  const needle = fold(quote).replace(/\s/g, "");
  if (!needle) return [];
  const matches: Match[] = [];
  for (let start = page.joined.indexOf(needle); start !== -1; start = page.joined.indexOf(needle, start + 1)) {
    const end = start + needle.length;
    if (continuesWord(page, start) || continuesWord(page, end)) continue;
    matches.push(toMatch(page, start, end));
  }
  return matches;
}

/** Whether the characters on both sides of a position belong to the same word or number. */
function continuesWord({ glyphs }: PageText, position: number): boolean {
  const before = glyphs[position - 1];
  const after = glyphs[position];
  if (!before || !after || after.startsWord) return false;
  const isWord = (glyph: Glyph) => /[\p{L}\p{N}]/u.test(glyph.char);
  const isSeparator = (glyph: Glyph) => /[.,]/.test(glyph.char);
  if (isWord(before) && isWord(after)) return true;
  if (isSeparator(before)) return isWord(after) && /\p{N}/u.test(glyphs[position - 2]?.char ?? "");
  if (isSeparator(after)) {
    const next = glyphs[position + 1];
    return /\p{N}/u.test(before.char) && !!next && !next.startsWord && /\p{N}/u.test(next.char);
  }
  return false;
}

function toMatch(page: PageText, start: number, end: number): Match {
  const spans = new Map<number, { from: number; to: number }>();
  for (const glyph of page.glyphs.slice(start, end)) {
    const span = spans.get(glyph.run);
    if (span) span.to = glyph.offset + 1;
    else spans.set(glyph.run, { from: glyph.offset, to: glyph.offset + 1 });
  }
  const boxes = [...spans].map(([index, { from, to }]) => {
    const run = page.runs[index]!;
    const perCharacter = run.width / run.text.length;
    return { x: run.x + from * perCharacter, y: run.y, width: (to - from) * perCharacter, height: run.height };
  });
  return { boxes, y: boxes[0]!.y + boxes[0]!.height / 2 };
}

/**
 * Picks one match per cell for a table row. A figure such as "100.00" is often printed on many lines, so the row
 * is placed on the line that most of its cells share, and each cell takes the match nearest to that line,
 * from left to right.
 */
export function placeRow(candidates: Match[][], after = -Infinity): { chosen: (Match | undefined)[]; y: number | undefined } {
  const tolerance = 3;
  const votes = (y: number) => candidates.filter((matches) => matches.some((match) => Math.abs(match.y - y) <= tolerance)).length;
  const lines = [...new Set(candidates.flat().map((match) => match.y))].sort((a, b) => a - b);
  const most = Math.max(0, ...lines.map(votes));
  const best = lines.filter((y) => votes(y) === most);
  // Identical rows tie, so continue below the previous row, in reading order.
  const y = best.find((line) => line > after + tolerance) ?? best[0];
  if (y === undefined) return { chosen: candidates.map(() => undefined), y };
  const place = (match: Match) => `${match.boxes[0]!.x} ${match.y}`;
  const taken = new Set<string>();
  const chosen = candidates.map((matches) => {
    // Two columns can print the same figure, so a place already used goes to a later cell only as a last resort.
    const [nearest] = matches.toSorted(
      (a, b) =>
        Number(taken.has(place(a))) - Number(taken.has(place(b))) ||
        Math.abs(a.y - y) - Math.abs(b.y - y) ||
        a.boxes[0]!.x - b.boxes[0]!.x,
    );
    if (nearest) taken.add(place(nearest));
    return nearest;
  });
  return { chosen, y };
}
