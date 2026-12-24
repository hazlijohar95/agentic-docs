export interface Searchable {
  title: string;
  words: string[];
}

const FILLER = new Set(["a", "an", "and", "are", "can", "do", "for", "how", "i", "in", "is", "it", "me", "my", "of", "on", "our", "please", "the", "to", "we", "with", "you"]);
const split = (text: string) => text.toLowerCase().match(/[a-z0-9&]+/g) ?? [];

/** Finds features by the words people use for them. Titles count more than synonyms. An empty query returns everything. */
export function search<T extends Searchable>(items: T[], query: string): T[] {
  const asked = split(query).filter((word) => !FILLER.has(word));
  if (!asked.length) return query.trim() ? [] : [...items];
  return items
    .map((item) => {
      const title = split(item.title);
      const words = item.words.flatMap(split);
      const score = asked.reduce((sum, word) => sum + (matches(title, word) ? 3 : matches(words, word) ? 2 : 0), 0);
      return { item, score };
    })
    .filter(({ score }) => score > 0)
    .sort((a, b) => b.score - a.score)
    .map(({ item }) => item);
}

/** Matches while typing ("vari") and across endings ("comments", "comment"). */
const matches = (known: string[], word: string) => known.some((item) => item.startsWith(word) || (item.length > 3 && word.startsWith(item)));
