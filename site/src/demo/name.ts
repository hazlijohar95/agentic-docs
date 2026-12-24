/** The name of the product, written in the cells of a sheet. Two rows above and two below the letters are for d, t, i and g. */
const LETTERS: Record<string, string[]> = {
  a: ["", "", "####", "   #", "####", "#  #", "####"],
  c: ["", "", "####", "#", "#", "#", "####"],
  d: ["   #", "   #", "####", "#  #", "#  #", "#  #", "####"],
  e: ["", "", "####", "#  #", "####", "#", "####"],
  g: ["", "", "####", "#  #", "#  #", "#  #", "####", "   #", "####"],
  i: ["#", "", "#", "#", "#", "#", "#"],
  n: ["", "", "####", "#  #", "#  #", "#  #", "#  #"],
  o: ["", "", "####", "#  #", "#  #", "#  #", "####"],
  s: ["", "", "####", "#", "####", "   #", "####"],
  t: ["#", "#", "###", "#", "#", "#", "###"],
};
const ROWS = 11;

function word(text: string): string {
  let column = 1;
  let filled = "";
  for (const letter of text) {
    const rows = LETTERS[letter]!;
    rows.forEach((row, y) => [...row].forEach((cell, x) => cell === "#" && (filled += `M${column + x} ${y + 1}h1v1h-1z`)));
    column += Math.max(...rows.map((row) => row.length)) + 1;
  }
  const lines = [...Array.from({ length: column + 1 }, (_, x) => `M${x} 0v${ROWS}`), ...Array.from({ length: ROWS + 1 }, (_, y) => `M0 ${y}h${column}`)].join("");
  return `<svg viewBox="0 0 ${column} ${ROWS}" style="flex:${column}"><path class="name-lines" d="${lines}"/><path class="name-cells" d="${filled}"/><rect class="name-pick" width="1" height="1"/></svg>`;
}

export const productName = ["agentic", "docs"].map(word).join("");
