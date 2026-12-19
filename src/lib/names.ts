// Short names that tell apart things sharing a name: the 15 "TB" sheets of 15
// trial-balance files, or the Oct and Nov versions of one reconciliation.

const EXTENSION_RE = /\.(xlsx|xlsm|xlsb|xls|accdb|mdb)$/i;
const WORD_RE = /[^\s_\-.,]+/g;

/**
 * For each file name, the part that tells it apart from the others: its
 * words, less the words most of the names share, from the first word kept to
 * the last. `TB_DE01_Q3.xlsx`, `TB_UK01_Q3.xlsx`, `TB_DE01_Q3 (1).xlsx` →
 * `DE01`, `UK01`, `DE01_Q3 (1)`. A name left with nothing, or with the same
 * part as another name, keeps its whole name without the extension.
 */
export function distinguishingNames(fileNames: readonly string[]): Map<string, string> {
  const unique = [...new Set(fileNames)];
  const bases = unique.map((n) => n.replace(EXTENSION_RE, ''));
  const words = bases.map((b) => [...b.matchAll(WORD_RE)]);
  const share = new Map<string, number>();
  for (const ws of words) {
    for (const w of new Set(ws.map((m) => m[0].toLowerCase()))) share.set(w, (share.get(w) ?? 0) + 1);
  }
  const common = (w: string) => unique.length > 1 && share.get(w.toLowerCase())! * 2 > unique.length;
  const parts = bases.map((base, i) => {
    const kept = words[i].filter((m) => !common(m[0]));
    if (kept.length === 0) return base;
    const last = kept[kept.length - 1];
    return base.slice(kept[0].index, last.index + last[0].length);
  });
  const count = new Map<string, number>();
  for (const p of parts) count.set(p.toLowerCase(), (count.get(p.toLowerCase()) ?? 0) + 1);
  return new Map(unique.map((n, i) => [n, count.get(parts[i].toLowerCase())! > 1 ? bases[i] : parts[i]]));
}
