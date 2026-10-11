import fs from 'node:fs';
import readline from 'node:readline';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');

const trainFilePath = path.join(rootDir, 'language_trainer', 'train.txt');
const englishTxtPath = path.join(rootDir, 'src', 'engine', 'words', 'english.txt');
const topFreqJsonPath = path.join(rootDir, 'src', 'engine', 'words', 'top_freq.json');

async function trainLanguage() {
  console.log('--- MeeBI Language & Vocabulary Trainer ---');
  if (!fs.existsSync(trainFilePath)) {
    console.error(`Training file not found: ${trainFilePath}`);
    process.exit(1);
  }

  const stats = fs.statSync(trainFilePath);
  console.log(`Training dataset: ${trainFilePath} (${(stats.size / (1024 * 1024)).toFixed(2)} MB)`);

  const stream = fs.createReadStream(trainFilePath, { encoding: 'utf8' });
  const rl = readline.createInterface({ input: stream, crlfDelay: Infinity });

  const wordFreq = new Map();
  let lineCount = 0;
  let tokenCount = 0;
  const startTime = Date.now();

  for await (const line of rl) {
    lineCount++;
    const words = line.toLowerCase().match(/\b[a-z]{2,30}\b/g);
    if (words) {
      tokenCount += words.length;
      for (const w of words) {
        wordFreq.set(w, (wordFreq.get(w) || 0) + 1);
      }
    }
    if (lineCount % 500000 === 0) {
      console.log(`  Processed ${lineCount.toLocaleString()} lines (${tokenCount.toLocaleString()} tokens)...`);
    }
  }

  const elapsed = ((Date.now() - startTime) / 1000).toFixed(2);
  console.log(`Parsed ${lineCount.toLocaleString()} lines with ${tokenCount.toLocaleString()} tokens in ${elapsed}s.`);
  console.log(`Found ${wordFreq.size.toLocaleString()} unique word forms.`);

  // Load existing dictionary
  const existingWords = new Set();
  if (fs.existsSync(englishTxtPath)) {
    const lines = fs.readFileSync(englishTxtPath, 'utf8').split('\n');
    for (const line of lines) {
      const w = line.trim().toLowerCase();
      if (w) existingWords.add(w);
    }
  }
  console.log(`Existing dictionary baseline: ${existingWords.size.toLocaleString()} words.`);

  // Validation filter for candidate words
  const isValidWord = (w) => {
    if (w.length < 2) return false;
    if (/(.)\1\1/.test(w)) return false; // 3 identical characters in a row
    if (/^[bcdfghjklmnpqrstvwxyz]{5,}$/.test(w)) return false; // purely consonant clusters
    return true;
  };

  // A corpus word that is one typing slip away from a dictionary word used far
  // more often ("teh" next to "the", "recieve" next to "receive") is a typo,
  // not a word: adding it would stop the spell fixer from putting it right.
  const oneEditIndex = new Map();
  const indexKey = (k, w) => { let a = oneEditIndex.get(k); if (!a) { a = []; oneEditIndex.set(k, a); } a.push(w); };
  for (const w of existingWords) {
    if (w.length < 3) continue;
    indexKey(w, w);
    for (let i = 0; i < w.length; i++) indexKey(w.slice(0, i) + w.slice(i + 1), w);
  }
  const neighbours = (w) => {
    const out = new Set();
    const keys = [w];
    for (let i = 0; i < w.length; i++) keys.push(w.slice(0, i) + w.slice(i + 1));
    for (const k of keys) for (const c of oneEditIndex.get(k) ?? []) if (c !== w) out.add(c);
    for (let i = 0; i + 1 < w.length; i++) {
      const swapped = w.slice(0, i) + w[i + 1] + w[i] + w.slice(i + 2);
      if (swapped !== w && existingWords.has(swapped)) out.add(swapped);
    }
    return out;
  };
  // Only the slips people actually make count: two letters swapped ("teh",
  // "becuase"), a letter doubled or not ("begining", "prefered") and, in long
  // words, one vowel for another ("seperate"). Anything else one letter away
  // ("murine" by "marine", "donut" by "donuts") is a word in its own right.
  const rank = new Map(Array.from(wordFreq.entries()).filter(([, f]) => f >= 8).sort((a, b) => b[1] - a[1]).slice(0, 25000).map(([w], i) => [w, i + 1]));
  const VOWEL = /[aeiou]/;
  const slip = (w, n) => {
    if (w.length === n.length) {
      const d = [];
      for (let i = 0; i < w.length; i++) if (w[i] !== n[i]) d.push(i);
      if (d.length === 2 && d[1] === d[0] + 1 && w[d[0]] === n[d[1]] && w[d[1]] === n[d[0]]) return 'swap';
      if (d.length === 1 && VOWEL.test(w[d[0]]) && VOWEL.test(n[d[0]])) return 'vowel';
      return null;
    }
    const [a, b] = w.length > n.length ? [w, n] : [n, w];
    for (let i = 0; i < a.length; i++) if (a.slice(0, i) + a.slice(i + 1) === b) return a[i] === a[i - 1] || a[i] === a[i + 1] ? 'double' : null;
    return null;
  };
  const looksLikeTypo = (w) => {
    const own = rank.get(w);
    for (const n of neighbours(w)) {
      const r = rank.get(n);
      if (!r || r > 10000 || (own && own <= r * 10)) continue;
      const kind = slip(w, n);
      if (kind === 'swap' && (w.length <= 3 || !own)) return true;
      if (kind === 'double') return true;
      if (kind === 'vowel' && w.length >= 8 && !own && r <= 3000) return true;
    }
    return w.length <= 3 && !own; // short codes need to be common to count as words
  };

  const newWords = [];
  let typos = 0;
  for (const [w, f] of wordFreq.entries()) {
    if (f >= 4 && isValidWord(w) && !existingWords.has(w)) {
      if (looksLikeTypo(w)) typos++;
      else newWords.push(w);
    }
  }
  console.log(`Left out ${typos.toLocaleString()} likely typos of commoner words.`);
  console.log(`New verified words added from training corpus: ${newWords.length.toLocaleString()}`);

  const combinedWords = Array.from(new Set([...existingWords, ...newWords])).sort();
  fs.writeFileSync(englishTxtPath, combinedWords.join('\n') + '\n', 'utf8');
  console.log(`Saved updated dictionary: ${englishTxtPath} (${combinedWords.length.toLocaleString()} words, ${(fs.statSync(englishTxtPath).size / 1024).toFixed(1)} KB)`);

  // Build top frequency rank index (top 25,000 frequent words)
  const sortedByFreq = Array.from(wordFreq.entries())
    .filter(([w, f]) => isValidWord(w) && f >= 8)
    .sort((a, b) => b[1] - a[1]);

  const topFreq = {};
  const maxRanks = Math.min(25000, sortedByFreq.length);
  for (let i = 0; i < maxRanks; i++) {
    topFreq[sortedByFreq[i][0]] = i + 1;
  }

  fs.writeFileSync(topFreqJsonPath, JSON.stringify(topFreq), 'utf8');
  console.log(`Saved frequency rank index: ${topFreqJsonPath} (${Object.keys(topFreq).length.toLocaleString()} words)`);
  console.log('--- Training Complete ---');
}

trainLanguage().catch(err => {
  console.error('Training failed:', err);
  process.exit(1);
});
