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

  const newWords = [];
  for (const [w, f] of wordFreq.entries()) {
    if (f >= 4 && isValidWord(w) && !existingWords.has(w)) {
      newWords.push(w);
    }
  }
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
