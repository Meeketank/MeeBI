import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');

const dictionaryJsonPath = path.join(rootDir, 'dictionary', 'merged.json');
const englishTxtPath = path.join(rootDir, 'src', 'engine', 'words', 'english.txt');
const lexiconJsonPath = path.join(rootDir, 'src', 'engine', 'words', 'lexicon.json');

// Canonical base lemma -> all irregular/specific inflected forms
const CANONICAL_IRREGULARS = {
  leave: ['left', 'leaving', 'leaves'],
  do: ['did', 'done', 'doing', 'does'],
  go: ['went', 'gone', 'going', 'goes'],
  make: ['made', 'making', 'makes'],
  sell: ['sold', 'selling', 'sells'],
  buy: ['bought', 'buying', 'buys'],
  pay: ['paid', 'paying', 'pays'],
  give: ['gave', 'given', 'giving', 'gives'],
  take: ['took', 'taken', 'taking', 'takes'],
  get: ['got', 'gotten', 'getting', 'gets'],
  see: ['saw', 'seen', 'seeing', 'sees'],
  know: ['knew', 'known', 'knowing', 'knows'],
  grow: ['grew', 'grown', 'growing', 'grows'],
  lose: ['lost', 'losing', 'loses', 'loss', 'losses'],
  win: ['won', 'winning', 'wins'],
  spend: ['spent', 'spending', 'spends'],
  send: ['sent', 'sending', 'sends'],
  build: ['built', 'building', 'builds'],
  find: ['found', 'finding', 'finds'],
  bring: ['brought', 'bringing', 'brings'],
  think: ['thought', 'thinking', 'thinks'],
  keep: ['kept', 'keeping', 'keeps'],
  hold: ['held', 'holding', 'holds'],
  run: ['ran', 'running', 'runs'],
  fall: ['fell', 'fallen', 'falling', 'falls'],
  rise: ['rose', 'risen', 'rising', 'rises'],
  write: ['wrote', 'written', 'writing', 'writes'],
  show: ['showed', 'shown', 'showing', 'shows'],
  break: ['broke', 'broken', 'breaking', 'breaks'],
  choose: ['chose', 'chosen', 'choosing', 'chooses'],
  lead: ['led', 'leading', 'leads'],
  drive: ['drove', 'driven', 'driving', 'drives'],
  meet: ['met', 'meeting', 'meets'],
  speak: ['spoke', 'spoken', 'speaking', 'speaks'],
  begin: ['began', 'begun', 'beginning', 'begins'],
  quit: ['quits', 'quitting', 'quitted'],
  exit: ['exited', 'exiting', 'exits'],
  depart: ['departed', 'departing', 'departs'],
  high: ['higher', 'highest'],
  low: ['lower', 'lowest'],
  big: ['bigger', 'biggest'],
  small: ['smaller', 'smallest'],
  large: ['larger', 'largest'],
  good: ['better', 'best'],
  bad: ['worse', 'worst'],
  far: ['further', 'furthest', 'farther', 'farthest'],
  near: ['nearer', 'nearest'],
  early: ['earlier', 'earliest'],
  late: ['later', 'latest']
};

async function trainDictionary() {
  console.log('=== MeeBI Deep Dictionary & Lexicon Training ===\n');

  if (!fs.existsSync(dictionaryJsonPath)) {
    console.error(`Dictionary file not found at: ${dictionaryJsonPath}`);
    process.exit(1);
  }

  console.log('1. Reading dictionary/merged.json...');
  const rawData = JSON.parse(fs.readFileSync(dictionaryJsonPath, 'utf8'));
  const totalEntries = Object.keys(rawData).length;
  console.log(`   Loaded ${totalEntries.toLocaleString()} dictionary entries.`);

  const clean = w => (w || '').toLowerCase().replace(/_/g, ' ').trim();
  const isSafeWord = w => /^[a-z]+(-[a-z]+)*$/.test(w) && !['constructor', 'prototype', '__proto__', 'tostring', 'valueof'].includes(w);

  // 2. Build vocabulary set
  console.log('2. Extracting English vocabulary...');
  const existingWords = new Set();
  if (fs.existsSync(englishTxtPath)) {
    const lines = fs.readFileSync(englishTxtPath, 'utf8').split('\n');
    for (const l of lines) {
      const w = l.trim().toLowerCase();
      if (w) existingWords.add(w);
    }
  }

  const allWords = new Set(existingWords);
  const antonymsMap = new Map();
  const synonymsMap = new Map();
  const lemmasMap = new Map();
  const inflectionsMap = new Map();

  for (const [rawKey, entry] of Object.entries(rawData)) {
    const w = clean(rawKey);
    if (!isSafeWord(w)) continue;
    allWords.add(w);

    // Antonyms
    if (entry.ANTONYMS && entry.ANTONYMS.length > 0) {
      const ants = entry.ANTONYMS.map(clean).filter(a => isSafeWord(a) && a !== w);
      if (ants.length > 0) {
        let set = antonymsMap.get(w);
        if (!set) { set = new Set(); antonymsMap.set(w, set); }
        for (const a of ants) {
          set.add(a);
          allWords.add(a);
          let revSet = antonymsMap.get(a);
          if (!revSet) { revSet = new Set(); antonymsMap.set(a, revSet); }
          revSet.add(w);
        }
      }
    }

    // Synonyms & Hypernyms
    const synList = [];
    if (entry.SYNONYMS && entry.SYNONYMS.length > 0) {
      for (const s of entry.SYNONYMS) {
        const sw = clean(s);
        if (isSafeWord(sw) && sw !== w) synList.push(sw);
      }
    }
    if (entry.MEANINGS && entry.MEANINGS.length > 0) {
      for (const m of entry.MEANINGS) {
        if (m[2] && Array.isArray(m[2])) {
          for (const hyp of m[2]) {
            const hw = clean(hyp);
            if (isSafeWord(hw) && hw !== w) synList.push(hw);
          }
        }
      }
    }

    if (synList.length > 0) {
      let set = synonymsMap.get(w);
      if (!set) { set = new Set(); synonymsMap.set(w, set); }
      for (const s of synList) {
        set.add(s);
        allWords.add(s);
      }
    }
  }

  // 3. Process lemmas and inflections
  console.log('3. Learning morphological inflections (past, present, participle, plurals)...');

  // Seed canonical irregular verbs and inflections
  for (const [base, forms] of Object.entries(CANONICAL_IRREGULARS)) {
    let inflSet = inflectionsMap.get(base);
    if (!inflSet) { inflSet = new Set(); inflectionsMap.set(base, inflSet); }
    for (const f of forms) {
      lemmasMap.set(f, base);
      inflSet.add(f);
      allWords.add(f);
      allWords.add(base);
    }
  }

  // Regular verb/noun inflections across all vocabulary
  const endings = ['ing', 'ed', 'es', 's', 'ies', 'er', 'est'];
  for (const w of allWords) {
    if (lemmasMap.has(w)) continue;
    for (const end of endings) {
      if (w.endsWith(end) && w.length > end.length + 2) {
        let stem = '';
        if (end === 'ies') stem = w.slice(0, -3) + 'y';
        else if (end === 'es' && /(?:[sxz]|ch|sh|[bcdfghjklmnpqrstvwxyz]o)$/.test(w.slice(0, -2))) stem = w.slice(0, -2);
        else if (end === 'ed' && allWords.has(w.slice(0, -1))) stem = w.slice(0, -1);
        else if (end === 'ed' && allWords.has(w.slice(0, -2))) stem = w.slice(0, -2);
        else if (end === 'ing' && allWords.has(w.slice(0, -3) + 'e')) stem = w.slice(0, -3) + 'e';
        else if (end === 'ing' && allWords.has(w.slice(0, -3))) stem = w.slice(0, -3);
        else if (end === 's' && !w.endsWith('ss') && allWords.has(w.slice(0, -1))) stem = w.slice(0, -1);

        if (stem && allWords.has(stem) && stem !== w) {
          lemmasMap.set(w, stem);
          let list = inflectionsMap.get(stem);
          if (!list) { list = new Set(); inflectionsMap.set(stem, list); }
          list.add(w);
          break;
        }
      }
    }
  }

  // Add specific domain antonym pairs
  const pairedForms = [
    [['high', 'higher', 'highest'], ['low', 'lower', 'lowest']],
    [['more', 'most'], ['less', 'least']],
    [['top'], ['bottom']],
    [['max', 'maximum'], ['min', 'minimum']],
    [['first', 'earliest'], ['last', 'latest']],
    [['profit', 'gain'], ['loss', 'deficit']],
    [['increase', 'gain', 'growth'], ['decrease', 'loss', 'decline', 'drop']]
  ];

  for (const [groupA, groupB] of pairedForms) {
    for (let i = 0; i < Math.min(groupA.length, groupB.length); i++) {
      const a = groupA[i], b = groupB[i];
      let setA = antonymsMap.get(a); if (!setA) { setA = new Set(); antonymsMap.set(a, setA); }
      let setB = antonymsMap.get(b); if (!setB) { setB = new Set(); antonymsMap.set(b, setB); }
      setA.add(b); setB.add(a);
    }
  }

  console.log(`   Learned ${antonymsMap.size.toLocaleString()} antonym/negation words.`);
  console.log(`   Learned ${lemmasMap.size.toLocaleString()} inflected form-to-lemma mappings.`);
  console.log(`   Learned ${inflectionsMap.size.toLocaleString()} base lemma inflections sets.`);
  console.log(`   Learned ${synonymsMap.size.toLocaleString()} synonym words.`);

  // 4. Save english.txt
  console.log('4. Saving updated English dictionary (english.txt)...');
  const sortedWords = Array.from(allWords).sort();
  fs.writeFileSync(englishTxtPath, sortedWords.join('\n') + '\n', 'utf8');
  console.log(`   Saved ${englishTxtPath} (${sortedWords.length.toLocaleString()} words).`);

  // 5. Save lexicon.json (compact)
  console.log('5. Compiling optimized offline lexicon (lexicon.json)...');
  const mapToObj = m => {
    const obj = {};
    for (const [k, v] of m.entries()) {
      obj[k] = v instanceof Set ? Array.from(v) : v;
    }
    return obj;
  };

  const lexicon = {
    antonyms: mapToObj(antonymsMap),
    lemmas: mapToObj(lemmasMap),
    inflections: mapToObj(inflectionsMap),
    synonyms: mapToObj(synonymsMap)
  };

  fs.writeFileSync(lexiconJsonPath, JSON.stringify(lexicon), 'utf8');
  const sizeMb = (fs.statSync(lexiconJsonPath).size / (1024 * 1024)).toFixed(2);
  console.log(`   Saved ${lexiconJsonPath} (${sizeMb} MB).`);

  console.log('\n=== Training Complete Successfully ===');
}

trainDictionary().catch(err => {
  console.error('Training failed:', err);
  process.exit(1);
});
