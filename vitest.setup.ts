import { loadLexicon } from './src/engine/dictionary';
import { loadDictionary } from './src/engine/english';
await Promise.all([loadLexicon(), loadDictionary()]);
