// ESLint (QA 26 Nov 2026, N5). The findings already in the code are a baseline: every rule
// warns, and `npm run lint` allows no more warnings than the count at launch (package.json
// --max-warnings), so a new finding fails it. Lower that number as findings are fixed; the
// Rules of Hooks findings come first, since those can break React at run time.
import js from '@eslint/js';
import tseslint from 'typescript-eslint';
import reactHooks from 'eslint-plugin-react-hooks';
import globals from 'globals';

export default tseslint.config(
  { ignores: ['dist/**', 'node_modules/**', 'src-tauri/**', 'kernels/**', 'public/**', 'coverage/**', '**/*.min.js'] },
  {
    files: ['**/*.{ts,tsx}'],
    extends: [js.configs.recommended, ...tseslint.configs.recommended],
    languageOptions: { ecmaVersion: 2022, globals: { ...globals.browser, ...globals.node } },
    plugins: { 'react-hooks': reactHooks },
    linterOptions: { reportUnusedDisableDirectives: 'off' },
    rules: {
      ...Object.fromEntries(Object.keys({ ...js.configs.recommended.rules, ...Object.assign({}, ...tseslint.configs.recommended.map(c => c.rules ?? {})) }).map(r => [r, 'warn'])),
      'react-hooks/rules-of-hooks': 'warn',
      'react-hooks/exhaustive-deps': 'warn',
      // TypeScript already checks these (tsc --noEmit), and the core rules misread TS types
      'no-undef': 'off',
      'no-unused-vars': 'off',
      'no-redeclare': 'off',
    },
  },
);
