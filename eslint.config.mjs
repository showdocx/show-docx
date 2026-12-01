import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import eslint from '@eslint/js';
import tseslint from '@typescript-eslint/eslint-plugin';
import tsParser from '@typescript-eslint/parser';

const ROOT_DIR = dirname(fileURLToPath(import.meta.url));

/** Globals available in Node 20+ (extension host, build/release scripts, config). */
const NODE_GLOBALS = {
  AbortController: 'readonly',
  AbortSignal: 'readonly',
  Blob: 'readonly',
  Buffer: 'readonly',
  Event: 'readonly',
  EventTarget: 'readonly',
  FormData: 'readonly',
  Headers: 'readonly',
  MessageChannel: 'readonly',
  MessagePort: 'readonly',
  NodeJS: 'readonly',
  ReadableStream: 'readonly',
  Request: 'readonly',
  Response: 'readonly',
  TextDecoder: 'readonly',
  TextEncoder: 'readonly',
  TransformStream: 'readonly',
  URL: 'readonly',
  URLSearchParams: 'readonly',
  WritableStream: 'readonly',
  __dirname: 'readonly',
  __filename: 'readonly',
  clearImmediate: 'readonly',
  clearInterval: 'readonly',
  clearTimeout: 'readonly',
  console: 'readonly',
  crypto: 'readonly',
  fetch: 'readonly',
  performance: 'readonly',
  process: 'readonly',
  queueMicrotask: 'readonly',
  setImmediate: 'readonly',
  setInterval: 'readonly',
  setTimeout: 'readonly',
  structuredClone: 'readonly',
};

/** Globals available in the VS Code webview (browser DOM + acquireVsCodeApi). */
const BROWSER_GLOBALS = {
  AbortController: 'readonly',
  AbortSignal: 'readonly',
  Blob: 'readonly',
  CSS: 'readonly',
  CustomEvent: 'readonly',
  DOMException: 'readonly',
  DOMParser: 'readonly',
  Document: 'readonly',
  DocumentFragment: 'readonly',
  Element: 'readonly',
  Event: 'readonly',
  EventTarget: 'readonly',
  File: 'readonly',
  FileReader: 'readonly',
  FormData: 'readonly',
  HTMLAnchorElement: 'readonly',
  HTMLButtonElement: 'readonly',
  HTMLCanvasElement: 'readonly',
  HTMLDivElement: 'readonly',
  HTMLElement: 'readonly',
  HTMLImageElement: 'readonly',
  HTMLInputElement: 'readonly',
  HTMLParagraphElement: 'readonly',
  HTMLSelectElement: 'readonly',
  HTMLSpanElement: 'readonly',
  HTMLStyleElement: 'readonly',
  HTMLTableCellElement: 'readonly',
  HTMLTableElement: 'readonly',
  HTMLTableRowElement: 'readonly',
  HTMLTextAreaElement: 'readonly',
  Headers: 'readonly',
  Image: 'readonly',
  IntersectionObserver: 'readonly',
  KeyboardEvent: 'readonly',
  MessageEvent: 'readonly',
  MouseEvent: 'readonly',
  MutationObserver: 'readonly',
  Node: 'readonly',
  NodeFilter: 'readonly',
  NodeList: 'readonly',
  PointerEvent: 'readonly',
  Range: 'readonly',
  ResizeObserver: 'readonly',
  SVGElement: 'readonly',
  Selection: 'readonly',
  Text: 'readonly',
  TextDecoder: 'readonly',
  TextEncoder: 'readonly',
  TreeWalker: 'readonly',
  URL: 'readonly',
  URLSearchParams: 'readonly',
  WheelEvent: 'readonly',
  acquireVsCodeApi: 'readonly',
  atob: 'readonly',
  btoa: 'readonly',
  cancelAnimationFrame: 'readonly',
  clearInterval: 'readonly',
  clearTimeout: 'readonly',
  console: 'readonly',
  document: 'readonly',
  fetch: 'readonly',
  getComputedStyle: 'readonly',
  location: 'readonly',
  matchMedia: 'readonly',
  navigator: 'readonly',
  performance: 'readonly',
  queueMicrotask: 'readonly',
  requestAnimationFrame: 'readonly',
  setInterval: 'readonly',
  setTimeout: 'readonly',
  structuredClone: 'readonly',
  window: 'readonly',
};

const BASE_TS_RULES = {
  ...tseslint.configs.recommended.rules,
  '@typescript-eslint/consistent-type-imports': 'error',
  '@typescript-eslint/no-explicit-any': 'error',
  '@typescript-eslint/no-unused-vars': ['error', { argsIgnorePattern: '^_' }],
  'eqeqeq': ['error', 'always'],
  'curly': ['error', 'all'],
};

const TYPE_AWARE_RULES = {
  '@typescript-eslint/await-thenable': 'error',
  '@typescript-eslint/no-floating-promises': ['error', { checkThenables: true }],
  '@typescript-eslint/no-misused-promises': 'error',
};

export default [
  {
    ignores: ['dist/**', 'dist-test/**', 'node_modules/**', '.vscode-test/**', 'playwright-report/**', 'test-results/**', '*.vsix'],
  },
  eslint.configs.recommended,
  {
    files: ['src/**/*.ts'],
    languageOptions: {
      parser: tsParser,
      parserOptions: {
        ecmaVersion: 2022,
        sourceType: 'module',
        project: ['./tsconfig.json'],
        tsconfigRootDir: ROOT_DIR,
      },
      globals: NODE_GLOBALS,
    },
    plugins: {
      '@typescript-eslint': tseslint,
    },
    rules: {
      ...BASE_TS_RULES,
      ...TYPE_AWARE_RULES,
      'no-restricted-imports': ['error', {
        patterns: [{
          group: ['**/webview-src/**', '**/webview-src', '../webview-src/**'],
          message: 'Extension host code under src/ must not import from webview-src/. Move shared pure code to shared/.',
        }],
      }],
    },
  },
  {
    files: ['shared/**/*.ts'],
    languageOptions: {
      parser: tsParser,
      parserOptions: {
        ecmaVersion: 2022,
        sourceType: 'module',
        project: ['./tsconfig.json'],
        tsconfigRootDir: ROOT_DIR,
      },
      globals: {},
    },
    plugins: {
      '@typescript-eslint': tseslint,
    },
    rules: {
      ...BASE_TS_RULES,
      ...TYPE_AWARE_RULES,
      'no-restricted-imports': ['error', {
        paths: [{
          name: 'vscode',
          message: 'Shared modules must stay runtime-neutral and must not import vscode.',
        }],
        patterns: [
          {
            group: ['node:*'],
            message: 'Shared modules must stay runtime-neutral and must not import Node built-ins.',
          },
          {
            group: ['**/src/**', '**/src', '../src/**', '**/webview-src/**', '**/webview-src', '../webview-src/**'],
            message: 'Shared modules must not depend on src/ or webview-src/.',
          },
        ],
      }],
    },
  },
  {
    files: ['webview-src/**/*.ts'],
    languageOptions: {
      parser: tsParser,
      parserOptions: {
        ecmaVersion: 2022,
        sourceType: 'module',
        project: ['./tsconfig.webview.json'],
        tsconfigRootDir: ROOT_DIR,
      },
      globals: BROWSER_GLOBALS,
    },
    plugins: {
      '@typescript-eslint': tseslint,
    },
    rules: {
      ...BASE_TS_RULES,
      ...TYPE_AWARE_RULES,
      'no-restricted-imports': ['error', {
        paths: [{
          name: 'vscode',
          message: 'Webview code runs in the browser and must not import vscode.',
        }],
        patterns: [
          {
            group: ['node:*'],
            message: 'Webview code runs in the browser and must not import Node built-ins.',
          },
          {
            group: ['**/src/**', '**/src', '../src/**'],
            message: 'Webview code must not import from src/. Move shared pure code to shared/.',
          },
        ],
      }],
    },
  },
  {
    files: ['test/integration/**/*.ts'],
    languageOptions: {
      parser: tsParser,
      parserOptions: {
        ecmaVersion: 2022,
        sourceType: 'module',
      },
      globals: NODE_GLOBALS,
    },
    plugins: {
      '@typescript-eslint': tseslint,
    },
    rules: BASE_TS_RULES,
  },
  {
    files: ['test/unit/**/*.ts'],
    languageOptions: {
      parser: tsParser,
      parserOptions: {
        ecmaVersion: 2022,
        sourceType: 'module',
      },
      globals: {
        ...NODE_GLOBALS,
        ...BROWSER_GLOBALS,
      },
    },
    plugins: {
      '@typescript-eslint': tseslint,
    },
    rules: BASE_TS_RULES,
  },
  {
    files: ['esbuild.mjs', 'eslint.config.mjs', 'playwright.config.mjs', 'scripts/**/*.mjs'],
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: 'module',
      globals: NODE_GLOBALS,
    },
  },
  {
    files: ['test/webview/**/*.mjs'],
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: 'module',
      globals: {
        ...NODE_GLOBALS,
        ...BROWSER_GLOBALS,
      },
    },
  },
];
