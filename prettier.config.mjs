/** @type {import('prettier').Config} */
export default {
  semi: false,
  singleQuote: true,
  printWidth: 120,
  trailingComma: 'all',
  plugins: ['prettier-plugin-packagejson', '@ianvs/prettier-plugin-sort-imports', 'prettier-plugin-tailwindcss'],
  // Built-ins, packages, Nuxt aliases, then relative imports.
  importOrder: ['<BUILTIN_MODULES>', '<THIRD_PARTY_MODULES>', '', '^#', '^~/', '', '^[.]'],
  importOrderTypeScriptVersion: '5.9.3',
  // The docs get their Tailwind setup from the Docd layer.
  tailwindStylesheet: './node_modules/@baybreezy/docd/app/assets/css/tailwind.css',
  tailwindFunctions: ['cn', 'tv'],
}
