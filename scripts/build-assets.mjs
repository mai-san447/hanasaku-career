// 公開するファイルを dist/<住所の前半>/ に並べ直す。
// このサイトは emko.work/hanasaku-career/ の下で公開するので、
// Workers の静的配信でも /hanasaku-career/... の住所でファイルが見つかるようにする。
// 依存ライブラリは使わない（Node.js だけで動く）。
import {cp, readdir, rm} from 'node:fs/promises';
import path from 'node:path';

const PREFIX = 'hanasaku-career';
// 公開しないもの（設定・説明のファイルと、社内向けの資料 docs/ と SETUP.md）
const EXCLUDE = new Set(['.git', '.github', '.gitignore', '.wrangler', 'node_modules', 'dist', 'scripts', 'wrangler.jsonc', 'README.md', 'SETUP.md', 'docs', 'Thumbs.db', '.DS_Store']);

await rm('dist', {recursive: true, force: true});
// '.' をまるごとコピーすると dist 自身の中へ写すことになり失敗するので、最上位を1つずつ写す。
for (const entry of await readdir('.')) {
  if (EXCLUDE.has(entry)) continue;
  await cp(entry, path.join('dist', PREFIX, entry), {
    recursive: true,
    filter: src => !EXCLUDE.has(path.basename(src)),
  });
}
console.log(`dist/${PREFIX}/ に公開用ファイルを並べました`);
