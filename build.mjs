// 모든 코드를 외부 참조가 없는 HTML 한 파일로 묶는다.
import { build } from 'esbuild';
import { createHash } from 'node:crypto';
import { readFile, writeFile } from 'node:fs/promises';

const r = await build({ entryPoints: ['src/ui/app.js'], bundle: true, minify: true, format: 'iife', platform: 'browser', target: 'es2022', charset: 'utf8', write: false, legalComments: 'none', define: { global: 'globalThis', 'process.env.NODE_ENV': '"production"' }, external: ['fs', 'stream', 'crypto', 'child_process'], logLevel: 'warning' });
const js = r.outputFiles[0].text.replace(/<\/(script)/gi, '<\\/$1').replace(/<!--/g, '<\\!--');
const css = (await build({ entryPoints: ['src/style.css'], minify: true, charset: 'utf8', write: false })).outputFiles[0].text;
const sha = createHash('sha256').update(js).digest('base64');
// connect-src 'none': 어떤 코드도 외부로 데이터를 보낼 수 없다. 스크립트는 해시가 일치하는 이 한 개만 실행된다.
const csp = `default-src 'none'; script-src 'sha256-${sha}'; style-src 'unsafe-inline'; img-src data:; connect-src 'none'; form-action 'none'; base-uri 'none'`;
const lic = await readFile('THIRD_PARTY.txt', 'utf8');
const html = `<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="${csp}">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>엑셀 로컬</title>
<!--
${lic.replace(/--/g, '- -')}
-->
<style>${css}</style>
</head>
<body><script>${js}</script></body>
</html>
`;
await writeFile('ExcelLocal.html', html);
console.log(`ExcelLocal.html ${(Buffer.byteLength(html) / 1048576).toFixed(2)} MB`);
