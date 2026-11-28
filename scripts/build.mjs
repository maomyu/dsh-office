import { build } from 'esbuild'
await build({entryPoints:['src/client/index.jsx'],bundle:true,format:'cjs',platform:'browser',target:['es2022'],outfile:'dist/client.js',external:['react'],loader:{'.css':'text'},minify:false,banner:{js:'window.__ModuleLoader__.load({id:"dsh-office",factory(require){var module={exports:{}};var exports=module.exports;'},footer:{js:'return module.exports;}});'}})
