const esbuild=require('esbuild'),fs=require('fs');
(async()=>{
 await esbuild.build({entryPoints:['management/bridge-entry.js'],outfile:'assets/auth-bridge.js',bundle:true,minify:true,platform:'browser',format:'iife',legalComments:'eof'});
 await esbuild.build({entryPoints:['management/portal.js'],outfile:'assets/management.js',bundle:true,minify:true,platform:'browser',format:'iife',legalComments:'eof'});
 await esbuild.build({entryPoints:['management/crypto-entry.cjs'],outfile:'apps-script/JwtVerifier.gs',bundle:true,minify:true,platform:'browser',format:'iife',globalName:'CpcJwtCrypto',define:{self:'globalThis','navigator.appName':'"Netscape"'},legalComments:'eof'});
 fs.writeFileSync('apps-script/CPC_Management_Install.txt',fs.readFileSync('apps-script/Code.gs','utf8')+'\n\n'+fs.readFileSync('apps-script/Management.gs','utf8')+'\n\n'+fs.readFileSync('apps-script/JwtVerifier.gs','utf8'));
 fs.copyFileSync('node_modules/@azure/msal-browser/LICENSE','assets/vendor/MSAL-LICENSE.txt');
 fs.copyFileSync('node_modules/node-forge/LICENSE','apps-script/FORGE-LICENSE.txt');
})();
