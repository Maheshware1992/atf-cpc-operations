const forge=require('node-forge/lib/forge');
require('node-forge/lib/rsa');require('node-forge/lib/sha256');
exports.verify=function(token,jwk){
 const p=token.split('.');
 const fromUrl=s=>forge.util.decode64(s.replace(/-/g,'+').replace(/_/g,'/')+'='.repeat((4-s.length%4)%4));
 const big=s=>new forge.jsbn.BigInteger(forge.util.bytesToHex(fromUrl(s)),16);
 const key=forge.pki.rsa.setPublicKey(big(jwk.n),big(jwk.e));
 if(key.n.bitLength()<2048)return false;
 const md=forge.md.sha256.create();md.update(p[0]+'.'+p[1],'utf8');
 return key.verify(md.digest().bytes(),fromUrl(p[2]));
};
