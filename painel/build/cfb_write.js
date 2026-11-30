// Monta o contêiner OLE (Compound File Binary) do vbaProject.bin.
// Entrada (stdin): JSON {"caminho/do/stream": "base64"}; argumento: arquivo de saída.
const CFB = require("cfb");
const fs = require("fs");
const entrada = JSON.parse(fs.readFileSync(0, "utf8"));
const cfb = CFB.utils.cfb_new();
for (const [nome, b64] of Object.entries(entrada)) {
  CFB.utils.cfb_add(cfb, "/" + nome, Buffer.from(b64, "base64"));
}
// remove o stream marcador que a biblioteca cria na raiz
for (const n of ["/\u0001Sh33tJ5", "/Sh33tJ5"]) { try { CFB.utils.cfb_del(cfb, n); } catch (e) {} }
fs.writeFileSync(process.argv[2], CFB.write(cfb, { type: "buffer", fileType: "cfb" }));
