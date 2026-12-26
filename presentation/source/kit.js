// Helpers for build.js: PptxGenJS, sharp, writing the deck with its theme colours, and patching the zip.
const fs = require("fs");
const path = require("path");
const { applyTheme } = require("../../slides/apply_theme.js");

const jszip = () => require(require.resolve("jszip", { paths: [require.resolve("pptxgenjs")] }));

// Change parts of a finished file: await patch("deck.pptx", async (zip) => { ... zip.file(name, xml) ... })
async function patch(file, change = async () => {}) {
  const zip = await jszip().loadAsync(fs.readFileSync(file));
  await change(zip);
  for (const name of Object.keys(zip.files)) if (zip.files[name].dir) delete zip.files[name];
  fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  return path.resolve(file);
}

async function finish(pres, file, theme) {
  await pres.writeFile({ fileName: file });
  await applyTheme(file, theme);
  return patch(file);
}

module.exports = { pptxgen: require("pptxgenjs"), get sharp() { return require("sharp"); }, finish, patch };
