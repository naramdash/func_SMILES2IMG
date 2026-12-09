const fs = require('fs');
const path = require('path');

const repoRoot = path.resolve(__dirname, '../..');
const sourceDir = path.join(repoRoot, 'examples');
const targetDir = path.join(repoRoot, 'website', 'public', 'examples');

const playbooks = [
  'func_SMILES2IMG_Excel_Playbook.xlsx',
  'func_SMILES2IMG_Word_Playbook.docx',
  'func_SMILES2IMG_PowerPoint_Playbook.pptx',
];

fs.mkdirSync(targetDir, { recursive: true });

let copied = 0;
for (const file of playbooks) {
  const src = path.join(sourceDir, file);
  const dst = path.join(targetDir, file);
  if (!fs.existsSync(src)) {
    console.error(`ERROR: Missing Playbook source file: examples/${file}`);
    process.exit(1);
  }

  let needsCopy = !fs.existsSync(dst);
  if (!needsCopy) {
    const srcStat = fs.statSync(src);
    const dstStat = fs.statSync(dst);
    if (srcStat.size !== dstStat.size || srcStat.mtimeMs > dstStat.mtimeMs) {
      needsCopy = true;
    }
  }

  if (needsCopy) {
    fs.copyFileSync(src, dst);
    copied++;
  }
}

console.log(`Synced Playbooks from examples/ -> website/public/examples/ (${copied} updated, ${playbooks.length} total).`);
