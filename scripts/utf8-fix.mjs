import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

function walk(d) {
  for (const ent of fs.readdirSync(d, { withFileTypes: true })) {
    const p = path.join(d, ent.name);
    if (ent.isDirectory()) walk(p);
    else if (/\.(js|mjs)$/i.test(ent.name)) {
      let b = fs.readFileSync(p);
      if (b[0] === 0xff && b[1] === 0xfe) b = b.slice(2);
      const looks16 =
        b.length > 5 && b[1] === 0 && b[3] === 0 && b[5] === 0;
      const s = (looks16 ? b.toString('utf16le') : b.toString('utf8')).replace(
        /\r\n/g,
        '\n',
      );
      fs.writeFileSync(p, s, 'utf8');
    }
  }
}

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
walk(path.join(root, 'src'));
walk(path.join(root, 'scripts'));
