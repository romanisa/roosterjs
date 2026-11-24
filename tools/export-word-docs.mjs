// Writes word-docs/<id>.htm for every Word Desktop fixture. Open in Word Desktop (File > Open) to get a real document
// with the same content; then Ctrl+A, Ctrl+C and paste into Outlook (recorder on) for real-clipboard verification.
// Save as .docx and upload to OneDrive to reproduce the Word Online cases. INDEX.md lists what to look for.
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { loadFixtures } from '../lib/gallery.mjs';
const dir = path.join(path.dirname(fileURLToPath(import.meta.url)), '..', 'word-docs');
fs.mkdirSync(dir, { recursive: true });
const list = (await loadFixtures()).filter(f => /^WD-/.test(f.id));
const idx = ['# Word source documents', '', 'Open each `.htm` in Word Desktop, check it looks like the description, then Ctrl+A → Ctrl+C → paste into Outlook with `__wpo.startRecording({note:"<id>"})` active.', 'Images that reference `file:///` are intentionally missing here — insert any picture in Word to reproduce WD-16/18/24.', '', '| File | Category | What to check after paste |', '|---|---|---|'];
for (const f of list) {
    const html = f.html.replace(/<head>/i, '<head><meta http-equiv=Content-Type content="text/html; charset=utf-8">');
    fs.writeFileSync(path.join(dir, `${f.id}.htm`), html);
    idx.push(`| [${f.id}.htm](${f.id}.htm) | ${f.category} | ${f.title.replace(/\|/g, '/')} — ${(f.checks || []).map(c => c[0]).join('; ').replace(/\|/g, '/')} |`);
}
fs.writeFileSync(path.join(dir, 'INDEX.md'), idx.join('\n') + '\n');
console.log(`Wrote ${list.length} documents to ${dir}`);
