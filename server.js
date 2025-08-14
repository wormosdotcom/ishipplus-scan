const imghash = require('imghash');
const express = require('express');
const path = require('path');
const multer = require('multer');
const XLSX = require('xlsx');
const { nanoid } = require('nanoid');
const dayjs = require('dayjs');
const { Low } = require('lowdb');
const { JSONFile } = require('lowdb/node');

const app = express();
const PORT = process.env.PORT || 3000;

// views & static
app.set('view engine','ejs');
app.set('views', path.join(__dirname,'views'));
app.use(express.static(path.join(__dirname,'public')));

// db
const adapter = new JSONFile(path.join(__dirname,'data','db.json'));
const db = new Low(adapter, { comps: [] });
(async () => { await db.read(); db.data ||= { comps: [] }; await db.write(); })();

// uploads
const uploadDir = path.join(__dirname,'uploads');
require('fs').mkdirSync(uploadDir,{recursive:true});
const storage = multer.diskStorage({
  destination: (_, __, cb) => cb(null, uploadDir),
  filename: (_, file, cb) => cb(null, nanoid() + (path.extname(file.originalname)||'.xlsx'))
});
const upload = multer({ storage });

// helpers
const AdmZip = require('adm-zip');
const crypto = require('crypto');

function hamming(a, b) {
  const x = BigInt('0x' + a) ^ BigInt('0x' + b);
  return x.toString(2).split('1').length - 1;
}
function phashToPct(a, b, bits = 16) {
  const max = bits * bits;
  return Math.max(0, Math.min(100, (1 - hamming(a, b) / max) * 100));
}
async function pHashFromBuffer(buf, bits = 16) {
  // returns a hex pHash string (works with buffers)
  return await imghash.hash(buf, bits);
}

function sha256(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

function rowsFromExcel(p) {
  // 1) Try URL-based sheets first
  const wb = XLSX.readFile(p);
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const json = XLSX.utils.sheet_to_json(sheet, { defval: '' });
  const keys = json.length ? Object.keys(json[0]) : [];
  const urlKey = keys.find(k => k.toLowerCase().includes('url'));
  if (urlKey) {
    return json
      .map(r => ({ url: String(r[urlKey] || '').trim(), filename: String((r.Filename || r.Name || '')).trim() }))
      .filter(r => /^https?:\/\//i.test(r.url));
  }

  // 2) Fallback: pull **embedded images** from /xl/media inside the .xlsx (zip)
  const zip = new AdmZip(p);
  const imgs = zip.getEntries()
    .filter(e => e.entryName.startsWith('xl/media/') && !e.isDirectory);
  return imgs.map(e => {
    const buf = e.getData();
    return {
      // synthetic URL so the table shows something
      url: `embedded://${e.entryName}`,
      filename: e.entryName.split('/').pop(),
      _buf: buf,
      _fingerprint: sha256(buf)   // identity for exact-match
    };
  });
}

async function compareSimple(A, B) {
  // pHash for embedded buffers (so resized images still match)
  for (const r of A) if (r._buf && !r._phash) r._phash = await pHashFromBuffer(r._buf);
  for (const r of B) if (r._buf && !r._phash) r._phash = await pHashFromBuffer(r._buf);

  const idOf = r => r._fingerprint || r.url; // quick exact key
  const items = [];
  let matched = 0, uniqueA = 0, uniqueB = 0;

  // exact matches first (fingerprint/url)
  const exactB = new Map(B.map(x => [idOf(x), x]));
  const remainingB = new Set(B);
  for (const a of A) {
    const k = idOf(a);
    if (exactB.has(k)) {
      const b = exactB.get(k);
      items.push({ source: 'A', filename: a.filename || a.url, matchStatus: 'MATCH', similarity: 100 });
      exactB.delete(k); remainingB.delete(b); matched++; a._done = true;
    }
  }

  // perceptual (pHash) matches for the rest
  const THRESHOLD = 85; // tweak if you want stricter/looser
  for (const a of A.filter(x => !x._done)) {
    if (!a._phash) { uniqueA++; items.push({ source:'A', filename:a.filename||a.url, matchStatus:'UNIQUE', similarity:0 }); continue; }
    let best = { b: null, score: 0 };
    for (const b of remainingB) {
      if (!b._phash) continue;
      const score = phashToPct(a._phash, b._phash);
      if (score > best.score) best = { b, score };
    }
    if (best.b && best.score >= THRESHOLD) {
      items.push({ source:'A', filename:a.filename||a.url, matchStatus:'MATCH', similarity: Math.round(best.score) });
      remainingB.delete(best.b); matched++;
    } else {
      uniqueA++; items.push({ source:'A', filename:a.filename||a.url, matchStatus:'UNIQUE', similarity:0 });
    }
  }

  for (const b of remainingB) {
    uniqueB++; items.push({ source:'B', filename:b.filename||b.url, matchStatus:'UNIQUE', similarity:0 });
  }

  return { items, summary: { total: items.length, matched, uniqueA, uniqueB } };
}

// routes
app.get('/', (req,res)=> res.render('landing',{title:'ImageCompare — Home'}));
app.get('/dashboard', (req,res)=> res.render('dashboard',{title:'Dashboard'}));
app.post('/compare', upload.fields([{name:'fileA'},{name:'fileB'}]), async (req,res)=>{
  try{
    const a = req.files['fileA']?.[0]; const b = req.files['fileB']?.[0];
    if(!a || !b) return res.status(400).send('Upload both files');
    const A = rowsFromExcel(a.path); const B = rowsFromExcel(b.path);
    const r = await compareSimple(A,B);
    await db.read();
    const id = nanoid();
    db.data.comps.unshift({ id, createdAt:new Date().toISOString(), files:{A:a.originalname,B:b.originalname}, ...r });
    await db.write();
    res.redirect('/results/'+id);
   } catch (e) {
    console.error('COMPARE ERROR:', e);  // Will print the real error in your terminal
    res.status(500).send('Error: ' + (e?.message || String(e)));
  }
});

app.get('/results/:id', async (req,res)=>{
  await db.read();
  const cmp = db.data.comps.find(c=>c.id===req.params.id);
  if(!cmp) return res.status(404).send('Not found');
  res.render('results',{title:'Results', cmp});
});
app.get('/history', async (req,res)=>{ await db.read(); res.render('history',{title:'History', list: db.data.comps }); });
app.get('/settings', (req,res)=> res.render('settings',{title:'Settings'}));

app.listen(PORT, ()=> console.log(`Running at http://localhost:${PORT}`));
