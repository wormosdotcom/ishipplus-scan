// api/index.js  (Express app for Vercel Serverless)
const express = require('express');
const path = require('path');
const multer = require('multer');
const XLSX = require('xlsx');
const { nanoid } = require('nanoid');
const AdmZip = require('adm-zip');
const crypto = require('crypto');
const imghash = require('imghash');

const app = express();

// views + static
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));       // <— views will live in api/views
app.use('/public', express.static(path.join(__dirname, '..', 'public'))); // keep /public at project root

// In-memory history (resets on redeploy — OK for MVP on Vercel)
const comps = [];

// UPLOAD: use memory (serverless has no disk)
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 10 * 1024 * 1024 } });

// helpers
const hamming = (a,b)=>{ const x=BigInt('0x'+a)^BigInt('0x'+b); return x.toString(2).split('1').length-1; };
const phashToPct = (a,b,bits=16)=> Math.max(0, Math.min(100, (1 - hamming(a,b)/(bits*bits))*100));

function sha256(buf){ return crypto.createHash('sha256').update(buf).digest('hex'); }

function rowsFromExcelBuffer(buf){
  // Try URL-based first
  const wb = XLSX.read(buf, { type:'buffer' });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const json = XLSX.utils.sheet_to_json(sheet, { defval: '' });
  const keys = json.length ? Object.keys(json[0]) : [];
  const urlKey = keys.find(k => k.toLowerCase().includes('url'));
  if (urlKey) {
    return json
      .map(r => ({ url: String(r[urlKey]||'').trim(), filename: String((r.Filename||r.Name||'')).trim() }))
      .filter(r => /^https?:\/\//i.test(r.url));
  }
  // Fallback: embedded images in /xl/media
  const zip = new AdmZip(buf);
  const imgs = zip.getEntries().filter(e => e.entryName.startsWith('xl/media/') && !e.isDirectory);
  return imgs.map(e => {
    const b = e.getData();
    return { url:`embedded://${e.entryName}`, filename:e.entryName.split('/').pop(), _buf:b, _fingerprint:sha256(b) };
  });
}

async function pHashFromBuffer(buf, bits=16){ return await imghash.hash(buf, bits); }

async function compareSimple(A,B){
  // pHash for embedded buffers
  for (const r of A) if (r._buf && !r._phash) r._phash = await pHashFromBuffer(r._buf);
  for (const r of B) if (r._buf && !r._phash) r._phash = await pHashFromBuffer(r._buf);

  const idOf = r => r._fingerprint || r.url;
  const items = [];
  let matched=0, uniqueA=0, uniqueB=0;

  const exactB = new Map(B.map(x => [idOf(x), x]));
  const remainingB = new Set(B);

  for (const a of A){
    const k = idOf(a);
    if (exactB.has(k)){
      const b = exactB.get(k);
      items.push({ source:'A', filename:a.filename||a.url, matchStatus:'MATCH', similarity:100 });
      exactB.delete(k); remainingB.delete(b); matched++; a._done=true;
    }
  }

  const THRESHOLD = 85;
  for (const a of A.filter(x=>!x._done)){
    if (!a._phash){ uniqueA++; items.push({source:'A', filename:a.filename||a.url, matchStatus:'UNIQUE', similarity:0}); continue; }
    let best={b:null,score:0};
    for (const b of remainingB){
      if (!b._phash) continue;
      const score = phashToPct(a._phash, b._phash);
      if (score > best.score) best={b,score};
    }
    if (best.b && best.score >= THRESHOLD){
      items.push({ source:'A', filename:a.filename||a.url, matchStatus:'MATCH', similarity:Math.round(best.score) });
      remainingB.delete(best.b); matched++;
    } else {
      uniqueA++; items.push({ source:'A', filename:a.filename||a.url, matchStatus:'UNIQUE', similarity:0 });
    }
  }

  for (const b of remainingB){
    uniqueB++; items.push({ source:'B', filename:b.filename||b.url, matchStatus:'UNIQUE', similarity:0 });
  }

  return { items, summary:{ total:items.length, matched, uniqueA, uniqueB } };
}

// routes
app.get('/', (req,res)=> res.render('landing',{ title:'iShipPlus Scan — Home' }));
app.get('/dashboard', (req,res)=> res.render('dashboard',{ title:'Dashboard' }));
app.get('/history', (req,res)=> res.render('history',{ title:'History', list: comps }));
app.get('/settings', (req,res)=> res.render('settings',{ title:'Settings' }));

app.post('/compare', upload.fields([{name:'fileA'},{name:'fileB'}]), async (req,res)=>{
  try{
    const a = req.files?.fileA?.[0], b = req.files?.fileB?.[0];
    if (!a || !b) return res.status(400).send('Upload both files');
    const A = rowsFromExcelBuffer(a.buffer);
    const B = rowsFromExcelBuffer(b.buffer);
    const r = await compareSimple(A,B);
    const id = nanoid();
    const rec = { id, createdAt: new Date().toISOString(), files:{A:a.originalname, B:b.originalname}, ...r };
    comps.unshift(rec);
    res.redirect('/results/'+id);
  } catch (e){
    console.error('COMPARE ERROR:', e);
    res.status(500).send('Error: ' + (e?.message || String(e)));
  }
});

app.get('/results/:id', (req,res)=>{
  const cmp = comps.find(c=>c.id===req.params.id);
  if (!cmp) return res.status(404).send('Not found');
  res.render('results', { title:'Results', cmp });
});

// Vercel requires a default handler export
module.exports = (req, res) => app(req, res);