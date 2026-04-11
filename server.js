const express = require('express');
const multer  = require('multer');
const XLSX    = require('xlsx');
const path    = require('path');
const fs      = require('fs');

const app  = express();
const PORT = process.env.PORT || 3000;

// ── Thư mục & file lưu trữ ──────────────────────────────
const uploadsDir = path.join(__dirname, 'uploads');
const dataDir    = path.join(__dirname, 'data');
const dataFile   = path.join(dataDir, 'vocab.json');

if (!fs.existsSync(uploadsDir)) fs.mkdirSync(uploadsDir, { recursive: true });
if (!fs.existsSync(dataDir))    fs.mkdirSync(dataDir,    { recursive: true });

// ── Load / Save vocab từ file JSON ───────────────────────
function loadVocabFromDisk() {
  try {
    if (fs.existsSync(dataFile)) {
      const raw    = fs.readFileSync(dataFile, 'utf-8');
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) {
        console.log(`📂 Đã load ${parsed.length} từ từ data/vocab.json`);
        return parsed;
      }
    }
  } catch (e) {
    console.warn('⚠️  Không đọc được file lưu trữ:', e.message);
  }
  return [];
}

function saveVocabToDisk(store) {
  try {
    fs.writeFileSync(dataFile, JSON.stringify(store, null, 2), 'utf-8');
  } catch (e) {
    console.error('❌ Lỗi lưu vocab:', e.message);
  }
}

// ── Khởi tạo ─────────────────────────────────────────────
let vocabStore = loadVocabFromDisk();

// ── Middleware ────────────────────────────────────────────
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, 'public')));

// ── Multer ────────────────────────────────────────────────
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, uploadsDir),
  filename:    (req, file, cb) => cb(null, Date.now() + '-' + file.originalname),
});
const upload = multer({
  storage,
  fileFilter: (req, file, cb) => {
    const ok = ['.xlsx', '.xls', '.csv', '.json'];
    const ext = path.extname(file.originalname).toLowerCase();
    ok.includes(ext) ? cb(null, true) : cb(new Error('Chỉ hỗ trợ: xlsx, xls, csv, json'));
  },
  limits: { fileSize: 20 * 1024 * 1024 },
});

// ── Chuẩn hoá cột ────────────────────────────────────────
const COL_ALIASES = {
  word:     ['word','từ','tu','english','anh','vocabulary','term'],
  phonetic: ['phonetic','phiên âm','phien am','ipa','pronunciation'],
  meaning:  ['meaning','nghĩa','nghia','vietnamese','việt','viet','definition','dịch','dich','translation'],
  example:  ['example','ví dụ','vi du','sentence','câu','cau','sample'],
  topic:    ['topic','chủ đề','chu de','category','danh mục','tag','group'],
  level:    ['level','cấp độ','cap do','difficulty','trình độ','rank'],
};

function normalizeRows(rawData) {
  if (!rawData.length) return [];
  const first = rawData[0];
  const cm    = {};
  for (const [field, aliases] of Object.entries(COL_ALIASES)) {
    const found = Object.keys(first).find(k => aliases.includes(k.toLowerCase().trim()));
    if (found) cm[field] = found;
  }
  const maxId = vocabStore.length ? Math.max(...vocabStore.map(w => w.id)) : 0;
  return rawData
    .map((row, i) => ({
      id:       maxId + i + 1,
      word:     (row[cm.word]     || '').toString().trim(),
      phonetic: (row[cm.phonetic] || '').toString().trim(),
      meaning:  (row[cm.meaning]  || '').toString().trim(),
      example:  (row[cm.example]  || '').toString().trim(),
      topic:    (row[cm.topic]    || 'General').toString().trim(),
      level:    (row[cm.level]    || 'beginner').toString().trim().toLowerCase(),
      status:   'new',
    }))
    .filter(w => w.word && w.meaning);
}

// ══════════════════════════════════════════════════════════
//  API
// ══════════════════════════════════════════════════════════

// GET /api/vocab
app.get('/api/vocab', (req, res) => {
  const { topic, search, status } = req.query;
  let result = [...vocabStore];
  if (topic)  result = result.filter(w => w.topic === topic);
  if (status) result = result.filter(w => w.status === status);
  if (search) {
    const q = search.toLowerCase();
    result = result.filter(w =>
      w.word.toLowerCase().includes(q) || w.meaning.toLowerCase().includes(q));
  }
  res.json({ success: true, data: result, total: result.length });
});

// GET /api/stats
app.get('/api/stats', (req, res) => {
  res.json({
    success: true,
    data: {
      total:    vocabStore.length,
      new:      vocabStore.filter(w => w.status === 'new').length,
      learned:  vocabStore.filter(w => w.status === 'learned').length,
      mastered: vocabStore.filter(w => w.status === 'mastered').length,
    },
  });
});

// GET /api/topics
app.get('/api/topics', (req, res) => {
  const map = {};
  vocabStore.forEach(w => {
    if (!map[w.topic]) map[w.topic] = { name: w.topic, count: 0, learned: 0, mastered: 0 };
    map[w.topic].count++;
    if (w.status === 'learned')  map[w.topic].learned++;
    if (w.status === 'mastered') map[w.topic].mastered++;
  });
  res.json({ success: true, data: Object.values(map) });
});

// POST /api/upload  – parse file, thêm vào store, lưu disk
app.post('/api/upload', upload.single('file'), (req, res) => {
  if (!req.file)
    return res.status(400).json({ success: false, message: 'Không có file được gửi lên' });

  try {
    const ext = path.extname(req.file.originalname).toLowerCase();
    let rawData = [];

    if (['.xlsx', '.xls', '.csv'].includes(ext)) {
      const wb = XLSX.readFile(req.file.path);
      const ws = wb.Sheets[wb.SheetNames[0]];
      rawData   = XLSX.utils.sheet_to_json(ws, { defval: '' });
    } else if (ext === '.json') {
      const content = fs.readFileSync(req.file.path, 'utf-8');
      rawData = JSON.parse(content);
      if (!Array.isArray(rawData)) rawData = [rawData];
    }

    const newWords = normalizeRows(rawData);
    if (!newWords.length)
      return res.status(400).json({ success: false, message: 'Không tìm thấy từ vựng hợp lệ trong file!' });

    vocabStore = [...vocabStore, ...newWords];
    saveVocabToDisk(vocabStore);

    try { fs.unlinkSync(req.file.path); } catch (_) {}

    console.log(`✅ Import ${newWords.length} từ → tổng ${vocabStore.length}`);
    res.json({ success: true, imported: newWords.length, total: vocabStore.length, preview: newWords.slice(0, 5) });

  } catch (err) {
    try { if (req.file) fs.unlinkSync(req.file.path); } catch (_) {}
    res.status(500).json({ success: false, message: 'Lỗi xử lý file: ' + err.message });
  }
});

// PATCH /api/vocab/:id/status
app.patch('/api/vocab/:id/status', (req, res) => {
  const { status } = req.body;
  if (!['new', 'learned', 'mastered'].includes(status))
    return res.status(400).json({ success: false, message: 'Trạng thái không hợp lệ' });

  const word = vocabStore.find(w => w.id == req.params.id);
  if (!word) return res.status(404).json({ success: false, message: 'Không tìm thấy từ' });

  word.status = status;
  saveVocabToDisk(vocabStore);
  res.json({ success: true, data: word });
});

// DELETE /api/vocab/all  – xoá toàn bộ
app.delete('/api/vocab/all', (req, res) => {
  vocabStore = [];
  saveVocabToDisk(vocabStore);
  res.json({ success: true, message: 'Đã xoá toàn bộ từ vựng', total: 0 });
});

// DELETE /api/vocab/:id  – xoá 1 từ
app.delete('/api/vocab/:id', (req, res) => {
  const before   = vocabStore.length;
  vocabStore     = vocabStore.filter(w => w.id != req.params.id);
  if (vocabStore.length === before)
    return res.status(404).json({ success: false, message: 'Không tìm thấy từ' });
  saveVocabToDisk(vocabStore);
  res.json({ success: true, total: vocabStore.length });
});

// SPA fallback
app.get('*', (req, res) =>
  res.sendFile(path.join(__dirname, 'public', 'index.html')));

app.listen(PORT, () => {
  console.log(`\n🐷 ══════════════════════════════════`);
  console.log(`   Heo English đang chạy!`);
  console.log(`   👉  http://localhost:${PORT}`);
  console.log(`   💾  Lưu tại: data/vocab.json`);
  console.log(`   📊  Từ vựng hiện tại: ${vocabStore.length}`);
  console.log(`🐷 ══════════════════════════════════\n`);
});
