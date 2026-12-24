require('dotenv').config();
const express        = require('express');
const fetch          = require('node-fetch');
const admin          = require('firebase-admin');
const multer         = require('multer');
const fs             = require('fs');
const os             = require('os');
const path           = require('path');
const { randomUUID } = require('crypto');
const Anthropic      = require('@anthropic-ai/sdk');
const XLSX           = require('xlsx');
const { GoogleAuth } = require('google-auth-library');
const { McpServer }  = require('@modelcontextprotocol/sdk/server/mcp.js');
const { StreamableHTTPServerTransport } = require('@modelcontextprotocol/sdk/server/streamableHttp.js');
const { z } = require('zod');

// ── Chipax ────────────────────────────────────────────────
const CHIPAX_APP_ID     = (process.env.CHIPAX_APP_ID     || '').trim();
const CHIPAX_SECRET_KEY = (process.env.CHIPAX_SECRET_KEY || '').trim();
const CHIPAX_BASE       = 'https://api.chipax.com/v2';
let chipaxTokenCache    = null; // { token, expiresAt }

async function chipaxToken() {
  if (chipaxTokenCache && chipaxTokenCache.expiresAt > Date.now() + 60000) {
    return chipaxTokenCache.token;
  }
  const r = await fetch(`${CHIPAX_BASE}/login`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ app_id: CHIPAX_APP_ID, secret_key: CHIPAX_SECRET_KEY }),
  });
  if (!r.ok) throw new Error(`Chipax login error ${r.status}`);
  const d = await r.json();
  const token = d.token || d.message;
  chipaxTokenCache = { token, expiresAt: Date.now() + 23 * 60 * 60 * 1000 }; // 23h
  return token;
}

// Fetch todas las páginas de un endpoint paginado de Chipax
async function chipaxGetAll(path) {
  const first = await chipaxGet(path);
  const items = first.data || first;
  if (!Array.isArray(items)) return first;
  const meta = first.meta || first.pagination || {};
  const totalPages = meta.last_page || meta.totalPages || meta.total_pages || 1;
  if (totalPages <= 1) return first;
  const sep = path.includes('?') ? '&' : '?';
  const pages = await Promise.all(
    Array.from({ length: totalPages - 1 }, (_, i) => chipaxGet(`${path}${sep}page=${i + 2}`))
  );
  const allItems = [...items];
  pages.forEach(p => { const d = p.data || p; if (Array.isArray(d)) allItems.push(...d); });
  return { ...first, data: allItems };
}

async function chipaxGet(path, attempts = 3) {
  const token = await chipaxToken();
  const r = await fetch(`${CHIPAX_BASE}${path}`, {
    headers: { Authorization: `JWT ${token}` },
  });
  if (r.status === 401 && attempts > 0) {
    chipaxTokenCache = null;
    return chipaxGet(path, 0); // re-auth, no más retries de 401
  }
  if ((r.status === 500 || r.status === 502 || r.status === 503 || r.status === 429) && attempts > 1) {
    const delay = (4 - attempts) * 1500; // 1.5s, 3s
    await new Promise(res => setTimeout(res, delay));
    return chipaxGet(path, attempts - 1);
  }
  if (!r.ok) throw new Error(`Chipax GET ${path} error ${r.status}: ${await r.text()}`);
  return r.json();
}

const GOOGLE_SHEET_ID      = process.env.GOOGLE_SHEET_ID || '';
const MONACO_EERR_SHEET_ID    = '1civhBvKt9Cw6CHF7vl6DPlHtkzl7JlgBI7rGtCLYWLE';
const VENTAS_SHEET_ID         = '1CVrtIe7TFz1FUOeMZaoD2ikS8cMeoJeep3UrTFHfO30';
const GOOGLE_SA       = process.env.GOOGLE_SERVICE_ACCOUNT ? JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT) : null;

async function getSheetsRows(range) {
  if (!GOOGLE_SA) throw new Error('GOOGLE_SERVICE_ACCOUNT no configurada');
  const auth = new GoogleAuth({ credentials: GOOGLE_SA, scopes: ['https://www.googleapis.com/auth/spreadsheets.readonly'] });
  const token = await auth.getAccessToken();
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${GOOGLE_SHEET_ID}/values/${encodeURIComponent(range)}`;
  const resp = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
  if (!resp.ok) { const t = await resp.text(); throw new Error(`Sheets API error ${resp.status}: ${t}`); }
  const data = await resp.json();
  return data.values || [];
}

const ANTHROPIC_API_KEY = (process.env.ANTHROPIC_API_KEY || '').trim();
const anthropic = new Anthropic({ apiKey: ANTHROPIC_API_KEY });
const upload = multer({
  storage: multer.diskStorage({
    destination: (req, file, cb) => cb(null, os.tmpdir()),
    filename:    (req, file, cb) => cb(null, `pdf_${Date.now()}_${file.originalname}`)
  }),
  limits: { fileSize: 500 * 1024 * 1024 }
});

let serviceAccount;
if (process.env.FIREBASE_SERVICE_ACCOUNT) {
  serviceAccount = JSON.parse(process.env.FIREBASE_SERVICE_ACCOUNT);
} else {
  try {
    serviceAccount = require('./firebase-service-account.json');
  } catch {
    console.error('❌  Falta firebase-service-account.json o variable FIREBASE_SERVICE_ACCOUNT');
    process.exit(1);
  }
}

admin.initializeApp({
  credential:    admin.credential.cert(serviceAccount),
  storageBucket: 'fudo-2cfb7.firebasestorage.app'
});
const db     = admin.firestore();
const bucket = admin.storage().bucket();

const app = express();
app.use(express.json({ limit: '5mb' }));
app.get('/', (req, res) => {
  res.set('Cache-Control', 'no-store');
  res.sendFile(path.join(__dirname, 'landing.html'));
});
app.get('/admin', (req, res) => {
  res.set('Cache-Control', 'no-store');
  res.sendFile(path.join(__dirname, 'index.html'));
});
app.get('/api/today', (req, res) => {
  res.json({ today: getTodayChile() });
});
app.get('/portal', (req, res) => {
  res.set('Cache-Control', 'no-store');
  res.sendFile(path.join(__dirname, 'portal.html'));
});
app.use(express.static(__dirname, {
  etag: false, lastModified: false,
  setHeaders: res => res.set('Cache-Control', 'no-store')
}));

const FUDO_AUTH      = 'https://auth.fu.do/authenticate';
const FUDO_API       = 'https://api.fu.do/v1alpha1';
const fudoTokenCache = {}; // { [restaurantId]: { token, cachedAt } }
const fudoPMCache    = {}; // { [restaurantId]: { methods, cachedAt } }
const TOKEN_TTL      = 7 * 60 * 60 * 1000; // 7h
const PM_TTL         = 60 * 60 * 1000;     // 1h
const sleep          = ms => new Promise(r => setTimeout(r, ms));

function getTodayChile() {
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: 'America/Santiago',
    year: 'numeric', month: '2-digit', day: '2-digit'
  }).format(new Date());
}

async function getFudoToken(restaurantId, attempt = 0) {
  const cached = fudoTokenCache[restaurantId];
  if (cached && (Date.now() - cached.cachedAt) < TOKEN_TTL) return cached.token;
  const restDoc = await db.collection('restaurants').doc(restaurantId).get();
  if (!restDoc.exists) throw new Error('Local no encontrado');
  const { fudoUser, fudoPassword } = restDoc.data();
  const r = await fetch(FUDO_AUTH, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ login: fudoUser, password: fudoPassword })
  });
  const text = await r.text();
  if (text.trim().toLowerCase().startsWith('retry') && attempt < 5) {
    const wait = 3000 * (attempt + 1);
    console.log(`  ⏳ Auth retry ${attempt + 1} para ${restaurantId} — esperando ${wait/1000}s`);
    await sleep(wait);
    return getFudoToken(restaurantId, attempt + 1);
  }
  let data;
  try { data = JSON.parse(text); } catch { throw new Error('Fudo auth error: ' + text.slice(0, 100)); }
  if (!data.token) throw new Error('No se pudo autenticar con Fudo: ' + JSON.stringify(data));
  fudoTokenCache[restaurantId] = { token: `Bearer ${data.token}`, cachedAt: Date.now() };
  return fudoTokenCache[restaurantId].token;
}

async function fetchFudoPage(auth, url, attempt = 0) {
  console.log(`→ Fudo [${attempt}]: ${url.replace(FUDO_API, '')}`);
  const r    = await fetch(url, { headers: { Authorization: auth } });
  const text = await r.text();
  try {
    return JSON.parse(text);
  } catch {
    if (text.trim().toLowerCase().startsWith('retry') && attempt < 8) {
      const wait = 4000 * (attempt + 1);
      console.log(`  ⏳ Retry later — esperando ${wait/1000}s...`);
      await sleep(wait);
      return fetchFudoPage(auth, url, attempt + 1);
    }
    console.error(`  ❌ Respuesta inesperada: "${text.substring(0, 100)}"`);
    throw new Error(`Fudo API error: ${text}`);
  }
}

// ── Firebase Auth middleware ──────────────────────────────
async function requireAuth(req, res, next) {
  const header = req.headers['authorization'];
  if (!header?.startsWith('Bearer ')) return res.status(401).json({ error: 'No autorizado' });
  try {
    const decoded = await admin.auth().verifyIdToken(header.slice(7));
    req.uid   = decoded.uid;
    req.email = decoded.email;
    next();
  } catch {
    res.status(401).json({ error: 'Sesión expirada, vuelve a iniciar sesión' });
  }
}

async function requireBuyer(req, res, next) {
  const auth = req.headers.authorization;
  if (!auth?.startsWith('Bearer ')) return res.status(401).json({ error: 'No autenticado' });
  try {
    const decoded = await admin.auth().verifyIdToken(auth.slice(7));
    if (decoded.type !== 'buyer') return res.status(403).json({ error: 'Acceso denegado' });
    req.uid   = decoded.uid;
    req.email = decoded.email;
    next();
  } catch { res.status(401).json({ error: 'Token inválido' }); }
}

async function isAdmin(uid) {
  const doc = await db.collection('users').doc(uid).get();
  return doc.exists && doc.data().role === 'superadmin';
}

async function isEditor(uid) {
  const doc = await db.collection('users').doc(uid).get();
  const role = doc.exists && doc.data().role;
  return role === 'admin' || role === 'superadmin';
}

// ── API: restaurants for current user ────────────────────
app.get('/api/restaurants', requireAuth, async (req, res) => {
  try {
    let userDoc = await db.collection('users').doc(req.uid).get();

    // First-time setup: if Firestore has no users yet, make this user admin
    if (!userDoc.exists) {
      const snap = await db.collection('users').limit(1).get();
      if (snap.empty) {
        await db.collection('users').doc(req.uid).set({
          email: req.email, name: req.email, role: 'admin', restaurantIds: []
        });
        userDoc = await db.collection('users').doc(req.uid).get();
      } else {
        return res.status(403).json({ error: 'Usuario no autorizado. Contacta al administrador.' });
      }
    }

    const userData = userDoc.data();
    let restaurants;
    if (userData.role === 'admin' || userData.role === 'superadmin') {
      const snap = await db.collection('restaurants').get();
      restaurants = snap.docs.map(d => ({ id: d.id, name: d.data().name, sections: d.data().sections || [], noFudo: !!d.data().noFudo }));
    } else {
      const ids  = userData.restaurantIds || [];
      const docs = await Promise.all(ids.map(id => db.collection('restaurants').doc(id).get()));
      restaurants = docs.filter(d => d.exists).map(d => ({ id: d.id, name: d.data().name, sections: d.data().sections || [], noFudo: !!d.data().noFudo }));
    }

    res.json({
      restaurants,
      role:       userData.role,
      name:       userData.name,
      modules:    userData.modules    || ['ventas'],
      categories: userData.categories || []
    });
  } catch(e) {
    res.status(500).json({ error: e.message });
  }
});


// ── API: ventas del día (desde /sales) ─────────────────────
// GET /api/ventas/:restaurantId?date=YYYY-MM-DD
app.get('/api/ventas/:restaurantId', requireAuth, async (req, res) => {
  res.set('Cache-Control', 'no-store');
  const { restaurantId } = req.params;
  const today   = getTodayChile();
  const dateFrom = req.query.from || req.query.date || today;
  const dateTo   = req.query.to   || req.query.date || today;
  const from = dateFrom <= dateTo ? dateFrom : dateTo;
  const to   = dateFrom <= dateTo ? dateTo   : dateFrom;
  try {
    const userDoc = await db.collection('users').doc(req.uid).get();
    if (!userDoc.exists) return res.status(403).json({ error: 'Usuario no autorizado' });
    const userData = userDoc.data();
    if (userData.role !== 'admin' && userData.role !== 'superadmin' && !(userData.restaurantIds || []).includes(restaurantId)) {
      return res.status(403).json({ error: 'Sin acceso a este local' });
    }
    const restDoc = await db.collection('restaurants').doc(restaurantId).get();
    if (!restDoc.exists) return res.status(404).json({ error: 'Local no encontrado' });
    if (restDoc.data()?.noFudo) return res.json({ noFudo: true });

    const auth = await getFudoToken(restaurantId);

    // Compute UTC window for the Chile date range (DST-aware: CLT=UTC-4 winter, CLST=UTC-3 summer)
    function chileStartUTC(dateStr) {
      const t4 = new Date(dateStr + 'T04:00:00Z');
      return new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Santiago' }).format(t4) === dateStr
        ? t4 : new Date(dateStr + 'T03:00:00Z');
    }
    const startUTC = chileStartUTC(from);
    const endUTC   = new Date(chileStartUTC(to).getTime() + 24 * 60 * 60 * 1000 - 1000);
    const startStr = startUTC.toISOString().slice(0, 19);
    const endStr   = endUTC.toISOString().slice(0, 19);
    const dateFilter = `filter%5BcreatedAt%5D=${encodeURIComponent(`gte.${startStr},lte.${endStr}`)}`;

    // Fetch all sales for the day (paginated)
    let allSales = [], allIncluded = [], page = 1;
    while (true) {
      const salesData = await fetchFudoPage(auth,
        `${FUDO_API}/sales?${dateFilter}&page%5Bsize%5D=250&page%5Bnumber%5D=${page}&include=payments,tips`
      );
      const batch = salesData.data || [];
      allSales    = allSales.concat(batch);
      allIncluded = allIncluded.concat(salesData.included || []);
      if (batch.length < 250) break;
      page++;
    }

    // Server-side date filter: Fudo's lte may be ignored, so we filter manually
    // Convert each sale's createdAt to Chilean date and verify it's within [from, to]
    const toDateCL = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Santiago' });
    allSales = allSales.filter(sale => {
      const ca = sale.attributes?.createdAt;
      if (!ca) return true;
      const saleDate = toDateCL.format(new Date(ca));
      return saleDate >= from && saleDate <= to;
    });

    console.log(`Ventas ${restaurantId} ${from}→${to}: ${allSales.length} ventas`);

    if (!allSales.length) {
      return res.json({ from, to, noData: true, message: `Sin ventas para ${from === to ? from : from + ' — ' + to}` });
    }

    // Fetch payment methods (cached 1h)
    let paymentMethods = {};
    const pmCached = fudoPMCache[restaurantId];
    if (pmCached && (Date.now() - pmCached.cachedAt) < PM_TTL) {
      paymentMethods = pmCached.methods;
    } else {
      const pmData = await fetchFudoPage(auth, `${FUDO_API}/payment-methods`);
      (pmData.data || []).forEach(pm => { paymentMethods[pm.id] = pm.attributes.name; });
      fudoPMCache[restaurantId] = { methods: paymentMethods, cachedAt: Date.now() };
    }

    // Build lookup tables from included
    const paymentLookup = {};
    allIncluded.forEach(inc => {
      if (inc.type === 'Payment') {
        paymentLookup[inc.id] = {
          amount:   inc.attributes.amount || 0,
          canceled: inc.attributes.canceled,
          methodId: inc.relationships?.paymentMethod?.data?.id
        };
      }
    });

    // Aggregate: total ventas + breakdown by payment method (excludes propinas)
    let total = 0;
    const byPayMethod = {};
    allSales.forEach(sale => {
      total += sale.attributes.total || 0;
      (sale.relationships?.payments?.data || []).forEach(r => {
        const pay = paymentLookup[r.id];
        if (pay && !pay.canceled) {
          const m = paymentMethods[pay.methodId] || 'Otro';
          byPayMethod[m] = (byPayMethod[m] || 0) + pay.amount;
        }
      });
    });

    res.json({ from, to, fudoRange: { start: startStr, end: endStr }, total, byPayMethod, salesCount: allSales.length });
  } catch(e) {
    console.error('ventas error:', e);
    res.status(500).json({ error: e.message });
  }
});

// ── Admin: restaurants ────────────────────────────────────
app.get('/api/admin/restaurants', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo administradores' });
  const snap = await db.collection('restaurants').get();
  res.json({ restaurants: snap.docs.map(d => ({ id: d.id, name: d.data().name, fudoUser: d.data().fudoUser, sections: d.data().sections || [], noFudo: !!d.data().noFudo })) });
});

app.patch('/api/admin/restaurants/:id', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo administradores' });
  const { sections } = req.body;
  await db.collection('restaurants').doc(req.params.id).update({ sections: sections || [] });
  res.json({ ok: true });
});

app.post('/api/admin/restaurants', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo administradores' });
  const { name, fudoUser, fudoPassword, noFudo } = req.body;
  if (!name) return res.status(400).json({ error: 'Faltan campos' });
  if (!noFudo && (!fudoUser || !fudoPassword)) return res.status(400).json({ error: 'Faltan usuario y contraseña Fudo' });
  const data = { name, noFudo: !!noFudo };
  if (!noFudo) { data.fudoUser = fudoUser; data.fudoPassword = fudoPassword; }
  const ref = await db.collection('restaurants').add(data);
  res.json({ id: ref.id });
});

app.delete('/api/admin/restaurants/:id', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo administradores' });
  await db.collection('restaurants').doc(req.params.id).delete();
  delete fudoTokenCache[req.params.id];
  res.json({ ok: true });
});

// ── Admin: users ──────────────────────────────────────────
app.get('/api/admin/users', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo administradores' });
  const snap = await db.collection('users').get();
  res.json({ users: snap.docs.map(d => ({ uid: d.id, ...d.data() })) });
});

app.post('/api/admin/users', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo administradores' });
  const { email, password, name, role, restaurantIds, categories, modules } = req.body;
  if (!email || !password) return res.status(400).json({ error: 'Email y contraseña requeridos' });
  try {
    const record = await admin.auth().createUser({ email, password, displayName: name || email });
    await db.collection('users').doc(record.uid).set({
      email, name: name || email, role: role || 'user',
      restaurantIds: restaurantIds || [],
      categories:    categories    || [],
      modules:       modules       || ['ventas']
    });
    res.json({ uid: record.uid });
  } catch(e) {
    res.status(500).json({ error: e.message });
  }
});

app.put('/api/admin/users/:uid', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo administradores' });
  const update = {};
  const { role, restaurantIds, name, categories, modules } = req.body;
  if (role          !== undefined) update.role          = role;
  if (restaurantIds !== undefined) update.restaurantIds = restaurantIds;
  if (name          !== undefined) update.name          = name;
  if (categories    !== undefined) update.categories    = categories;
  if (modules       !== undefined) update.modules       = modules;
  await db.collection('users').doc(req.params.uid).update(update);
  res.json({ ok: true });
});

app.delete('/api/admin/users/:uid', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo administradores' });
  await admin.auth().deleteUser(req.params.uid);
  await db.collection('users').doc(req.params.uid).delete();
  res.json({ ok: true });
});

// ── Me ────────────────────────────────────────────────────
app.get('/api/me', requireAuth, async (req, res) => {
  const doc = await db.collection('users').doc(req.uid).get();
  if (!doc.exists) return res.status(403).json({ error: 'Usuario no encontrado' });
  res.json({ uid: req.uid, ...doc.data() });
});

// ── Inventario: Categorías ────────────────────────────────
// ── Inventario: Proveedores ───────────────────────────────
// ── Inventario: Categorías ────────────────────────────────
app.get('/api/inv/categories', requireAuth, async (req, res) => {
  const snap = await db.collection('inv_categories').orderBy('name').get();
  res.json({ categories: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
});

app.post('/api/inv/categories', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });
  const ref = await db.collection('inv_categories').add({ name });
  res.json({ id: ref.id });
});

app.put('/api/inv/categories/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });
  await db.collection('inv_categories').doc(req.params.id).update({ name });
  res.json({ ok: true });
});

app.delete('/api/inv/categories/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  await db.collection('inv_categories').doc(req.params.id).delete();
  res.json({ ok: true });
});

app.get('/api/inv/suppliers', requireAuth, async (req, res) => {
  const snap = await db.collection('suppliers').orderBy('name').get();
  res.json({ suppliers: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
});

app.post('/api/inv/suppliers', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, phone, email, notes } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });
  const ref = await db.collection('suppliers').add({ name, phone: phone||'', email: email||'', notes: notes||'' });
  res.json({ id: ref.id });
});

app.put('/api/inv/suppliers/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, phone, email, notes } = req.body;
  await db.collection('suppliers').doc(req.params.id).update({ name, phone: phone||'', email: email||'', notes: notes||'' });
  res.json({ ok: true });
});

app.delete('/api/inv/suppliers/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  await db.collection('suppliers').doc(req.params.id).delete();
  res.json({ ok: true });
});

// ── Inventario: Productos ─────────────────────────────────
app.get('/api/inv/products', requireAuth, async (req, res) => {
  const [prodSnap, supSnap, restSnap, priceSnap] = await Promise.all([
    db.collection('products').orderBy('name').get(),
    db.collection('suppliers').get(),
    db.collection('restaurants').get(),
    db.collection('product_price_history').get()
  ]);
  const suppliers = {};
  const restNames = {};
  supSnap.docs.forEach(d  => { suppliers[d.id] = d.data().name; });
  restSnap.docs.forEach(d => { restNames[d.id] = d.data().name; });

  // Build latestPrice map: productId → precio del mes más reciente
  const latestPriceMap = {};
  priceSnap.docs.forEach(d => {
    const { productId, mes, precio } = d.data();
    if (!productId) return;
    if (!latestPriceMap[productId] || mes > latestPriceMap[productId].mes) {
      latestPriceMap[productId] = { mes, precio };
    }
  });

  const products = prodSnap.docs.map(d => {
    const data = d.data();
    return {
      id: d.id, ...data,
      supplierNames:   (data.supplierIds  || []).map(id => suppliers[id] || id),
      restaurantNames: (data.restaurantIds|| []).map(id => restNames[id] || id),
      costPerUnit: latestPriceMap[d.id]?.precio ?? data.costPerUnit ?? 0,
      latestPriceMes: latestPriceMap[d.id]?.mes ?? null
    };
  });
  res.json({ products });
});

app.post('/api/inv/products', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, category, unit, tipoImpuesto, supplierIds, restaurantIds, restaurantSections, esGDD, costPerUnit } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });
  const ref = await db.collection('products').add({
    name, category: category||'', unit: unit||'unidad',
    tipoImpuesto: tipoImpuesto || 'alimento',
    supplierIds: supplierIds||[], restaurantIds: restaurantIds||[],
    restaurantSections: restaurantSections||{},
    esGDD: esGDD === true,
    costPerUnit: costPerUnit != null ? Number(costPerUnit) : 0
  });
  res.json({ id: ref.id });
});

app.put('/api/inv/products/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, category, unit, tipoImpuesto, supplierIds, restaurantIds, restaurantSections, esGDD, costPerUnit, capacidadCC } = req.body;
  await db.collection('products').doc(req.params.id).update({
    name, category: category||'', unit: unit||'unidad',
    tipoImpuesto: tipoImpuesto || 'alimento',
    supplierIds: supplierIds||[], restaurantIds: restaurantIds||[],
    restaurantSections: restaurantSections||{},
    esGDD: esGDD === true,
    costPerUnit: costPerUnit != null ? Number(costPerUnit) : 0,
    capacidadCC: capacidadCC != null ? Math.max(0, Number(capacidadCC) || 0) : 0
  });
  res.json({ ok: true });
});

app.patch('/api/inv/products/:id/cost', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { costPerUnit } = req.body;
  await db.collection('products').doc(req.params.id).update({ costPerUnit: Number(costPerUnit) || 0 });
  res.json({ ok: true });
});

// ── Historial de Precios por Producto ─────────────────────
app.get('/api/inv/products/:id/prices', requireAuth, async (req, res) => {
  const snap = await db.collection('product_price_history')
    .where('productId', '==', req.params.id)
    .get();
  const prices = snap.docs.map(d => ({ id: d.id, ...d.data() }))
    .sort((a, b) => b.mes.localeCompare(a.mes));
  res.json({ prices });
});

// Divisores de impuesto por tipo (Chile)
const TAX_DIVISORS = {
  alimento:        1.19,   // IVA 19%
  carne:           1.24,   // IVA 19% + imp. carne 5%
  cerveza:         1.395,  // IVA 19% + ILA 20.5%
  vino_licor:      1.505,  // IVA 19% + ILA 31.5%
  beb_azucarada:   1.37,   // IVA 19% + IABA 18%
  beb_sin_azucar:  1.29,   // IVA 19% + IABA 10%
  harina:          1.31,   // IVA 19% + imp. 12%
  sin_impuesto:    1.00
};
// Tasas adicionales (sin IVA) — incluidas en costo, IVA excluido
const ILA_RATES = {
  alimento:        0,
  carne:           0.05,   // 5%
  cerveza:         0.205,  // 20.5%
  vino_licor:      0.315,  // 31.5%
  beb_azucarada:   0.18,   // 18%
  beb_sin_azucar:  0.10,   // 10%
  harina:          0.12,   // 12%
  sin_impuesto:    0
};

// Guarda un precio en el historial del insumo (lo usan la pantalla de Ingredientes y el MCP del Gerente de Compras)
async function guardarPrecioInsumo(productId, body) {
  const { mes, precio, precioBruto, precioNeto, descuento, cantidadCompra, unidadCompra, tipoImpuesto, fleteNeto, capacidadCC, unidadesPorEnvase, extra } = body;
  if (!mes) { const e = new Error('Faltan campos'); e.status = 400; throw e; }

  // Si viene el flujo detallado, calcular costo unitario
  let costoUnitario;
  const envase = (unidadesPorEnvase != null && Number(unidadesPorEnvase) > 0) ? Number(unidadesPorEnvase) : 1;
  let entry = { productId, mes, unidadesPorEnvase: envase };

  if (precioNeto != null) {
    // Flujo nuevo: usuario ingresa precio neto → calculamos bruto
    const divisor          = TAX_DIVISORS[tipoImpuesto] || 1.19;
    const dto              = Math.max(0, Math.min(100, Number(descuento) || 0));
    const cantidad         = Math.max(0.0001, Number(cantidadCompra) || 1);
    const neto             = Number(precioNeto);
    const netoConDto       = neto * (1 - dto / 100);
    const brutoRef         = neto * divisor;
    const ccBotella        = Math.max(0, Number(capacidadCC) || 0);
    const flete            = Math.max(0, Number(fleteNeto) || 0);

    const ilaRate = ILA_RATES[tipoImpuesto] || 0;
    const ila     = netoConDto * ilaRate;
    if (ccBotella > 0) {
      // Fórmula tragos: (netoConDto + ILA) / cantidad + fleteNeto → dividir por cc
      const costoBotella = (netoConDto + ila) / cantidad + flete;
      costoUnitario      = costoBotella / ccBotella;
    } else {
      // Fórmula normal: (netoConDto + imp.adicional) / cantidad + flete por unidad
      costoUnitario = (netoConDto + ila) / cantidad + flete;
    }

    entry = { ...entry,
      precioNeto: Math.round(neto * 100) / 100,
      precioBruto: Math.round(brutoRef * 100) / 100,
      descuento: dto,
      cantidadCompra: cantidad, unidadCompra: unidadCompra || '',
      tipoImpuesto: tipoImpuesto || 'alimento',
      precioNetoConDto: Math.round(netoConDto * 100) / 100,
      fleteNeto: flete,
      ...(ccBotella > 0 ? { capacidadCC: ccBotella } : {}),
      precio: Math.round(costoUnitario * 100) / 100
    };
  } else if (precioBruto != null) {
    // Flujo legado: usuario ingresó bruto → calculamos neto
    const divisor          = TAX_DIVISORS[tipoImpuesto] || 1.19;
    const dto              = Math.max(0, Math.min(100, Number(descuento) || 0));
    const cantidad         = Math.max(0.0001, Number(cantidadCompra) || 1);
    const brutoConDto      = Number(precioBruto) * (1 - dto / 100);
    const neto             = brutoConDto / divisor;
    costoUnitario          = neto / cantidad;

    entry = { ...entry,
      precioBruto: Number(precioBruto), descuento: dto,
      cantidadCompra: cantidad, unidadCompra: unidadCompra || '',
      tipoImpuesto: tipoImpuesto || 'alimento',
      precioBrutoConDto: Math.round(brutoConDto * 100) / 100,
      precioNeto: Math.round(neto * 100) / 100,
      precio: Math.round(costoUnitario * 100) / 100
    };
  } else if (precio != null) {
    // Flujo simple (compatibilidad hacia atrás)
    costoUnitario = Number(precio);
    entry.precio = costoUnitario;
  } else {
    const e = new Error('Faltan campos'); e.status = 400; throw e;
  }

  if (extra && typeof extra === 'object') entry = { ...entry, ...extra };

  // Upsert: if same productId+mes exists, overwrite
  const existing = await db.collection('product_price_history')
    .where('productId', '==', productId)
    .where('mes', '==', mes)
    .get();
  let entryId;
  if (!existing.empty) {
    await existing.docs[0].ref.update({ ...entry, updatedAt: admin.firestore.FieldValue.serverTimestamp() });
    entryId = existing.docs[0].id;
  } else {
    const ref = await db.collection('product_price_history').add({ ...entry, createdAt: admin.firestore.FieldValue.serverTimestamp() });
    entryId = ref.id;
  }

  // Actualizar costPerUnit en el producto si el mes es igual o más reciente (solo si es un producto real)
  const prodSnap = await db.collection('products').doc(productId).get();
  if (prodSnap.exists) {
    const currentMonth = prodSnap.data().lastPriceMonth || '';
    if (entry.mes >= currentMonth) {
      await db.collection('products').doc(productId).update({
        costPerUnit:    entry.precio,
        lastPriceMonth: entry.mes
      });
    }
  }

  return { id: entryId, precio: entry.precio, mes: entry.mes };
}

app.post('/api/inv/products/:id/prices', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  try {
    const r = await guardarPrecioInsumo(req.params.id, { ...req.body, extra: { fuente: 'manual' } });
    res.json({ id: r.id, precio: r.precio });
  } catch (e) {
    res.status(e.status || 500).json({ error: e.message });
  }
});

app.delete('/api/inv/products/:id/prices/:entryId', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  await db.collection('product_price_history').doc(req.params.entryId).delete();
  res.json({ ok: true });
});

app.delete('/api/inv/products/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  await db.collection('products').doc(req.params.id).delete();
  res.json({ ok: true });
});

// ── Inventario: Stock ─────────────────────────────────────
app.get('/api/inv/stock/:restaurantId', requireAuth, async (req, res) => {
  const { restaurantId } = req.params;
  const userDoc = await db.collection('users').doc(req.uid).get();
  if (!userDoc.exists) return res.status(403).json({ error: 'Sin acceso' });
  const userData = userDoc.data();
  if (userData.role !== 'admin' && userData.role !== 'superadmin' && !(userData.restaurantIds||[]).includes(restaurantId)) {
    return res.status(403).json({ error: 'Sin acceso a este local' });
  }

  const [prodSnap, prepSnap, recipeSnap, stockSnap, supSnap] = await Promise.all([
    db.collection('products').orderBy('name').get(),
    db.collection('preparations').orderBy('name').get(),
    db.collection('recipes').orderBy('name').get(),
    db.collection('stock').doc(restaurantId).collection('products').get(),
    db.collection('suppliers').get()
  ]);

  const stockMap = {};
  stockSnap.docs.forEach(d => { stockMap[d.id] = d.data(); });
  const suppliersMap = {};
  supSnap.docs.forEach(d => { suppliersMap[d.id] = d.data().name; });

  const allowedCats   = userData.categories || [];
  const sectionFilter = req.query.section   || '';

  function passesFilters(data) {
    const inRest = (data.restaurantIds || []).includes(restaurantId);
    const inCat  = allowedCats.length === 0 || allowedCats.includes(data.category);
    if (!inRest || !inCat) return false;
    if (sectionFilter) {
      const assignedSections = (data.restaurantSections || {})[restaurantId] || [];
      if (!assignedSections.includes(sectionFilter)) return false;
    }
    return true;
  }

  const prodItems = prodSnap.docs
    .filter(d => passesFilters(d.data()))
    .map(d => ({
      id: d.id, type: 'ingredient',
      name: d.data().name,
      category: d.data().category || '',
      unit: d.data().unit || 'unidad',
      supplierIds:   d.data().supplierIds || [],
      supplierNames: (d.data().supplierIds || []).map(id => suppliersMap[id] || id),
      quantity:    stockMap[d.id]?.quantity    ?? null,
      minQuantity: stockMap[d.id]?.minQuantity ?? null,
      lastUpdated: stockMap[d.id]?.lastUpdated ?? null,
      updatedBy:   stockMap[d.id]?.updatedBy   ?? null,
    }));

  const prepItems = prepSnap.docs
    .filter(d => passesFilters(d.data()))
    .map(d => ({
      id: d.id, type: 'preparation',
      name: d.data().name,
      category: d.data().category || '',
      unit: d.data().unit || 'unidad',
      supplierIds: [], supplierNames: [],
      quantity:    stockMap[d.id]?.quantity    ?? null,
      minQuantity: stockMap[d.id]?.minQuantity ?? null,
      lastUpdated: stockMap[d.id]?.lastUpdated ?? null,
      updatedBy:   stockMap[d.id]?.updatedBy   ?? null,
    }));

  function passesFiltersRecipe(data) {
    const ids = data.inventoryRestaurantIds || [];
    if (!ids.includes(restaurantId)) return false;
    const inCat = allowedCats.length === 0 || allowedCats.includes(data.category || data.categoria || '');
    return inCat;
  }

  const recipeItems = recipeSnap.docs
    .filter(d => passesFiltersRecipe(d.data()))
    .map(d => ({
      id: d.id, type: 'recipe',
      name: d.data().name,
      category: d.data().category || d.data().categoria || '',
      unit: d.data().unit || 'porcion',
      supplierIds: [], supplierNames: [],
      quantity:    stockMap[d.id]?.quantity    ?? null,
      minQuantity: stockMap[d.id]?.minQuantity ?? null,
      lastUpdated: stockMap[d.id]?.lastUpdated ?? null,
      updatedBy:   stockMap[d.id]?.updatedBy   ?? null,
    }));

  const items = [...prodItems, ...prepItems, ...recipeItems].sort((a, b) => a.name.localeCompare(b.name, 'es'));

  res.json({ items });
});

app.put('/api/inv/stock/:restaurantId/:productId', requireAuth, async (req, res) => {
  const { restaurantId, productId } = req.params;
  const userDoc = await db.collection('users').doc(req.uid).get();
  if (!userDoc.exists) return res.status(403).json({ error: 'Sin acceso' });
  const userData = userDoc.data();
  if (userData.role !== 'admin' && userData.role !== 'superadmin' && !(userData.restaurantIds||[]).includes(restaurantId)) {
    return res.status(403).json({ error: 'Sin acceso a este local' });
  }

  const { quantity, minQuantity } = req.body;
  await db.collection('stock').doc(restaurantId).collection('products').doc(productId).set({
    quantity:    quantity    !== undefined ? Number(quantity)    : null,
    minQuantity: minQuantity !== undefined ? Number(minQuantity) : null,
    lastUpdated: new Date().toISOString(),
    updatedBy:   req.email
  }, { merge: true });

  res.json({ ok: true });
});

// Guardar inventario histórico + actualizar stock actual
app.post('/api/inv/inventories/:restaurantId', requireAuth, async (req, res) => {
  const { restaurantId } = req.params;
  const userDoc = await db.collection('users').doc(req.uid).get();
  if (!userDoc.exists) return res.status(403).json({ error: 'Sin acceso' });
  const userData = userDoc.data();
  if (userData.role !== 'admin' && userData.role !== 'superadmin' && !(userData.restaurantIds||[]).includes(restaurantId)) {
    return res.status(403).json({ error: 'Sin acceso a este local' });
  }

  const { date, items, section } = req.body;
  if (!date || !Array.isArray(items) || items.length === 0) {
    return res.status(400).json({ error: 'Fecha e items requeridos' });
  }

  // 1. Save historical record
  const allSupplierIds = [...new Set(items.flatMap(item => item.supplierIds || []))];
  const record = {
    restaurantId,
    date,
    section:        section || '',
    createdAt:      new Date().toISOString(),
    createdBy:      req.email,
    createdByName:  userData.name || req.email,
    itemCount:      items.length,
    supplierIds:    allSupplierIds,
    items
  };
  const ref = await db.collection('inventoryRecords').add(record);

  // 2. Update current stock
  const batch = db.batch();
  for (const { productId, quantity } of items) {
    if (!productId || quantity === undefined) continue;
    const stockRef = db.collection('stock').doc(restaurantId).collection('products').doc(productId);
    batch.set(stockRef, {
      quantity:    Number(quantity),
      lastUpdated: new Date().toISOString(),
      updatedBy:   req.email
    }, { merge: true });
  }
  await batch.commit();

  res.json({ ok: true, id: ref.id });
});

// Listar inventarios históricos de un local
app.get('/api/inv/inventories/:restaurantId', requireAuth, async (req, res) => {
  const { restaurantId } = req.params;
  const userDoc = await db.collection('users').doc(req.uid).get();
  if (!userDoc.exists) return res.status(403).json({ error: 'Sin acceso' });
  const userData = userDoc.data();
  if (userData.role !== 'admin' && userData.role !== 'superadmin' && !(userData.restaurantIds||[]).includes(restaurantId)) {
    return res.status(403).json({ error: 'Sin acceso a este local' });
  }

  const snap = await db.collection('inventoryRecords')
    .where('restaurantId', '==', restaurantId)
    .orderBy('date', 'desc')
    .limit(60)
    .get();

  const records = snap.docs.map(d => ({
    id: d.id,
    date:          d.data().date,
    section:       d.data().section || '',
    createdByName: d.data().createdByName,
    createdBy:     d.data().createdBy,
    itemCount:     d.data().itemCount,
    createdAt:     d.data().createdAt,
    supplierIds:   d.data().supplierIds || []
  }));

  res.json({ records });
});

// Obtener detalle de un inventario
app.get('/api/inv/inventories/:restaurantId/:recordId', requireAuth, async (req, res) => {
  const { restaurantId, recordId } = req.params;
  const userDoc = await db.collection('users').doc(req.uid).get();
  if (!userDoc.exists) return res.status(403).json({ error: 'Sin acceso' });
  const userData = userDoc.data();
  if (userData.role !== 'admin' && userData.role !== 'superadmin' && !(userData.restaurantIds||[]).includes(restaurantId)) {
    return res.status(403).json({ error: 'Sin acceso a este local' });
  }

  const [doc, supSnap] = await Promise.all([
    db.collection('inventoryRecords').doc(recordId).get(),
    db.collection('suppliers').get()
  ]);
  if (!doc.exists) return res.status(404).json({ error: 'Registro no encontrado' });

  const suppliersMap = {};
  supSnap.docs.forEach(d => { suppliersMap[d.id] = d.data().name; });

  const data = doc.data();
  const itemsWithoutSupplier = (data.items || []).filter(i => !i.supplierIds);
  let productMap = {};
  if (itemsWithoutSupplier.length) {
    const prodDocs = await Promise.all(
      [...new Set(itemsWithoutSupplier.map(i => i.productId))].map(id => db.collection('products').doc(id).get())
    );
    prodDocs.forEach(d => { if (d.exists) productMap[d.id] = d.data(); });
  }

  const enrichedItems = (data.items || []).map(item => {
    const supIds = item.supplierIds?.length ? item.supplierIds : (productMap[item.productId]?.supplierIds || []);
    return { ...item, supplierIds: supIds, supplierNames: supIds.map(id => suppliersMap[id] || id) };
  });

  res.json({ id: doc.id, ...data, items: enrichedItems });
});

app.delete('/api/inv/inventories/:restaurantId/:recordId', requireAuth, async (req, res) => {
  try {
    if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo superadmin' });
    const { recordId } = req.params;
    await db.collection('inventoryRecords').doc(recordId).delete();
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Añadir cantidad al stock existente
app.post('/api/inv/stock/:restaurantId/:productId/add', requireAuth, async (req, res) => {
  const { restaurantId, productId } = req.params;
  const userDoc = await db.collection('users').doc(req.uid).get();
  if (!userDoc.exists) return res.status(403).json({ error: 'Sin acceso' });
  const userData = userDoc.data();
  if (userData.role !== 'admin' && userData.role !== 'superadmin' && !(userData.restaurantIds||[]).includes(restaurantId)) {
    return res.status(403).json({ error: 'Sin acceso a este local' });
  }

  const { amount } = req.body;
  if (amount === undefined || isNaN(Number(amount))) return res.status(400).json({ error: 'Cantidad inválida' });

  const ref = db.collection('stock').doc(restaurantId).collection('products').doc(productId);
  const doc = await ref.get();
  const current = doc.exists ? (doc.data().quantity || 0) : 0;
  const newQty  = Math.max(0, current + Number(amount));

  await ref.set({
    quantity:    newQty,
    lastUpdated: new Date().toISOString(),
    updatedBy:   req.email
  }, { merge: true });

  res.json({ ok: true, quantity: newQty });
});

// ── Clientes ─────────────────────────────────────────────
app.get('/api/inv/clients', requireAuth, async (req, res) => {
  const snap = await db.collection('clients').orderBy('name').get();
  // Never expose portalPassword hash to the frontend
  res.json({ clients: snap.docs.map(d => {
    const { portalPasswordHash, ...data } = d.data();
    return { id: d.id, ...data };
  })});
});

app.post('/api/inv/clients', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, rut, fantasyName, phone, address, hasPortalAccess, portalEmail, portalPassword } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });

  let portalUid = null;
  if (hasPortalAccess && portalEmail) {
    if (!portalPassword) return res.status(400).json({ error: 'Contraseña requerida para el portal' });
    try {
      const authUser = await admin.auth().createUser({
        email: portalEmail, password: portalPassword, displayName: name
      });
      await admin.auth().setCustomUserClaims(authUser.uid, { type: 'buyer' });
      portalUid = authUser.uid;
    } catch(e) {
      return res.status(400).json({ error: `Error al crear acceso: ${e.message}` });
    }
  }

  const ref = await db.collection('clients').add({
    name, rut: rut||'', fantasyName: fantasyName||'', phone: phone||'', address: address||'',
    hasPortalAccess: hasPortalAccess || false,
    portalEmail:     hasPortalAccess ? (portalEmail||'') : '',
    portalUid:       portalUid
  });
  res.json({ id: ref.id });
});

app.put('/api/inv/clients/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, rut, fantasyName, phone, address, hasPortalAccess, portalEmail, portalPassword } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });

  const ref      = db.collection('clients').doc(req.params.id);
  const snap     = await ref.get();
  if (!snap.exists) return res.status(404).json({ error: 'No encontrado' });
  const existing = snap.data();

  let portalUid = existing.portalUid || null;

  // Enabling portal for the first time
  if (hasPortalAccess && !existing.hasPortalAccess) {
    if (!portalEmail) return res.status(400).json({ error: 'Email requerido para el portal' });
    if (!portalPassword) return res.status(400).json({ error: 'Contraseña requerida para el portal' });
    try {
      const authUser = await admin.auth().createUser({
        email: portalEmail, password: portalPassword, displayName: name
      });
      await admin.auth().setCustomUserClaims(authUser.uid, { type: 'buyer' });
      portalUid = authUser.uid;
    } catch(e) {
      return res.status(400).json({ error: `Error al crear acceso: ${e.message}` });
    }
  }

  // Disabling portal
  if (!hasPortalAccess && existing.hasPortalAccess && existing.portalUid) {
    try { await admin.auth().deleteUser(existing.portalUid); } catch {}
    portalUid = null;
  }

  // Updating password (portal already active)
  if (hasPortalAccess && existing.hasPortalAccess && portalPassword && existing.portalUid) {
    try { await admin.auth().updateUser(existing.portalUid, { password: portalPassword }); } catch {}
  }

  // Updating email (portal already active)
  if (hasPortalAccess && existing.hasPortalAccess && portalEmail && portalEmail !== existing.portalEmail && existing.portalUid) {
    try { await admin.auth().updateUser(existing.portalUid, { email: portalEmail }); } catch {}
  }

  await ref.update({
    name, rut: rut||'', fantasyName: fantasyName||'', phone: phone||'', address: address||'',
    hasPortalAccess: hasPortalAccess || false,
    portalEmail:     hasPortalAccess ? (portalEmail||'') : '',
    portalUid
  });
  res.json({ ok: true });
});

app.delete('/api/inv/clients/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const snap = await db.collection('clients').doc(req.params.id).get();
  if (snap.exists && snap.data().portalUid) {
    try { await admin.auth().deleteUser(snap.data().portalUid); } catch {}
  }
  await db.collection('clients').doc(req.params.id).delete();
  res.json({ ok: true });
});

// ── Catálogo de productos ─────────────────────────────────
app.get('/api/inv/catalog', requireAuth, async (req, res) => {
  const snap = await db.collection('catalog').orderBy('name').get();
  res.json({ catalog: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
});

app.post('/api/inv/catalog', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, category, unit, currentPrice } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });
  const month = new Date().toISOString().slice(0, 7); // YYYY-MM
  const ref = await db.collection('catalog').add({
    name,
    category:          category || '',
    unit:              unit || 'unidad',
    currentPrice:      currentPrice ?? null,
    currentPriceSince: currentPrice != null ? month : null,
    priceHistory:      []
  });
  res.json({ id: ref.id });
});

app.put('/api/inv/catalog/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, category, unit, currentPrice } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });

  const ref      = db.collection('catalog').doc(req.params.id);
  const snap     = await ref.get();
  if (!snap.exists) return res.status(404).json({ error: 'No encontrado' });
  const existing = snap.data();

  const month        = new Date().toISOString().slice(0, 7);
  let priceHistory   = existing.priceHistory || [];
  const priceChanged = currentPrice != null && existing.currentPrice != null
                       && currentPrice !== existing.currentPrice;

  if (priceChanged) {
    // Log old price to history (avoid duplicating same month)
    const alreadyLogged = priceHistory.some(h => h.month === existing.currentPriceSince);
    if (!alreadyLogged && existing.currentPriceSince) {
      priceHistory = [...priceHistory, {
        price:  existing.currentPrice,
        month:  existing.currentPriceSince,
        setAt:  new Date().toISOString()
      }];
    }
  }

  await ref.update({
    name,
    category:          category || '',
    unit:              unit || 'unidad',
    currentPrice:      currentPrice ?? null,
    currentPriceSince: priceChanged ? month : (existing.currentPriceSince || (currentPrice != null ? month : null)),
    priceHistory
  });
  res.json({ ok: true });
});

app.delete('/api/inv/catalog/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  await db.collection('catalog').doc(req.params.id).delete();
  res.json({ ok: true });
});

app.post('/api/inv/price-history', requireAuth, async (req, res) => {
  console.log('[price-history] POST received from', req.email);
  try {
    if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
    const { items } = req.body;
    if (!Array.isArray(items) || !items.length) return res.status(400).json({ error: 'Sin items' });

    const now  = new Date();
    const date = now.toISOString().substring(0, 10); // "2026-03-18"
    const mes  = now.toISOString().substring(0, 7);  // "2026-03"

    await db.collection('price_history').add({
      savedAt:  admin.firestore.FieldValue.serverTimestamp(),
      savedBy:  req.email,
      date,
      mes,
      items: items
        .filter(p => p.currentPrice != null)
        .map(p => ({
          productId: p.id,
          name:      p.name,
          category:  p.category || '',
          unit:      p.unit || '',
          price:     p.currentPrice,
        })),
    });

    console.log('[price-history] Snapshot guardado:', date, '—', items.length, 'productos');
    res.json({ ok: true, saved: items.length, date });
  } catch(e) {
    console.error('[price-history] Error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ── Reuniones ───────────────────────────────────────────────
// Sections
app.get('/api/reuniones/sections', requireAuth, async (req, res) => {
  const userDoc = await db.collection('users').doc(req.uid).get();
  const role = userDoc.data()?.role;
  let snap;
  if (role === 'superadmin') {
    snap = await db.collection('reuniones_sections').get();
  } else {
    snap = await db.collection('reuniones_sections')
      .where('allowedUids', 'array-contains', req.uid).get();
  }
  const sections = snap.docs.map(d => ({ id: d.id, ...d.data() }))
    .sort((a, b) => a.name.localeCompare(b.name));
  res.json({ sections });
});

app.post('/api/reuniones/sections', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo superadmin' });
  const { name, color, allowedUids } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });
  const ref = await db.collection('reuniones_sections').add({
    name,
    color: color || '#ff5023',
    allowedUids: allowedUids || [],
    createdAt: admin.firestore.FieldValue.serverTimestamp(),
    createdBy: req.uid,
  });
  res.json({ id: ref.id });
});

app.put('/api/reuniones/sections/:id', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo superadmin' });
  const { name, color, allowedUids } = req.body;
  const update = {};
  if (name !== undefined) update.name = name;
  if (color !== undefined) update.color = color;
  if (allowedUids !== undefined) update.allowedUids = allowedUids;
  await db.collection('reuniones_sections').doc(req.params.id).update(update);
  res.json({ ok: true });
});

app.delete('/api/reuniones/sections/:id', requireAuth, async (req, res) => {
  if (!await isAdmin(req.uid)) return res.status(403).json({ error: 'Solo superadmin' });
  // Delete all pages in section
  const pages = await db.collection('reuniones_pages').where('sectionId', '==', req.params.id).get();
  const batch = db.batch();
  pages.docs.forEach(d => batch.delete(d.ref));
  batch.delete(db.collection('reuniones_sections').doc(req.params.id));
  await batch.commit();
  res.json({ ok: true });
});

// Pages
app.get('/api/reuniones/sections/:sectionId/pages', requireAuth, async (req, res) => {
  const snap = await db.collection('reuniones_pages')
    .where('sectionId', '==', req.params.sectionId)
    .get();
  const pages = snap.docs.map(d => ({ id: d.id, ...d.data() }))
    .sort((a, b) => {
      const ta = a.createdAt?._seconds ?? 0;
      const tb = b.createdAt?._seconds ?? 0;
      return ta - tb;
    });
  res.json({ pages });
});

app.post('/api/reuniones/sections/:sectionId/pages', requireAuth, async (req, res) => {
  const { name } = req.body;
  const ref = await db.collection('reuniones_pages').add({
    sectionId: req.params.sectionId,
    name: name || 'Nueva página',
    content: '',
    createdAt: admin.firestore.FieldValue.serverTimestamp(),
    updatedAt: admin.firestore.FieldValue.serverTimestamp(),
  });
  res.json({ id: ref.id });
});

app.put('/api/reuniones/pages/:id', requireAuth, async (req, res) => {
  const { name, content } = req.body;
  const update = { updatedAt: admin.firestore.FieldValue.serverTimestamp() };
  if (name !== undefined) update.name = name;
  if (content !== undefined) update.content = content;
  await db.collection('reuniones_pages').doc(req.params.id).update(update);
  res.json({ ok: true });
});

app.delete('/api/reuniones/pages/:id', requireAuth, async (req, res) => {
  await db.collection('reuniones_pages').doc(req.params.id).delete();
  res.json({ ok: true });
});

// ── Cierres de caja ───────────────────────────────────────
const cierresCache = {}; // { [restaurantId]: { data, cachedAt } }
const CIERRES_TTL  = 10 * 60 * 1000; // 10 min

async function getCierresForRest(restaurantId) {
  const cached = cierresCache[restaurantId];
  if (cached && (Date.now() - cached.cachedAt) < CIERRES_TTL) return cached.data;

  const snap = await db.collection('ingresos')
    .where('restaurantId', '==', restaurantId)
    .get();
  const data = snap.docs
    .map(d => ({ id: d.id, ...d.data() }))
    .sort((a, b) => (b.fecha || '').localeCompare(a.fecha || ''));
  cierresCache[restaurantId] = { data, cachedAt: Date.now() };
  return data;
}

app.get('/api/cierres/:restaurantId', requireAuth, async (req, res) => {
  const { restaurantId } = req.params;
  const userDoc = await db.collection('users').doc(req.uid).get();
  if (!userDoc.exists) return res.status(403).json({ error: 'Sin acceso' });
  const userData = userDoc.data();
  if (userData.role !== 'admin' && userData.role !== 'superadmin' && !(userData.restaurantIds||[]).includes(restaurantId)) {
    return res.status(403).json({ error: 'Sin acceso a este local' });
  }
  let cierres = await getCierresForRest(restaurantId);
  if (!req.query.all) cierres = cierres.slice(0, 90);
  res.json({ cierres });
});

app.post('/api/cierres', requireAuth, async (req, res) => {
  const userDoc = await db.collection('users').doc(req.uid).get();
  if (!userDoc.exists) return res.status(403).json({ error: 'Sin acceso' });
  const userData = userDoc.data();
  const { restaurantId, fecha, local, totalPrograma, propinasPrograma, transbank, transbankPropinas,
    efectivo, propinaAMano, gastos, garzones, propnasPagadas, comentarios,
    envioDelivery, propinasDelivery, montoDelivery, cantidadDelivery,
    cantidadRetiro, montoRetiro, bookingTotal } = req.body;
  if (!restaurantId || !fecha) return res.status(400).json({ error: 'Local y fecha requeridos' });
  if (userData.role !== 'admin' && userData.role !== 'superadmin' && !(userData.restaurantIds||[]).includes(restaurantId)) {
    return res.status(403).json({ error: 'Sin acceso a este local' });
  }
  const n0 = v => v != null && v !== '' ? Number(v) : 0;
  const ref = await db.collection('ingresos').add({
    restaurantId, fecha, local: local||'',
    totalPrograma:    totalPrograma    != null && totalPrograma    !== '' ? Number(totalPrograma)    : null,
    propinasPrograma: n0(propinasPrograma),
    transbank:        n0(transbank),
    transbankPropinas:n0(transbankPropinas),
    efectivo:         n0(efectivo),
    propinaAMano:     n0(propinaAMano),
    gastos:           n0(gastos),
    garzones:         n0(garzones),
    propnasPagadas:   n0(propnasPagadas),
    comentarios:      comentarios      || null,
    envioDelivery:    n0(envioDelivery),
    propinasDelivery: n0(propinasDelivery),
    montoDelivery:    n0(montoDelivery),
    cantidadDelivery: n0(cantidadDelivery),
    cantidadRetiro:   n0(cantidadRetiro),
    montoRetiro:      n0(montoRetiro),
    bookingTotal:     n0(bookingTotal),
    createdAt:   new Date().toISOString(),
    createdBy:   req.email,
    createdByName: userData.name || req.email,
  });
  delete cierresCache[restaurantId]; // invalidar caché
  res.json({ id: ref.id });
});

app.put('/api/cierres/:id', requireAuth, async (req, res) => {
  const userDoc = await db.collection('users').doc(req.uid).get();
  if (!userDoc.exists) return res.status(403).json({ error: 'Sin acceso' });
  const { restaurantId, fecha, local, totalPrograma, propinasPrograma, transbank, transbankPropinas,
    efectivo, propinaAMano, gastos, garzones, propnasPagadas, comentarios,
    envioDelivery, propinasDelivery, montoDelivery, cantidadDelivery,
    cantidadRetiro, montoRetiro, bookingTotal } = req.body;
  const n  = v => v != null && v !== '' ? Number(v) : null; // solo para totalPrograma
  const n0 = v => v != null && v !== '' ? Number(v) : 0;
  await db.collection('ingresos').doc(req.params.id).update({
    fecha, local: local||'', restaurantId,
    totalPrograma: n(totalPrograma),
    propinasPrograma: n0(propinasPrograma), transbankPropinas: n0(transbankPropinas),
    transbank: n0(transbank), efectivo: n0(efectivo), propinaAMano: n0(propinaAMano),
    gastos: n0(gastos), garzones: n0(garzones), propnasPagadas: n0(propnasPagadas),
    comentarios: comentarios||null,
    envioDelivery: n0(envioDelivery), propinasDelivery: n0(propinasDelivery),
    montoDelivery: n0(montoDelivery), cantidadDelivery: n0(cantidadDelivery),
    cantidadRetiro: n0(cantidadRetiro), montoRetiro: n0(montoRetiro),
    bookingTotal: n0(bookingTotal),
  });
  if (restaurantId) delete cierresCache[restaurantId];
  res.json({ ok: true });
});

app.delete('/api/cierres/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const doc = await db.collection('ingresos').doc(req.params.id).get();
  const restId = doc.exists ? doc.data().restaurantId : null;
  await db.collection('ingresos').doc(req.params.id).delete();
  if (restId) delete cierresCache[restId]; // invalidar caché
  res.json({ ok: true });
});

// ── Sincronizar cierres desde Google Sheets ───────────────
app.post('/api/cierres/sync-sheets', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  try {
    const rows = await getSheetsRows('Respuestas Actualizada!A:Q');
    if (rows.length < 2) return res.json({ ok: true, inserted: 0, updated: 0, skipped: 0 });

    const headers = rows[0].map(h => (h || '').trim());
    const colIdx  = name => headers.indexOf(name);

    const iFecha    = colIdx('Fecha');
    const iLocal    = colIdx('Local');
    const iTotalProg= colIdx('Total Programa');
    const iPropProg = colIdx('Propina Programa');
    const iTotalPOS = colIdx('Total POS');
    const iPropPOS  = colIdx('Propina POS');
    const iEfectivo = colIdx('Total Efectivo');
    const iPropEf   = colIdx('Propina Efectivo');
    const iGasto    = colIdx('Gasto');
    const iCantDel  = colIdx('Cantidad Delivery');
    const iVtaDel   = colIdx('Venta Delivery');
    const iEnvioDel = colIdx('Envio Delivery');
    const iPropDel  = colIdx('Propina Delivery');
    const iVtaRet   = colIdx('Venta Retiro');
    const iCantRet  = colIdx('Cantidad Retiro');
    const iComment  = colIdx('Comentarios');
    const iCabana   = colIdx('Total Cabaña');

    const restSnap = await db.collection('restaurants').get();
    const nameToId = {};
    restSnap.docs.forEach(d => {
      // Incluye nombres anteriores (aliases) para que las planillas antiguas sigan calzando
      (d.data().aliases || []).forEach(al => { nameToId[String(al).toLowerCase().trim()] = { id: d.id, name: d.data().name }; });
      nameToId[(d.data().name||'').toLowerCase().trim()] = { id: d.id, name: d.data().name };
    });

    const n0 = v => {
      if (v === undefined || v === '' || v === null) return 0;
      let s = String(v).trim().replace(/[$\s]/g, '');
      // Formato chileno: 1.234.567 o 1.234.567,89
      if (s.includes(',')) {
        // Coma como decimal: quitar puntos de miles y convertir coma a punto
        s = s.replace(/\./g, '').replace(',', '.');
      } else if (/\.\d{3}(\.|$)/.test(s) || /^\d{1,3}(\.\d{3})+$/.test(s)) {
        // Punto como separador de miles (ej: 924.000 o 1.234.567)
        s = s.replace(/\./g, '');
      }
      return Number(s.replace(/[^0-9.-]/g, '')) || 0;
    };
    const parseDate = v => {
      if (!v) return null;
      // Google Sheets serial number
      if (/^\d+(\.\d+)?$/.test(String(v))) {
        const d = new Date(Math.round((Number(v) - 25569) * 86400 * 1000));
        return d.toISOString().slice(0, 10);
      }
      // DD/MM/YYYY or YYYY-MM-DD
      const parts = String(v).split(/[\/\-]/);
      if (parts.length === 3) {
        if (parts[0].length === 4) return `${parts[0]}-${parts[1].padStart(2,'0')}-${parts[2].padStart(2,'0')}`;
        return `${parts[2]}-${parts[1].padStart(2,'0')}-${parts[0].padStart(2,'0')}`;
      }
      return null;
    };

    let inserted = 0, updated = 0, skipped = 0;
    const dataRows = rows.slice(1);
    const BATCH = 50;

    for (let i = 0; i < dataRows.length; i += BATCH) {
      const chunk = dataRows.slice(i, i + BATCH);
      await Promise.all(chunk.map(async row => {
        const fecha     = parseDate(row[iFecha]);
        const localName = (row[iLocal] || '').trim();
        if (!fecha || !localName) { skipped++; return; }
        const restMatch = nameToId[localName.toLowerCase()];
        if (!restMatch) { skipped++; return; }
        const { id: restaurantId, name: local } = restMatch;
        const data = {
          restaurantId, fecha, local,
          totalPrograma:     n0(row[iTotalProg]),
          propinasPrograma:  n0(row[iPropProg]),
          transbank:         n0(row[iTotalPOS]),
          transbankPropinas: n0(row[iPropPOS]),
          efectivo:          n0(row[iEfectivo]),
          propinaAMano:      n0(row[iPropEf]),
          gastos:            n0(row[iGasto]),
          cantidadDelivery:  n0(row[iCantDel]),
          montoDelivery:     n0(row[iVtaDel]),
          envioDelivery:     n0(row[iEnvioDel]),
          propinasDelivery:  n0(row[iPropDel]),
          montoRetiro:       n0(row[iVtaRet]),
          cantidadRetiro:    n0(row[iCantRet]),
          comentarios:       row[iComment] || null,
          bookingTotal:      n0(row[iCabana]),
          syncedAt:          new Date().toISOString(),
        };
        const existing = await db.collection('ingresos')
          .where('restaurantId', '==', restaurantId).where('fecha', '==', fecha).limit(1).get();
        if (!existing.empty) { await existing.docs[0].ref.update(data); updated++; }
        else { await db.collection('ingresos').add({ ...data, createdAt: new Date().toISOString() }); inserted++; }
        delete cierresCache[restaurantId];
      }));
    }
    res.json({ ok: true, inserted, updated, skipped });
  } catch(e) {
    console.error('sync-sheets error:', e);
    res.status(500).json({ error: e.message });
  }
});

// ── Importar cierres desde Excel ──────────────────────────
app.post('/api/cierres/import-excel', requireAuth, upload.single('file'), async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  if (!req.file) return res.status(400).json({ error: 'No se recibió archivo' });

  try {
    // Cargar restaurantes para mapear nombre → id
    const restSnap = await db.collection('restaurants').get();
    const nameToId = {};
    restSnap.docs.forEach(d => {
      const name = (d.data().name || '').trim();
      (d.data().aliases || []).forEach(al => { nameToId[String(al).toLowerCase().trim()] = { id: d.id, name }; });
      nameToId[name.toLowerCase()] = { id: d.id, name };
    });

    const wb = XLSX.readFile(req.file.path);
    const ws = wb.Sheets['Respuestas Actualizada'];
    if (!ws) return res.status(400).json({ error: 'No se encontró hoja "Respuestas Actualizada"' });

    const rows = XLSX.utils.sheet_to_json(ws, { defval: null });

    const n0 = v => (v != null && v !== '') ? Number(v) : 0;
    const excelDate = v => {
      if (!v) return null;
      if (typeof v === 'string' && v.match(/^\d{4}-\d{2}-\d{2}/)) return v.slice(0, 10);
      if (typeof v === 'number') {
        const d = new Date(Math.round((v - 25569) * 86400 * 1000));
        return d.toISOString().slice(0, 10);
      }
      return null;
    };

    let inserted = 0, updated = 0, skipped = 0;
    const batchSize = 400;
    let batchOps = [];

    const flush = async () => {
      await Promise.all(batchOps.map(op => op()));
      batchOps = [];
    };

    for (const row of rows) {
      const fecha = excelDate(row['Fecha']);
      const localName = (row['Local'] || '').trim();
      if (!fecha || !localName) { skipped++; continue; }

      const restMatch = nameToId[localName.toLowerCase()];
      if (!restMatch) { skipped++; continue; }

      const { id: restaurantId, name: local } = restMatch;

      const data = {
        restaurantId, fecha, local,
        totalPrograma:    n0(row['Total Programa']),
        propinasPrograma: n0(row['Propina Programa']),
        transbank:        n0(row['Total POS']),
        transbankPropinas:n0(row['Propina POS']),
        efectivo:         n0(row['Total Efectivo']),
        propinaAMano:     n0(row['Propina Efectivo']),
        gastos:           n0(row['Gasto']),
        cantidadDelivery: n0(row['Cantidad Delivery']),
        montoDelivery:    n0(row['Venta Delivery']),
        envioDelivery:    n0(row['Envio Delivery']),
        propinasDelivery: n0(row['Propina Delivery']),
        montoRetiro:      n0(row['Venta Retiro']),
        cantidadRetiro:   n0(row['Cantidad Retiro']),
        comentarios:      row['Comentarios'] || null,
        bookingTotal:     n0(row['Total Cabaña']),
        importedAt:       new Date().toISOString(),
      };

      // Buscar si ya existe un cierre para esta fecha+restaurante
      batchOps.push(async () => {
        const existing = await db.collection('ingresos')
          .where('restaurantId', '==', restaurantId)
          .where('fecha', '==', fecha)
          .limit(1).get();
        if (!existing.empty) {
          await existing.docs[0].ref.update(data);
          updated++;
        } else {
          await db.collection('ingresos').add({ ...data, createdAt: new Date().toISOString() });
          inserted++;
        }
        delete cierresCache[restaurantId];
      });

      if (batchOps.length >= batchSize) await flush();
    }
    await flush();
    fs.unlinkSync(req.file.path);
    res.json({ ok: true, inserted, updated, skipped });
  } catch (e) {
    console.error('import-excel error:', e);
    res.status(500).json({ error: e.message });
  }
});

// ── Pedidos de compra ────────────────────────────────────
app.post('/api/orden-compra/parse', requireAuth, async (req, res) => {
  if (!ANTHROPIC_API_KEY) return res.status(500).json({ error: 'ANTHROPIC_API_KEY no configurada' });
  const { text, restaurantId } = req.body;
  if (!text || !restaurantId) return res.status(400).json({ error: 'Faltan parámetros' });

  try {
    const [prodSnap, prepSnap, stockSnap] = await Promise.all([
      db.collection('products').get(),
      db.collection('preparations').get(),
      db.collection('stock').doc(restaurantId).collection('products').get()
    ]);
    const stockMap = {};
    stockSnap.docs.forEach(d => { stockMap[d.id] = d.data(); });

    const inventario = [
      ...prodSnap.docs.map(d => ({ id: d.id, name: d.data().name, unit: d.data().unit || '', quantity: stockMap[d.id]?.quantity ?? null })),
      ...prepSnap.docs.map(d => ({ id: d.id, name: d.data().name, unit: d.data().unit || '', quantity: stockMap[d.id]?.quantity ?? null }))
    ];

    const inventarioStr = inventario.map(p => `- ${p.name} (${p.unit || 'unidad'}): stock ${p.quantity ?? 'sin registro'}`).join('\n');

    const prompt = `Eres un asistente de gestión de restaurantes. El siguiente texto es un pedido enviado por un trabajador vía WhatsApp. Extrae la lista de productos que pide con sus cantidades y unidades.

TEXTO DEL PEDIDO:
${text}

INVENTARIO DEL LOCAL (usa estos nombres exactos si coinciden):
${inventarioStr}

Devuelve un JSON puro (sin markdown):
{ "items": [ { "producto": "nombre del inventario si coincide, sino nombre del pedido", "cantidadPedida": número, "unidad": "unidad" } ] }

Reglas:
- Usa el nombre EXACTO del inventario si el producto coincide (aunque esté escrito diferente).
- Si no coincide con ninguno, usa el nombre como viene en el pedido.
- Extrae todos los productos. Solo devuelve el JSON.`;

    const response = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: { 'x-api-key': ANTHROPIC_API_KEY, 'anthropic-version': '2023-06-01', 'content-type': 'application/json' },
      body: JSON.stringify({ model: 'claude-opus-4-6', max_tokens: 1024, messages: [{ role: 'user', content: prompt }] })
    });
    const claudeData = await response.json();
    if (!response.ok) throw new Error(claudeData.error?.message || 'Error Claude API');

    const raw = claudeData.content?.[0]?.text || '{}';
    const parsed = JSON.parse(raw.replace(/```json|```/g, '').trim());
    const items = parsed.items || [];

    const invByName = {};
    inventario.forEach(p => { invByName[p.name.toLowerCase().trim()] = p; });

    const result = items.map(item => {
      const match = invByName[item.producto.toLowerCase().trim()];
      return {
        producto:       item.producto,
        cantidadPedida: item.cantidadPedida,
        unidad:         item.unidad || match?.unit || '',
        stockActual:    match?.quantity ?? null,
        enInventario:   !!match
      };
    });

    res.json({ items: result });
  } catch(e) {
    console.error('orden-compra/parse error:', e);
    res.status(500).json({ error: e.message });
  }
});

// ── Umbrales por categoría ────────────────────────────────
app.get('/api/settings/thresholds', requireAuth, async (req, res) => {
  const doc = await db.collection('settings').doc('categoryThresholds').get();
  res.json({ thresholds: doc.exists ? doc.data() : {} });
});

app.put('/api/settings/thresholds', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  await db.collection('settings').doc('categoryThresholds').set(req.body);
  res.json({ ok: true });
});

// ── Manuales / PDFs (Firebase Storage) ───────────────────
app.get('/api/manuals', requireAuth, async (req, res) => {
  try {
    const snap = await db.collection('manuals').orderBy('createdAt', 'desc').get();
    res.json({ manuals: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/manuals/:id/file', requireAuth, async (req, res) => {
  try {
    const doc = await db.collection('manuals').doc(req.params.id).get();
    if (!doc.exists) return res.status(404).json({ error: 'No encontrado' });
    const { fileName, title, size } = doc.data();
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `inline; filename="${encodeURIComponent(title)}.pdf"`);
    if (size) res.setHeader('Content-Length', size);
    bucket.file(fileName).createReadStream()
      .on('error', e => res.status(500).end())
      .pipe(res);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/manuals', requireAuth, (req, res, next) => {
  upload.single('pdf')(req, res, err => {
    if (err) return res.status(400).json({ error: err.message });
    next();
  });
}, async (req, res) => {
  try {
    if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
    if (!req.file) return res.status(400).json({ error: 'No se recibió archivo' });
    const { title, restaurantId } = req.body;
    if (!title) return res.status(400).json({ error: 'Título requerido' });

    const fileName = `manuals/${Date.now()}_${req.file.originalname.replace(/[^a-zA-Z0-9._-]/g,'_')}`;
    await new Promise((resolve, reject) => {
      const ws = bucket.file(fileName).createWriteStream({ contentType: 'application/pdf', resumable: true });
      fs.createReadStream(req.file.path).on('error', reject).pipe(ws).on('error', reject).on('finish', resolve);
    });
    fs.unlink(req.file.path, () => {});

    const ref = await db.collection('manuals').add({
      title, fileName, size: req.file.size,
      restaurantId: restaurantId || null,
      createdAt: new Date().toISOString(),
      createdBy: req.uid
    });
    res.json({ id: ref.id });
  } catch(e) {
    if (req.file?.path) fs.unlink(req.file.path, () => {});
    res.status(500).json({ error: e.message });
  }
});

app.put('/api/manuals/:id', requireAuth, async (req, res) => {
  try {
    if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
    const { title, restaurantId } = req.body;
    if (!title) return res.status(400).json({ error: 'Título requerido' });
    await db.collection('manuals').doc(req.params.id).update({ title, restaurantId: restaurantId || null });
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.delete('/api/manuals/:id', requireAuth, async (req, res) => {
  try {
    if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
    const doc = await db.collection('manuals').doc(req.params.id).get();
    if (!doc.exists) return res.status(404).json({ error: 'No encontrado' });
    const { fileName } = doc.data();
    try { await bucket.file(fileName).delete(); } catch {}
    await db.collection('manuals').doc(req.params.id).delete();
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── Configuración general ─────────────────────────────────
app.get('/api/settings/general', requireAuth, async (req, res) => {
  const doc = await db.collection('settings').doc('general').get();
  res.json(doc.exists ? doc.data() : { whatsappNumber: '56994409188' });
});

app.put('/api/settings/general', requireAuth, async (req, res) => {
  if (req.role !== 'superadmin') {
    // need to check role from firestore
    const u = await db.collection('users').doc(req.uid).get();
    if (!u.exists || u.data().role !== 'superadmin') return res.status(403).json({ error: 'Sin permisos' });
  }
  const { whatsappNumber } = req.body;
  await db.collection('settings').doc('general').set({ whatsappNumber }, { merge: true });
  res.json({ ok: true });
});

// ── Portal: catálogo público para compradores ─────────────
app.get('/api/portal/catalog', requireBuyer, async (req, res) => {
  const snap = await db.collection('catalog').orderBy('name').get();
  res.json({ catalog: snap.docs.map(d => ({ id: d.id, ...d.data() })).filter(p => p.currentPrice != null) });
});

// ── Portal: pedidos del comprador ─────────────────────────
app.post('/api/portal/orders', requireBuyer, async (req, res) => {
  const { items, notes } = req.body;
  if (!items?.length) return res.status(400).json({ error: 'El pedido está vacío' });

  // Get client info
  const clientSnap = await db.collection('clients').where('portalUid', '==', req.uid).limit(1).get();
  const client = clientSnap.empty ? null : { id: clientSnap.docs[0].id, ...clientSnap.docs[0].data() };

  const total = items.reduce((s, i) => s + (i.price * i.quantity), 0);

  const ref = await db.collection('orders').add({
    buyerUid:    req.uid,
    buyerEmail:  req.email,
    clientId:    client?.id || null,
    clientName:  client?.name || req.email,
    items,
    notes:       notes || '',
    total,
    status:      'pendiente',
    createdAt:   new Date().toISOString()
  });

  // Get WA number from settings
  const settingsDoc = await db.collection('settings').doc('general').get();
  const waNumber = settingsDoc.exists ? (settingsDoc.data().whatsappNumber || '56994409188') : '56994409188';

  res.json({ id: ref.id, waNumber });
});

app.get('/api/portal/orders', requireBuyer, async (req, res) => {
  const snap = await db.collection('orders')
    .where('buyerUid', '==', req.uid)
    .get();
  const orders = snap.docs.map(d => ({ id: d.id, ...d.data() }))
    .sort((a, b) => (b.createdAt || '').localeCompare(a.createdAt || ''));
  res.json({ orders });
});

// ── Admin: ver todos los pedidos ──────────────────────────
app.get('/api/orders', requireAuth, async (req, res) => {
  const snap = await db.collection('orders').orderBy('createdAt', 'desc').get();
  res.json({ orders: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
});

app.put('/api/orders/:id/status', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { status } = req.body;
  await db.collection('orders').doc(req.params.id).update({ status });
  res.json({ ok: true });
});

// Actualizar items del pedido (sinStock por índice)
app.patch('/api/orders/:id/items', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { idx, sinStock } = req.body;
  const doc  = db.collection('orders').doc(req.params.id);
  const snap = await doc.get();
  if (!snap.exists) return res.status(404).json({ error: 'No encontrado' });
  const items = snap.data().items || [];
  if (idx < 0 || idx >= items.length) return res.status(400).json({ error: 'Índice inválido' });
  items[idx] = { ...items[idx], sinStock: !!sinStock };
  // Recalcular total solo con items con stock
  const total = items.filter(i => !i.sinStock).reduce((s, i) => s + (i.price * i.quantity), 0);
  await doc.update({ items, total });
  res.json({ ok: true, items, total });
});

// Subir comprobante de pago (múltiples permitidos)
app.post('/api/orders/:id/comprobantes', requireAuth, upload.single('file'), async (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'No se recibió archivo' });
  try {
    const buf  = fs.readFileSync(req.file.path);
    const ext  = req.file.originalname.split('.').pop() || 'jpg';
    const mime = req.file.mimetype;
    const dest = `orders/${req.params.id}/comprobantes/${Date.now()}_${randomUUID()}.${ext}`;
    const ref  = bucket.file(dest);
    await ref.save(buf, { contentType: mime, resumable: false });
    await ref.makePublic();
    const url = `https://storage.googleapis.com/${bucket.name}/${dest}`;
    const doc = db.collection('orders').doc(req.params.id);
    const snap = await doc.get();
    const comprobantes = snap.data()?.comprobantes || [];
    comprobantes.push(url);
    await doc.update({ comprobantes });
    try { fs.unlinkSync(req.file.path); } catch {}
    res.json({ ok: true, url, comprobantes });
  } catch(e) {
    try { fs.unlinkSync(req.file.path); } catch {}
    res.status(500).json({ error: e.message });
  }
});

// Eliminar comprobante por índice
app.delete('/api/orders/:id/comprobantes/:idx', requireAuth, async (req, res) => {
  const doc  = db.collection('orders').doc(req.params.id);
  const snap = await doc.get();
  const arr  = snap.data()?.comprobantes || [];
  arr.splice(Number(req.params.idx), 1);
  await doc.update({ comprobantes: arr });
  res.json({ ok: true, comprobantes: arr });
});

// Subir factura (una sola)
app.post('/api/orders/:id/factura', requireAuth, upload.single('file'), async (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'No se recibió archivo' });
  try {
    const buf  = fs.readFileSync(req.file.path);
    const ext  = req.file.originalname.split('.').pop() || 'pdf';
    const mime = req.file.mimetype;
    const dest = `orders/${req.params.id}/factura/${Date.now()}.${ext}`;
    const ref  = bucket.file(dest);
    await ref.save(buf, { contentType: mime, resumable: false });
    await ref.makePublic();
    const url = `https://storage.googleapis.com/${bucket.name}/${dest}`;
    await db.collection('orders').doc(req.params.id).update({ facturaUrl: url });
    try { fs.unlinkSync(req.file.path); } catch {}
    res.json({ ok: true, url });
  } catch(e) {
    try { fs.unlinkSync(req.file.path); } catch {}
    res.status(500).json({ error: e.message });
  }
});

// Eliminar factura
app.delete('/api/orders/:id/factura', requireAuth, async (req, res) => {
  await db.collection('orders').doc(req.params.id).update({ facturaUrl: null });
  res.json({ ok: true });
});

// ── GDD: Guías de Despacho ────────────────────────────────
// Nombres de productos, preparaciones y recetas marcados como "Viene por Guía de Despacho"
async function gddMarkedNames() {
  const snaps = await Promise.all(['products', 'preparations', 'recipes'].map(c => db.collection(c).where('esGDD', '==', true).get()));
  return snaps.flatMap(s => s.docs.map(d => d.data().name).filter(Boolean)).sort();
}

app.get('/api/gdd/names', requireAuth, async (req, res) => {
  res.json({ names: await gddMarkedNames() });
});

// Una guía puede venir en varias hojas (ej. GDD Barra): se analizan juntas como una sola guía
app.post('/api/gdd/scan', requireAuth, upload.array('files', 10), async (req, res) => {
  const files = req.files || [];
  if (!files.length) return res.status(400).json({ error: 'No se recibió archivo' });
  if (!ANTHROPIC_API_KEY) return res.status(500).json({ error: 'ANTHROPIC_API_KEY no configurada' });
  const borrarTemporales = () => files.forEach(f => { try { fs.unlinkSync(f.path); } catch {} });

  try {
    const hojas = files.map(f => ({ buf: fs.readFileSync(f.path), mime: f.mimetype, name: f.originalname }));
    const contentBlocks = hojas.map(({ buf, mime }) => mime === 'application/pdf'
      ? { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: buf.toString('base64') } }
      : { type: 'image',    source: { type: 'base64', media_type: mime,              data: buf.toString('base64') } });

    // Cargar lista de productos, preparaciones y recetas marcados como GDD para que Claude haga matching
    const productNames = await gddMarkedNames();
    const productList  = productNames.join('\n');

    const prompt = `Eres un asistente que extrae datos de guías de despacho chilenas.
Analiza la imagen/documento y extrae la siguiente información en JSON puro (sin markdown):
{
  "proveedor": "nombre del proveedor del encabezado",
  "fecha": "fecha en formato YYYY-MM-DD si se puede leer, sino null",
  "destino": "el destino indicado en la línea 'Destino' (o 'Local') de la guía, aparte del encabezado. Puede estar escrito a mano, o ser una lista de opciones con casillas: en ese caso es SOLO la opción cuya casilla tiene una marca (X, ✓, relleno o círculo); las casillas vacías no cuentan. Puede ser un local del grupo o un cliente externo (ej: 'Giardini', 'Patio Renata'). Copialo tal cual. Si no hay nada o no estás seguro de cuál está marcada, null",
  "items": [
    { "categoria": "CATEGORÍA", "producto": "nombre EXACTO del producto según la lista", "unidad": "unidad", "cantidad": número o null si está vacío, "comentarios": "texto si hay" }
  ]
}

LISTA DE PRODUCTOS (usa EXACTAMENTE estos nombres, incluyendo la unidad entre paréntesis si la tiene):
${productList}

IMPORTANTE:
- Para cada producto de la guía, primero busca una coincidencia EXACTA en la LISTA DE PRODUCTOS (ignorando mayúsculas/minúsculas). Si existe un match exacto, úsalo siempre.
- ATENCIÓN: muchos nombres en la lista tienen ingredientes entre paréntesis, ej: "Torta Cuatro Leches (Leche, Leche Condensada, Leche Evaporada, Manjar)". En la guía puede aparecer solo la parte principal: "Torta Cuatro Leches" o incluso "Cuatro Leches". Compara IGNORANDO el contenido entre paréntesis y elige el producto de la lista cuya parte principal (antes del paréntesis) coincida mejor con el texto de la guía.
- La guía puede omitir prefijos o sufijos que sí están en la lista. Ej: en la "GDD Heladería" la columna "Helado" dice solo el sabor ("Frambuesa", "Pie de Limón") y en la lista es "Helado Frambuesa 5L", "Helado Pie de Limón 5L". Un sabor de helado nunca corresponde a una torta, fruta o ingrediente suelto.
- Solo si no hay match exacto ni por nombre base, busca el nombre más parecido. Cuando hay productos similares (ej: "Rallado" vs "Barra"), elige el que coincida en TODOS los descriptores del texto original.
- Si no encuentras ningún match claro, usa el nombre tal como aparece en la guía.
- SIEMPRE usa el nombre COMPLETO de la lista (incluyendo los paréntesis si los tiene) como valor de "producto" en el JSON.
- Incluye TODOS los productos de la tabla, tengan o no cantidad.
- Si la cantidad está vacía/no marcada, ponla como null.
- Sé preciso con las cantidades manuscritas (números escritos a mano).
- Si una categoría agrupa varias filas, repite la categoría en cada item.
Devuelve SOLO el JSON, nada más.`;

    const leerHoja = async contentBlock => {
      const anthropicRes = await fetch('https://api.anthropic.com/v1/messages', {
        method: 'POST',
        headers: {
          'x-api-key':         ANTHROPIC_API_KEY,
          'anthropic-version': '2023-06-01',
          'content-type':      'application/json'
        },
        body: JSON.stringify({
          model:      'claude-opus-4-6',
          max_tokens: 8192, // hojas como las de la GDD Barra tienen más de 50 productos
          messages: [{ role: 'user', content: [contentBlock, { type: 'text', text: prompt }] }]
        })
      });
      const anthropicData = await anthropicRes.json();
      if (!anthropicRes.ok) throw new Error(anthropicData.error?.message || 'Error Claude API');
      if (anthropicData.stop_reason === 'max_tokens') throw new Error('Una hoja tiene demasiados productos para leerla de una vez.');
      const raw = anthropicData.content?.[0]?.text || '';
      return JSON.parse(raw.replace(/```json|```/g, '').trim());
    };

    // Cada hoja se lee en paralelo (leerlas juntas en una sola llamada pasa el límite de 60s de Vercel)
    // y se juntan: encabezado de la primera hoja que lo tenga, productos de todas.
    const leidas = await Promise.all(contentBlocks.map(leerHoja));
    const data = {
      proveedor: leidas.find(d => d.proveedor)?.proveedor || null,
      fecha:     leidas.find(d => d.fecha)?.fecha         || null,
      // Si las hojas no coinciden en el destino, no se elige ninguno: se pide a mano
      destino:   new Set(leidas.map(d => d.destino).filter(Boolean)).size === 1 ? leidas.find(d => d.destino).destino : null,
      items:     leidas.flatMap(d => d.items || [])
    };
    // Subir las hojas a Firebase Storage
    const imageUrls = [];
    for (const { buf, mime, name } of hojas) {
      try {
        const ext      = name.split('.').pop() || 'jpg';
        const destName = `gdd/${Date.now()}_${randomUUID()}.${ext}`;
        const fileRef  = bucket.file(destName);
        await fileRef.save(buf, { contentType: mime, resumable: false });
        await fileRef.makePublic();
        imageUrls.push(`https://storage.googleapis.com/${bucket.name}/${destName}`);
      } catch(storageErr) {
        console.error('Storage upload error (no fatal):', storageErr.message);
      }
    }

    borrarTemporales();
    res.json({ ok: true, data, imageUrls, gddNames: productNames });
  } catch(e) {
    borrarTemporales();
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/gdd/records', requireAuth, async (req, res) => {
  const { proveedor, fecha, items, restaurantId, clientId, imageUrls = [] } = req.body;
  if (!items?.length) return res.status(400).json({ error: 'Items requeridos' });
  const userDoc  = await db.collection('users').doc(req.uid).get();
  const userData = userDoc.data();
  const ref = await db.collection('gdd_records').add({
    proveedor:    proveedor || '',
    fecha:        fecha || '',
    items,
    restaurantId: restaurantId || '',
    clientId:     clientId || '',  // cliente externo (Helados B2B) cuando el destino no es un local
    imageUrl:     imageUrls[0] || null,  // primera hoja (guías antiguas solo tienen este campo)
    imageUrls,
    // Las guías anteriores a esta marca usan nombres viejos y no se revisan
    revisarNombres: true,
    createdAt:    new Date().toISOString(),
    createdBy:    req.email,
    createdByName: userData?.name || req.email
  });
  res.json({ ok: true, id: ref.id });
});

app.patch('/api/gdd/records/:id/items', requireAuth, async (req, res) => {
  const { idx, cantidad, producto } = req.body;
  if (idx === undefined) return res.status(400).json({ error: 'idx requerido' });
  if (producto !== undefined && !await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const docRef = db.collection('gdd_records').doc(req.params.id);
  const doc = await docRef.get();
  if (!doc.exists) return res.status(404).json({ error: 'No encontrado' });
  const items = doc.data().items || [];
  if (idx < 0 || idx >= items.length) return res.status(400).json({ error: 'Índice inválido' });
  const item = { ...items[idx] };
  if (cantidad !== undefined) item.cantidad = cantidad === null ? null : Number(cantidad);
  if (producto) {
    // Conserva lo que decía el papel la primera vez que se corrige
    if (item.nombreGuia === undefined) item.nombreGuia = item.producto;
    item.producto = producto;
  }
  items[idx] = item;
  await docRef.update({ items });
  res.json({ ok: true });
});

app.delete('/api/gdd/records/:id', requireAuth, async (req, res) => {
  await db.collection('gdd_records').doc(req.params.id).delete();
  res.json({ ok: true });
});

app.get('/api/gdd/records', requireAuth, async (req, res) => {
  const snap = await db.collection('gdd_records').orderBy('createdAt', 'desc').limit(50).get();
  res.json({ records: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
});

app.get('/api/gdd/export-data', requireAuth, async (req, res) => {
  const [gddSnap, prodSnap, prepSnap, recipeSnap, priceSnap, restSnap] = await Promise.all([
    db.collection('gdd_records').orderBy('createdAt', 'desc').get(),
    db.collection('products').get(),
    db.collection('preparations').get(),
    db.collection('recipes').get(),
    db.collection('product_price_history').get(),
    db.collection('restaurants').get()
  ]);
  res.json({
    records:      gddSnap.docs.map(d  => ({ id: d.id,  ...d.data()  })),
    products:     prodSnap.docs.map(d => ({ id: d.id,  ...d.data()  })),
    preparations: prepSnap.docs.map(d => ({ id: d.id,  ...d.data()  })),
    recipes:      recipeSnap.docs.map(d=> ({ id: d.id,  ...d.data()  })),
    priceHistory: priceSnap.docs.map(d=> ({ id: d.id,  ...d.data()  })),
    restaurants:  restSnap.docs.map(d => ({ id: d.id,  ...d.data()  }))
  });
});

// Marca/desmarca "Viene por Guía de Despacho" sin tocar el resto del documento
app.patch('/api/gdd/marca/:coleccion/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { coleccion, id } = req.params;
  if (!['products', 'preparations', 'recipes'].includes(coleccion)) return res.status(400).json({ error: 'Colección inválida' });
  const ref = db.collection(coleccion).doc(id);
  if (!(await ref.get()).exists) return res.status(404).json({ error: 'No encontrado' });
  await ref.update({ esGDD: req.body.esGDD === true });
  res.json({ ok: true });
});

app.patch('/api/gdd/records/:id', requireAuth, async (req, res) => {
  const allowed = ['fecha', 'proveedor', 'restaurantId', 'clientId'];
  const update = {};
  allowed.forEach(k => { if (req.body[k] !== undefined) update[k] = req.body[k]; });
  if (!Object.keys(update).length) return res.status(400).json({ error: 'Sin campos' });
  await db.collection('gdd_records').doc(req.params.id).update(update);
  res.json({ ok: true });
});

// ── Márgenes: Recetas ─────────────────────────────────────
app.get('/api/recipes', requireAuth, async (req, res) => {
  const snap = await db.collection('recipes').orderBy('name').get();
  res.json({ recipes: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
});

app.post('/api/recipes/import', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { recipes } = req.body;
  if (!Array.isArray(recipes) || !recipes.length) return res.status(400).json({ error: 'Sin recetas' });

  // For each recipe, upsert by (name + restaurantId)
  const existing = await db.collection('recipes').get();
  const existMap = {};
  existing.docs.forEach(d => {
    const key = `${d.data().name}__${d.data().restaurantId}`;
    existMap[key] = d.id;
  });

  const batch = db.batch();
  let count = 0;
  for (const r of recipes) {
    if (!r.name) continue;
    const key = `${r.name}__${r.restaurantId}`;
    const docId = existMap[key];
    const data = {
      name: r.name,
      restaurantId: r.restaurantId || null,
      restaurantName: r.restaurantName || '',
      restaurantIds: r.restaurantIds || (r.restaurantId ? [r.restaurantId] : []),
      sellingPrice: r.sellingPrice || 0,
      sellingPrices: r.sellingPrices || (r.restaurantId && r.sellingPrice ? { [r.restaurantId]: r.sellingPrice } : {}),
      ingredients: r.ingredients || [],
      esGDD: r.esGDD === true,
      rendimientoAgua: Number(r.rendimientoAgua) || 0,
      rendimientoAire: Number(r.rendimientoAire) || 0,
      merma: Number(r.merma) || 0,
      porciones: Math.max(0.1, parseFloat(r.porciones) || 1),
      category: r.category || r.categoria || '',
      subcategoria: r.subcategoria || '',
      comentario: r.comentario || '',
      updatedAt: admin.firestore.FieldValue.serverTimestamp()
    };
    if (docId) {
      batch.update(db.collection('recipes').doc(docId), data);
    } else {
      const ref = db.collection('recipes').doc();
      data.createdAt = admin.firestore.FieldValue.serverTimestamp();
      batch.set(ref, data);
    }
    count++;
  }
  await batch.commit();
  res.json({ ok: true, count });
});

app.put('/api/recipes/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const update = {};
  const { sellingPrice, sellingPrices, restaurantIds, inventoryRestaurantIds, restaurantId, restaurantName, ingredients, name, esPromedio, esGDD, rendimientoAgua, rendimientoAire, merma, porciones, category, categoria, subcategoria, comentario } = req.body;
  if (sellingPrice            !== undefined) update.sellingPrice            = Number(sellingPrice) || 0;
  if (sellingPrices           !== undefined) update.sellingPrices           = sellingPrices;
  if (restaurantIds           !== undefined) update.restaurantIds           = restaurantIds;
  if (inventoryRestaurantIds  !== undefined) update.inventoryRestaurantIds  = inventoryRestaurantIds;
  if (restaurantId     !== undefined) update.restaurantId     = restaurantId;
  if (restaurantName   !== undefined) update.restaurantName   = restaurantName;
  if (ingredients      !== undefined) update.ingredients      = ingredients;
  if (name             !== undefined) update.name             = name;
  if (esPromedio       !== undefined) update.esPromedio       = esPromedio === true;
  if (esGDD            !== undefined) update.esGDD            = esGDD === true;
  if (rendimientoAgua  !== undefined) update.rendimientoAgua  = Number(rendimientoAgua)  || 0;
  if (rendimientoAire  !== undefined) update.rendimientoAire  = Number(rendimientoAire)  || 0;
  if (merma            !== undefined) update.merma            = Number(merma)            || 0;
  if (porciones        !== undefined) update.porciones        = Math.max(0.1, parseFloat(porciones) || 1);
  const catVal = category !== undefined ? category : categoria;
  if (catVal           !== undefined) { update.category = catVal || ''; update.categoria = admin.firestore.FieldValue.delete(); }
  if (subcategoria     !== undefined) update.subcategoria     = subcategoria || '';
  if (comentario       !== undefined) update.comentario       = comentario   || '';
  update.updatedAt = admin.firestore.FieldValue.serverTimestamp();
  await db.collection('recipes').doc(req.params.id).update(update);
  res.json({ ok: true });
});

app.delete('/api/recipes/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  await db.collection('recipes').doc(req.params.id).delete();
  res.json({ ok: true });
});

// ── Márgenes: Preparaciones ───────────────────────────────
app.get('/api/preparations', requireAuth, async (req, res) => {
  const snap = await db.collection('preparations').orderBy('name').get();
  res.json({ preparations: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
});

app.post('/api/preparations', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, ingredients, esGDD, esPromedio, category, unit, restaurantIds, restaurantSections, rendimientoAgua, rendimientoAire, porciones, comentario } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });
  const ref = await db.collection('preparations').add({
    name, ingredients: ingredients || [],
    esGDD: esGDD === true,
    esPromedio: esPromedio === true,
    category: category || '',
    unit: unit || 'unidad',
    restaurantIds: restaurantIds || [],
    restaurantSections: restaurantSections || {},
    rendimientoAgua: Number(rendimientoAgua) || 0,
    rendimientoAire: Number(rendimientoAire) || 0,
    porciones: Math.max(0.1, parseFloat(porciones) || 1),
    comentario: comentario || '',
    createdAt: admin.firestore.FieldValue.serverTimestamp()
  });
  res.json({ id: ref.id });
});

app.put('/api/preparations/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, ingredients, esGDD, esPromedio, category, unit, restaurantIds, restaurantSections, rendimientoAgua, rendimientoAire, merma, porciones, comentario } = req.body;
  const update = { updatedAt: admin.firestore.FieldValue.serverTimestamp() };
  if (name               !== undefined) update.name               = name;
  if (ingredients        !== undefined) update.ingredients        = ingredients;
  if (esGDD              !== undefined) update.esGDD              = esGDD === true;
  if (esPromedio         !== undefined) update.esPromedio         = esPromedio === true;
  if (category           !== undefined) update.category           = category;
  if (unit               !== undefined) update.unit               = unit;
  if (restaurantIds      !== undefined) update.restaurantIds      = restaurantIds;
  if (restaurantSections !== undefined) update.restaurantSections = restaurantSections;
  if (rendimientoAgua    !== undefined) update.rendimientoAgua    = Number(rendimientoAgua)  || 0;
  if (rendimientoAire    !== undefined) update.rendimientoAire    = Number(rendimientoAire)  || 0;
  if (merma              !== undefined) update.merma              = Number(merma)            || 0;
  if (porciones          !== undefined) update.porciones          = Math.max(0.1, parseFloat(porciones) || 1);
  if (comentario         !== undefined) update.comentario         = comentario || '';
  await db.collection('preparations').doc(req.params.id).update(update);
  res.json({ ok: true });
});

app.post('/api/preparations/:id/cost-snapshot', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { mes, costo } = req.body; // mes = 'YYYY-MM', costo = number
  if (!mes || costo === undefined) return res.status(400).json({ error: 'Faltan datos' });
  const ref = db.collection('preparations').doc(req.params.id);
  const doc = await ref.get();
  if (!doc.exists) return res.status(404).json({ error: 'No encontrado' });
  const history = doc.data().costHistory || [];
  const idx = history.findIndex(h => h.mes === mes);
  if (idx >= 0) {
    history[idx] = { mes, costo: Number(costo) };
  } else {
    history.push({ mes, costo: Number(costo) });
    history.sort((a, b) => b.mes.localeCompare(a.mes));
  }
  await ref.update({ costHistory: history, updatedAt: admin.firestore.FieldValue.serverTimestamp() });
  res.json({ ok: true, history });
});

// Helper: chequea uso de cualquier ID (ingrediente o preparación)
async function checkUsage(id, { isPrep = false } = {}) {
  const usage = [];

  const [recipesSnap, prepsSnap, restsSnap, invSnap] = await Promise.all([
    db.collection('recipes').get(),
    db.collection('preparations').get(),
    db.collection('restaurants').get(),
    db.collection('inventoryRecords').orderBy('createdAt', 'desc').limit(500).get()
  ]);

  // Recetas que lo usan
  const ingField = isPrep ? 'preparationId' : 'productId';
  const usedRecipes = recipesSnap.docs.filter(d =>
    (d.data().ingredients || []).some(i => i[ingField] === id));
  if (usedRecipes.length)
    usage.push({ tipo: 'Recetas', items: usedRecipes.map(d => d.data().name) });

  // Preparaciones que lo usan
  const usedPreps = prepsSnap.docs.filter(d =>
    d.id !== id && (d.data().ingredients || []).some(i => i[ingField] === id));
  if (usedPreps.length)
    usage.push({ tipo: 'Preparaciones', items: usedPreps.map(d => d.data().name) });

  // Stock actual en cada local (por ID — aplica a productos y preparaciones)
  const stockChecks = await Promise.all(
    restsSnap.docs.map(r => db.collection('stock').doc(r.id).collection('products').doc(id).get())
  );
  const restsWithStock = restsSnap.docs.filter((r, i) => {
    const s = stockChecks[i];
    return s.exists && (s.data().quantity || 0) > 0;
  });
  if (restsWithStock.length)
    usage.push({ tipo: 'Stock en locales', items: restsWithStock.map(d => d.data().name) });

  // Registros de inventario históricos (productId = id, aplica a ingredientes y preparaciones)
  const usedInv = invSnap.docs.filter(d =>
    (d.data().items || []).some(i => i.productId === id));
  if (usedInv.length)
    usage.push({ tipo: 'Registros de inventario', items: [`${usedInv.length} registro(s) histórico(s)`] });

  return usage;
}

// Verificar uso de un ingrediente antes de eliminar
app.get('/api/inv/products/:id/usage', requireAuth, async (req, res) => {
  const usage = await checkUsage(req.params.id, { isPrep: false });
  res.json({ usage, seguro: usage.length === 0 });
});

// Verificar uso de una preparación antes de eliminar
app.get('/api/preparations/:id/usage', requireAuth, async (req, res) => {
  const usage = await checkUsage(req.params.id, { isPrep: true });
  res.json({ usage, seguro: usage.length === 0 });
});

// Convertir ingrediente → preparación
app.post('/api/inv/products/:id/convert-to-prep', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const prodSnap = await db.collection('products').doc(req.params.id).get();
  if (!prodSnap.exists) return res.status(404).json({ error: 'Ingrediente no encontrado' });
  const prod = prodSnap.data();
  const ref = await db.collection('preparations').add({
    name: prod.name,
    ingredients: [],
    esGDD: prod.esGDD === true,
    category: prod.category || '',
    unit: prod.unit || 'unidad',
    createdAt: admin.firestore.FieldValue.serverTimestamp()
  });
  await db.collection('products').doc(req.params.id).delete();
  res.json({ ok: true, prepId: ref.id });
});

app.delete('/api/preparations/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  await db.collection('preparations').doc(req.params.id).delete();
  res.json({ ok: true });
});

// ── Márgenes: Promos ─────────────────────────────────────────────────────────
app.get('/api/promos', requireAuth, async (req, res) => {
  const snap = await db.collection('promos').orderBy('name').get();
  res.json({ promos: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
});

app.post('/api/promos', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, restaurantId, restaurantName, sellingPrice, recipes, comentario } = req.body;
  if (!name) return res.status(400).json({ error: 'Nombre requerido' });
  const ref = await db.collection('promos').add({
    name, restaurantId: restaurantId || null, restaurantName: restaurantName || '',
    sellingPrice: Number(sellingPrice) || 0,
    recipes: recipes || [],
    comentario: comentario || '',
    createdAt: admin.firestore.FieldValue.serverTimestamp()
  });
  res.json({ id: ref.id });
});

app.put('/api/promos/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { name, restaurantId, restaurantName, sellingPrice, recipes, comentario } = req.body;
  const update = { updatedAt: admin.firestore.FieldValue.serverTimestamp() };
  if (name             !== undefined) update.name             = name;
  if (restaurantId     !== undefined) update.restaurantId     = restaurantId;
  if (restaurantName   !== undefined) update.restaurantName   = restaurantName;
  if (sellingPrice     !== undefined) update.sellingPrice     = Number(sellingPrice) || 0;
  if (recipes          !== undefined) update.recipes          = recipes;
  if (comentario       !== undefined) update.comentario       = comentario;
  await db.collection('promos').doc(req.params.id).update(update);
  res.json({ ok: true });
});

app.delete('/api/promos/:id', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  await db.collection('promos').doc(req.params.id).delete();
  res.json({ ok: true });
});

// ── Config: unidades personalizadas ──────────────────────────────────────────
const UNITS_DOC = () => db.collection('config').doc('units');

app.get('/api/config/units', requireAuth, async (req, res) => {
  const snap = await UNITS_DOC().get();
  res.json({ units: snap.exists ? (snap.data().list || []) : [] });
});

app.post('/api/config/units', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const { value, label } = req.body;
  if (!value || !label) return res.status(400).json({ error: 'Faltan campos' });
  const snap = await UNITS_DOC().get();
  const list = snap.exists ? (snap.data().list || []) : [];
  if (list.find(u => u.value === value)) return res.status(400).json({ error: 'Ya existe' });
  list.push({ value, label });
  await UNITS_DOC().set({ list });
  res.json({ ok: true, units: list });
});

app.delete('/api/config/units/:value', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  const snap = await UNITS_DOC().get();
  const list = snap.exists ? (snap.data().list || []) : [];
  const updated = list.filter(u => u.value !== req.params.value);
  await UNITS_DOC().set({ list: updated });
  res.json({ ok: true, units: updated });
});

// ── Agente IA ─────────────────────────────────────────────────────────────────
function agentCalcPrepCost(prep, preparations, ingredients) {
  if (!prep) return 0;
  const items = (prep.ingredients || []).filter(i => i.quantity > 0);
  let cost = 0;
  items.forEach(item => {
    if (item.type === 'preparation') {
      const sub = preparations.find(p => p.id === item.preparationId || p.name === item.name);
      cost += agentCalcPrepCost(sub, preparations, ingredients) * (item.quantity || 0);
    } else {
      const prod = ingredients.find(p => p.id === item.productId || p.name === item.name);
      cost += (prod?.costPerUnit || 0) * (item.quantity || 0);
    }
  });
  if (prep.esPromedio && items.length > 1) cost = cost / items.length;
  const agua = prep.rendimientoAgua || 0;
  const aire = prep.rendimientoAire || 0;
  if (agua > 0) cost = cost / (1 + agua / 100);
  if (aire > 0) cost = cost / (1 + aire / 100);
  const porciones = prep.porciones > 1 ? prep.porciones : 1;
  return porciones > 1 ? cost / porciones : cost;
}

function agentCalcRecipeCost(recipe, preparations, ingredients) {
  const items = (recipe.ingredients || []).filter(i => i.quantity > 0);
  let cost = 0;
  items.forEach(item => {
    if (item.type === 'preparation') {
      const prep = preparations.find(p => p.id === item.preparationId || p.name === item.name);
      cost += agentCalcPrepCost(prep, preparations, ingredients) * (item.quantity || 0);
    } else {
      const prod = ingredients.find(p => p.id === item.productId || p.name === item.name);
      cost += (prod?.costPerUnit || 0) * (item.quantity || 0);
    }
  });
  if (recipe.esPromedio && items.length > 1) cost = cost / items.length;
  const agua = recipe.rendimientoAgua || 0;
  const aire = recipe.rendimientoAire || 0;
  if (agua > 0) cost = cost / (1 + agua / 100);
  if (aire > 0) cost = cost / (1 + aire / 100);
  const porciones = recipe.porciones > 1 ? recipe.porciones : 1;
  return porciones > 1 ? cost / porciones : cost;
}

const AGENT_TOOLS = [
  {
    name: 'get_restaurants',
    description: 'Devuelve la lista de restaurantes/locales disponibles.',
    input_schema: { type: 'object', properties: {} }
  },
  {
    name: 'get_recipes',
    description: 'Devuelve recetas con costo y margen calculado. Filtra opcionalmente por nombre de restaurante.',
    input_schema: {
      type: 'object',
      properties: {
        restaurantName: { type: 'string', description: 'Nombre del local (opcional). Ej: "Daily Grind"' }
      }
    }
  },
  {
    name: 'get_promos',
    description: 'Devuelve promos con costo total y margen. Filtra opcionalmente por nombre de restaurante.',
    input_schema: {
      type: 'object',
      properties: {
        restaurantName: { type: 'string', description: 'Nombre del local (opcional)' }
      }
    }
  },
  {
    name: 'get_ingredients',
    description: 'Devuelve ingredientes con su costo por unidad actual.',
    input_schema: { type: 'object', properties: {} }
  }
];

async function executeAgentTool(toolName, toolInput) {
  if (toolName === 'get_restaurants') {
    const snap = await db.collection('restaurants').get();
    return snap.docs.map(d => ({ id: d.id, name: d.data().name }));
  }

  if (toolName === 'get_ingredients') {
    const snap = await db.collection('products').get();
    return snap.docs.map(d => ({
      name: d.data().name, unit: d.data().unit || '',
      costPerUnit: d.data().costPerUnit || 0, category: d.data().category || ''
    }));
  }

  if (toolName === 'get_recipes') {
    const [rSnap, pSnap, iSnap] = await Promise.all([
      db.collection('recipes').get(),
      db.collection('preparations').get(),
      db.collection('products').get()
    ]);
    const preparations = pSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    const ingredients  = iSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    let recipes = rSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    if (toolInput.restaurantName) {
      const q = toolInput.restaurantName.toLowerCase();
      recipes = recipes.filter(r => (r.restaurantName || '').toLowerCase().includes(q));
    }
    return recipes.map(r => {
      const cost       = agentCalcRecipeCost(r, preparations, ingredients);
      const selling    = r.sellingPrice || 0;
      const sellingNet = selling > 0 ? selling / 1.19 : 0;
      const margin     = sellingNet > 0 ? ((sellingNet - cost) / sellingNet * 100) : null;
      return {
        nombre: r.name, local: r.restaurantName || '—', categoria: r.category || '—',
        costo: Math.round(cost), precioVenta: selling,
        margen: margin !== null ? Math.round(margin) + '%' : 'sin precio',
        porciones: r.porciones || 1,
        ingredientes: (r.ingredients || []).filter(i => i.quantity > 0).length
      };
    }).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
  }

  if (toolName === 'get_promos') {
    const [promoSnap, recipeSnap, prepSnap, ingSnap] = await Promise.all([
      db.collection('promos').get(),
      db.collection('recipes').get(),
      db.collection('preparations').get(),
      db.collection('products').get()
    ]);
    const recipes      = recipeSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    const preparations = prepSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    const ingredients  = ingSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    let promos = promoSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    if (toolInput.restaurantName) {
      const q = toolInput.restaurantName.toLowerCase();
      promos = promos.filter(p => (p.restaurantName || '').toLowerCase().includes(q));
    }
    return promos.map(p => {
      const recipeObjs = (p.recipes || []).map(id => recipes.find(r => r.id === id)).filter(Boolean);
      const cost       = recipeObjs.reduce((s, r) => s + agentCalcRecipeCost(r, preparations, ingredients), 0);
      const selling    = p.sellingPrice || 0;
      const sellingNet = selling > 0 ? selling / 1.19 : 0;
      const margin     = sellingNet > 0 ? ((sellingNet - cost) / sellingNet * 100) : null;
      return {
        nombre: p.name, local: p.restaurantName || '—',
        recetas: recipeObjs.map(r => r.name),
        costo: Math.round(cost), precioVenta: selling,
        margen: margin !== null ? Math.round(margin) + '%' : 'sin precio'
      };
    });
  }

  return { error: 'Tool no encontrada' };
}

app.post('/api/agent', requireAuth, async (req, res) => {
  if (!ANTHROPIC_API_KEY) return res.status(500).json({ error: 'API key no configurada' });
  const { message, history = [] } = req.body;
  if (!message) return res.status(400).json({ error: 'Mensaje requerido' });

  const system = `Eres un asistente experto en análisis de costos y márgenes para restaurantes del grupo Monaco (Chile).
Tenés acceso a datos reales de recetas, ingredientes, preparaciones y promos de los locales.
Los locales incluyen: Daily Grind, Fuente Zapallar, y otros del grupo.
Los precios están en pesos chilenos (CLP). El IVA en Chile es 19% — los precios de venta son brutos (con IVA).
El margen se calcula como: (precioVenta/1.19 - costo) / (precioVenta/1.19) × 100.
Cuando necesites datos, usá las herramientas disponibles. Respondé siempre en español, con números concretos y recomendaciones útiles.`;

  const messages = [...history, { role: 'user', content: message }];

  try {
    let response = await anthropic.messages.create({
      model: 'claude-opus-4-6', max_tokens: 2048,
      system, tools: AGENT_TOOLS, messages,
      thinking: { type: 'adaptive' }
    });

    while (response.stop_reason === 'tool_use') {
      const toolBlocks = response.content.filter(b => b.type === 'tool_use');
      messages.push({ role: 'assistant', content: response.content });
      const results = [];
      for (const tool of toolBlocks) {
        const result = await executeAgentTool(tool.name, tool.input);
        results.push({ type: 'tool_result', tool_use_id: tool.id, content: JSON.stringify(result) });
      }
      messages.push({ role: 'user', content: results });
      response = await anthropic.messages.create({
        model: 'claude-opus-4-6', max_tokens: 2048,
        system, tools: AGENT_TOOLS, messages,
        thinking: { type: 'adaptive' }
      });
    }

    const text = response.content.find(b => b.type === 'text')?.text || '';
    messages.push({ role: 'assistant', content: response.content });
    // Strip non-serializable thinking blocks from history
    const cleanHistory = messages.map(m => ({
      role: m.role,
      content: Array.isArray(m.content)
        ? m.content.filter(b => b.type !== 'thinking').map(b => b.type === 'text' ? { type: 'text', text: b.text } : b)
        : m.content
    }));
    res.json({ response: text, history: cleanHistory });
  } catch (e) {
    console.error('Agent error:', e);
    res.status(500).json({ error: e.message });
  }
});

// ── Chipax endpoints ──────────────────────────────────────
let chipaxLineasCache = null;
async function getChipaxLineas() {
  if (chipaxLineasCache) return chipaxLineasCache;
  const data = await chipaxGet('/lineas-negocio');
  chipaxLineasCache = Array.isArray(data) ? data : (data.data || []);
  return chipaxLineasCache;
}

function normName(s) {
  return (s||'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim();
}

app.get('/api/chipax/lineas-negocio', requireAuth, async (req, res) => {
  try {
    console.log('chipax app_id set:', !!CHIPAX_APP_ID, 'secret set:', !!CHIPAX_SECRET_KEY);
    res.json(await getChipaxLineas());
  } catch(e) {
    console.error('chipax lineas-negocio ERROR:', e.message, e.stack);
    res.status(500).json({ error: e.message });
  }
});

// Cache RO y cuentas
const chipaxROCache    = {};
let   chipaxCuentasCache = null;

async function getChipaxCuentas() {
  if (chipaxCuentasCache) return chipaxCuentasCache;
  const tree   = await chipaxGet('/cuentas/tree');
  const nodes  = tree.data || tree;
  // Aplanar árbol: { cuentaId → { nombre, padre } }
  // Para nodos a profundidad 3+, colapsamos al nivel 2 (sub) y nivel 1 (cat),
  // así transacciones en sub-cuentas de "Sueldos (Remuneraciones)" no se pierden.
  const map = {};
  function flatten(node, ancestors) {
    if (node.id && node.id !== 1) {
      const depth = ancestors.length;
      if (depth === 0) {
        map[node.id] = { nombre: node.name, padre: null };
      } else if (depth === 1) {
        map[node.id] = { nombre: node.name, padre: ancestors[0] };
      } else {
        // Profundidad 3+: colapsar al sub (ancestors[1]) y cat (ancestors[0])
        map[node.id] = { nombre: ancestors[1], padre: ancestors[0] };
      }
    }
    const next = node.id === 1 ? [] : [...ancestors, node.name];
    (node.children || []).forEach(c => flatten(c, next));
  }
  (Array.isArray(nodes) ? nodes : [nodes]).forEach(n => flatten(n, []));
  chipaxCuentasCache = map;
  return map;
}

// Mapping restaurantId → lineaNegocioId (guardado en Firestore)
app.get('/api/chipax/mapping', requireAuth, async (req, res) => {
  try {
    const snap = await db.collection('settings').doc('chipax_mapping').get();
    res.json(snap.exists ? snap.data() : {});
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/chipax/mapping', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  try {
    const { restaurantId, lineaNegocioId, lineaNombre } = req.body;
    await db.collection('settings').doc('chipax_mapping').set(
      { [restaurantId]: { lineaNegocioId, lineaNombre } }, { merge: true }
    );
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Endpoint temporal de debug — breakdown por cuentaId con mapping, filtrable por periodo
app.get('/api/chipax/debug-raw', requireAuth, async (req, res) => {
  const { lineaNegocioId, year, periodo, cuentaId: filtCuentaId } = req.query;
  if (!lineaNegocioId || !year) return res.status(400).json({ error: 'Falta lineaNegocioId o year' });
  try {
    const qs = `fechaInicial=${year}-01-01&fechaFinal=${year}-12-31&lineaNegocioId=${lineaNegocioId}`;
    const [roData, cuentas] = await Promise.all([chipaxGetAll(`/ro-datos?${qs}`), getChipaxCuentas()]);
    const todos = roData.data || roData || [];
    const tiposCounts = {};
    todos.forEach(r => { tiposCounts[r.tipoMovimiento] = (tiposCounts[r.tipoMovimiento] || 0) + 1; });

    let egresos = todos.filter(r => r.tipoMovimiento === 'Egreso');
    if (periodo) egresos = egresos.filter(r => (r.periodo || r.fecha?.slice(0,7)) === periodo);

    // Si se pide cuentaId específico, devolver TODAS sus transacciones del año (sin filtro de periodo)
    if (filtCuentaId) {
      const cid = parseInt(filtCuentaId);
      const txs = todos.filter(r => r.cuentaId === cid).map(r => ({
        periodo: r.periodo, fecha: r.fecha, fechaClasificacion: r.fechaClasificacion,
        montoAsignado: r.montoAsignado, montoNeto: r.montoNeto,
        descripcion: r.descripcion || r.glosa
      })).sort((a,b) => (a.periodo||'').localeCompare(b.periodo||''));
      const cnt = cuentas[cid] || {};
      return res.json({ cuentaId: cid, nombre: cnt.nombre, padre: cnt.padre, count: txs.length,
        totalMontoAsignado: txs.reduce((s,r) => s+Math.abs(r.montoAsignado||0),0), transactions: txs });
    }

    // También analizar NON-Egreso en el período para ver si se pierden montos
    let otrosTipos = todos.filter(r => r.tipoMovimiento !== 'Egreso');
    if (periodo) otrosTipos = otrosTipos.filter(r => (r.periodo || r.fecha?.slice(0,7)) === periodo);

    // Agrupar por cuentaId con suma
    const byCuenta = {};
    egresos.forEach(r => {
      const cid = r.cuentaId;
      const cnt = cuentas[cid] || {};
      const key = `${cid}`;
      if (!byCuenta[key]) byCuenta[key] = {
        cuentaId: cid, nombre: cnt.nombre || '??', padre: cnt.padre || '??',
        count: 0, totalMontoAsignado: 0, totalMontoNeto: 0, sample: []
      };
      byCuenta[key].count++;
      byCuenta[key].totalMontoAsignado += Math.abs(r.montoAsignado || 0);
      byCuenta[key].totalMontoNeto += Math.abs(r.montoNeto || 0);
      if (byCuenta[key].sample.length < 2) byCuenta[key].sample.push({
        periodo: r.periodo, fecha: r.fecha, montoAsignado: r.montoAsignado,
        montoNeto: r.montoNeto, descripcion: r.descripcion || r.glosa
      });
    });

    const breakdown = Object.values(byCuenta).sort((a,b) => b.totalMontoAsignado - a.totalMontoAsignado);
    const grandTotal = egresos.reduce((s,r) => s + Math.abs(r.montoAsignado || r.montoNeto || 0), 0);

    // Mostrar transacciones de otros tipos (no Egreso) en el período
    const otrosResumen = otrosTipos.map(r => ({
      tipoMovimiento: r.tipoMovimiento, cuentaId: r.cuentaId,
      cuentaNombre: (cuentas[r.cuentaId] || {}).nombre, cuentaPadre: (cuentas[r.cuentaId] || {}).padre,
      periodo: r.periodo, montoAsignado: r.montoAsignado, montoNeto: r.montoNeto,
      descripcion: r.descripcion || r.glosa
    }));

    res.json({ total: egresos.length, grandTotal, periodo: periodo || 'todos', tiposCounts, breakdown, otrosEnPeriodo: otrosResumen });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/chipax/ro-datos', requireAuth, async (req, res) => {
  const { lineaNegocioId, fechaInicial, fechaFinal } = req.query;
  if (!fechaInicial || !fechaFinal) return res.status(400).json({ error: 'Faltan fechaInicial y fechaFinal' });
  const cacheKey = `${lineaNegocioId||'0'}_${fechaInicial}_${fechaFinal}`;
  const cached   = chipaxROCache[cacheKey];
  if (cached && cached.cachedAt > Date.now() - 10 * 60 * 1000) {
    return res.json(cached.data);
  }
  try {
    const qs      = `fechaInicial=${fechaInicial}&fechaFinal=${fechaFinal}${lineaNegocioId ? `&lineaNegocioId=${lineaNegocioId}` : ''}`;
    const [roData, cuentas] = await Promise.all([chipaxGetAll(`/ro-datos?${qs}`), getChipaxCuentas()]);
    const egresos = (roData.data || roData || []).filter(r => r.tipoMovimiento === 'Egreso');

    // Log estructura de un egreso para diagnóstico (solo una vez)
    if (egresos.length > 0) {
      const sample = egresos[0];
      console.log('[ro-datos] campos egreso sample:', JSON.stringify({
        periodo: sample.periodo, fecha: sample.fecha, fechaClasificacion: sample.fechaClasificacion,
        montoNeto: sample.montoNeto, montoAsignado: sample.montoAsignado, tipoMovimiento: sample.tipoMovimiento
      }));
    }

    // Agrupar por categoria (padre) → subcategoria → periodo → suma montoTotal abs
    const grouped = {}; // { categoria: { sub: { periodo: monto } } }
    egresos.forEach(r => {
      const cuenta = cuentas[r.cuentaId] || {};
      const sub    = cuenta.nombre || 'Sin clasificar';
      const cat    = cuenta.padre  || 'Otros';
      // Chipax agrupa por fechaClasificacion (la fecha que el usuario asigna manualmente)
      const per    = r.fechaClasificacion?.slice(0, 7) || r.periodo || r.fecha?.slice(0, 7) || 'N/A';
      // Filtrar períodos fuera del rango solicitado
      if (!per.startsWith(fechaInicial.slice(0, 4)) && !per.startsWith(fechaFinal.slice(0, 4))) return;
      const monto  = Math.abs(r.montoAsignado || r.montoNeto || 0);
      if (!grouped[cat]) grouped[cat] = {};
      if (!grouped[cat][sub]) grouped[cat][sub] = {};
      grouped[cat][sub][per] = (grouped[cat][sub][per] || 0) + monto;
    });

    const result = { grouped, raw: egresos };
    chipaxROCache[cacheKey] = { data: result, cachedAt: Date.now() };
    // Guardar en Firestore para uso de "Todos los locales"
    if (lineaNegocioId && fechaInicial) {
      const year = fechaInicial.slice(0, 4);
      db.collection('eerr_chipax_cache').doc(`${lineaNegocioId}_${year}_v3`).set({ grouped, savedAt: Date.now() }).catch(() => {});
    }
    res.json(result);
  } catch(e) {
    console.error('chipax ro-datos:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// GET /api/chipax/ro-datos-todos?year=YYYY — lee de Firestore (guardado al cargar cada local)
app.get('/api/chipax/ro-datos-todos', requireAuth, async (req, res) => {
  const { year } = req.query;
  if (!year) return res.status(400).json({ error: 'Falta year' });
  try {
    const mappingSnap = await db.collection('settings').doc('chipax_mapping').get();
    const mapping     = mappingSnap.exists ? mappingSnap.data() : {};
    const lineasIds   = [...new Set(Object.values(mapping).map(v => v?.lineaNegocioId).filter(Boolean))];
    if (!lineasIds.length) return res.json({ grouped: {} });

    // Leer caché de Firestore para cada linea (guardado al cargar cada local individualmente)
    const snapshots = await Promise.all(
      lineasIds.map(lid => db.collection('eerr_chipax_cache').doc(`${lid}_${year}_v3`).get())
    );

    const mergedGrouped = {};
    let lineasConDatos = 0;
    snapshots.forEach((snap, i) => {
      if (!snap.exists) { console.log(`[ro-datos-todos] linea ${lineasIds[i]} sin cache en Firestore`); return; }
      lineasConDatos++;
      const grp = snap.data().grouped || {};
      Object.entries(grp).forEach(([cat, subs]) => {
        if (!mergedGrouped[cat]) mergedGrouped[cat] = {};
        Object.entries(subs).forEach(([sub, periodos]) => {
          if (!mergedGrouped[cat][sub]) mergedGrouped[cat][sub] = {};
          Object.entries(periodos).forEach(([per, val]) => {
            mergedGrouped[cat][sub][per] = (mergedGrouped[cat][sub][per] || 0) + val;
          });
        });
      });
    });

    console.log(`[ro-datos-todos] ${lineasConDatos}/${lineasIds.length} lineas con datos en Firestore`);
    res.json({ grouped: mergedGrouped, lineasConDatos, lineasTotal: lineasIds.length });
  } catch(e) {
    console.error('chipax ro-datos-todos:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ── EERR Google Sheets ────────────────────────────────────
async function getEerrSheetRows(sheetName) {
  if (!GOOGLE_SA) throw new Error('GOOGLE_SERVICE_ACCOUNT no configurada');
  const auth  = new GoogleAuth({ credentials: GOOGLE_SA, scopes: ['https://www.googleapis.com/auth/spreadsheets.readonly'] });
  const token = await auth.getAccessToken();
  const url   = `https://sheets.googleapis.com/v4/spreadsheets/${MONACO_EERR_SHEET_ID}/values/${encodeURIComponent(sheetName + '!A:M')}`;
  const resp  = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
  if (!resp.ok) throw new Error(`Sheets error ${resp.status}: ${await resp.text()}`);
  const data  = await resp.json();
  return data.values || [];
}

// ── Ventas Google Sheets ──────────────────────────────────
async function getVentasSheetRows(sheetName) {
  if (!GOOGLE_SA) throw new Error('GOOGLE_SERVICE_ACCOUNT no configurada');
  const auth  = new GoogleAuth({ credentials: GOOGLE_SA, scopes: ['https://www.googleapis.com/auth/spreadsheets.readonly'] });
  const token = await auth.getAccessToken();
  const url   = `https://sheets.googleapis.com/v4/spreadsheets/${VENTAS_SHEET_ID}/values/${encodeURIComponent(sheetName + '!A:L')}`;
  const resp  = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
  if (!resp.ok) throw new Error(`Sheets ventas error ${resp.status}: ${await resp.text()}`);
  const data  = await resp.json();
  return data.values || [];
}

// GET /api/ventas-sheets/tabs — lista las pestañas del archivo de ventas
app.get('/api/ventas-sheets/tabs', requireAuth, async (req, res) => {
  try {
    if (!GOOGLE_SA) throw new Error('GOOGLE_SERVICE_ACCOUNT no configurada');
    const auth  = new GoogleAuth({ credentials: GOOGLE_SA, scopes: ['https://www.googleapis.com/auth/spreadsheets.readonly'] });
    const token = await auth.getAccessToken();
    const url   = `https://sheets.googleapis.com/v4/spreadsheets/${VENTAS_SHEET_ID}`;
    const resp  = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
    if (!resp.ok) throw new Error(`Sheets error ${resp.status}`);
    const data  = await resp.json();
    const tabs  = (data.sheets || []).map(s => s.properties.title);
    res.json({ tabs });
  } catch(e) {
    res.status(500).json({ error: e.message });
  }
});

// GET /api/ventas-sheets?sheet=Ventas Monaco Maitencillo
app.get('/api/ventas-sheets', requireAuth, async (req, res) => {
  const sheetName = req.query.sheet;
  if (!sheetName) return res.status(400).json({ error: 'Falta parámetro sheet' });
  try {
    const rows = await getVentasSheetRows(sheetName);
    if (rows.length === 0) return res.json({ headers: [], rows: [] });
    const [headers, ...dataRows] = rows;
    const result = dataRows.map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i] || ''; });
      return obj;
    });
    res.json({ sheet: sheetName, total: result.length, headers, rows: result });
  } catch (e) {
    console.error('ventas-sheets error:', e);
    res.status(500).json({ error: e.message });
  }
});

// GET /api/receta-detalle?nombre=Hamburguesa Juicy Lucy
app.get('/api/receta-detalle', requireAuth, async (req, res) => {
  const nombre = (req.query.nombre || '').trim().toLowerCase();
  if (!nombre) return res.status(400).json({ error: 'nombre requerido' });
  try {
    const [rSnap, pSnap, iSnap, restSnap, priceSnap] = await Promise.all([
      db.collection('recipes').get(),
      db.collection('preparations').get(),
      db.collection('products').get(),
      db.collection('restaurants').get(),
      db.collection('product_price_history').get()
    ]);

    // Build latest price map (same as /api/inv/products)
    const latestPriceMap = {};
    priceSnap.docs.forEach(d => {
      const { productId, mes, precio } = d.data();
      if (!productId) return;
      if (!latestPriceMap[productId] || mes > latestPriceMap[productId].mes)
        latestPriceMap[productId] = { mes, precio };
    });

    const preparations = pSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    const ingMap = Object.fromEntries(iSnap.docs.map(d => {
      const data = d.data();
      return [d.id, { id: d.id, ...data, costPerUnit: latestPriceMap[d.id]?.precio ?? data.costPerUnit ?? 0 }];
    }));
    const restMap = Object.fromEntries(restSnap.docs.map(d => [d.id, d.data().name]));

    const recipe = rSnap.docs.map(d => ({ id: d.id, ...d.data() }))
      .find(r => (r.name || '').toLowerCase() === nombre);
    if (!recipe) return res.status(404).json({ error: 'Receta no encontrada' });

    // Mirror frontend calcPrepCost exactly (including merma)
    function calcPrepCostSrv(prep) {
      if (!prep) return 0;
      const items = (prep.ingredients || []).filter(i => i.quantity > 0);
      let cost = 0;
      items.forEach(item => {
        if (item.type === 'preparation') {
          const sub = preparations.find(p => p.id === item.preparationId || p.name === item.name);
          cost += calcPrepCostSrv(sub) * (item.quantity || 0);
        } else {
          const prod = ingMap[item.productId] || Object.values(ingMap).find(p => p.name === item.name);
          cost += (prod?.costPerUnit || 0) * (item.quantity || 0);
        }
      });
      if (prep.esPromedio && items.length > 1) cost /= items.length;
      const agua = prep.rendimientoAgua || 0;
      const aire = prep.rendimientoAire || 0;
      const merma = prep.merma || 0;
      if (agua > 0) cost /= (1 + agua / 100);
      if (aire > 0) cost /= (1 + aire / 100);
      if (merma > 0 && merma < 100) cost /= (1 - merma / 100);
      const porciones = prep.porciones > 1 ? prep.porciones : 1;
      return porciones > 1 ? cost / porciones : cost;
    }

    function calcRecipeCostSrv(r) {
      const items = (r.ingredients || []).filter(i => i.quantity > 0);
      let cost = 0;
      items.forEach(item => {
        if (item.type === 'preparation') {
          const prep = preparations.find(p => p.id === item.preparationId || p.name === item.name);
          cost += calcPrepCostSrv(prep) * (item.quantity || 0);
        } else {
          const prod = ingMap[item.productId] || Object.values(ingMap).find(p => p.name === item.name);
          cost += (prod?.costPerUnit || 0) * (item.quantity || 0);
        }
      });
      if (r.esPromedio && items.length > 1) cost /= items.length;
      const agua = r.rendimientoAgua || 0;
      const aire = r.rendimientoAire || 0;
      const merma = r.merma || 0;
      if (agua > 0) cost /= (1 + agua / 100);
      if (aire > 0) cost /= (1 + aire / 100);
      if (merma > 0 && merma < 100) cost /= (1 - merma / 100);
      const porciones = r.porciones > 1 ? r.porciones : 1;
      return porciones > 1 ? cost / porciones : cost;
    }

    function resolveItems(items) {
      return (items || []).filter(i => i.quantity > 0).map(item => {
        if (item.type === 'preparation') {
          const prep = preparations.find(p => p.id === item.preparationId || p.name === item.name);
          const costoPrep = calcPrepCostSrv(prep);
          return { nombre: item.name, tipo: 'preparacion', cantidad: item.quantity, unit: prep?.unit || 'u', costoPorUnidad: costoPrep, costoTotal: costoPrep * item.quantity };
        } else {
          const prod = ingMap[item.productId] || Object.values(ingMap).find(p => p.name === item.name);
          return { nombre: item.name, tipo: 'ingrediente', cantidad: item.quantity, unit: prod?.unit || '—', costoPorUnidad: prod?.costPerUnit || 0, costoTotal: (prod?.costPerUnit || 0) * item.quantity };
        }
      });
    }

    const cost = calcRecipeCostSrv(recipe);
    const sellingPrices = recipe.sellingPrices || {};
    const restaurantIds = recipe.restaurantIds || [];
    const locales = restaurantIds.map(id => {
      const precio = sellingPrices[id] || recipe.sellingPrice || 0;
      const net    = precio > 0 ? precio / 1.19 : 0;
      return { id, nombre: restMap[id] || id, precio, margen: net > 0 ? Math.round((net - cost) / net * 100) : null };
    });
    if (locales.length === 0 && recipe.restaurantName) {
      const precio = recipe.sellingPrice || 0;
      const net    = precio > 0 ? precio / 1.19 : 0;
      locales.push({ nombre: recipe.restaurantName, precio, margen: net > 0 ? Math.round((net - cost) / net * 100) : null });
    }

    res.json({
      nombre: recipe.name, categoria: recipe.category || '—',
      costo: Math.round(cost), porciones: recipe.porciones || 1,
      locales, ingredientes: resolveItems(recipe.ingredients)
    });
  } catch (e) {
    console.error('receta-detalle error:', e);
    res.status(500).json({ error: e.message });
  }
});

// ── Márgenes: historial de margen por receta ─────────────
// Solo lectura. Reconstruye el costo de cada mes con product_price_history (último precio registrado ≤ mes).
// Usa la receta y el precio de venta ACTUALES. La usan la pantalla de Márgenes y el MCP.
async function historialMargen({ recipeId, nombre, restaurantId, desde, hasta } = {}) {
  const errorDe = msg => { const e = new Error(msg); e.status = 400; return e; };
  // Meses como número correlativo, para no depender de la zona horaria
  const aNum = m => {
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(m)) throw errorDe('Los meses deben tener formato AAAA-MM');
    return Number(m.slice(0, 4)) * 12 + Number(m.slice(5)) - 1;
  };
  const aMes = n => `${Math.floor(n / 12)}-${String(n % 12 + 1).padStart(2, '0')}`;
  const fin = aNum(hasta || new Date().toLocaleDateString('en-CA', { timeZone: 'America/Santiago' }).slice(0, 7));
  const ini = desde ? aNum(desde) : fin - 11;
  if (ini > fin) throw errorDe('"desde" no puede ser posterior a "hasta"');
  if (fin - ini >= 36) throw errorDe('El rango máximo es de 36 meses');
  const meses = Array.from({ length: fin - ini + 1 }, (_, i) => aMes(ini + i));

  const [rSnap, pSnap, iSnap, priceSnap, restSnap] = await Promise.all([
    db.collection('recipes').get(),
    db.collection('preparations').get(),
    db.collection('products').get(),
    db.collection('product_price_history').get(),
    db.collection('restaurants').get()
  ]);

  const hist = {}; // productId → [{ mes, precio }] ascendente
  priceSnap.docs.forEach(d => {
    const { productId, mes, precio } = d.data();
    if (!productId || !mes || precio == null) return;
    (hist[productId] ||= []).push({ mes, precio: Number(precio) || 0 });
  });
  Object.values(hist).forEach(a => a.sort((x, y) => x.mes.localeCompare(y.mes)));

  const indexar = docs => {
    const porId = new Map(), porNombre = new Map();
    docs.forEach(d => {
      const o = { id: d.id, ...d.data() };
      porId.set(d.id, o);
      if (o.name && !porNombre.has(o.name)) porNombre.set(o.name, o);
    });
    return (id, name) => porId.get(id) || porNombre.get(name);
  };
  const buscarInsumo = indexar(iSnap.docs);
  const buscarPrep   = indexar(pSnap.docs);
  const restMap = Object.fromEntries(restSnap.docs.map(d => [d.id, d.data().name]));

  function precioEnMes(prod, mes, faltantes) {
    const a = hist[prod.id];
    if (!a) { faltantes.add(prod.name || prod.id); return Number(prod.costPerUnit) || 0; }
    let v = null;
    for (const e of a) { if (e.mes > mes) break; v = e.precio; }
    if (v === null) { faltantes.add(prod.name || prod.id); v = a[0].precio; }
    return v;
  }

  // Misma lógica que calcPrepCost / calcRecipeCost de la pantalla de Márgenes, con el precio de cada mes
  function costoEnMes(obj, mes, faltantes, nivel = 0) {
    if (!obj || nivel > 10) return 0;
    const items = (obj.ingredients || []).filter(i => i.quantity > 0);
    let cost = 0;
    for (const item of items) {
      if (item.type === 'preparation') {
        const prep = buscarPrep(item.preparationId, item.name);
        if (!prep) faltantes.add(item.name || 'Preparación eliminada');
        cost += costoEnMes(prep, mes, faltantes, nivel + 1) * item.quantity;
      } else {
        const prod = buscarInsumo(item.productId, item.name);
        if (!prod) faltantes.add(item.name || 'Insumo eliminado');
        else cost += precioEnMes(prod, mes, faltantes) * item.quantity;
      }
    }
    if (obj.esPromedio && items.length > 1) cost /= items.length;
    if (obj.rendimientoAgua > 0) cost /= (1 + obj.rendimientoAgua / 100);
    if (obj.rendimientoAire > 0) cost /= (1 + obj.rendimientoAire / 100);
    if (obj.merma > 0 && obj.merma < 100) cost /= (1 - obj.merma / 100);
    return obj.porciones > 1 ? cost / obj.porciones : cost;
  }

  const localesDe = r => (r.restaurantIds?.length ? r.restaurantIds : [r.restaurantId]).filter(Boolean);
  const redondear = n => Math.round(n * 10) / 10;
  let recipes = rSnap.docs.map(d => ({ id: d.id, ...d.data() }));
  if (recipeId)     recipes = recipes.filter(r => r.id === recipeId);
  if (nombre)       recipes = recipes.filter(r => (r.name || '').toLowerCase().includes(nombre.toLowerCase()));
  if (restaurantId) recipes = recipes.filter(r => localesDe(r).includes(restaurantId));

  const recetas = recipes.map(r => {
    const conPrecios = Object.values(r.sellingPrices || {}).some(v => v > 0);
    const locales = localesDe(r).filter(id => !restaurantId || id === restaurantId);
    const serie = meses.map(mes => {
      const faltantes = new Set();
      const costo = costoEnMes(r, mes, faltantes);
      return {
        mes, costo: Math.round(costo),
        locales: locales.map(id => {
          const precioVenta = Number(conPrecios ? r.sellingPrices[id] : r.sellingPrice) || 0;
          const neto = precioVenta / 1.19;
          return {
            restaurantId: id, restaurante: restMap[id] || id, precioVenta,
            margenPct: neto > 0 ? redondear((neto - costo) / neto * 100) : null,
            costoPct:  neto > 0 ? redondear(costo / neto * 100) : null
          };
        }),
        insumosSinPrecioEnMes: [...faltantes]
      };
    });
    const c0 = serie[0].costo, cN = serie[serie.length - 1].costo;
    return { recipeId: r.id, nombre: r.name, categoria: r.category || r.categoria || null, variacionCostoPct: c0 > 0 ? redondear((cN - c0) / c0 * 100) : null, serie };
  });
  recetas.sort((a, b) => Math.abs(b.variacionCostoPct || 0) - Math.abs(a.variacionCostoPct || 0));
  return { desde: meses[0], hasta: meses[meses.length - 1], meses, recetas };
}

// GET /api/recipes/margin-history?desde=AAAA-MM&hasta=AAAA-MM[&recipeId=][&restaurantId=]
app.get('/api/recipes/margin-history', requireAuth, async (req, res) => {
  try {
    // Los compradores del portal también tienen token válido: aquí solo entran usuarios del admin
    const user = await db.collection('users').doc(req.uid).get();
    if (!user.exists) return res.status(403).json({ error: 'Sin permisos' });
    const { recipeId, restaurantId, desde, hasta } = req.query;
    res.json(await historialMargen({ recipeId, restaurantId, desde, hasta }));
  } catch (e) {
    if (!e.status) console.error('margin-history error:', e);
    res.status(e.status || 500).json({ error: e.message });
  }
});

// GET /api/recetas-margenes — returns { nombre → { margen, costo, sellingPrices } } for all recipes
app.get('/api/recetas-margenes', requireAuth, async (req, res) => {
  try {
    const [rSnap, pSnap, iSnap, priceSnap, restSnap] = await Promise.all([
      db.collection('recipes').get(),
      db.collection('preparations').get(),
      db.collection('products').get(),
      db.collection('product_price_history').get(),
      db.collection('restaurants').get()
    ]);
    const latestPriceMap = {};
    priceSnap.docs.forEach(d => {
      const { productId, mes, precio } = d.data();
      if (!productId) return;
      if (!latestPriceMap[productId] || mes > latestPriceMap[productId].mes) latestPriceMap[productId] = { mes, precio };
    });
    const preparations = pSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    const ingMap = Object.fromEntries(iSnap.docs.map(d => {
      const data = d.data();
      return [d.id, { id: d.id, ...data, costPerUnit: latestPriceMap[d.id]?.precio ?? data.costPerUnit ?? 0 }];
    }));
    const restMap = Object.fromEntries(restSnap.docs.map(d => [d.id, d.data().name]));

    function cpc(prep) {
      if (!prep) return 0;
      const items = (prep.ingredients || []).filter(i => i.quantity > 0);
      let c = 0;
      items.forEach(i => {
        if (i.type === 'preparation') { const s = preparations.find(p => p.id === i.preparationId || p.name === i.name); c += cpc(s) * (i.quantity || 0); }
        else { const p = ingMap[i.productId] || Object.values(ingMap).find(p => p.name === i.name); c += (p?.costPerUnit || 0) * (i.quantity || 0); }
      });
      if (prep.esPromedio && items.length > 1) c /= items.length;
      const agua = prep.rendimientoAgua || 0, aire = prep.rendimientoAire || 0, merma = prep.merma || 0;
      if (agua > 0) c /= (1 + agua / 100); if (aire > 0) c /= (1 + aire / 100);
      if (merma > 0 && merma < 100) c /= (1 - merma / 100);
      const por = prep.porciones > 1 ? prep.porciones : 1;
      return por > 1 ? c / por : c;
    }

    function crc(r) {
      const items = (r.ingredients || []).filter(i => i.quantity > 0);
      let c = 0;
      items.forEach(i => {
        if (i.type === 'preparation') { const pr = preparations.find(p => p.id === i.preparationId || p.name === i.name); c += cpc(pr) * (i.quantity || 0); }
        else { const p = ingMap[i.productId] || Object.values(ingMap).find(p => p.name === i.name); c += (p?.costPerUnit || 0) * (i.quantity || 0); }
      });
      if (r.esPromedio && items.length > 1) c /= items.length;
      const agua = r.rendimientoAgua || 0, aire = r.rendimientoAire || 0, merma = r.merma || 0;
      if (agua > 0) c /= (1 + agua / 100); if (aire > 0) c /= (1 + aire / 100);
      if (merma > 0 && merma < 100) c /= (1 - merma / 100);
      const por = r.porciones > 1 ? r.porciones : 1;
      return por > 1 ? c / por : c;
    }

    const result = {};
    rSnap.docs.forEach(d => {
      const r = { id: d.id, ...d.data() };
      const cost = crc(r);
      const sellingPrices = r.sellingPrices || {};
      const restaurantIds = r.restaurantIds || [];
      const locales = restaurantIds.map(id => {
        const precio = sellingPrices[id] || r.sellingPrice || 0;
        const net = precio > 0 ? precio / 1.19 : 0;
        return { nombre: restMap[id] || id, precio, margen: net > 0 ? Math.round((net - cost) / net * 100) : null };
      });
      if (locales.length === 0 && r.sellingPrice) {
        const net = r.sellingPrice / 1.19;
        locales.push({ nombre: r.restaurantName || '—', precio: r.sellingPrice, margen: Math.round((net - cost) / net * 100) });
      }
      result[r.name] = { costo: Math.round(cost), locales };
    });
    res.json(result);
  } catch(e) { console.error('recetas-margenes error:', e); res.status(500).json({ error: e.message }); }
});

const MESES_ES = { enero:1,febrero:2,marzo:3,abril:4,mayo:5,junio:6,julio:7,agosto:8,septiembre:9,octubre:10,noviembre:11,diciembre:12 };

// Parsear monto chileno: "1.234.567" → 1234567
function parseMontoSheet(v) {
  if (!v) return 0;
  let s = String(v).trim().replace(/[$\s]/g,'');
  if (s.includes(',')) s = s.replace(/\./g,'').replace(',','.');
  else if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g,'');
  return Math.abs(Number(s.replace(/[^0-9.-]/g,'')) || 0);
}

// GET /api/eerr/efectivo-pagado?localName=X&year=Y
app.get('/api/eerr/efectivo-pagado', requireAuth, async (req, res) => {
  const { localName, year } = req.query;
  try {
    const rows = await getEerrSheetRows('Efectivo Pagado');
    if (!rows.length) return res.json({});
    const headers = rows[0].map(h => (h||'').trim());
    const iMes    = headers.indexOf('Mes Correspondiente');
    const iLocal  = headers.indexOf('LOCAL');
    const iTipo   = headers.indexOf('TIPO GASTO');
    const iMonto  = headers.indexOf('MONTO');
    const iYear   = headers.indexOf('AÑO');

    // grouped: { tipoGasto: { 'YYYY-MM': monto } }
    const grouped = {};
    rows.slice(1).forEach(row => {
      const rowYear = String(row[iYear] || '').trim();
      if (year && rowYear !== String(year)) return;
      const mesStr  = (row[iMes] || '').trim().toLowerCase();
      const mesNum  = MESES_ES[mesStr];
      if (!mesNum) return;
      const periodo = `${rowYear}-${String(mesNum).padStart(2,'0')}`;
      const tipo    = (row[iTipo] || '').trim() || 'Sin clasificar';
      const monto   = parseMontoSheet(row[iMonto]);
      if (!monto) return;

      // LOCAL puede ser múltiple "A / B / C"
      const localesRaw = (row[iLocal] || '').split('/').map(l => l.trim()).filter(Boolean);
      if (!localesRaw.length) return;

      // Filtrar por localName si se especifica
      const normLocal = s => s.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');
      const matching  = localName
        ? localesRaw.filter(l => normLocal(l).includes(normLocal(localName)) || normLocal(localName).includes(normLocal(l)))
        : localesRaw;
      if (localName && !matching.length) return;

      const montoPorLocal = monto / localesRaw.length;
      if (!grouped[tipo]) grouped[tipo] = {};
      grouped[tipo][periodo] = (grouped[tipo][periodo] || 0) + montoPorLocal;
    });

    res.json(grouped);
  } catch(e) {
    console.error('eerr efectivo-pagado:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// GET /api/eerr/scotiabank?localName=X&year=Y
app.get('/api/eerr/scotiabank', requireAuth, async (req, res) => {
  const { localName, year } = req.query;
  try {
    const rows = await getEerrSheetRows('Scotiabank');
    if (!rows.length) return res.json({});
    const headers = rows[0].map(h => (h||'').trim());
    const iFiltro = headers.indexOf('FILTRO');
    const iCargos = headers.indexOf('Cargos (CLP)');
    const iMes    = headers.indexOf('Mes Correspondiente');
    const iLocal  = headers.indexOf('LOCAL');
    const iTipo   = headers.indexOf('TIPO GASTO');
    const iYear   = headers.indexOf('AÑO');

    const grouped = {};
    rows.slice(1).forEach(row => {
      // Solo filas sin FILTRO y con cargo
      const filtro = (row[iFiltro] || '').trim();
      if (filtro) return; // tiene valor en FILTRO → excluir
      const cargo = parseMontoSheet(row[iCargos]);
      if (!cargo) return; // sin cargo → excluir

      const rowYear = String(row[iYear] || '').trim();
      if (year && rowYear !== String(year)) return;
      const mesStr  = (row[iMes] || '').trim().toLowerCase();
      const mesNum  = MESES_ES[mesStr];
      if (!mesNum) return;
      const periodo = `${rowYear}-${String(mesNum).padStart(2,'0')}`;
      const tipo    = (row[iTipo] || '').trim() || 'Sin clasificar';
      const local   = (row[iLocal] || '').trim();

      const normLocal = s => s.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');
      if (localName && !normLocal(local).includes(normLocal(localName)) && !normLocal(localName).includes(normLocal(local))) return;
      if (!local && localName) return;

      if (!grouped[tipo]) grouped[tipo] = {};
      grouped[tipo][periodo] = (grouped[tipo][periodo] || 0) + cargo;
    });

    res.json(grouped);
  } catch(e) {
    console.error('eerr scotiabank:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// GET /api/eerr/config
app.get('/api/eerr/config', requireAuth, async (req, res) => {
  try {
    const snap = await db.collection('settings').doc('eerr_config').get();
    res.json(snap.exists ? snap.data() : { excluded: [] });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// PUT /api/eerr/config
app.put('/api/eerr/config', requireAuth, async (req, res) => {
  if (!await isEditor(req.uid)) return res.status(403).json({ error: 'Sin permisos' });
  try {
    const { excluded } = req.body;
    await db.collection('settings').doc('eerr_config').set({ excluded: excluded || [] });
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// GET /api/eerr/chipax-subs — todos los subs únicos de todas las lineas mapeadas
app.get('/api/eerr/chipax-subs', requireAuth, async (req, res) => {
  try {
    const mappingSnap = await db.collection('settings').doc('chipax_mapping').get();
    const mapping = mappingSnap.exists ? mappingSnap.data() : {};
    const lineasIds = [...new Set(Object.values(mapping).map(v => v?.lineaNegocioId).filter(Boolean))];
    if (!lineasIds.length) return res.json({ subs: [] });
    const year = new Date().getFullYear();
    const fechaInicial = `${year-1}-01-01`;
    const fechaFinal   = `${year}-12-31`;
    const allSubs = {}; // { cat: Set(subs) }
    await Promise.all(lineasIds.map(async lid => {
      try {
        const qs = `fechaInicial=${fechaInicial}&fechaFinal=${fechaFinal}&lineaNegocioId=${lid}`;
        const [roData, cuentas] = await Promise.all([chipaxGetAll(`/ro-datos?${qs}`), getChipaxCuentas()]);
        const egresos = (roData.data||roData||[]).filter(r => r.tipoMovimiento === 'Egreso');
        egresos.forEach(r => {
          const cuenta = cuentas[r.cuentaId] || {};
          const cat = cuenta.padre || cuenta.nombre || 'Sin categoría';
          const sub = cuenta.nombre || 'Sin subcategoría';
          if (!allSubs[cat]) allSubs[cat] = new Set();
          allSubs[cat].add(sub);
        });
      } catch(e) { /* skip */ }
    }));
    const subs = Object.entries(allSubs)
      .map(([cat, s]) => ({ cat, subs: [...s].sort() }))
      .sort((a,b) => a.cat.localeCompare(b.cat));
    res.json({ subs });
  } catch(e) {
    console.error('eerr chipax-subs:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// GET /api/eerr/gdd?year=Y
app.get('/api/eerr/gdd', requireAuth, async (req, res) => {
  const { year } = req.query;
  if (!year) return res.status(400).json({ error: 'year requerido' });
  try {
    const lines = {}; // { "GDD Cafetería Mónaco": { "2025-01": 608184, ... } }

    // 1. Leer hoja histórica "Guias de Despacho"
    const sheetRows = await getEerrSheetRows('Guias de Despacho');
    console.log('GDD sheet rows:', sheetRows.length, 'headers:', sheetRows[0]);
    if (sheetRows.length > 1) {
      const headers = sheetRows[0].map(h => (h||'').trim());
      const iLocal = headers.indexOf('Local');
      const iAnio  = headers.findIndex(h => /^a[ñn]o$/i.test(h));
      const iMes   = headers.indexOf('Mes');
      const iMonto = headers.indexOf('Monto');
      console.log('GDD header indices:', { iLocal, iAnio, iMes, iMonto });
      if (iLocal>=0 && iAnio>=0 && iMes>=0 && iMonto>=0) {
        sheetRows.slice(1).forEach(row => {
          const localName = (row[iLocal]||'').trim();
          const rowYear   = String(row[iAnio]||'').trim();
          const mes       = parseInt(row[iMes], 10);
          const monto     = parseMontoSheet(row[iMonto]);
          if (!localName || rowYear !== year || !mes || !monto) return;
          const period = `${year}-${String(mes).padStart(2,'0')}`;
          if (!lines[localName]) lines[localName] = {};
          lines[localName][period] = (lines[localName][period]||0) + monto;
        });
      }
    }

    // 2. Datos crudos de Firestore (el cliente calcula los totales con su lógica completa)
    const [gddSnap, prodSnap, prepSnap, priceSnap, restSnap] = await Promise.all([
      db.collection('gdd_records')
        .where('fecha', '>=', `${year}-01-01`)
        .where('fecha', '<=', `${year}-12-31`)
        .get(),
      db.collection('products').get(),
      db.collection('preparations').get(),
      db.collection('product_price_history').get(),
      db.collection('restaurants').get(),
    ]);

    res.json({
      sheetLines: lines,
      records:      gddSnap.docs.map(d => ({ id: d.id, ...d.data() })),
      products:     prodSnap.docs.map(d => ({ id: d.id, ...d.data() })),
      preparations: prepSnap.docs.map(d => ({ id: d.id, ...d.data() })),
      priceHistory: priceSnap.docs.map(d => ({ id: d.id, ...d.data() })),
      restaurants:  restSnap.docs.map(d => ({ id: d.id, ...d.data() })),
    });
  } catch(e) {
    console.error('eerr gdd:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ── GOKU: gastos semana (Chipax /compras = DTEs de compra) ─
app.get('/api/goku/gastos', requireAuth, async (req, res) => {
  const { from, to } = req.query;
  if (!from || !to) return res.status(400).json({ error: 'Faltan from y to' });
  try {
    // Paginate through all pages
    let allItems = [], page = 1;
    while (true) {
      const data = await chipaxGet(`/compras?fechaInicial=${from}&fechaFinal=${to}&page=${page}`);
      const items = data.items || [];
      allItems = allItems.concat(items);
      const { totalPages = 1, currentPage = 1 } = data.paginationAttributes || {};
      if (currentPage >= totalPages) break;
      page++;
    }

    // Log all items before filtering
    console.log(`GOKU gastos raw ${allItems.length} items:`);
    allItems.forEach(i => console.log(`  [${i.anulado ? 'ANULADO' : 'OK'}] ${i.razonSocial || 'Sin nombre'} | tipo:${i.tipo} | neto:${i.montoNeto} | fechaEmision:${i.fechaEmision} | estado:${i.estado}`));

    // NC types: 61 = Nota de Crédito electrónica, 56 = NC no electrónica
    // Chipax usa el campo "tipo" (no "tipoDocumento")
    const NC_TIPOS = [61, 56, '61', '56'];
    const isNC = (i) => NC_TIPOS.includes(i.tipo ?? i.tipoDocumento);

    // Exclude anulados
    const docs = allItems.filter(i => !i.anulado);

    // For NC documents, amount is NEGATIVE (reduces expense)
    const signedAmount = (i) => {
      const neto = i.montoNeto || 0;
      return isNC(i) ? -Math.abs(neto) : neto;
    };
    const signedIva = (i) => {
      const total = i.montoTotal || 0;
      return isNC(i) ? -Math.abs(total) : total;
    };

    const total    = docs.reduce((s, i) => s + signedAmount(i), 0);
    const totalIva = docs.reduce((s, i) => s + signedIva(i), 0);

    // Group by proveedor — NCs reduce the proveedor's total
    const byProveedor = {};
    docs.forEach(i => {
      const nombre = i.razonSocial || 'Sin nombre';
      byProveedor[nombre] = (byProveedor[nombre] || 0) + signedAmount(i);
    });

    // Count only facturas (not NCs) for display
    const nFacturas = docs.filter(i => !isNC(i)).length;

    console.log(`GOKU gastos ${from}→${to}: ${nFacturas} facturas, neto $${total.toLocaleString('es-CL')}`);
    res.json({ from, to, total, totalIva, count: nFacturas, byProveedor });
  } catch(e) {
    console.error('goku gastos error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ── GOKU CONFIG (clasificación de proveedores) ──────────────
app.get('/api/goku/config', requireAuth, async (req, res) => {
  try {
    const doc = await db.collection('settings').doc('goku').get();
    if (!doc.exists) return res.json({ categorias: {} });
    const data = doc.data();
    // migración del formato antiguo { insumos[], noInsumos[] } → { categorias{} }
    if (!data.categorias && (data.insumos || data.noInsumos)) {
      const categorias = {};
      (data.insumos  || []).forEach(p => { categorias[p] = 'insumo'; });
      (data.noInsumos|| []).forEach(p => { categorias[p] = 'otro'; });
      return res.json({ categorias });
    }
    res.json({ categorias: data.categorias || {} });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/goku/config', requireAuth, async (req, res) => {
  try {
    const { categorias = {} } = req.body;
    await db.collection('settings').doc('goku').set({ categorias }, { merge: false });
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── FLUJO DE CAJA PROYECTADO ────────────────────────────────

function flujoDocId(restaurantId, year) { return `${restaurantId}_${year}`; }
function flujoEmpty() {
  return { margen: 0, prevision: 0, transbankBruto: Array(12).fill(0), efectivo: Array(12).fill(0), gastos: [] };
}
async function flujoGet(restaurantId, year) {
  const doc = await db.collection('flujo_proyectado').doc(flujoDocId(restaurantId, year)).get();
  if (!doc.exists) return flujoEmpty();
  const d = doc.data();
  return {
    margen:         d.margen         || 0,
    prevision:      d.prevision      || 0,
    transbankBruto: d.transbankBruto || Array(12).fill(0),
    efectivo:       d.efectivo       || Array(12).fill(0),
    gastos:         d.gastos         || [],
    diasSemana:     d.diasSemana     || [],
  };
}
async function flujoSave(restaurantId, year, data) {
  await db.collection('flujo_proyectado').doc(flujoDocId(restaurantId, year)).set(data, { merge: true });
}

// GET histórico de cierres por restaurante (agrupa por año/mes) — DEBE ir antes de /:year
app.get('/api/flujo/:restaurantId/historico', requireAuth, async (req, res) => {
  try {
    const { restaurantId } = req.params;
    const cierres = await getCierresForRest(restaurantId);
    const byYear = {};
    cierres.forEach(c => {
      if (!c.fecha) return;
      const year  = c.fecha.slice(0, 4);
      const month = parseInt(c.fecha.slice(5, 7)) - 1;
      if (month < 0 || month > 11) return;
      if (!byYear[year]) byYear[year] = { transbank: Array(12).fill(0), efectivo: Array(12).fill(0) };
      byYear[year].transbank[month] += Number(c.transbank || 0);
      byYear[year].efectivo[month]  += Number(c.efectivo  || 0);
    });
    res.json({ byYear });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// GET datos completos
app.get('/api/flujo/:restaurantId/:year', requireAuth, async (req, res) => {
  try {
    res.json(await flujoGet(req.params.restaurantId, req.params.year));
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// PUT margen + prevision
app.put('/api/flujo/:restaurantId/:year/margen', requireAuth, async (req, res) => {
  try {
    const { margen, prevision, diasSemana } = req.body;
    const data = await flujoGet(req.params.restaurantId, req.params.year);
    data.margen      = Number(margen)    || 0;
    data.prevision   = Number(prevision) || 0;
    data.diasSemana  = Array.isArray(diasSemana) ? diasSemana.map(Number) : [];
    await flujoSave(req.params.restaurantId, req.params.year, data);
    res.json(data);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// PUT ingresos (transbankBruto + efectivo)
app.put('/api/flujo/:restaurantId/:year/ingresos', requireAuth, async (req, res) => {
  try {
    const { transbankBruto, efectivo } = req.body;
    const data = await flujoGet(req.params.restaurantId, req.params.year);
    data.transbankBruto = (transbankBruto || Array(12).fill(0)).map(Number);
    data.efectivo       = (efectivo       || Array(12).fill(0)).map(Number);
    await flujoSave(req.params.restaurantId, req.params.year, data);
    res.json(data);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// POST agregar gasto
app.post('/api/flujo/:restaurantId/:year/gastos', requireAuth, async (req, res) => {
  try {
    const { name, tipo, previred, montos } = req.body;
    if (!name) return res.status(400).json({ error: 'name requerido' });
    const data = await flujoGet(req.params.restaurantId, req.params.year);
    data.gastos.push({ id: randomUUID(), name, tipo: tipo || 'gasto', previred: !!previred, montos: (montos || Array(12).fill(0)).map(Number) });
    await flujoSave(req.params.restaurantId, req.params.year, data);
    res.json(data);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// PUT editar gasto
app.put('/api/flujo/:restaurantId/:year/gastos/:gastoId', requireAuth, async (req, res) => {
  try {
    const { name, tipo, previred, montos } = req.body;
    const data = await flujoGet(req.params.restaurantId, req.params.year);
    const g = data.gastos.find(x => x.id === req.params.gastoId);
    if (!g) return res.status(404).json({ error: 'Gasto no encontrado' });
    if (name)              g.name    = name;
    if (tipo)              g.tipo    = tipo;
    if (previred !== undefined) g.previred = !!previred;
    if (montos)            g.montos  = montos.map(Number);
    await flujoSave(req.params.restaurantId, req.params.year, data);
    res.json(data);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// DELETE gasto
app.delete('/api/flujo/:restaurantId/:year/gastos/:gastoId', requireAuth, async (req, res) => {
  try {
    const data = await flujoGet(req.params.restaurantId, req.params.year);
    data.gastos = data.gastos.filter(x => x.id !== req.params.gastoId);
    await flujoSave(req.params.restaurantId, req.params.year, data);
    res.json(data);
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── VEGETA ──────────────────────────────────────────────────

// GET config (items a calzar) por restaurant
app.get('/api/vegeta/items/:restaurantId', requireAuth, async (req, res) => {
  try {
    const doc = await db.collection('vegeta_config').doc(req.params.restaurantId).get();
    res.json({ items: doc.exists ? (doc.data().items || []) : [] });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// POST agregar ítem
app.post('/api/vegeta/items/:restaurantId', requireAuth, async (req, res) => {
  try {
    const { id, name, type, unit, gddKeyword } = req.body;
    if (!id || !name) return res.status(400).json({ error: 'id y name requeridos' });
    const ref = db.collection('vegeta_config').doc(req.params.restaurantId);
    const doc = await ref.get();
    const items = doc.exists ? (doc.data().items || []) : [];
    if (items.find(i => i.id === id)) return res.status(400).json({ error: 'Ítem ya existe' });
    items.push({ id, name, type: type || 'product', unit: unit || '', gddKeyword: gddKeyword || name });
    await ref.set({ items }, { merge: true });
    res.json({ ok: true, items });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// DELETE quitar ítem
app.delete('/api/vegeta/items/:restaurantId/:itemId', requireAuth, async (req, res) => {
  try {
    const ref = db.collection('vegeta_config').doc(req.params.restaurantId);
    const doc = await ref.get();
    const items = (doc.exists ? doc.data().items || [] : []).filter(i => i.id !== req.params.itemId);
    await ref.set({ items }, { merge: true });
    res.json({ ok: true, items });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// PATCH actualizar gddKeyword de un ítem
app.patch('/api/vegeta/items/:restaurantId/:itemId', requireAuth, async (req, res) => {
  try {
    const { gddKeyword } = req.body;
    const ref = db.collection('vegeta_config').doc(req.params.restaurantId);
    const doc = await ref.get();
    const items = doc.exists ? (doc.data().items || []) : [];
    const item = items.find(i => i.id === req.params.itemId);
    if (!item) return res.status(404).json({ error: 'Ítem no encontrado' });
    item.gddKeyword = gddKeyword || item.name;
    await ref.set({ items }, { merge: true });
    res.json({ ok: true, items });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Tolerancias centralizadas para estados Vegeta
const VEGETA_TOL = { OK: 5, ADVERTENCIA: 15 };

// Recorre el árbol de ingredientes de una receta/prep y devuelve { productId → qty } por 1 unidad de output
function vegetaFlattenIngs(recipeOrPrep, preparations, mult) {
  if (mult === undefined) mult = 1;
  const por = (recipeOrPrep.porciones > 1) ? recipeOrPrep.porciones : 1;
  const result = {};
  for (const item of (recipeOrPrep.ingredients || [])) {
    if (!(item.quantity > 0)) continue;
    const qty = item.quantity * mult / por;
    if (item.type === 'preparation') {
      const prep = preparations.find(p =>
        p.id === (item.preparationId || item.productId) || p.name === item.name
      );
      if (prep) {
        const sub = vegetaFlattenIngs(prep, preparations, qty);
        for (const [pid, q] of Object.entries(sub)) {
          result[pid] = (result[pid] || 0) + q;
        }
      }
    } else {
      const pid = item.productId;
      if (pid) result[pid] = (result[pid] || 0) + qty;
    }
  }
  return result;
}

// GET calce semana (extendido con consumo teórico, desviaciones, mermas)
app.get('/api/vegeta/calce/:restaurantId', requireAuth, async (req, res) => {
  try {
    const { restaurantId } = req.params;
    const { from, to } = req.query;
    if (!from || !to) return res.status(400).json({ error: 'from y to requeridos' });

    // 1. Config: items + sheetTab
    const cfgDoc = await db.collection('vegeta_config').doc(restaurantId).get();
    const cfgData = cfgDoc.exists ? cfgDoc.data() : {};
    const trackedItems = cfgData.items || [];
    const sheetTab = cfgData.sheetTab || null;
    if (!trackedItems.length) return res.json({
      from, to, results: [], sheetTab, ventasError: null, productosSinReceta: [],
      stockInicialDate: null, stockFinalDate: null, resumen: null
    });

    // 2. Cargar todo en paralelo
    const [recipesSnap, prepsSnap, invSnap, gddSnap, priceSnap, mermasSnap] = await Promise.all([
      db.collection('recipes').get(),
      db.collection('preparations').get(),
      db.collection('inventoryRecords').where('restaurantId', '==', restaurantId).get(),
      db.collection('gdd_records').where('restaurantId', '==', restaurantId).get(),
      db.collection('product_price_history').get(),
      db.collection('vegeta_mermas').where('restaurantId', '==', restaurantId).get()
    ]);

    const preparations = prepsSnap.docs.map(d => ({ id: d.id, ...d.data() }));
    const allRecipes   = recipesSnap.docs.map(d => ({ id: d.id, ...d.data() }));

    // Mapa de precio más reciente
    const latestPriceMap = {};
    priceSnap.docs.forEach(d => {
      const { productId, mes, precio } = d.data();
      if (!productId) return;
      if (!latestPriceMap[productId] || mes > latestPriceMap[productId].mes)
        latestPriceMap[productId] = { mes, precio };
    });

    // 3. Inventarios
    const allInv = invSnap.docs.map(d => ({ date: d.data().date, items: d.data().items || [] }))
      .filter(r => r.date).sort((a, b) => a.date.localeCompare(b.date));
    const invInicial = (() => { const a = allInv.filter(r => r.date <= from); return a.length ? a[a.length - 1] : null; })();
    const invFinal   = (() => { const a = allInv.filter(r => r.date <= to);   return a.length ? a[a.length - 1] : null; })();

    // 4. GDD del período
    const gddRecords = gddSnap.docs.map(d => d.data()).filter(r => r.fecha >= from && r.fecha <= to);

    // 5. Mermas registradas del período
    const mermasDelPeriodo = mermasSnap.docs.map(d => ({ id: d.id, ...d.data() }))
      .filter(m => m.fecha >= from && m.fecha <= to);

    // 6. Ventas del Google Sheets (si hay sheetTab configurado)
    let ventasRows = [], ventasError = null, productosSinReceta = [];
    if (sheetTab) {
      try {
        const rawRows = await getVentasSheetRows(sheetTab);
        if (rawRows.length > 1) {
          const [headers, ...dataRows] = rawRows;
          const fromDate = new Date(from + 'T00:00:00');
          const toDate   = new Date(to   + 'T23:59:59');
          ventasRows = dataRows.map(row => {
            const obj = {};
            headers.forEach((h, i) => { obj[h] = row[i] || ''; });
            return obj;
          }).filter(row => {
            if ((row['Cancelada'] || '').toLowerCase() === 'si') return false;
            const parts = (row['Creación'] || '').split(' ')[0].split('-');
            if (parts.length < 3) return false;
            const d = new Date(`${parts[2]}-${parts[1]}-${parts[0]}T00:00:00`);
            return d >= fromDate && d <= toDate;
          });
        }
      } catch(e) { ventasError = e.message; }
    }

    // 7. Conteo de unidades vendidas por nombre de producto
    const unitsSold = {};
    ventasRows.forEach(row => {
      const nombre = (row['Producto'] || '').trim();
      const qty = parseInt(row['Cantidad']) || 1;
      if (nombre) unitsSold[nombre] = (unitsSold[nombre] || 0) + qty;
    });

    // 8. Recetas activas en este local
    const recipesForRest = allRecipes.filter(r => {
      const rests = r.restaurantIds || (r.restaurantId ? [r.restaurantId] : []);
      return rests.includes(restaurantId);
    });
    productosSinReceta = Object.keys(unitsSold).filter(p => !recipesForRest.some(r => r.name === p));

    // 9. Consumo teórico por ingrediente vía traversal del árbol de recetas
    const consumoTeoricoPorIng = {}; // productId → qty total
    const detallePorIng = {};        // productId → [{ recipeName, units, qtyPerUnit, total }]
    for (const recipe of recipesForRest) {
      const units = unitsSold[recipe.name] || 0;
      if (units === 0) continue;
      const flattened = vegetaFlattenIngs(recipe, preparations, 1);
      for (const [pid, qtyPerUnit] of Object.entries(flattened)) {
        const total = qtyPerUnit * units;
        consumoTeoricoPorIng[pid] = (consumoTeoricoPorIng[pid] || 0) + total;
        if (!detallePorIng[pid]) detallePorIng[pid] = [];
        detallePorIng[pid].push({ recipeName: recipe.name, units, qtyPerUnit: +(qtyPerUnit.toFixed(5)), total: +(total.toFixed(5)) });
      }
    }

    // 10. Función de estado
    function calcEstado(r) {
      if (r.consumoReal == null || r.stockInicial == null || r.stockFinal == null) return 'sin-info';
      if (r.consumoTeorico == null) return sheetTab ? 'sin-receta' : 'sin-ventas';
      if (r.consumoTeorico === 0 && r.consumoReal === 0) return 'ok';
      if (r.consumoTeorico === 0) return 'revisar';
      if (r.consumoReal < 0) return 'revisar';
      const pct = Math.abs((r.consumoReal - r.consumoTeorico) / r.consumoTeorico * 100);
      if (pct <= VEGETA_TOL.OK)          return 'ok';
      if (pct <= VEGETA_TOL.ADVERTENCIA) return 'advertencia';
      return 'critico';
    }

    // 11. Construir resultado por ítem
    const results = trackedItems.map(item => {
      const keyword = (item.gddKeyword || item.name).toLowerCase();

      // Stock
      const siMatch = (invInicial?.items || []).find(i => i.productId === item.id);
      const stockInicial = siMatch != null ? Number(siMatch.quantity) : null;
      const sfMatch = (invFinal?.items || []).find(i => i.productId === item.id);
      const stockFinal = sfMatch != null ? Number(sfMatch.quantity) : null;

      // GDD
      let entradasGDD = 0;
      const gddMatches = [];
      gddRecords.forEach(record => {
        (record.items || []).forEach(gi => {
          const prod = (gi.producto || '').toLowerCase();
          if (prod.includes(keyword) || keyword.includes(prod.split(' ')[0])) {
            const cant = Number(gi.cantidad) || 0;
            entradasGDD += cant;
            if (cant > 0) gddMatches.push({ fecha: record.fecha, proveedor: record.proveedor, producto: gi.producto, cantidad: cant, unidad: gi.unidad });
          }
        });
      });

      const consumoReal = (stockInicial != null && stockFinal != null)
        ? +(stockInicial + entradasGDD - stockFinal).toFixed(3) : null;

      const consumoTeorico = consumoTeoricoPorIng[item.id] != null
        ? +(consumoTeoricoPorIng[item.id].toFixed(4)) : null;

      const costoPorUnidad = latestPriceMap[item.id]?.precio ?? null;

      const desviacion = (consumoReal != null && consumoTeorico != null)
        ? +(consumoReal - consumoTeorico).toFixed(4) : null;
      const desviacionPct = (desviacion != null && consumoTeorico > 0)
        ? +(desviacion / consumoTeorico * 100).toFixed(1) : null;
      const desviacionPesos = (desviacion != null && costoPorUnidad != null)
        ? Math.round(desviacion * costoPorUnidad) : null;

      const mermaRegistrada = mermasDelPeriodo
        .filter(m => m.productId === item.id)
        .reduce((s, m) => s + (Number(m.cantidad) || 0), 0);

      const desviacionNoExplicada = (desviacion != null)
        ? +(desviacion - mermaRegistrada).toFixed(4) : null;
      const desviacionNoExplicadaPesos = (desviacionNoExplicada != null && costoPorUnidad != null)
        ? Math.round(desviacionNoExplicada * costoPorUnidad) : null;

      // Recetas directamente vinculadas (para panel config)
      const linkedRecipes = [];
      allRecipes.forEach(recipe => {
        const rests = recipe.restaurantIds || (recipe.restaurantId ? [recipe.restaurantId] : []);
        if (!rests.includes(restaurantId)) return;
        const ing = (recipe.ingredients || []).find(i => i.productId === item.id || i.preparationId === item.id);
        if (ing) linkedRecipes.push({ id: recipe.id, name: recipe.name, type: 'recipe', quantity: ing.quantity || 0, unit: item.unit });
      });
      linkedRecipes.sort((a, b) => b.quantity - a.quantity);

      const row = { id: item.id, name: item.name, type: item.type, unit: item.unit,
        stockInicial, stockFinal, entradasGDD, consumoReal,
        consumoTeorico, costoPorUnidad,
        desviacion, desviacionPct, desviacionPesos,
        mermaRegistrada, desviacionNoExplicada, desviacionNoExplicadaPesos,
        gddMatches, linkedRecipes, ventasDetalle: detallePorIng[item.id] || [],
        nivelControl: item.nivelControl || 'normal' };

      row.estado = calcEstado(row);

      const advertencias = [];
      if (stockInicial == null) advertencias.push('Sin inventario inicial para el período');
      if (stockFinal == null)   advertencias.push('Sin inventario final para el período');
      if (costoPorUnidad == null) advertencias.push('Sin costo unitario registrado');
      if (consumoReal != null && consumoReal < 0) advertencias.push('Consumo real negativo');
      if (!sheetTab) advertencias.push('Sin hoja de ventas vinculada');
      row.advertencias = advertencias;

      return row;
    });

    // 12. Resumen general
    const withCosto = results.filter(r => r.costoPorUnidad != null);
    const costoTeorico = withCosto.reduce((s, r) => s + ((r.consumoTeorico || 0) * r.costoPorUnidad), 0);
    const costoReal    = withCosto.reduce((s, r) => s + ((r.consumoReal    || 0) * r.costoPorUnidad), 0);
    const desviacionTotal            = results.reduce((s, r) => s + (r.desviacionPesos || 0), 0);
    const mermaTotal                 = results.reduce((s, r) => s + r.mermaRegistrada * (r.costoPorUnidad || 0), 0);
    const desviacionNoExplicadaTotal = results.reduce((s, r) => s + (r.desviacionNoExplicadaPesos || 0), 0);
    const ingredientesConAlerta      = results.filter(r => r.estado === 'advertencia' || r.estado === 'critico').length;
    const pctEnRango = results.length > 0 ? Math.round(results.filter(r => r.estado === 'ok').length / results.length * 100) : 0;

    res.json({
      from, to, results, sheetTab, ventasError, productosSinReceta,
      stockInicialDate: invInicial?.date || null,
      stockFinalDate:   invFinal?.date   || null,
      resumen: {
        costoTeorico: Math.round(costoTeorico), costoReal: Math.round(costoReal),
        desviacionTotal: Math.round(desviacionTotal), mermaTotal: Math.round(mermaTotal),
        desviacionNoExplicadaTotal: Math.round(desviacionNoExplicadaTotal),
        ingredientesConAlerta, pctEnRango, totalIngredientes: results.length
      }
    });
  } catch(e) {
    console.error('vegeta calce error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// GET mermas del período
app.get('/api/vegeta/mermas/:restaurantId', requireAuth, async (req, res) => {
  try {
    const { from, to } = req.query;
    const snap = await db.collection('vegeta_mermas').where('restaurantId', '==', req.params.restaurantId).get();
    let mermas = snap.docs.map(d => ({ id: d.id, ...d.data() }));
    if (from) mermas = mermas.filter(m => m.fecha >= from);
    if (to)   mermas = mermas.filter(m => m.fecha <= to);
    mermas.sort((a, b) => b.fecha.localeCompare(a.fecha));
    res.json({ mermas });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// POST registrar merma
app.post('/api/vegeta/mermas/:restaurantId', requireAuth, async (req, res) => {
  try {
    const { productId, productName, cantidad, unidad, motivo, fecha, notas } = req.body;
    if (!productId || !(cantidad > 0) || !fecha) return res.status(400).json({ error: 'productId, cantidad y fecha requeridos' });
    const doc = await db.collection('vegeta_mermas').add({
      restaurantId: req.params.restaurantId,
      productId, productName: productName || '',
      cantidad: Number(cantidad), unidad: unidad || '',
      motivo: motivo || 'otro', fecha, notas: notas || '',
      creadoEn: admin.firestore.FieldValue.serverTimestamp()
    });
    res.json({ ok: true, id: doc.id });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// DELETE merma
app.delete('/api/vegeta/mermas/:restaurantId/:mermaId', requireAuth, async (req, res) => {
  try {
    await db.collection('vegeta_mermas').doc(req.params.mermaId).delete();
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// PATCH config general del local (sheetTab, etc.)
app.patch('/api/vegeta/config/:restaurantId', requireAuth, async (req, res) => {
  try {
    const { sheetTab } = req.body;
    await db.collection('vegeta_config').doc(req.params.restaurantId).set({ sheetTab: sheetTab || null }, { merge: true });
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// PATCH nivelControl de un ítem
app.patch('/api/vegeta/items/:restaurantId/:itemId/control', requireAuth, async (req, res) => {
  try {
    const { nivelControl } = req.body;
    const ref = db.collection('vegeta_config').doc(req.params.restaurantId);
    const doc = await ref.get();
    const items = doc.exists ? (doc.data().items || []) : [];
    const item = items.find(i => i.id === req.params.itemId);
    if (!item) return res.status(404).json({ error: 'Ítem no encontrado' });
    item.nivelControl = nivelControl || 'normal';
    await ref.set({ items }, { merge: true });
    res.json({ ok: true, items });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── RRHH ──────────────────────────────────────────────────────
// Trabajadores y liquidaciones: solo superadmin (datos personales y sueldos).
async function requireSuperadmin(req, res, next) {
  try { if (await isAdmin(req.uid)) return next(); res.status(403).json({ error: 'Solo el superadministrador puede ver RRHH' }); }
  catch (e) { res.status(500).json({ error: e.message }); }
}
app.get('/api/rrhh/employees', requireAuth, requireSuperadmin, async (req, res) => {
  try {
    const snap = await db.collection('rrhh_employees').orderBy('createdAt','desc').get();
    res.json({ employees: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/rrhh/employees', requireAuth, requireSuperadmin, async (req, res) => {
  try {
    const data = { ...req.body, createdAt: new Date().toISOString(), createdBy: req.email };
    const ref = await db.collection('rrhh_employees').add(data);
    res.json({ id: ref.id, ...data });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/rrhh/employees/:id', requireAuth, requireSuperadmin, async (req, res) => {
  try {
    const data = { ...req.body, updatedAt: new Date().toISOString(), updatedBy: req.email };
    await db.collection('rrhh_employees').doc(req.params.id).set(data, { merge: true });
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.delete('/api/rrhh/employees/:id', requireAuth, requireSuperadmin, async (req, res) => {
  try {
    await db.collection('rrhh_employees').doc(req.params.id).delete();
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/rrhh/liquidaciones', requireAuth, requireSuperadmin, async (req, res) => {
  try {
    const snap = await db.collection('rrhh_liquidaciones').orderBy('createdAt','desc').limit(200).get();
    res.json({ liquidaciones: snap.docs.map(d => ({ id: d.id, ...d.data() })) });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.post('/api/rrhh/liquidaciones', requireAuth, requireSuperadmin, async (req, res) => {
  try {
    const data = { ...req.body, createdAt: new Date().toISOString(), createdBy: req.email };
    const ref = await db.collection('rrhh_liquidaciones').add(data);
    res.json({ id: ref.id, ...data });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.delete('/api/rrhh/liquidaciones/:id', requireAuth, requireSuperadmin, async (req, res) => {
  try {
    await db.collection('rrhh_liquidaciones').doc(req.params.id).delete();
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── RRHH · HORARIOS (turnos por semana) ──────────────────────
// Colección rrhh_horarios, un doc por semana: id = lunes de la semana (YYYY-MM-DD).
// { semana, turnos: { [empId]: { [YYYY-MM-DD]: { restaurantId, entrada, salida, colacion } | { libre: true } } },
//   jornadas: { [empId]: '5x2' | '6x1' }, updatedAt, updatedBy }
// Acceso: ver horariosAcceso().
const HORARIO_SLOTS = (() => {
  const s = [];
  for (let m = 11 * 60 + 30; m <= 23 * 60 + 30; m += 30) s.push(String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0'));
  for (let m = 0; m <= 2 * 60; m += 30) s.push(String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0'));
  return s;
})();
const HORARIO_JORNADAS = ['', '5x2', '6x1'];

function horarioSemanaValida(semana) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(semana)) return false;
  const d = new Date(semana + 'T12:00:00Z');
  return !isNaN(d) && d.toISOString().slice(0, 10) === semana && d.getUTCDay() === 1;
}
function horarioDiasDeSemana(semana) {
  const base = new Date(semana + 'T12:00:00Z');
  return Array.from({ length: 7 }, (_, i) => new Date(base.getTime() + i * 86400000).toISOString().slice(0, 10));
}
// Acceso a Horarios: superadmin (todos los locales) o usuarios con el módulo "horarios",
// que ven solo los locales marcados en Usuarios (restaurantIds), aunque su rol sea admin.
async function horariosAcceso(uid) {
  const doc = await db.collection('users').doc(uid).get();
  if (!doc.exists) return null;
  const u = doc.data();
  const todos = u.role === 'superadmin';
  if (!todos && !(u.modules || []).includes('horarios')) return null;
  return { todos, restaurantIds: u.restaurantIds || [] };
}
async function requireHorarios(req, res, next) {
  try {
    const acc = await horariosAcceso(req.uid);
    if (!acc) return res.status(403).json({ error: 'No tienes acceso a Horarios' });
    req.horAcceso = acc; next();
  } catch (e) { res.status(500).json({ error: e.message }); }
}
const horPuedeLocal = (acc, restaurantId) => acc.todos || acc.restaurantIds.includes(restaurantId);
// Locales de un trabajador: el principal (restaurantId) más los adicionales (localesExtra), según su ficha
const horLocalesEmp = e => [...new Set([e.restaurantId, ...(Array.isArray(e.localesExtra) ? e.localesExtra : [])].filter(Boolean))];
const horPuedeEmp = (acc, e) => acc.todos || horLocalesEmp(e).some(id => horPuedeLocal(acc, id));

// Lista mínima de trabajadores para armar turnos (sin sueldos ni datos personales)
app.get('/api/rrhh/horarios-personal', requireAuth, requireHorarios, async (req, res) => {
  try {
    const [snap, restSnap] = await Promise.all([db.collection('rrhh_employees').get(), db.collection('restaurants').get()]);
    // color: posición en la lista completa, para que cada local tenga el mismo color para todos
    const locales = restSnap.docs.map((d, i) => ({ id: d.id, name: d.data().name || '', color: i })).filter(r => horPuedeLocal(req.horAcceso, r.id));
    const personal = snap.docs.map(d => ({ id: d.id, ...d.data() }))
      .filter(e => e.activo !== false && horPuedeEmp(req.horAcceso, e))
      .map(e => ({ id: e.id, nombre: e.nombre || '', cargo: e.cargo || '', locales: horLocalesEmp(e).filter(id => horPuedeLocal(req.horAcceso, id)), variosLocales: horLocalesEmp(e).length > 1 }));
    res.json({ personal, locales });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

app.get('/api/rrhh/horarios/:semana', requireAuth, requireHorarios, async (req, res) => {
  try {
    const { semana } = req.params;
    if (!horarioSemanaValida(semana)) return res.status(400).json({ error: 'Semana inválida (debe ser un lunes YYYY-MM-DD)' });
    const doc = await db.collection('rrhh_horarios').doc(semana).get();
    const data = doc.exists ? doc.data() : {};
    let turnos = data.turnos || {}, jornadas = data.jornadas || {};
    if (!req.horAcceso.todos) {
      const snap = await db.collection('rrhh_employees').get();
      const ok = new Set(snap.docs.filter(d => horPuedeEmp(req.horAcceso, d.data())).map(d => d.id));
      turnos = Object.fromEntries(Object.entries(turnos).filter(([k]) => ok.has(k)));
      jornadas = Object.fromEntries(Object.entries(jornadas).filter(([k]) => ok.has(k)));
    }
    res.json({ semana, turnos, jornadas, slots: HORARIO_SLOTS });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/rrhh/horarios/:semana/turno', requireAuth, requireHorarios, async (req, res) => {
  try {
    const { semana } = req.params;
    if (!horarioSemanaValida(semana)) return res.status(400).json({ error: 'Semana inválida' });
    const { empId, fecha, restaurantId, entrada, salida, colacion, libre, borrar } = req.body || {};
    if (!empId || typeof empId !== 'string' || !/^[A-Za-z0-9_-]{1,100}$/.test(empId)) return res.status(400).json({ error: 'Trabajador inválido' });
    if (!horarioDiasDeSemana(semana).includes(fecha)) return res.status(400).json({ error: 'La fecha no pertenece a esa semana' });
    const emp = await db.collection('rrhh_employees').doc(empId).get();
    if (!emp.exists) return res.status(404).json({ error: 'Trabajador no encontrado' });
    if (!horPuedeEmp(req.horAcceso, emp.data())) return res.status(403).json({ error: 'Ese trabajador es de un local al que no tienes acceso' });

    // Un turno puesto en un local ajeno no se puede pisar ni borrar
    const semDoc = await db.collection('rrhh_horarios').doc(semana).get();
    const actual = semDoc.exists ? semDoc.data().turnos?.[empId]?.[fecha] : null;
    if (actual?.restaurantId && !horPuedeLocal(req.horAcceso, actual.restaurantId)) return res.status(403).json({ error: 'Ese día ya tiene turno en otro local' });

    let valor;
    if (borrar) valor = admin.firestore.FieldValue.delete();
    else if (libre) valor = { libre: true };
    else {
      if (!restaurantId || typeof restaurantId !== 'string') return res.status(400).json({ error: 'Falta el local del turno' });
      if (!horPuedeLocal(req.horAcceso, restaurantId)) return res.status(403).json({ error: 'No tienes acceso a ese local' });
      if (!horLocalesEmp(emp.data()).includes(restaurantId)) return res.status(400).json({ error: 'El trabajador no tiene ese local en su ficha' });
      valor = { restaurantId };
      if (entrada || salida) {
        if (!HORARIO_SLOTS.includes(entrada) || !HORARIO_SLOTS.includes(salida)) return res.status(400).json({ error: 'Horario fuera del rango 11:30 – 02:00' });
        if (HORARIO_SLOTS.indexOf(salida) <= HORARIO_SLOTS.indexOf(entrada)) return res.status(400).json({ error: 'La salida debe ser después de la entrada' });
        // Colación en horas (no cuenta como trabajada)
        const col = colacion ?? 0;
        if (![0, 0.5, 1, 1.5, 2, 2.5, 3, 3.5, 4].includes(col)) return res.status(400).json({ error: 'Colación inválida' });
        if (col >= (HORARIO_SLOTS.indexOf(salida) - HORARIO_SLOTS.indexOf(entrada)) / 2) return res.status(400).json({ error: 'La colación no puede durar igual o más que el turno' });
        valor.entrada = entrada; valor.salida = salida; valor.colacion = col;
      }
    }
    const ref = db.collection('rrhh_horarios').doc(semana);
    await ref.set({ semana }, { merge: true });
    await ref.update(new admin.firestore.FieldPath('turnos', empId, fecha), valor, 'updatedAt', admin.firestore.FieldValue.serverTimestamp(), 'updatedBy', req.email || req.uid);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// Copia la semana anterior a esta semana para los trabajadores de un local, solo en los días vacíos.
app.post('/api/rrhh/horarios/:semana/copiar-anterior', requireAuth, requireHorarios, async (req, res) => {
  try {
    const { semana } = req.params;
    if (!horarioSemanaValida(semana)) return res.status(400).json({ error: 'Semana inválida' });
    const { restaurantId } = req.body || {};
    if (!restaurantId || typeof restaurantId !== 'string') return res.status(400).json({ error: 'Falta el local' });
    if (!horPuedeLocal(req.horAcceso, restaurantId)) return res.status(403).json({ error: 'No tienes acceso a ese local' });
    const anterior = new Date(new Date(semana + 'T12:00:00Z').getTime() - 7 * 86400000).toISOString().slice(0, 10);
    const [prevDoc, curDoc, empSnap] = await Promise.all([
      db.collection('rrhh_horarios').doc(anterior).get(),
      db.collection('rrhh_horarios').doc(semana).get(),
      db.collection('rrhh_employees').get(),
    ]);
    if (!prevDoc.exists) return res.json({ ok: true, copiados: 0 });
    const ok = new Set(empSnap.docs.filter(d => d.data().activo !== false && horLocalesEmp(d.data()).includes(restaurantId)).map(d => d.id));
    const prev = prevDoc.data(), cur = curDoc.exists ? curDoc.data() : {};
    const args = []; let copiados = 0;
    for (const [empId, dias] of Object.entries(prev.turnos || {})) {
      if (!ok.has(empId)) continue;
      for (const [fecha, t] of Object.entries(dias || {})) {
        if (t && t.restaurantId && t.restaurantId !== restaurantId) continue;
        const nueva = new Date(new Date(fecha + 'T12:00:00Z').getTime() + 7 * 86400000).toISOString().slice(0, 10);
        if (cur.turnos?.[empId]?.[nueva]) continue;
        args.push(new admin.firestore.FieldPath('turnos', empId, nueva), t); copiados++;
      }
    }
    for (const [empId, j] of Object.entries(prev.jornadas || {})) {
      if (ok.has(empId) && !cur.jornadas?.[empId]) args.push(new admin.firestore.FieldPath('jornadas', empId), j);
    }
    if (args.length) {
      const ref = db.collection('rrhh_horarios').doc(semana);
      await ref.set({ semana }, { merge: true });
      await ref.update(...args, 'updatedAt', admin.firestore.FieldValue.serverTimestamp(), 'updatedBy', req.email || req.uid);
    }
    res.json({ ok: true, copiados });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/rrhh/horarios/:semana/jornada', requireAuth, requireHorarios, async (req, res) => {
  try {
    const { semana } = req.params;
    if (!horarioSemanaValida(semana)) return res.status(400).json({ error: 'Semana inválida' });
    const { empId, jornada } = req.body || {};
    if (!empId || typeof empId !== 'string' || !/^[A-Za-z0-9_-]{1,100}$/.test(empId)) return res.status(400).json({ error: 'Trabajador inválido' });
    if (!HORARIO_JORNADAS.includes(jornada || '')) return res.status(400).json({ error: 'Jornada inválida' });
    const emp = await db.collection('rrhh_employees').doc(empId).get();
    if (!emp.exists) return res.status(404).json({ error: 'Trabajador no encontrado' });
    if (!horPuedeEmp(req.horAcceso, emp.data())) return res.status(403).json({ error: 'Ese trabajador es de un local al que no tienes acceso' });
    const ref = db.collection('rrhh_horarios').doc(semana);
    const path = new admin.firestore.FieldPath('jornadas', empId);
    await ref.set({ semana }, { merge: true });
    await ref.update(path, jornada ? jornada : admin.firestore.FieldValue.delete(), 'updatedAt', admin.firestore.FieldValue.serverTimestamp(), 'updatedBy', req.email || req.uid);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── CONTROL ING vs INVENTARIO ─────────────────────────────────────────────────

// Inventarios con items completos (para calce)
app.get('/api/ctrl/inventories/:restaurantId', requireAuth, async (req, res) => {
  try {
    const { restaurantId } = req.params;
    const snap = await db.collection('inventoryRecords')
      .where('restaurantId', '==', restaurantId)
      .orderBy('date', 'desc')
      .limit(60)
      .get();
    const inventories = snap.docs.map(d => ({
      id: d.id,
      date:          toDateStr(d.data().date),
      section:       d.data().section || '',
      createdByName: d.data().createdByName || '',
      itemCount:     (d.data().items || []).length,
      items:         d.data().items || []
    }));
    res.json({ inventories });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Normaliza cualquier valor de fecha (Firestore Timestamp, string, Date) a "YYYY-MM-DD"
function toDateStr(val) {
  if (!val) return '';
  if (typeof val === 'string') return val.slice(0, 10);
  if (val && typeof val.toDate === 'function') return val.toDate().toISOString().slice(0, 10);
  if (val instanceof Date) return val.toISOString().slice(0, 10);
  if (val && typeof val._seconds === 'number') return new Date(val._seconds * 1000).toISOString().slice(0, 10);
  return String(val).slice(0, 10);
}

// stopAt = Set de productIds que se están inventariando — no expandir más allá de ellos
function ctrlFlattenIngs(recipeOrPrep, preparations, mult, stopAt) {
  if (mult === undefined) mult = 1;
  const por = (recipeOrPrep.porciones > 1) ? recipeOrPrep.porciones : 1;
  const result = {};
  for (const item of (recipeOrPrep.ingredients || [])) {
    if (!(item.quantity > 0)) continue;
    const qty = item.quantity * mult / por;
    if (item.type === 'preparation') {
      const prepId = item.preparationId || item.productId;
      // Si la preparación es un ítem inventariado, contarla directamente sin expandir
      if (stopAt && stopAt.has(prepId)) {
        if (prepId) result[prepId] = (result[prepId] || 0) + qty;
      } else {
        const prep = preparations.find(p => p.id === prepId || p.name === item.name);
        if (prep) {
          const sub = ctrlFlattenIngs(prep, preparations, qty, stopAt);
          for (const [pid, q] of Object.entries(sub)) result[pid] = (result[pid] || 0) + q;
        }
      }
    } else {
      const pid = item.productId;
      if (pid) result[pid] = (result[pid] || 0) + qty;
    }
  }
  return result;
}

app.post('/api/ctrl/ing/calce', requireAuth, async (req, res) => {
  try {
    const { restaurantId, invInicialId, invFinalId, productIds, sheetTab, ventasFrom, ventasTo } = req.body;
    if (!restaurantId || !invInicialId || !invFinalId || !productIds?.length)
      return res.status(400).json({ error: 'Faltan campos' });

    // 1. Cargar datos base en paralelo
    const [invIniDoc, invFinDoc, recipesSnap, prepsSnap, prodsSnap, gddSnap] = await Promise.all([
      db.collection('inventoryRecords').doc(invInicialId).get(),
      db.collection('inventoryRecords').doc(invFinalId).get(),
      db.collection('recipes').get(),
      db.collection('preparations').get(),
      db.collection('products').get(),
      db.collection('gdd').where('restaurantId', '==', restaurantId).get(),
    ]);
    if (!invIniDoc.exists || !invFinDoc.exists)
      return res.status(404).json({ error: 'Inventario no encontrado' });

    const invIni = { id: invIniDoc.id, ...invIniDoc.data() };
    const invFin = { id: invFinDoc.id, ...invFinDoc.data() };

    // Normalizar fechas de inventario — pueden ser Timestamp o string
    const invIniDateStr = toDateStr(invIni.date);
    const invFinDateStr = toDateStr(invFin.date);

    // Determinar período (de menor a mayor fecha)
    const from = invIniDateStr <= invFinDateStr ? invIniDateStr : invFinDateStr;
    const to   = invIniDateStr <= invFinDateStr ? invFinDateStr : invIniDateStr;
    const invInicial = invIniDateStr === from ? invIni : invFin;
    const invFinal   = invIniDateStr === from ? invFin : invIni;

    // Filtrar recetas por restaurante (igual que el módulo inventario usa inventoryRestaurantIds)
    const recipes = recipesSnap.docs.map(d => ({ id: d.id, ...d.data() }))
      .filter(r => {
        const ids = r.inventoryRestaurantIds || [];
        return ids.length === 0 || ids.includes(restaurantId);
      });
    // Preparaciones: filtrar por restaurante si tienen el campo, sino son globales
    const preparations = prepsSnap.docs.map(d => ({ id: d.id, ...d.data() }))
      .filter(p => {
        const ids = p.restaurantIds || p.inventoryRestaurantIds || [];
        return ids.length === 0 || ids.includes(restaurantId);
      });
    const products     = prodsSnap.docs.map(d => ({ id: d.id, ...d.data() }));

    // 2. GDD del período — siempre usa fechas de inventario (from/to)
    const allGdd = gddSnap.docs.map(d => ({ ...d.data(), _fechaStr: toDateStr(d.data().fecha) }));
    console.log(`[calce] GDD total: ${allGdd.length}, from=${from}, to=${to}`);
    if (allGdd.length) console.log(`[calce] GDD fechas: ${allGdd.map(g => g._fechaStr).join(', ')}`);
    const gddRecords = allGdd.filter(r => r._fechaStr >= from && r._fechaStr <= to);
    console.log(`[calce] GDD en período: ${gddRecords.length}`);

    // 3. Ventas del Google Sheets (opcional)
    // La hoja tiene columnas: Creación (DD-MM-YYYY HH:MM), Producto, Cantidad, Cancelada
    let ventasRows = [], hasVentas = false;
    let iNombreV = -1, iCantV = -1;
    if (sheetTab) {
      try {
        const rawRows = await getVentasSheetRows(sheetTab);
        if (rawRows.length > 1) {
          const [headers, ...dataRows] = rawRows;
          iNombreV        = headers.findIndex(h => /nombre|producto/i.test(h));
          iCantV          = headers.findIndex(h => /cantidad|qty/i.test(h));
          const iCreacion  = headers.findIndex(h => /creaci[oó]n|fecha|date/i.test(h));
          const iCancelada = headers.findIndex(h => /cancelada/i.test(h));
          const fromD = new Date((ventasFrom || from) + 'T00:00:00');
          const toD   = new Date((ventasTo   || to)   + 'T23:59:59');
          dataRows.forEach(row => {
            if (iCancelada >= 0 && (row[iCancelada] || '').toLowerCase() === 'si') return;
            const dateStr = row[iCreacion] || '';
            // formato DD-MM-YYYY HH:MM o YYYY-MM-DD
            let dt;
            const parts = dateStr.split(' ')[0].split('-');
            if (parts.length === 3) {
              if (parts[0].length === 4) dt = new Date(`${parts[0]}-${parts[1]}-${parts[2]}T00:00:00`);
              else                       dt = new Date(`${parts[2]}-${parts[1]}-${parts[0]}T00:00:00`);
            }
            if (dt && !isNaN(dt) && dt >= fromD && dt <= toD) ventasRows.push(row);
          });
          hasVentas = ventasRows.length > 0;
        }
      } catch(e) { console.warn('ctrl ventas error:', e.message); }
    }

    // 4. Calcular consumo teórico por productId si hay ventas
    const consumoTeoricoPorProd = {};
    const consumoTeoricoDetalle = {};
    if (hasVentas) {
      // Agrupar ventas por nombre de producto
      const ventasPorNombre = {};
      ventasRows.forEach(row => {
        const nombre = (row[iNombreV] || '').trim();
        const cant   = parseFloat((row[iCantV] || '0').toString().replace(',', '.')) || 0;
        if (nombre && cant > 0) ventasPorNombre[nombre] = (ventasPorNombre[nombre] || 0) + cant;
      });
      // Para cada producto vendido, encontrar su receta y aplanar ingredientes
      // stopAt = productIds inventariados: detiene la expansión al llegar a esos items
      const stopAt = new Set(productIds);
      Object.entries(ventasPorNombre).forEach(([nombre, cantVendida]) => {
        const recipe = recipes.find(r => r.name?.toLowerCase().trim() === nombre.toLowerCase().trim());
        if (!recipe) return;
        const flattened = ctrlFlattenIngs(recipe, preparations, cantVendida, stopAt);
        Object.entries(flattened).forEach(([pid, qty]) => {
          consumoTeoricoPorProd[pid] = (consumoTeoricoPorProd[pid] || 0) + qty;
          if (!consumoTeoricoDetalle[pid]) consumoTeoricoDetalle[pid] = [];
          consumoTeoricoDetalle[pid].push({
            recipeName: nombre,
            cantVendida: +cantVendida.toFixed(2),
            usoPorUnidad: +(qty / cantVendida).toFixed(4),
            subtotal: +qty.toFixed(4)
          });
        });
      });
    }

    // 5. Calcular resultados por producto seleccionado
    const allItems = [...products, ...preparations, ...recipes];
    const results = productIds.map(productId => {
      const prod = allItems.find(p => p.id === productId);
      const name = prod?.name || productId;
      const unit = prod?.unit || '';
      const sku  = prod?.sku  || null;

      // Stock
      const siItem = (invInicial.items || []).find(i => i.productId === productId);
      const sfItem = (invFinal.items   || []).find(i => i.productId === productId);
      // fallback: use name from inventory item if not found in collections
      const resolvedName = prod?.name || siItem?.name || sfItem?.name || productId;
      const stockInicial = siItem != null ? Number(siItem.quantity) : null;
      const stockFinal   = sfItem != null ? Number(sfItem.quantity) : null;

      // GDD: SKU match exacto primero; fallback a nombre completo (no por palabra suelta)
      const nameLow = resolvedName.toLowerCase().trim();
      let entradasGDD = 0;
      gddRecords.forEach(record => {
        (record.items || []).forEach(gi => {
          const skuMatch = sku && gi.sku && gi.sku === sku;
          const gddNombre = (gi.producto || '').toLowerCase().trim();
          // el nombre del GDD debe contener el nombre completo del producto (no solo la primera palabra)
          const strMatch = !skuMatch && nameLow.length >= 4 && gddNombre.includes(nameLow);
          if (skuMatch || strMatch) entradasGDD += Number(gi.cantidad) || 0;
        });
      });

      // Consumo real = stockInicial + entradas - stockFinal
      const consumoReal = (stockInicial != null && stockFinal != null)
        ? +(stockInicial + entradasGDD - stockFinal).toFixed(4)
        : null;

      const consumoTeorico = consumoTeoricoPorProd[productId] != null
        ? +consumoTeoricoPorProd[productId].toFixed(4)
        : null;

      const desviacion = (consumoReal != null && consumoTeorico != null)
        ? +(consumoReal - consumoTeorico).toFixed(4)
        : null;

      const detalle = (consumoTeoricoDetalle || {})[productId] || [];
      return { productId, name: resolvedName, unit, sku, stockInicial, stockFinal, entradasGDD, consumoReal, consumoTeorico, desviacion, detalle };
    });

    // Resumen GDD para mostrar en la UI
    const gddSummary = gddRecords.map(r => ({
      fecha: r._fechaStr,
      proveedor: r.proveedor || r.supplier || '',
      itemCount: (r.items || []).length,
    })).sort((a, b) => a.fecha.localeCompare(b.fecha));

    // Info inventarios usados
    const invInfo = {
      inicial: { date: toDateStr(invInicial.date), createdByName: invInicial.createdByName || '', section: invInicial.section || '' },
      final:   { date: toDateStr(invFinal.date),   createdByName: invFinal.createdByName   || '', section: invFinal.section   || '' },
    };

    res.json({ from, to, ventasFrom: ventasFrom || from, ventasTo: ventasTo || to, results, hasVentas, gddSummary, invInfo });
  } catch(e) {
    console.error('ctrl calce error:', e);
    res.status(500).json({ error: e.message });
  }
});

app.get('/api/ctrl/config/:restaurantId', requireAuth, async (req, res) => {
  try {
    const doc = await db.collection('ctrl_config').doc(req.params.restaurantId).get();
    res.json(doc.exists ? doc.data() : { sheetTab: '', productIds: [] });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/ctrl/config/:restaurantId', requireAuth, async (req, res) => {
  try {
    const { sheetTab, productIds, sectionCategories } = req.body;
    await db.collection('ctrl_config').doc(req.params.restaurantId).set(
      { sheetTab: sheetTab || '', productIds: productIds || [], sectionCategories: sectionCategories || {}, updatedAt: new Date().toISOString() },
      { merge: true }
    );
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Categorías por sección — configuración global (un solo documento para todos los locales)
app.get('/api/ctrl/section-categories', requireAuth, async (req, res) => {
  try {
    const doc = await db.collection('ctrl_config').doc('_global').get();
    res.json(doc.exists ? doc.data() : { sectionCategories: {} });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

app.put('/api/ctrl/section-categories', requireAuth, async (req, res) => {
  try {
    const { sectionCategories } = req.body;
    await db.collection('ctrl_config').doc('_global').set(
      { sectionCategories: sectionCategories || {}, updatedAt: new Date().toISOString() },
      { merge: true }
    );
    res.json({ ok: true });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// Categorías de productos + mapa productId→category (para el selector de sección-categoría)
app.get('/api/ctrl/product-categories', requireAuth, async (req, res) => {
  try {
    const snap = await db.collection('products').get();
    const catMap = {};
    snap.docs.forEach(d => { if (d.data().category) catMap[d.id] = d.data().category; });
    const cats = [...new Set(Object.values(catMap))].sort((a,b) => a.localeCompare(b,'es'));
    res.json({ categories: cats, catMap });
  } catch(e) { res.status(500).json({ error: e.message }); }
});

// ── MCP Server (Streamable HTTP, stateless para Vercel) ───────────────────────
const MCP_ACCESS_TOKEN = (process.env.MCP_ACCESS_TOKEN || '').trim();

function mcpTokenAuth(req, res, next) {
  if (!MCP_ACCESS_TOKEN) return next();
  if (req.params.token !== MCP_ACCESS_TOKEN) return res.status(401).json({ error: 'Unauthorized' });
  next();
}

function createMcpServer() {
  const server = new McpServer({ name: 'fudo-connect', version: '1.0.0' });

  server.tool('get_restaurantes', 'Lista los locales del grupo con su id y nombre.', {}, async () => {
    const snap = await db.collection('restaurants').get();
    const result = snap.docs.map(d => ({ id: d.id, nombre: d.data().name }));
    return { content: [{ type: 'text', text: JSON.stringify(result, null, 2) }] };
  });

  server.tool('get_menu_categorias', 'Devuelve todas las categorías de la carta (extraídas de las recetas).', {}, async () => {
    const snap = await db.collection('recipes').get();
    const cats = [...new Set(snap.docs.map(d => d.data().category || '').filter(Boolean))].sort((a, b) => a.localeCompare(b, 'es'));
    return { content: [{ type: 'text', text: JSON.stringify(cats, null, 2) }] };
  });

  server.tool(
    'get_productos',
    'Devuelve productos de la carta con nombre, categoría y precio de venta. Filtrable por local y categoría.',
    {
      restaurantName: z.string().optional().describe('Nombre del local (opcional). Ej: "Daily Grind"'),
      category:       z.string().optional().describe('Categoría de carta (opcional). Ej: "Bebidas"'),
    },
    async ({ restaurantName, category }) => {
      const snap = await db.collection('recipes').get();
      let items = snap.docs.map(d => ({ id: d.id, ...d.data() }));
      if (restaurantName) { const q = restaurantName.toLowerCase(); items = items.filter(r => (r.restaurantName || '').toLowerCase().includes(q)); }
      if (category)       { const q = category.toLowerCase();       items = items.filter(r => (r.category || '').toLowerCase().includes(q)); }
      const result = items.map(r => ({ nombre: r.name, local: r.restaurantName || '—', categoria: r.category || '—', precioVenta: r.sellingPrice || 0 })).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
      return { content: [{ type: 'text', text: JSON.stringify(result, null, 2) }] };
    }
  );

  server.tool(
    'get_recetas',
    'Devuelve recetas con nombre, categoría, costo calculado, precio de venta y margen (%). Filtrable por local.',
    { restaurantName: z.string().optional().describe('Nombre del local (opcional)') },
    async ({ restaurantName }) => {
      const [rSnap, pSnap, iSnap] = await Promise.all([db.collection('recipes').get(), db.collection('preparations').get(), db.collection('products').get()]);
      const preparations = pSnap.docs.map(d => ({ id: d.id, ...d.data() }));
      const ingredients  = iSnap.docs.map(d => ({ id: d.id, ...d.data() }));
      let recipes = rSnap.docs.map(d => ({ id: d.id, ...d.data() }));
      if (restaurantName) { const q = restaurantName.toLowerCase(); recipes = recipes.filter(r => (r.restaurantName || '').toLowerCase().includes(q)); }
      const result = recipes.map(r => {
        const cost = agentCalcRecipeCost(r, preparations, ingredients);
        const selling = r.sellingPrice || 0;
        const sellingNet = selling > 0 ? selling / 1.19 : 0;
        const margin = sellingNet > 0 ? Math.round((sellingNet - cost) / sellingNet * 100) : null;
        return { nombre: r.name, local: r.restaurantName || '—', categoria: r.category || '—', costo: Math.round(cost), precioVenta: selling, margen: margin !== null ? margin + '%' : 'sin precio', porciones: r.porciones || 1 };
      }).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
      return { content: [{ type: 'text', text: JSON.stringify(result, null, 2) }] };
    }
  );

  server.tool(
    'get_insumos',
    'Devuelve la lista de insumos/ingredientes con costo por unidad estándar (kg o L). Filtrable por local y búsqueda de texto.',
    {
      restaurantName: z.string().optional().describe('Nombre del local (opcional). Ej: "Giardini"'),
      search:         z.string().optional().describe('Texto para filtrar por nombre del insumo (opcional). Ej: "tomate"'),
    },
    async ({ restaurantName, search }) => {
      const [prodSnap, supSnap, restSnap, priceSnap] = await Promise.all([
        db.collection('products').orderBy('name').get(),
        db.collection('suppliers').get(),
        db.collection('restaurants').get(),
        db.collection('product_price_history').get(),
      ]);

      const suppliers = {};
      const restNames = {};
      supSnap.docs.forEach(d  => { suppliers[d.id] = d.data().name; });
      restSnap.docs.forEach(d => { restNames[d.id] = d.data().name; });

      // Precio más reciente por producto
      const latestPriceMap = {};
      const latestDateMap  = {};
      priceSnap.docs.forEach(d => {
        const { productId, mes, precio, updatedAt } = d.data();
        if (!productId) return;
        if (!latestPriceMap[productId] || mes > latestPriceMap[productId].mes) {
          latestPriceMap[productId] = { mes, precio };
          latestDateMap[productId]  = updatedAt || mes || null;
        }
      });

      // Factor de normalización: convierte la unidad guardada a kg o L
      function normalizeCost(costPerUnit, unit) {
        if (!unit) return { costoNeto: costPerUnit, unidadEstandar: 'unidad', factor: null };
        const u = unit.toLowerCase().trim();
        // Ya está en kg o L
        if (u === 'kg' || u === 'kilo' || u === 'kilos')          return { costoNeto: costPerUnit, unidadEstandar: 'kg',    factor: null };
        if (u === 'l'  || u === 'litro' || u === 'litros' || u === 'lt') return { costoNeto: costPerUnit, unidadEstandar: 'L',  factor: null };
        if (u === 'unidad' || u === 'und' || u === 'u')            return { costoNeto: costPerUnit, unidadEstandar: 'unidad', factor: null };
        // Gramos → kg
        if (u === 'g' || u === 'gr' || u === 'gramo' || u === 'gramos')
          return { costoNeto: Math.round(costPerUnit * 1000), unidadEstandar: 'kg', factor: '×1000 (g→kg)' };
        // Mililitros → L
        if (u === 'ml' || u === 'cc' || u === 'mililitro' || u === 'mililitros')
          return { costoNeto: Math.round(costPerUnit * 1000), unidadEstandar: 'L', factor: '×1000 (ml→L)' };
        // 100g
        if (u === '100g' || u === '100 g')
          return { costoNeto: Math.round(costPerUnit * 10), unidadEstandar: 'kg', factor: '×10 (100g→kg)' };
        // Porción genérica: dejar como unidad
        return { costoNeto: costPerUnit, unidadEstandar: u, factor: null };
      }

      let items = prodSnap.docs.map(d => {
        const data = d.data();
        const rawCost = latestPriceMap[d.id]?.precio ?? data.costPerUnit ?? 0;
        const { costoNeto, unidadEstandar, factor } = normalizeCost(rawCost, data.unit);
        return {
          id:           d.id,
          nombre:       data.name || '—',
          unidad:       unidadEstandar,
          costoNeto,
          factor,
          proveedor:    (data.supplierIds || []).map(id => suppliers[id]).filter(Boolean).join(', ') || null,
          locales:      (data.restaurantIds || []).map(id => restNames[id]).filter(Boolean),
          categoria:    data.category || null,
          actualizado:  latestDateMap[d.id] || null,
          tipoImpuesto: data.tipoImpuesto || null,
        };
      });

      // Filtros
      if (restaurantName) {
        const q = restaurantName.toLowerCase();
        items = items.filter(i => i.locales.some(l => l.toLowerCase().includes(q)));
      }
      if (search) {
        const q = search.toLowerCase();
        items = items.filter(i => i.nombre.toLowerCase().includes(q));
      }

      // Limpiar campos nulls para respuesta limpia
      const result = items.map(i => {
        const out = { id: i.id, nombre: i.nombre, unidad: i.unidad, costoNeto: i.costoNeto };
        if (i.tipoImpuesto) out.tipoImpuesto = i.tipoImpuesto;
        if (i.factor)     out.factorConversion = i.factor;
        if (i.proveedor)  out.proveedor = i.proveedor;
        if (i.locales?.length) out.locales = i.locales;
        if (i.categoria)  out.categoria = i.categoria;
        if (i.actualizado) out.actualizado = i.actualizado;
        return out;
      });

      return { content: [{ type: 'text', text: JSON.stringify(result, null, 2) }] };
    }
  );

  server.tool(
    'get_historial_precios',
    'Devuelve el historial de precios de un insumo (más reciente primero): mes, costo unitario neto, precio neto de compra, cantidad, proveedor y factura. Úsalo antes de registrar un precio para ver el último cargado.',
    {
      insumoId: z.string().optional().describe('Id del insumo (campo id de get_insumos). Preferido.'),
      nombre:   z.string().optional().describe('Nombre exacto del insumo, si no tienes el id.'),
    },
    async ({ insumoId, nombre }) => {
      let id = insumoId;
      if (!id && nombre) {
        const snap = await db.collection('products').where('name', '==', nombre).get();
        if (snap.empty) return { content: [{ type: 'text', text: JSON.stringify({ error: 'No existe un insumo con ese nombre exacto. Búscalo con get_insumos.' }) }] };
        id = snap.docs[0].id;
      }
      if (!id) return { content: [{ type: 'text', text: JSON.stringify({ error: 'Falta insumoId o nombre' }) }] };
      const prod = await db.collection('products').doc(id).get();
      if (!prod.exists) return { content: [{ type: 'text', text: JSON.stringify({ error: 'Insumo no encontrado' }) }] };
      const snap = await db.collection('product_price_history').where('productId', '==', id).get();
      const historial = snap.docs.map(d => d.data())
        .sort((a, b) => String(b.mes).localeCompare(String(a.mes)))
        .map(h => ({ mes: h.mes, costoUnitarioNeto: h.precio, precioNetoCompra: h.precioNeto ?? null, cantidadCompra: h.cantidadCompra ?? null, unidadCompra: h.unidadCompra || null, fleteNetoUnitario: h.fleteNeto || 0, proveedor: h.proveedor || null, factura: h.factura || null, fechaFactura: h.fechaFactura || null, fuente: h.fuente || null }));
      const p = prod.data();
      return { content: [{ type: 'text', text: JSON.stringify({ id, nombre: p.name, unidad: p.unit, tipoImpuesto: p.tipoImpuesto || 'alimento', capacidadCC: p.capacidadCC || null, cantidadSeIngresaEn: p.capacidadCC > 0 ? 'botellas' : p.unit, historial }, null, 2) }] };
    }
  );

  server.tool(
    'registrar_precio',
    'Registra el precio de compra de un insumo según una factura (lo usa el Gerente de Compras). Guarda en el historial del insumo el mes de la factura y actualiza su costo. Montos NETOS (sin IVA). costoUnitario = (precioNetoTotal − descuento + impuesto adicional) ÷ cantidad, en la unidad del insumo (kg, L o unidad). Suma el flete por unidad (si no se indica, usa el último registrado). NO guarda, y responde requiereConfirmacion, si el costo varía más de 40% o si reemplazaría un precio ingresado a mano: en esos casos muestra al usuario el valor actual y el nuevo, y confirma solo con su OK explícito. Si ya hay un precio del mismo mes con una factura de fecha posterior, no lo pisa.',
    {
      insumoId:       z.string().describe('Id del insumo (campo id de get_insumos).'),
      fechaFactura:   z.string().describe('Fecha de la factura, formato AAAA-MM-DD. El mes del historial sale de aquí.'),
      precioNetoTotal: z.number().describe('Monto neto de la línea de la factura para este insumo (sin IVA, después de descuentos de la línea si ya vienen aplicados).'),
      cantidad:       z.number().describe('Cantidad comprada expresada en la UNIDAD DEL INSUMO (ej. 20.02 si el insumo es en kg y se compraron 20,02 kg; 6 si es por unidad y vinieron 6). Convierte cajas, bolsas o gramos antes. EXCEPCIÓN: si get_historial_precios indica cantidadSeIngresaEn "botellas", va el número de botellas, no los cc.'),
      unidadCompra:   z.string().optional().describe('Cómo venía en la factura, solo informativo (ej. "caja 6 barras 3,5 kg").'),
      descuentoPct:   z.number().optional().describe('Descuento % si la factura lo trae aparte (0 por defecto).'),
      tipoImpuesto:   z.enum(['alimento','carne','cerveza','vino_licor','beb_azucarada','beb_sin_azucar','harina','sin_impuesto']).optional().describe('Si se omite, se usa el del insumo.'),
      fleteNetoUnitario: z.number().min(0).optional().describe('Flete neto por unidad (por botella en licores). Si se omite, se usa el último registrado del insumo; 0 = sin flete.'),
      confirmarVariacion: z.boolean().optional().describe('true SOLO si el usuario ya aprobó esta variación mayor a 40%.'),
      reemplazarManual: z.boolean().optional().describe('true SOLO si el usuario ya aprobó reemplazar el precio ingresado a mano.'),
      proveedor:      z.string().optional().describe('Razón social o nombre del proveedor.'),
      factura:        z.string().optional().describe('Número de factura.'),
    },
    async ({ insumoId, fechaFactura, precioNetoTotal, cantidad, unidadCompra, descuentoPct, tipoImpuesto, fleteNetoUnitario, confirmarVariacion, reemplazarManual, proveedor, factura }) => {
      const out = obj => ({ content: [{ type: 'text', text: JSON.stringify(obj, null, 2) }] });
      if (!/^\d{4}-\d{2}-\d{2}$/.test(fechaFactura || '')) return out({ ok: false, error: 'fechaFactura debe ser AAAA-MM-DD' });
      if (!(precioNetoTotal > 0) || !(cantidad > 0)) return out({ ok: false, error: 'precioNetoTotal y cantidad deben ser mayores que 0' });
      const prod = await db.collection('products').doc(insumoId).get();
      if (!prod.exists) return out({ ok: false, error: 'Insumo no encontrado. Usa el id de get_insumos.' });
      const p = prod.data();
      const mes = fechaFactura.slice(0, 7);
      const previo = await db.collection('product_price_history').where('productId', '==', insumoId).get();
      const hist = previo.docs.map(d => d.data()).sort((a, b) => String(b.mes).localeCompare(String(a.mes)));
      const delMes = hist.filter(h => h.mes === mes);
      const posterior = delMes.find(h => h.fechaFactura && h.fechaFactura > fechaFactura);
      if (posterior) {
        return out({ ok: false, omitido: true, motivo: `Ya hay un precio de ${mes} con una factura posterior (${posterior.fechaFactura}).`, costoActual: posterior.precio });
      }
      const anterior = hist.find(h => h.mes < mes) || null;
      const base = delMes[0] || anterior || hist[hist.length - 1] || null;

      const datos = {
        mes, precioNeto: precioNetoTotal, cantidadCompra: cantidad, unidadCompra: unidadCompra || '',
        descuento: descuentoPct || 0, tipoImpuesto: tipoImpuesto || p.tipoImpuesto || base?.tipoImpuesto || 'alimento',
        fleteNeto: fleteNetoUnitario ?? base?.fleteNeto ?? 0,
        capacidadCC: Number(p.capacidadCC) || 0,
        unidadesPorEnvase: base?.unidadesPorEnvase || 1,
      };
      // Mismo cálculo que guardarPrecioInsumo, para revisar antes de guardar
      const neto = precioNetoTotal * (1 - Math.max(0, Math.min(100, datos.descuento)) / 100);
      const porUnidad = neto * (1 + (ILA_RATES[datos.tipoImpuesto] || 0)) / cantidad + datos.fleteNeto;
      const costoNuevo = Math.round((datos.capacidadCC > 0 ? porUnidad / datos.capacidadCC : porUnidad) * 100) / 100;

      const referencia = [delMes[0]?.precio, anterior?.precio, base?.precio, p.costPerUnit].map(Number).find(n => n > 0) || null;
      const cambio = referencia ? Math.round((costoNuevo / referencia - 1) * 1000) / 10 : null;
      const pendientes = [];
      if (cambio !== null && Math.abs(cambio) > 40 && !confirmarVariacion) pendientes.push({ confirmarCon: 'confirmarVariacion', motivo: `El costo varía ${cambio}% (límite 40%). Revisa que la cantidad y la unidad estén bien.` });
      if (delMes.some(h => !h.fechaFactura || h.fuente === 'manual') && !reemplazarManual) pendientes.push({ confirmarCon: 'reemplazarManual', motivo: `Ya hay un precio de ${mes} ingresado a mano.` });
      if (pendientes.length) {
        return out({ ok: false, requiereConfirmacion: true, insumo: p.name, unidad: p.unit, costoActual: referencia, costoNuevo, variacionPct: cambio, fleteNetoUnitario: datos.fleteNeto, pendientes });
      }

      // Lo reemplazado queda guardado dentro del mismo registro, para poder deshacerlo
      const reemplazados = delMes.flatMap(({ reemplazados: previos, ...h }) => [...(previos || []), h]);
      const r = await guardarPrecioInsumo(insumoId, {
        ...datos,
        extra: { proveedor: proveedor || null, factura: factura || null, fechaFactura, fuente: 'Gerente de Compras (MCP)', ...(reemplazados.length ? { reemplazados } : {}) },
      });
      const variacion = anterior && anterior.precio > 0 ? Math.round((r.precio / anterior.precio - 1) * 1000) / 10 : null;
      return out({ ok: true, insumo: p.name, unidad: p.unit, mes: r.mes, costoUnitarioNeto: r.precio, anterior: anterior ? { mes: anterior.mes, costoUnitarioNeto: anterior.precio } : null, variacionPct: variacion, fleteNetoUnitario: datos.fleteNeto, ...(referencia ? {} : { aviso: 'Primer precio de este insumo: no hay referencia para comparar.' }) });
    }
  );

  server.tool(
    'get_historial_margen',
    'Historial mes a mes del costo y margen de las recetas, reconstruido con el historial de precios de insumos. Solo lectura. Usa la receta y el precio de venta ACTUALES: no refleja cambios pasados de gramaje ni de precio de venta. Con recipeId o nombre entrega el detalle por mes; sin ellos, un resumen primer mes vs último mes de todas las recetas, ordenado por cuánto cayó el margen. "insumosSinPrecioEnMes" lista insumos sin precio registrado hasta ese mes: ahí la variación es menos confiable.',
    {
      recipeId:     z.string().optional().describe('Id de la receta (opcional).'),
      nombre:       z.string().optional().describe('Nombre o parte del nombre de la receta (opcional). Ej: "Pizza Margarita"'),
      restaurantId: z.string().optional().describe('Id del local (opcional, de get_restaurantes).'),
      desde:        z.string().optional().describe('Primer mes, AAAA-MM. Por defecto, 11 meses antes de "hasta".'),
      hasta:        z.string().optional().describe('Último mes, AAAA-MM. Por defecto, el mes actual.'),
      limite:       z.number().int().min(1).max(1000).optional().describe('Solo para el resumen: cuántas filas entregar (50 por defecto). Conviene filtrar por restaurantId.'),
    },
    async (args) => {
      const out = obj => ({ content: [{ type: 'text', text: JSON.stringify(obj) }] });
      try {
        const h = await historialMargen(args);
        const nota = 'Calculado con la receta y el precio de venta actuales.';
        if (args.recipeId || args.nombre) return out({ ...h, nota });
        const filas = h.recetas.flatMap(r => {
          const a = r.serie[0], z = r.serie[r.serie.length - 1];
          return z.locales.map((l, i) => ({
            recipeId: r.recipeId, nombre: r.nombre, local: l.restaurante, precioVenta: l.precioVenta,
            costoInicial: a.costo, costoFinal: z.costo, variacionCostoPct: r.variacionCostoPct,
            margenInicialPct: a.locales[i].margenPct, margenFinalPct: l.margenPct,
            cambioMargenPuntos: l.margenPct === null ? null : Math.round((l.margenPct - a.locales[i].margenPct) * 10) / 10,
            insumosSinPrecioAlInicio: a.insumosSinPrecioEnMes.length,
          }));
        }).sort((x, y) => (x.cambioMargenPuntos ?? Infinity) - (y.cambioMargenPuntos ?? Infinity));
        return out({ desde: h.desde, hasta: h.hasta, nota, totalFilas: filas.length, recetas: filas.slice(0, args.limite || 50) });
      } catch (e) {
        return out({ error: e.message });
      }
    }
  );

  server.tool(
    'get_promos',
    'Devuelve promociones activas con nombre, recetas incluidas, precio de venta y margen (%). Filtrable por local.',
    { restaurantName: z.string().optional().describe('Nombre del local (opcional)') },
    async ({ restaurantName }) => {
      const [promoSnap, recipeSnap, prepSnap, ingSnap] = await Promise.all([db.collection('promos').get(), db.collection('recipes').get(), db.collection('preparations').get(), db.collection('products').get()]);
      const recipes      = recipeSnap.docs.map(d => ({ id: d.id, ...d.data() }));
      const preparations = prepSnap.docs.map(d => ({ id: d.id, ...d.data() }));
      const ingredients  = ingSnap.docs.map(d => ({ id: d.id, ...d.data() }));
      let promos = promoSnap.docs.map(d => ({ id: d.id, ...d.data() }));
      if (restaurantName) { const q = restaurantName.toLowerCase(); promos = promos.filter(p => (p.restaurantName || '').toLowerCase().includes(q)); }
      const result = promos.map(p => {
        const recipeObjs = (p.recipes || []).map(id => recipes.find(r => r.id === id)).filter(Boolean);
        const cost = recipeObjs.reduce((s, r) => s + agentCalcRecipeCost(r, preparations, ingredients), 0);
        const selling = p.sellingPrice || 0;
        const sellingNet = selling > 0 ? selling / 1.19 : 0;
        const margin = sellingNet > 0 ? Math.round((sellingNet - cost) / sellingNet * 100) : null;
        return { nombre: p.name, local: p.restaurantName || '—', recetas: recipeObjs.map(r => r.name), costo: Math.round(cost), precioVenta: selling, margen: margin !== null ? margin + '%' : 'sin precio' };
      });
      return { content: [{ type: 'text', text: JSON.stringify(result, null, 2) }] };
    }
  );


  server.tool(
    'get_reuniones',
    'Devuelve las notas del módulo Reuniones (secciones y páginas) como texto. Por defecto trae solo las páginas editadas en los últimos 14 días. Filtrable por sección y por texto. Solo lectura.',
    {
      seccion: z.string().optional().describe('Nombre (o parte) de la sección, ej: "equipo" (opcional)'),
      dias: z.number().optional().describe('Solo páginas creadas o editadas en los últimos N días (default 14; 0 = todas)'),
      buscar: z.string().optional().describe('Texto a buscar en el título o contenido (opcional)'),
    },
    async ({ seccion, dias, buscar }) => {
      const toDate = t => (t && typeof t.toDate === 'function') ? t.toDate() : (t?._seconds ? new Date(t._seconds * 1000) : null);
      const fmt = d => d ? d.toLocaleString('es-CL', { timeZone: 'America/Santiago', dateStyle: 'short', timeStyle: 'short' }) : null;
      const htmlToText = html => String(html || '')
        .replace(/<\s*br\s*\/?>/gi, '\n')
        .replace(/<\s*li[^>]*>/gi, '\n• ')
        .replace(/<\/\s*(p|div|h[1-6]|li|ul|ol)\s*>/gi, '\n')
        .replace(/<[^>]+>/g, '')
        .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'")
        .replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();

      const [secSnap, pageSnap] = await Promise.all([db.collection('reuniones_sections').get(), db.collection('reuniones_pages').get()]);
      let sections = secSnap.docs.map(d => ({ id: d.id, ...d.data() }));
      if (seccion) { const q = seccion.toLowerCase(); sections = sections.filter(s => (s.name || '').toLowerCase().includes(q)); }
      const secById = Object.fromEntries(sections.map(s => [s.id, s]));

      const nDias = dias === undefined ? 14 : dias;
      const desde = nDias > 0 ? Date.now() - nDias * 86400000 : 0;
      const q = buscar ? buscar.toLowerCase() : null;

      const paginas = pageSnap.docs.map(d => ({ id: d.id, ...d.data() }))
        .filter(p => secById[p.sectionId])
        .map(p => {
          const creada = toDate(p.createdAt), editada = toDate(p.updatedAt) || creada;
          return { p, creada, editada, texto: htmlToText(p.content) };
        })
        .filter(x => !desde || (x.editada && x.editada.getTime() >= desde))
        .filter(x => !q || (x.p.name || '').toLowerCase().includes(q) || x.texto.toLowerCase().includes(q))
        .sort((a, b) => (b.editada?.getTime() || 0) - (a.editada?.getTime() || 0))
        .slice(0, 50)
        .map(x => ({
          seccion: secById[x.p.sectionId].name,
          titulo: x.p.name,
          creada: fmt(x.creada),
          editada: fmt(x.editada),
          contenido: x.texto.length > 6000 ? x.texto.slice(0, 6000) + '…[recortado]' : x.texto,
        }));

      const result = { secciones: sections.map(s => s.name).sort((a, b) => a.localeCompare(b, 'es')), filtro: { seccion: seccion || null, dias: nDias, buscar: buscar || null }, paginas };
      return { content: [{ type: 'text', text: JSON.stringify(result, null, 2) }] };
    }
  );
  return server;
}

app.post('/mcp/:token', mcpTokenAuth, async (req, res) => {
  try {
    const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined });
    const server = createMcpServer();
    await server.connect(transport);
    await transport.handleRequest(req, res, req.body);
  } catch (e) {
    console.error('MCP error:', e.message);
    if (!res.headersSent) res.status(500).json({ error: e.message });
  }
});

app.get('/mcp/:token', mcpTokenAuth, async (req, res) => {
  res.status(405).json({ error: 'GET no soportado en modo stateless' });
});

module.exports = app;

if (require.main === module) {
  const PORT = 3737;
  app.listen(PORT, () => console.log(`\n  ✓ Fudo Connect: http://localhost:${PORT}\n`));
}
