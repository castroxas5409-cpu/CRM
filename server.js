/**
 * Agency CRM Backend Server
 * - Zero third-party dependencies (Node.js 18+ built-ins)
 * - Serves SPA frontend from ./public
 * - Handles Google Sheet authentication strictly server-side (never exposed to browser)
 * - Enforces admin privilege guards on Client CRUD & User Assignments
 * - Provides Google Drive/Slides sync, Saudi Online Calendar API, PPTX & ZIP generation
 */
const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

// Load .env manually into process.env
(function loadEnv() {
  const envPath = path.join(__dirname, '.env');
  if (!fs.existsSync(envPath)) return;
  for (const line of fs.readFileSync(envPath, 'utf8').split(/\r?\n/)) {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('#')) continue;
    const eq = trimmed.indexOf('=');
    if (eq === -1) continue;
    const k = trimmed.slice(0, eq).trim();
    const v = trimmed.slice(eq + 1).trim();
    if (!(k in process.env)) process.env[k] = v;
  }
})();

const {
  verifyCredentials,
  listPublicUsers,
  loadGoogleAuthConfig,
  saveGoogleAuthConfig,
  ensureClientMonthFolders,
  uploadFileToClientFolder,
  listClientCreativeFiles,
  listMirrorFolderContents,
  DRIVE_MIRROR_DIR,
  sanitizePathSegment,
} = require('./lib/google');
const { getSaudiEventsForMonth } = require('./lib/saudiCalendar');
const { getWeeklyTemplateInfo, buildMonthlyReportPptx } = require('./lib/pptx');
const { writeZip } = require('./lib/zip');
const {
  loadDb,
  todayIso,
  addDaysIso,
  computeClientMonth,
  getClientMonthWindow,
  generateDefaultTasksForClient,
  upsertClient,
  deleteClient,
  insertTasks,
  updateTaskWithSuccessors,
  deleteTask,
  reorderTasks,
  upsertCampaign,
  createMeeting,
  deleteMeeting,
  addReportHistory,
  updateSettings,
  setUserAssignment,
} = require('./lib/store');

const PORT = Number(process.env.PORT || 3456);
const SESSION_SECRET = process.env.SESSION_SECRET || 'dev-crm-secret';
const PUBLIC_DIR = path.join(__dirname, 'public');

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.mp4': 'video/mp4',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.zip': 'application/zip',
};

function signToken(payload) {
  const data = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const sig = crypto.createHmac('sha256', SESSION_SECRET).update(data).digest('base64url');
  return `${data}.${sig}`;
}

function verifyToken(token) {
  if (!token || !token.includes('.')) return null;
  const [data, sig] = token.split('.');
  const expected = crypto.createHmac('sha256', SESSION_SECRET).update(data).digest('base64url');
  if (sig !== expected) return null;
  try {
    const parsed = JSON.parse(Buffer.from(data, 'base64url').toString('utf8'));
    if (parsed.exp && Date.now() > parsed.exp) return null;
    return parsed;
  } catch {
    return null;
  }
}

function parseCookies(req) {
  const out = {};
  const header = req.headers.cookie || '';
  for (const part of header.split(';')) {
    const idx = part.indexOf('=');
    if (idx > 0) {
      out[part.slice(0, idx).trim()] = decodeURIComponent(part.slice(idx + 1).trim());
    }
  }
  return out;
}

function getSessionUser(req) {
  const cookies = parseCookies(req);
  const auth = req.headers.authorization;
  const bearer = auth && auth.startsWith('Bearer ') ? auth.slice(7).trim() : null;
  return verifyToken(bearer || cookies.crm_session);
}

function sendJson(res, status, data, extraHeaders = {}) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', ...extraHeaders });
  res.end(JSON.stringify(data));
}

function sendError(res, status, message) {
  sendJson(res, status, { error: message });
}

function readJsonBody(req, maxBytes = 25 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (c) => {
      size += c.length;
      if (size > maxBytes) {
        reject(new Error('Request body too large'));
        req.destroy();
        return;
      }
      chunks.push(c);
    });
    req.on('end', () => {
      try {
        const raw = Buffer.concat(chunks).toString('utf8');
        resolve(raw ? JSON.parse(raw) : {});
      } catch {
        reject(new Error('Invalid JSON payload'));
      }
    });
    req.on('error', reject);
  });
}

function filterClientsForUser(db, user) {
  if (user.privilege === 'admin') return db.clients;
  const allowed = db.userAssignments[user.username] || [];
  return db.clients.filter((c) => allowed.includes(c.id));
}

/**
 * Ensures every client has folders for their current month and current month tasks exist.
 */
async function syncClientMonthState(db, client) {
  const currentMonth = computeClientMonth(client.startDate);
  const monthKey = `month${currentMonth}`;
  let clientDirty = false;

  if (!client.driveFolders || !client.driveFolders[monthKey]) {
    client.driveFolders = client.driveFolders || {};
    client.driveFolders[monthKey] = await ensureClientMonthFolders(client, currentMonth, db.settings.driveFolderUrl);
    clientDirty = true;
  }

  if (clientDirty) {
    await upsertClient(client);
  }

  const hasTasksForMonth = db.tasks.some((t) => t.clientId === client.id && Number(t.month) === currentMonth);
  if (!hasTasksForMonth) {
    const newTasks = generateDefaultTasksForClient(client, currentMonth);
    await insertTasks(newTasks);
    db.tasks.push(...newTasks);
    return true;
  }

  return clientDirty;
}

function validateClientPayload(body, isEdit = false) {
  const required = ['name', 'type', 'niche', 'startDate', 'contractDurationMonths', 'state'];
  for (const field of required) {
    if (body[field] === undefined || body[field] === null || String(body[field]).trim() === '') {
      return `Missing required field: ${field}`;
    }
  }
  if (!['VIP', 'Drop'].includes(body.type)) return 'Type must be VIP or Drop';
  if (body.type === 'Drop' && (!body.supplier || !String(body.supplier).trim())) {
    return 'Supplier is required for Drop clients';
  }
  if (!Array.isArray(body.platforms) || body.platforms.length === 0) {
    return 'At least one advertising platform must be selected';
  }
  for (const p of body.platforms) {
    const b = Number(body.platformBudgets?.[p]);
    if (!b || b <= 0) return `Budget for ${p} is required and must be > 0`;
  }
  if (!body.googleAccount?.email?.trim() || !body.googleAccount?.password?.trim()) {
    return 'Google account email and password are required';
  }
  for (const p of body.platforms) {
    const login = body.platformLogins?.[p];
    if (!login || !['google', 'credentials'].includes(login.mode)) {
      return `Login method for ${p} is required`;
    }
    if (login.mode === 'credentials' && (!login.email?.trim() || !login.password?.trim())) {
      return `Email and password for ${p} login are required`;
    }
  }
  if (!['new', 'renewed', 'lost'].includes(body.state)) {
    return 'State must be new, renewed, or lost';
  }
  if (body.state === 'lost' && !isEdit && !body.lostReason?.trim()) {
    return 'Lost reason is required when state is lost';
  }
  return null;
}

const server = http.createServer(async (req, res) => {
  const urlObj = new URL(req.url, `http://${req.headers.host || 'localhost'}`);
  const pathname = urlObj.pathname;

  try {
    /* -------------------- AUTH ENDPOINTS -------------------- */
    if (pathname === '/api/auth/login' && req.method === 'POST') {
      const { username, password } = await readJsonBody(req);
      if (!username || !password) {
        return sendError(res, 400, 'Please enter both username and password');
      }
      const user = await verifyCredentials(username, password);
      if (!user) {
        return sendError(res, 401, 'Wrong username or password');
      }
      const token = signToken({
        username: user.username,
        privilege: user.privilege,
        exp: Date.now() + 1000 * 60 * 60 * 24 * 7,
      });
      return sendJson(
        res,
        200,
        { user, token },
        { 'Set-Cookie': `crm_session=${encodeURIComponent(token)}; Path=/; HttpOnly; SameSite=Lax; Max-Age=604800` }
      );
    }

    if (pathname === '/api/auth/logout' && req.method === 'POST') {
      return sendJson(res, 200, { ok: true }, { 'Set-Cookie': 'crm_session=; Path=/; HttpOnly; Max-Age=0' });
    }

    if (pathname === '/api/auth/me' && req.method === 'GET') {
      const user = getSessionUser(req);
      if (!user) return sendError(res, 401, 'Not authenticated');
      return sendJson(res, 200, { user: { username: user.username, privilege: user.privilege } });
    }

    /* -------------------- LOCAL DRIVE EXPLORER VIEW -------------------- */
    if (pathname === '/drive-explorer' && req.method === 'GET') {
      const user = getSessionUser(req);
      if (!user) {
        res.writeHead(302, { Location: '/' });
        return res.end();
      }
      const clientName = urlObj.searchParams.get('client') || '';
      const monthName = urlObj.searchParams.get('month') || '';
      const sub = urlObj.searchParams.get('sub') || '';
      const listing = listMirrorFolderContents(clientName, monthName, sub);
      const html = `<!doctype html><html><head><meta charset="utf-8"><title>Drive Folder: ${clientName}/${monthName}/${sub}</title>
      <style>body{font-family:system-ui,sans-serif;background:#0e0f15;color:#f5f6fa;padding:32px;max-width:780px;margin:auto}
      .card{background:#181924;border:1px solid rgba(255,255,255,0.08);border-radius:16px;padding:24px}
      h2{margin-top:0;color:#8b6eff}a{color:#a78bfa;text-decoration:none}li{padding:10px 0;border-bottom:1px solid rgba(255,255,255,0.06)}
      .badge{font-size:12px;background:rgba(124,93,250,0.2);color:#c4b5fd;padding:3px 8px;border-radius:99px;margin-left:8px}</style></head>
      <body><div class="card"><h2>📁 ${clientName} / ${monthName}${sub ? ' / ' + sub : ''}</h2>
      <p style="color:#8f95b2">Synced local Drive mirror folder. Connect Google Drive OAuth/Service Account in Settings to open directly in drive.google.com.</p>
      <ul>${listing.entries.length === 0 ? '<li>Folder is empty (ready for uploads).</li>' : listing.entries.map((e) =>
        e.isDir
          ? `<li>📂 <a href="/drive-explorer?client=${encodeURIComponent(clientName)}&month=${encodeURIComponent(monthName)}&sub=${encodeURIComponent((sub ? sub + '/' : '') + e.name)}">${e.name}</a> <span class="badge">Folder</span></li>`
          : `<li>📄 <a href="/api/drive/file?client=${encodeURIComponent(clientName)}&month=${encodeURIComponent(monthName)}&sub=${encodeURIComponent(sub)}&file=${encodeURIComponent(e.name)}" target="_blank">${e.name}</a> <span class="badge">${(e.size / 1024).toFixed(1)} KB</span></li>`
      ).join('')}</ul></div></body></html>`;
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      return res.end(html);
    }

    if (pathname === '/api/drive/file' && req.method === 'GET') {
      const user = getSessionUser(req);
      if (!user) return sendError(res, 401, 'Unauthorized');
      const clientName = sanitizePathSegment(urlObj.searchParams.get('client') || '');
      const monthName = sanitizePathSegment(urlObj.searchParams.get('month') || '');
      const sub = (urlObj.searchParams.get('sub') || '').split('/').filter(Boolean).map(sanitizePathSegment);
      const file = sanitizePathSegment(urlObj.searchParams.get('file') || '');
      const fp = path.join(DRIVE_MIRROR_DIR, clientName, monthName, ...sub, file);
      if (!fp.startsWith(DRIVE_MIRROR_DIR) || !fs.existsSync(fp)) {
        return sendError(res, 404, 'File not found');
      }
      const ext = path.extname(fp).toLowerCase();
      res.writeHead(200, {
        'Content-Type': MIME_TYPES[ext] || 'application/octet-stream',
        'Content-Disposition': `inline; filename="${file}"`,
      });
      return fs.createReadStream(fp).pipe(res);
    }

    /* -------------------- AUTHENTICATED API ROUTES -------------------- */
    if (pathname.startsWith('/api/')) {
      const user = getSessionUser(req);
      if (!user) return sendError(res, 401, 'Authentication required');

      const db = await loadDb();

      // Bootstrap all state visible to the current user
      if (pathname === '/api/bootstrap' && req.method === 'GET') {
        const visibleClients = filterClientsForUser(db, user);
        for (const c of visibleClients) {
          await syncClientMonthState(db, c);
        }

        const visibleIds = new Set(visibleClients.map((c) => c.id));
        const authCfg = loadGoogleAuthConfig();
        return sendJson(res, 200, {
          user: { username: user.username, privilege: user.privilege },
          clients: visibleClients,
          tasks: db.tasks.filter((t) => visibleIds.has(t.clientId)),
          campaigns: db.campaigns.filter((c) => visibleIds.has(c.clientId)),
          meetings: db.meetings.filter((m) => visibleIds.has(m.clientId)),
          reportsHistory: db.reportsHistory.filter((r) => visibleIds.has(r.clientId)),
          settings: db.settings,
          googleAuthStatus: {
            mode: authCfg.mode || 'local',
            connected: Boolean(authCfg.serviceAccountJson || authCfg.oauthAccessToken),
          },
        });
      }

      /* -------------------- SAUDI ONLINE EVENTS -------------------- */
      if (pathname === '/api/saudi-events' && req.method === 'GET') {
        const now = new Date();
        const year = Number(urlObj.searchParams.get('year')) || now.getFullYear();
        const month = Number(urlObj.searchParams.get('month')) || now.getMonth() + 1;
        const events = await getSaudiEventsForMonth(year, month);
        return sendJson(res, 200, events);
      }

      /* -------------------- CLIENTS CRUD & RENEWAL / LOST -------------------- */
      if (pathname === '/api/clients' && req.method === 'POST') {
        if (user.privilege !== 'admin') return sendError(res, 403, 'Admin privilege required');
        const body = await readJsonBody(req);
        const errMsg = validateClientPayload(body, false);
        if (errMsg) return sendError(res, 400, errMsg);

        const id = 'cli_' + crypto.randomBytes(4).toString('hex');
        const newClient = {
          id,
          name: body.name.trim(),
          type: body.type,
          niche: body.niche.trim(),
          supplier: body.type === 'Drop' ? body.supplier.trim() : '',
          platforms: body.platforms,
          platformBudgets: body.platformBudgets,
          googleAccount: body.googleAccount,
          platformLogins: body.platformLogins,
          apiKeys: body.apiKeys || {},
          startDate: body.startDate,
          contractDurationMonths: Number(body.contractDurationMonths),
          state: body.state,
          renewalDate: body.state === 'renewed' ? todayIso() : null,
          lostReason: body.state === 'lost' ? (body.lostReason || '').trim() : '',
          driveFolders: {},
          createdAt: new Date().toISOString(),
        };

        const m = computeClientMonth(newClient.startDate);
        newClient.driveFolders[`month${m}`] = await ensureClientMonthFolders(newClient, m, db.settings.driveFolderUrl);

        const defaultTasks = generateDefaultTasksForClient(newClient, m);
        await upsertClient(newClient);
        await insertTasks(defaultTasks);
        return sendJson(res, 201, { client: newClient, tasks: defaultTasks });
      }

      const clientMatch = pathname.match(/^\/api\/clients\/([^/]+)$/);
      if (clientMatch && req.method === 'PUT') {
        if (user.privilege !== 'admin') return sendError(res, 403, 'Admin privilege required');
        const clientId = clientMatch[1];
        const idx = db.clients.findIndex((c) => c.id === clientId);
        if (idx === -1) return sendError(res, 404, 'Client not found');

        const body = await readJsonBody(req);
        const errMsg = validateClientPayload(body, true);
        if (errMsg) return sendError(res, 400, errMsg);

        const existing = db.clients[idx];
        const updated = {
          ...existing,
          name: body.name.trim(),
          type: body.type,
          niche: body.niche.trim(),
          supplier: body.type === 'Drop' ? body.supplier.trim() : '',
          platforms: body.platforms,
          platformBudgets: body.platformBudgets,
          googleAccount: body.googleAccount,
          platformLogins: body.platformLogins,
          apiKeys: body.apiKeys || {},
          startDate: body.startDate,
          contractDurationMonths: Number(body.contractDurationMonths),
          state: body.state,
          renewalDate: body.state === 'renewed' ? (existing.renewalDate || todayIso()) : existing.renewalDate,
          lostReason: body.state === 'lost' ? (body.lostReason || existing.lostReason || '').trim() : '',
        };

        const m = computeClientMonth(updated.startDate);
        updated.driveFolders = updated.driveFolders || {};
        if (!updated.driveFolders[`month${m}`] || existing.type !== updated.type || existing.name !== updated.name) {
          updated.driveFolders[`month${m}`] = await ensureClientMonthFolders(updated, m, db.settings.driveFolderUrl);
        }

        await upsertClient(updated);
        return sendJson(res, 200, { client: updated });
      }

      if (clientMatch && req.method === 'DELETE') {
        if (user.privilege !== 'admin') return sendError(res, 403, 'Admin privilege required');
        const clientId = clientMatch[1];
        await deleteClient(clientId);
        return sendJson(res, 200, { ok: true });
      }

      const renewMatch = pathname.match(/^\/api\/clients\/([^/]+)\/renew$/);
      if (renewMatch && req.method === 'POST') {
        const clientId = renewMatch[1];
        const visible = filterClientsForUser(db, user);
        const client = visible.find((c) => c.id === clientId);
        if (!client) return sendError(res, 404, 'Client not found');

        const { months } = await readJsonBody(req);
        const addMonths = Number(months);
        if (!addMonths || addMonths < 1) return sendError(res, 400, 'Select at least 1 month');

        // Renewal adds to existing duration so month count continues seamlessly
        client.contractDurationMonths = Number(client.contractDurationMonths || 1) + addMonths;
        client.state = 'renewed';
        client.renewalDate = todayIso();
        await syncClientMonthState(db, client);
        await upsertClient(client);
        return sendJson(res, 200, { client });
      }

      const lostMatch = pathname.match(/^\/api\/clients\/([^/]+)\/lost$/);
      if (lostMatch && req.method === 'POST') {
        const clientId = lostMatch[1];
        const visible = filterClientsForUser(db, user);
        const client = visible.find((c) => c.id === clientId);
        if (!client) return sendError(res, 404, 'Client not found');

        const { reason } = await readJsonBody(req);
        if (!reason || !String(reason).trim()) return sendError(res, 400, 'Please enter a reason');

        client.state = 'lost';
        client.lostReason = String(reason).trim();
        await upsertClient(client);
        return sendJson(res, 200, { client });
      }

      /* -------------------- CLIENT CREATIVE ASSETS UPLOAD & LIST -------------------- */
      const creativesMatch = pathname.match(/^\/api\/clients\/([^/]+)\/creatives$/);
      if (creativesMatch && req.method === 'GET') {
        const clientId = creativesMatch[1];
        const client = filterClientsForUser(db, user).find((c) => c.id === clientId);
        if (!client) return sendError(res, 404, 'Client not found');
        const m = computeClientMonth(client.startDate);
        const images = await listClientCreativeFiles(client, m, 'Images');
        const videos = await listClientCreativeFiles(client, m, 'Videos');
        return sendJson(res, 200, { month: m, images, videos });
      }

      if (creativesMatch && req.method === 'POST') {
        const clientId = creativesMatch[1];
        const client = filterClientsForUser(db, user).find((c) => c.id === clientId);
        if (!client) return sendError(res, 404, 'Client not found');
        const { kind, fileName, dataBase64, mimeType } = await readJsonBody(req);
        if (!['Images', 'Videos'].includes(kind) || !fileName || !dataBase64) {
          return sendError(res, 400, 'Invalid creative upload payload');
        }
        const m = computeClientMonth(client.startDate);
        const cleanB64 = dataBase64.includes(',') ? dataBase64.split(',')[1] : dataBase64;
        const buf = Buffer.from(cleanB64, 'base64');
        const saved = await uploadFileToClientFolder(
          client,
          m,
          `Creatives/${kind}`,
          fileName,
          buf,
          mimeType || 'application/octet-stream',
          db.settings.driveFolderUrl
        );
        await upsertClient(client);
        return sendJson(res, 201, { saved });
      }

      /* -------------------- CAMPAIGNS -------------------- */
      if (pathname === '/api/campaigns' && req.method === 'POST') {
        const body = await readJsonBody(req);
        const client = filterClientsForUser(db, user).find((c) => c.id === body.clientId);
        if (!client) return sendError(res, 404, 'Client not found');

        const budget = Number(body.budget || 1000);
        const spent = Number(body.amountSpent || 0);
        const clicks = Number(body.clicks || 0);
        const reach = Number(body.reach || 10000);
        const conversions = Number(body.conversions || 0);
        const cmp = {
          id: 'cmp_' + crypto.randomBytes(4).toString('hex'),
          clientId: client.id,
          platform: body.platform,
          name: body.name,
          delivery: body.delivery || 'Active',
          budget,
          amountSpent: spent,
          cpm: reach ? Number(((spent / reach) * 1000).toFixed(2)) : 0,
          reach,
          ctr: reach ? Number(((clicks / reach) * 100).toFixed(2)) : 0,
          clicks,
          conversions,
          cp: conversions ? Number((spent / conversions).toFixed(2)) : 0,
          adSets: [
            {
              id: 'as_' + crypto.randomBytes(3).toString('hex'),
              name: `${body.name} — Broad Audience`,
              delivery: body.delivery || 'Active',
              budget,
              amountSpent: spent,
              cpm: reach ? Number(((spent / reach) * 1000).toFixed(2)) : 0,
              reach,
              ctr: reach ? Number(((clicks / reach) * 100).toFixed(2)) : 0,
              clicks,
              conversions,
              cp: conversions ? Number((spent / conversions).toFixed(2)) : 0,
            },
          ],
          ads: [
            {
              id: 'ad_' + crypto.randomBytes(3).toString('hex'),
              name: `${body.name} — Primary Creative`,
              delivery: body.delivery || 'Active',
              budget,
              amountSpent: spent,
              cpm: reach ? Number(((spent / reach) * 1000).toFixed(2)) : 0,
              reach,
              ctr: reach ? Number(((clicks / reach) * 100).toFixed(2)) : 0,
              clicks,
              conversions,
              cp: conversions ? Number((spent / conversions).toFixed(2)) : 0,
            },
          ],
        };
        await upsertCampaign(cmp);
        return sendJson(res, 201, { campaign: cmp });
      }

      const cmpMatch = pathname.match(/^\/api\/campaigns\/([^/]+)$/);
      if (cmpMatch && req.method === 'PATCH') {
        const cmp = db.campaigns.find((c) => c.id === cmpMatch[1]);
        if (!cmp) return sendError(res, 404, 'Campaign not found');
        if (!filterClientsForUser(db, user).some((c) => c.id === cmp.clientId)) {
          return sendError(res, 403, 'Forbidden');
        }
        const body = await readJsonBody(req);
        if (body.delivery) {
          cmp.delivery = body.delivery;
          if (body.cascade) {
            (cmp.adSets || []).forEach((a) => (a.delivery = body.delivery));
            (cmp.ads || []).forEach((a) => (a.delivery = body.delivery));
          }
        }
        if (body.itemType && body.itemId && body.itemDelivery) {
          const arr = body.itemType === 'adset' ? cmp.adSets : cmp.ads;
          const item = (arr || []).find((x) => x.id === body.itemId);
          if (item) item.delivery = body.itemDelivery;
        }
        await upsertCampaign(cmp);
        return sendJson(res, 200, { campaign: cmp });
      }

      /* -------------------- TASKS (GANTT & KANBAN) -------------------- */
      if (pathname === '/api/tasks' && req.method === 'POST') {
        const body = await readJsonBody(req);
        const client = filterClientsForUser(db, user).find((c) => c.id === body.clientId);
        if (!client) return sendError(res, 404, 'Client not found');

        const m = Number(body.month) || computeClientMonth(client.startDate);
        const existingCount = db.tasks.filter((t) => t.clientId === client.id && Number(t.month) === m).length;
        const today = todayIso();

        let status = body.status || 'pending';
        if (!body.openEnded && body.endDate < today && status !== 'completed') {
          status = 'completed';
        }

        const task = {
          id: 'task_' + crypto.randomBytes(4).toString('hex'),
          clientId: client.id,
          month: m,
          order: body.order ?? existingCount,
          title: body.title.trim(),
          startDate: body.startDate,
          endDate: body.endDate,
          durationDays: body.openEnded ? null : Number(body.durationDays || 1),
          openEnded: Boolean(body.openEnded),
          dependsOn: body.dependsOn || null,
          status,
        };
        await insertTasks([task]);
        return sendJson(res, 201, { task });
      }

      if (pathname === '/api/tasks/reorder' && req.method === 'POST') {
        const { clientId, orderedIds } = await readJsonBody(req);
        if (!filterClientsForUser(db, user).some((c) => c.id === clientId)) {
          return sendError(res, 403, 'Forbidden');
        }
        await reorderTasks(clientId, orderedIds);
        return sendJson(res, 200, { ok: true });
      }

      const taskMatch = pathname.match(/^\/api\/tasks\/([^/]+)$/);
      if (taskMatch && req.method === 'PUT') {
        const task = db.tasks.find((t) => t.id === taskMatch[1]);
        if (!task) return sendError(res, 404, 'Task not found');
        const client = filterClientsForUser(db, user).find((c) => c.id === task.clientId);
        if (!client) {
          return sendError(res, 403, 'Forbidden');
        }

        const body = await readJsonBody(req);
        const today = todayIso();
        const { cycleStartIso, cycleEndIso } = getClientMonthWindow(client.startDate, Number(task.month));
        const result = await updateTaskWithSuccessors(task.id, body, today, cycleStartIso, cycleEndIso);
        return sendJson(res, 200, result || { task });
      }

      if (taskMatch && req.method === 'DELETE') {
        const task = db.tasks.find((t) => t.id === taskMatch[1]);
        if (!task) return sendError(res, 404, 'Task not found');
        if (!filterClientsForUser(db, user).some((c) => c.id === task.clientId)) {
          return sendError(res, 403, 'Forbidden');
        }
        await deleteTask(taskMatch[1]);
        return sendJson(res, 200, { ok: true });
      }

      /* -------------------- MEETINGS -------------------- */
      if (pathname === '/api/meetings' && req.method === 'POST') {
        const body = await readJsonBody(req);
        const client = filterClientsForUser(db, user).find((c) => c.id === body.clientId);
        if (!client) return sendError(res, 404, 'Client not found');
        const meeting = {
          id: 'mtg_' + crypto.randomBytes(4).toString('hex'),
          clientId: client.id,
          title: body.title.trim(),
          date: body.date,
          time: body.time,
          notes: (body.notes || '').trim(),
          link: (body.link || '').trim(),
        };
        await createMeeting(meeting);
        return sendJson(res, 201, { meeting });
      }

      const mtgMatch = pathname.match(/^\/api\/meetings\/([^/]+)$/);
      if (mtgMatch && req.method === 'DELETE') {
        const mtg = db.meetings.find((m) => m.id === mtgMatch[1]);
        if (!mtg) return sendError(res, 404, 'Meeting not found');
        if (!filterClientsForUser(db, user).some((c) => c.id === mtg.clientId)) {
          return sendError(res, 403, 'Forbidden');
        }
        await deleteMeeting(mtgMatch[1]);
        return sendJson(res, 200, { ok: true });
      }

      /* -------------------- REPORTS (WEEKLY PNG / MONTHLY PPTX / ZIP / HISTORY) -------------------- */
      if (pathname === '/api/reports/weekly-template' && req.method === 'GET') {
        const info = await getWeeklyTemplateInfo(db.settings.weeklyTemplateUrl);
        return sendJson(res, 200, info);
      }

      // Save client-rendered weekly PNG (single or multi-zip) into Drive + History
      if (pathname === '/api/reports/weekly/save' && req.method === 'POST') {
        const { items } = await readJsonBody(req, 40 * 1024 * 1024);
        if (!Array.isArray(items) || items.length === 0) {
          return sendError(res, 400, 'No report items provided');
        }
        const visibleClients = filterClientsForUser(db, user);
        const zipEntries = [];
        const savedEntries = [];

        for (const item of items) {
          const client = visibleClients.find((c) => c.id === item.clientId);
          if (!client) continue;
          const m = computeClientMonth(client.startDate);
          await syncClientMonthState(db, client);
          const b64 = item.pngBase64.includes(',') ? item.pngBase64.split(',')[1] : item.pngBase64;
          const pngBuf = Buffer.from(b64, 'base64');
          const fileName = `${sanitizePathSegment(client.name)}_Weekly_Month${m}_${todayIso()}.png`;

          const uploaded = await uploadFileToClientFolder(
            client,
            m,
            'Reports/Weekly',
            fileName,
            pngBuf,
            'image/png',
            db.settings.driveFolderUrl
          );

          const histEntry = {
            id: 'rep_' + crypto.randomBytes(4).toString('hex'),
            clientId: client.id,
            clientName: client.name,
            month: m,
            type: 'weekly',
            fileName,
            downloadUrl: uploaded.driveUrl,
            localUrl: `/api/drive/file?client=${encodeURIComponent(sanitizePathSegment(client.name))}&month=month${m}&sub=${encodeURIComponent('Reports/Weekly')}&file=${encodeURIComponent(sanitizePathSegment(fileName))}`,
            createdAt: new Date().toISOString(),
          };
          savedEntries.push(histEntry);
          zipEntries.push([fileName, pngBuf]);
        }

        await addReportHistory(savedEntries);

        if (zipEntries.length > 1) {
          const zipBuf = writeZip(zipEntries);
          return sendJson(res, 200, {
            saved: savedEntries,
            bundleFileName: `Weekly_Reports_${todayIso()}.zip`,
            bundleMime: 'application/zip',
            bundleBase64: zipBuf.toString('base64'),
          });
        }

        return sendJson(res, 200, { saved: savedEntries });
      }

      // Generate Monthly PPTX (single PPTX or multi-client ZIP) and upload to Drive/History
      if (pathname === '/api/reports/monthly' && req.method === 'POST') {
        const { clientIds } = await readJsonBody(req);
        const visibleClients = filterClientsForUser(db, user);
        const targets = Array.isArray(clientIds) && clientIds.length
          ? visibleClients.filter((c) => clientIds.includes(c.id))
          : visibleClients.filter((c) => c.state !== 'lost');

        if (targets.length === 0) {
          return sendError(res, 400, 'No matching customers selected');
        }

        const zipEntries = [];
        const savedEntries = [];

        for (const client of targets) {
          const m = computeClientMonth(client.startDate);
          await syncClientMonthState(db, client);
          const completedTasks = db.tasks.filter(
            (t) => t.clientId === client.id && Number(t.month) === m && t.status === 'completed'
          );
          const pptxBuf = await buildMonthlyReportPptx(client, m, completedTasks, db.settings.monthlyTemplateUrl);
          const fileName = `${sanitizePathSegment(client.name)}_Monthly_Month${m}_${todayIso()}.pptx`;

          const uploaded = await uploadFileToClientFolder(
            client,
            m,
            'Reports/Monthly',
            fileName,
            pptxBuf,
            MIME_TYPES['.pptx'],
            db.settings.driveFolderUrl
          );

          const histEntry = {
            id: 'rep_' + crypto.randomBytes(4).toString('hex'),
            clientId: client.id,
            clientName: client.name,
            month: m,
            type: 'monthly',
            fileName,
            downloadUrl: uploaded.driveUrl,
            localUrl: `/api/drive/file?client=${encodeURIComponent(sanitizePathSegment(client.name))}&month=month${m}&sub=${encodeURIComponent('Reports/Monthly')}&file=${encodeURIComponent(sanitizePathSegment(fileName))}`,
            createdAt: new Date().toISOString(),
          };
          savedEntries.push(histEntry);
          zipEntries.push([fileName, pptxBuf]);
        }

        await addReportHistory(savedEntries);

        if (zipEntries.length === 1) {
          return sendJson(res, 200, {
            saved: savedEntries,
            fileName: zipEntries[0][0],
            mimeType: MIME_TYPES['.pptx'],
            fileBase64: zipEntries[0][1].toString('base64'),
          });
        }

        const zipBuf = writeZip(zipEntries);
        return sendJson(res, 200, {
          saved: savedEntries,
          fileName: `Monthly_Reports_${todayIso()}.zip`,
          mimeType: 'application/zip',
          fileBase64: zipBuf.toString('base64'),
        });
      }

      /* -------------------- SETTINGS & ADMIN USERS -------------------- */
      if (pathname === '/api/settings' && req.method === 'PUT') {
        const body = await readJsonBody(req);
        const allowedTextSizes = ['small', 'medium', 'large', 'xlarge'];
        const nextTextSize =
          user.privilege === 'admin' && allowedTextSizes.includes(body.textSize)
            ? body.textSize
            : (db.settings.textSize || 'medium');
        const nextSettings = {
          weeklyTemplateUrl: (body.weeklyTemplateUrl || db.settings.weeklyTemplateUrl).trim(),
          monthlyTemplateUrl: (body.monthlyTemplateUrl || db.settings.monthlyTemplateUrl).trim(),
          driveFolderUrl: (body.driveFolderUrl || db.settings.driveFolderUrl).trim(),
          textSize: nextTextSize,
        };
        if (body.googleAuth && user.privilege === 'admin') {
          saveGoogleAuthConfig(body.googleAuth);
        }
        await updateSettings(nextSettings);
        const authCfg = loadGoogleAuthConfig();
        return sendJson(res, 200, {
          settings: nextSettings,
          googleAuthStatus: {
            mode: authCfg.mode || 'local',
            connected: Boolean(authCfg.serviceAccountJson || authCfg.oauthAccessToken),
          },
        });
      }

      if (pathname === '/api/users' && req.method === 'GET') {
        if (user.privilege !== 'admin') return sendError(res, 403, 'Admin privilege required');
        const sheetUsers = await listPublicUsers();
        const usersWithAssignments = sheetUsers.map((u) => ({
          ...u,
          assignedClientIds: u.privilege === 'admin'
            ? db.clients.map((c) => c.id)
            : (db.userAssignments[u.username] || []),
        }));
        return sendJson(res, 200, { users: usersWithAssignments });
      }

      if (pathname === '/api/users/assign' && req.method === 'POST') {
        if (user.privilege !== 'admin') return sendError(res, 403, 'Admin privilege required');
        const { username, clientIds } = await readJsonBody(req);
        if (!username) return sendError(res, 400, 'Username is required');
        const ids = Array.isArray(clientIds) ? clientIds : [];
        await setUserAssignment(username, ids);
        return sendJson(res, 200, { ok: true, assignedClientIds: ids });
      }

      return sendError(res, 404, 'API endpoint not found');
    }

    /* -------------------- STATIC FRONTEND FILES -------------------- */
    let reqPath = pathname === '/' ? '/index.html' : pathname;
    const filePath = path.normalize(path.join(PUBLIC_DIR, reqPath));
    if (!filePath.startsWith(PUBLIC_DIR) || !fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
      res.writeHead(404, { 'Content-Type': 'text/plain' });
      return res.end('Not found');
    }
    const ext = path.extname(filePath).toLowerCase();
    res.writeHead(200, { 'Content-Type': MIME_TYPES[ext] || 'application/octet-stream' });
    fs.createReadStream(filePath).pipe(res);
  } catch (err) {
    console.error('[Server Error]', err);
    if (!res.headersSent) {
      sendError(res, 500, err.message || 'Internal server error');
    }
  }
});

server.listen(PORT, () => {
  console.log(`Agency CRM running at http://localhost:${PORT}`);
});
