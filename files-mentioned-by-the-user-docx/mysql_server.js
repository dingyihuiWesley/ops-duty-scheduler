import http from "node:http";
import fs from "node:fs/promises";
import path from "node:path";
import os from "node:os";
import { fileURLToPath } from "node:url";
import { spawn } from "node:child_process";
import { randomBytes, pbkdf2Sync, timingSafeEqual } from "node:crypto";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const HTML_FILE = path.join(__dirname, "值班排班工具.html");
const PORT = Number(process.env.PORT || 8787);
const PASSWORD_ITERATIONS = Number(process.env.AUTH_PASSWORD_ITERATIONS || 120000);
const SESSION_TTL_MS = Number(process.env.AUTH_SESSION_TTL_MS || 12 * 60 * 60 * 1000);
const MAX_JSON_BODY_BYTES = Number(process.env.MAX_JSON_BODY_BYTES || 25 * 1024 * 1024);

const dbConfig = {
  host: process.env.MYSQL_HOST || "127.0.0.1",
  port: Number(process.env.MYSQL_PORT || 3306),
  user: process.env.MYSQL_USER || "root",
  password: process.env.MYSQL_PASSWORD || "",
  database: process.env.MYSQL_DATABASE || "ops_duty_schedule"
};

let dbReady = false;
const sessions = new Map();

function localNetworkAddress() {
  for (const interfaces of Object.values(os.networkInterfaces())) {
    for (const item of interfaces || []) {
      if (item.family === "IPv4" && !item.internal) return item.address;
    }
  }
  return "127.0.0.1";
}

function commonHeaders(contentType) {
  return {
    "content-type": contentType,
    "cache-control": "no-store",
    "access-control-allow-origin": "*",
    "access-control-allow-methods": "GET,POST,OPTIONS",
    "access-control-allow-headers": "content-type, authorization"
  };
}

function jsonResponse(res, status, payload) {
  res.writeHead(status, commonHeaders("application/json; charset=utf-8"));
  res.end(JSON.stringify(payload));
}

async function readRequestJson(req) {
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    size += chunk.length;
    if (size > MAX_JSON_BODY_BYTES) {
      throw new Error("请求体过大");
    }
    chunks.push(chunk);
  }
  const text = Buffer.concat(chunks).toString("utf8");
  return text ? JSON.parse(text) : {};
}

function sqlString(value) {
  return `'${String(value).replace(/\\/g, "\\\\").replace(/'/g, "''")}'`;
}

function passwordHash(password, salt, iterations = PASSWORD_ITERATIONS) {
  return pbkdf2Sync(String(password), salt, iterations, 32, "sha256").toString("hex");
}

function makePasswordRecord(password) {
  const salt = randomBytes(16).toString("hex");
  return {
    salt,
    iterations: PASSWORD_ITERATIONS,
    hash: passwordHash(password, salt, PASSWORD_ITERATIONS)
  };
}

function verifyPassword(password, user) {
  const expected = Buffer.from(user.passwordHash, "hex");
  const actual = Buffer.from(passwordHash(password, user.passwordSalt, user.passwordIterations), "hex");
  return expected.length === actual.length && timingSafeEqual(expected, actual);
}

function cleanupSessions() {
  const now = Date.now();
  for (const [token, session] of sessions.entries()) {
    if (session.expiresAt <= now) sessions.delete(token);
  }
}

function createSession(user) {
  cleanupSessions();
  const token = randomBytes(32).toString("hex");
  const session = {
    userId: user.id,
    username: user.username,
    expiresAt: Date.now() + SESSION_TTL_MS
  };
  sessions.set(token, session);
  return { token, session };
}

function sessionFromRequest(req) {
  cleanupSessions();
  const header = req.headers.authorization || "";
  const match = String(header).match(/^Bearer\s+(.+)$/i);
  if (!match) return null;
  const token = match[1].trim();
  const session = sessions.get(token);
  if (!session || session.expiresAt <= Date.now()) {
    sessions.delete(token);
    return null;
  }
  session.expiresAt = Date.now() + SESSION_TTL_MS;
  return { token, session };
}

function requireSession(req, res) {
  const auth = sessionFromRequest(req);
  if (auth) return auth;
  jsonResponse(res, 401, { ok: false, error: "未登录或登录已过期" });
  return null;
}

function mysqlArgs(useDatabase = true, batch = false) {
  const args = [
    "-h", dbConfig.host,
    "-P", String(dbConfig.port),
    "-u", dbConfig.user
  ];
  if (dbConfig.password) args.push(`-p${dbConfig.password}`);
  if (batch) args.push("--batch", "--raw", "--skip-column-names");
  if (useDatabase) args.push(dbConfig.database);
  return args;
}

function runMysql(sql, { useDatabase = true, batch = false } = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn("mysql", mysqlArgs(useDatabase, batch), {
      stdio: ["pipe", "pipe", "pipe"]
    });
    const stdout = [];
    const stderr = [];
    child.stdout.on("data", chunk => stdout.push(chunk));
    child.stderr.on("data", chunk => stderr.push(chunk));
    child.on("error", reject);
    child.on("close", code => {
      const out = Buffer.concat(stdout).toString("utf8");
      const err = Buffer.concat(stderr).toString("utf8");
      if (code === 0) resolve(out);
      else reject(new Error(err || `mysql exited with code ${code}`));
    });
    child.stdin.end(sql);
  });
}

function parseExcelRows(filename, base64Data) {
  const script = String.raw`
import base64, html.parser, io, json, re, sys, zipfile
from xml.etree import ElementTree as ET

payload = json.load(sys.stdin)
data = base64.b64decode(payload.get("data", ""))

def clean(value):
    if value is None:
        return ""
    text = str(value).replace("\r", "\n").strip()
    text = re.sub(r"\n+", "\n", text)
    if re.fullmatch(r"-?\d+\.0", text):
        text = text[:-2]
    return text

def col_index(ref):
    letters = re.sub(r"[^A-Z]", "", ref.upper())
    value = 0
    for ch in letters:
        value = value * 26 + ord(ch) - 64
    return max(0, value - 1)

def parse_xlsx(blob):
    with zipfile.ZipFile(io.BytesIO(blob)) as zf:
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si"):
                shared.append(clean("".join(t.text or "" for t in si.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t"))))
        sheet_names = [name for name in zf.namelist() if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")]
        if not sheet_names:
            return []
        root = ET.fromstring(zf.read(sorted(sheet_names)[0]))
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        rows = []
        for row in root.iter(ns + "row"):
            values = {}
            for cell in row.iter(ns + "c"):
                ref = cell.attrib.get("r", "")
                idx = col_index(ref)
                cell_type = cell.attrib.get("t", "")
                text = ""
                if cell_type == "inlineStr":
                    inline = cell.find(ns + "is")
                    if inline is not None:
                        text = clean("".join(t.text or "" for t in inline.iter(ns + "t")))
                else:
                    node = cell.find(ns + "v")
                    if node is not None:
                        raw = clean(node.text)
                        if cell_type == "s" and raw.isdigit():
                            text = shared[int(raw)] if int(raw) < len(shared) else ""
                        else:
                            text = raw
                values[idx] = text
            if values:
                width = max(values) + 1
                rows.append([values.get(i, "") for i in range(width)])
        return rows

class TableParser(html.parser.HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows = []
        self.row = None
        self.cell = None
        self.in_cell = False

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.row = []
        elif tag in ("td", "th") and self.row is not None:
            self.cell = []
            self.in_cell = True

    def handle_data(self, data):
        if self.in_cell and self.cell is not None:
            self.cell.append(data)

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.in_cell:
            self.row.append(clean("".join(self.cell)))
            self.cell = None
            self.in_cell = False
        elif tag == "tr" and self.row is not None:
            if any(clean(item) for item in self.row):
                self.rows.append(self.row)
            self.row = None

def parse_html_table(blob):
    text = blob.decode("utf-8", errors="ignore")
    parser = TableParser()
    parser.feed(text)
    return parser.rows

rows = parse_xlsx(data) if data[:2] == b"PK" else parse_html_table(data)
json.dump({"rows": rows}, sys.stdout, ensure_ascii=False)
`;
  return new Promise((resolve, reject) => {
    const child = spawn("python3", ["-c", script], { stdio: ["pipe", "pipe", "pipe"] });
    const stdout = [];
    const stderr = [];
    child.stdout.on("data", chunk => stdout.push(chunk));
    child.stderr.on("data", chunk => stderr.push(chunk));
    child.on("error", reject);
    child.on("close", code => {
      const out = Buffer.concat(stdout).toString("utf8");
      const err = Buffer.concat(stderr).toString("utf8");
      if (code !== 0) {
        reject(new Error(err || `Excel 解析失败：${code}`));
        return;
      }
      try {
        const parsed = JSON.parse(out || "{}");
        resolve({ filename, rows: Array.isArray(parsed.rows) ? parsed.rows : [] });
      } catch (error) {
        reject(error);
      }
    });
    child.stdin.end(JSON.stringify({ filename, data: base64Data }));
  });
}

async function ensureDb() {
  if (dbReady) return;
  await runMysql(`
    CREATE DATABASE IF NOT EXISTS ${dbConfig.database}
      DEFAULT CHARACTER SET utf8mb4
      DEFAULT COLLATE utf8mb4_unicode_ci;
  `, { useDatabase: false });
  await runMysql(`
    CREATE TABLE IF NOT EXISTS schedule_state (
      id TINYINT UNSIGNED NOT NULL PRIMARY KEY,
      state_json JSON NOT NULL,
      updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
  `);
  await runMysql(`
    CREATE TABLE IF NOT EXISTS schedule_state_history (
      id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT PRIMARY KEY,
      state_json JSON NOT NULL,
      created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
  `);
  await runMysql(`
    CREATE TABLE IF NOT EXISTS admin_users (
      id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT PRIMARY KEY,
      username VARCHAR(64) NOT NULL UNIQUE,
      password_hash CHAR(64) NOT NULL,
      password_salt CHAR(32) NOT NULL,
      password_iterations INT UNSIGNED NOT NULL DEFAULT ${PASSWORD_ITERATIONS},
      active TINYINT(1) NOT NULL DEFAULT 1,
      created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
      updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
      last_login_at TIMESTAMP NULL DEFAULT NULL
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
  `);
  await ensureDefaultAdminUser();
  dbReady = true;
}

async function ensureDefaultAdminUser() {
  const output = await runMysql("SELECT COUNT(*) FROM admin_users", { batch: true });
  if (Number(output.trim() || 0) > 0) return;
  const username = String(process.env.ADMIN_USERNAME || "admin").trim();
  const password = String(process.env.ADMIN_PASSWORD || "wsj1234");
  const record = makePasswordRecord(password);
  await runMysql(`
    INSERT INTO admin_users (username, password_hash, password_salt, password_iterations)
    VALUES (${sqlString(username)}, ${sqlString(record.hash)}, ${sqlString(record.salt)}, ${record.iterations})
  `);
  console.log(`已创建默认管理员用户：${username}。生产环境请通过 ADMIN_USERNAME/ADMIN_PASSWORD 设置初始账号并及时修改密码。`);
}

function parseUserRow(output) {
  const line = output.trim();
  if (!line) return null;
  const [id, username, passwordHashValue, passwordSalt, passwordIterations, active] = line.split("\t");
  return {
    id: Number(id),
    username,
    passwordHash: passwordHashValue,
    passwordSalt,
    passwordIterations: Number(passwordIterations),
    active: active === "1"
  };
}

function stateHasScheduleData(state) {
  if (!state || typeof state !== "object") return false;
  const hasStaff = Array.isArray(state.staff) && state.staff.length > 0;
  const hasAssignments = state.assignments && typeof state.assignments === "object" && Object.values(state.assignments).some(day => {
    if (!day || typeof day !== "object") return false;
    return Object.values(day).some(value => Array.isArray(value) && value.length > 0);
  });
  return hasStaff || hasAssignments;
}

async function findUserByUsername(username) {
  const output = await runMysql(`
    SELECT id, username, password_hash, password_salt, password_iterations, active
    FROM admin_users
    WHERE username = ${sqlString(username)}
    LIMIT 1
  `, { batch: true });
  return parseUserRow(output);
}

async function handleApi(req, res) {
  try {
    await ensureDb();
    const url = new URL(req.url || "/", `http://${req.headers.host || "localhost"}`);
    const pathname = decodeURIComponent(url.pathname);

    if (req.method === "POST" && pathname === "/api/login") {
      const body = await readRequestJson(req);
      const username = String(body.username || "").trim();
      const password = String(body.password || "");
      if (!username || !password) {
        return jsonResponse(res, 400, { ok: false, error: "请输入用户名和密码" });
      }
      const user = await findUserByUsername(username);
      if (!user || !user.active || !verifyPassword(password, user)) {
        return jsonResponse(res, 401, { ok: false, error: "用户名或密码不正确" });
      }
      await runMysql(`UPDATE admin_users SET last_login_at = CURRENT_TIMESTAMP WHERE id = ${user.id}`);
      const { token, session } = createSession(user);
      return jsonResponse(res, 200, {
        ok: true,
        token,
        user: { username: session.username },
        expiresAt: new Date(session.expiresAt).toISOString()
      });
    }

    if (req.method === "GET" && pathname === "/api/session") {
      const auth = requireSession(req, res);
      if (!auth) return;
      return jsonResponse(res, 200, {
        ok: true,
        user: { username: auth.session.username },
        expiresAt: new Date(auth.session.expiresAt).toISOString()
      });
    }

    if (req.method === "POST" && pathname === "/api/logout") {
      const auth = sessionFromRequest(req);
      if (auth) sessions.delete(auth.token);
      return jsonResponse(res, 200, { ok: true });
    }

    if (req.method === "POST" && pathname === "/api/parse-schedule-excel") {
      const body = await readRequestJson(req);
      const filename = String(body.filename || "排班表.xlsx");
      const data = String(body.data || "");
      if (!data) return jsonResponse(res, 400, { ok: false, error: "缺少 Excel 文件内容" });
      const parsed = await parseExcelRows(filename, data);
      if (!parsed.rows.length) return jsonResponse(res, 400, { ok: false, error: "未读取到表格内容" });
      return jsonResponse(res, 200, { ok: true, ...parsed });
    }

    if (req.method === "GET" && pathname === "/api/schedule-state") {
      const output = await runMysql(
        "SELECT state_json, DATE_FORMAT(updated_at, '%Y-%m-%dT%H:%i:%s') FROM schedule_state WHERE id = 1",
        { batch: true }
      );
      const line = output.trim();
      const [stateJson, updatedAt] = line ? line.split("\t") : [];
      return jsonResponse(res, 200, {
        ok: true,
        state: stateJson ? JSON.parse(stateJson) : null,
        updatedAt: updatedAt || null
      });
    }

    if (req.method === "POST" && pathname === "/api/schedule-state") {
      const body = await readRequestJson(req);
      if (!body || typeof body.state !== "object" || Array.isArray(body.state)) {
        return jsonResponse(res, 400, { ok: false, error: "缺少 state 数据" });
      }
      if (!body.allowEmpty && !stateHasScheduleData(body.state)) {
        return jsonResponse(res, 400, { ok: false, error: "拒绝保存空排班数据" });
      }
      const stateJson = JSON.stringify(body.state);
      const stateLiteral = sqlString(stateJson);
      await runMysql(`
        INSERT INTO schedule_state (id, state_json)
        VALUES (1, ${stateLiteral})
        ON DUPLICATE KEY UPDATE state_json = VALUES(state_json);
        INSERT INTO schedule_state_history (state_json) VALUES (${stateLiteral});
      `);
      return jsonResponse(res, 200, { ok: true });
    }

    return jsonResponse(res, 404, { ok: false, error: "接口不存在" });
  } catch (error) {
    console.error(error);
    return jsonResponse(res, 500, { ok: false, error: error.message });
  }
}

const server = http.createServer(async (req, res) => {
  if (req.method === "OPTIONS") {
    res.writeHead(204, commonHeaders("text/plain; charset=utf-8"));
    res.end();
    return;
  }
  const url = new URL(req.url || "/", `http://${req.headers.host || "localhost"}`);
  const pathname = decodeURIComponent(url.pathname);
  if (pathname.startsWith("/api/")) return handleApi(req, res);
  if (req.method !== "GET" || !["/", "/值班排班工具.html"].includes(pathname)) {
    res.writeHead(404, commonHeaders("text/plain; charset=utf-8"));
    res.end("Not found");
    return;
  }
  const html = await fs.readFile(HTML_FILE);
  res.writeHead(200, commonHeaders("text/html; charset=utf-8"));
  res.end(html);
});

server.listen(PORT, () => {
  const address = localNetworkAddress();
  console.log(`排班工具已启动：http://${address}:${PORT}`);
  console.log(`本机访问：http://127.0.0.1:${PORT}`);
  console.log(`MySQL：${dbConfig.user}@${dbConfig.host}:${dbConfig.port}/${dbConfig.database}`);
});
