/**
 * Simple RBAC auth.
 * Users are stored in backend/users.json (created on first run).
 * Two roles: "admin" (full access incl. refresh/sync triggers) and
 * "viewer" (read-only dashboard access).
 *
 * For a small team this flat-file approach is fine. If you outgrow it,
 * swap loadUsers/saveUsers for real database calls and the rest of the
 * module stays the same.
 */

const fs = require('fs');
const path = require('path');
const bcrypt = require('bcryptjs');
const jwt = require('jsonwebtoken');

const USERS_FILE = path.join(__dirname, 'users.json');
const JWT_SECRET = process.env.JWT_SECRET || 'change-this-secret-in-env';
const TOKEN_EXPIRY = '12h';

function loadUsers() {
  try {
    return JSON.parse(fs.readFileSync(USERS_FILE, 'utf8'));
  } catch {
    return [];
  }
}

function saveUsers(users) {
  fs.writeFileSync(USERS_FILE, JSON.stringify(users, null, 2));
}

// Create the first admin account if no users exist yet.
function ensureDefaultAdmin() {
  const users = loadUsers();
  if (users.length > 0) return;

  const defaultPassword = process.env.DEFAULT_ADMIN_PASSWORD || 'ChangeMe123!';
  const hash = bcrypt.hashSync(defaultPassword, 10);
  users.push({ username: 'admin', passwordHash: hash, role: 'admin' });
  saveUsers(users);
  console.log('============================================');
  console.log(' Created default admin account:');
  console.log('   username: admin');
  console.log(`   password: ${defaultPassword}`);
  console.log(' Log in once and add real users, then remove/');
  console.log(' change this account.');
  console.log('============================================');
}

function findUser(username) {
  return loadUsers().find((u) => u.username === username);
}

function addUser(username, password, role) {
  const users = loadUsers();
  if (users.find((u) => u.username === username)) {
    throw new Error('User already exists');
  }
  const passwordHash = bcrypt.hashSync(password, 10);
  users.push({ username, passwordHash, role });
  saveUsers(users);
}

function removeUser(username) {
  const users = loadUsers().filter((u) => u.username !== username);
  saveUsers(users);
}

function verifyPassword(user, password) {
  return bcrypt.compareSync(password, user.passwordHash);
}

function issueToken(user) {
  return jwt.sign({ username: user.username, role: user.role }, JWT_SECRET, {
    expiresIn: TOKEN_EXPIRY,
  });
}

// Express middleware: requires a valid token, attaches req.user
function requireAuth(req, res, next) {
  const header = req.headers.authorization || '';
  const token = header.startsWith('Bearer ') ? header.slice(7) : null;
  if (!token) return res.status(401).json({ error: 'Missing token' });

  try {
    req.user = jwt.verify(token, JWT_SECRET);
    next();
  } catch {
    return res.status(401).json({ error: 'Invalid or expired token' });
  }
}

// Express middleware factory: requires one of the given roles
function requireRole(...roles) {
  return (req, res, next) => {
    if (!req.user || !roles.includes(req.user.role)) {
      return res.status(403).json({ error: 'Insufficient permissions' });
    }
    next();
  };
}

module.exports = {
  ensureDefaultAdmin,
  findUser,
  addUser,
  removeUser,
  verifyPassword,
  issueToken,
  requireAuth,
  requireRole,
  loadUsers,
};
