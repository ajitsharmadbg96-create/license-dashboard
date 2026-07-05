#!/usr/bin/env bash
# ============================================================
# License Dashboard + Sent Items Sync — automated setup
# Run as root (or with sudo) on RHEL/CentOS 9
#
# Usage:
#   chmod +x setup.sh
#   ./setup.sh
# ============================================================
set -e

PROJECT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
BACKEND_DIR="$PROJECT_DIR/backend"
ENV_FILE="$BACKEND_DIR/.env"

echo "============================================="
echo " License Dashboard - Automated Setup"
echo " Project dir: $PROJECT_DIR"
echo "============================================="

# ---------- 1. Node.js ----------
if ! command -v node >/dev/null 2>&1; then
  echo ">> Node.js not found. Installing Node.js 20 LTS..."
  dnf module reset nodejs -y || true
  dnf install -y https://rpm.nodesource.com/pub_20.x/nodistro/repo/nodesource-release-el9-1.noarch.rpm
  dnf install -y nodejs
else
  echo ">> Node.js already installed: $(node -v)"
fi

# ---------- 2. Install dependencies ----------
echo ">> Installing backend dependencies..."
cd "$BACKEND_DIR"
npm install --no-fund --no-audit

# ---------- 3. Create .env if missing ----------
if [ ! -f "$ENV_FILE" ]; then
  cp "$BACKEND_DIR/.env.example" "$ENV_FILE"
  echo ">> Created .env from template (mock mode ON by default)."
else
  echo ">> .env already exists, leaving it untouched."
fi

# ---------- 4. Ask whether to configure real credentials now ----------
read -p "Configure real Zoho / Microsoft credentials now? (y/N): " CONFIGURE_NOW
if [[ "$CONFIGURE_NOW" =~ ^[Yy]$ ]]; then
  echo "---- Microsoft 365 ----"
  read -p "MS Tenant ID: " MS_TENANT_ID
  read -p "MS Client ID: " MS_CLIENT_ID
  read -p "MS Client Secret: " MS_CLIENT_SECRET
  echo "---- Zoho ----"
  read -p "Zoho Client ID: " ZOHO_CLIENT_ID
  read -p "Zoho Client Secret: " ZOHO_CLIENT_SECRET
  read -p "Zoho Refresh Token: " ZOHO_REFRESH_TOKEN
  read -p "Zoho Org ID: " ZOHO_ORG_ID
  read -p "Zoho Accounts Domain [https://accounts.zoho.com]: " ZOHO_ACCOUNTS_DOMAIN
  read -p "Zoho API Domain [https://mail.zoho.com]: " ZOHO_API_DOMAIN
  ZOHO_ACCOUNTS_DOMAIN=${ZOHO_ACCOUNTS_DOMAIN:-https://accounts.zoho.com}
  ZOHO_API_DOMAIN=${ZOHO_API_DOMAIN:-https://mail.zoho.com}

  # Write values into .env, replacing placeholders
  sed -i \
    -e "s|^USE_MOCK_DATA=.*|USE_MOCK_DATA=false|" \
    -e "s|^MS_TENANT_ID=.*|MS_TENANT_ID=$MS_TENANT_ID|" \
    -e "s|^MS_CLIENT_ID=.*|MS_CLIENT_ID=$MS_CLIENT_ID|" \
    -e "s|^MS_CLIENT_SECRET=.*|MS_CLIENT_SECRET=$MS_CLIENT_SECRET|" \
    -e "s|^ZOHO_CLIENT_ID=.*|ZOHO_CLIENT_ID=$ZOHO_CLIENT_ID|" \
    -e "s|^ZOHO_CLIENT_SECRET=.*|ZOHO_CLIENT_SECRET=$ZOHO_CLIENT_SECRET|" \
    -e "s|^ZOHO_REFRESH_TOKEN=.*|ZOHO_REFRESH_TOKEN=$ZOHO_REFRESH_TOKEN|" \
    -e "s|^ZOHO_ORG_ID=.*|ZOHO_ORG_ID=$ZOHO_ORG_ID|" \
    -e "s|^ZOHO_ACCOUNTS_DOMAIN=.*|ZOHO_ACCOUNTS_DOMAIN=$ZOHO_ACCOUNTS_DOMAIN|" \
    -e "s|^ZOHO_API_DOMAIN=.*|ZOHO_API_DOMAIN=$ZOHO_API_DOMAIN|" \
    "$ENV_FILE"

  echo ">> Credentials saved to .env. Live mode enabled."
else
  echo ">> Skipping credential setup. Running in MOCK DATA mode for now."
  echo "   Edit $ENV_FILE later and set USE_MOCK_DATA=false when ready."
fi

# ---------- 5. Firewall ----------
echo ">> Opening port 4000 in firewalld (if active)..."
if command -v firewall-cmd >/dev/null 2>&1; then
  firewall-cmd --permanent --add-port=4000/tcp || true
  firewall-cmd --reload || true
else
  echo "   firewalld not found/active, skipping. Make sure port 4000 is reachable another way (e.g. AWS Security Group)."
fi

# ---------- 6. Install pm2 and run persistently ----------
if ! command -v pm2 >/dev/null 2>&1; then
  echo ">> Installing pm2 (process manager)..."
  npm install -g pm2
fi

echo ">> Starting the app with pm2..."
cd "$BACKEND_DIR"
pm2 delete license-dashboard >/dev/null 2>&1 || true
pm2 start server.js --name license-dashboard
pm2 save

echo ""
echo "============================================="
echo " Setup complete."
echo "============================================="
echo " Dashboard URL:  http://<this-server-public-ip>:4000"
echo " Health check:   curl http://localhost:4000/api/health"
echo " View logs:      pm2 logs license-dashboard"
echo " Restart app:    pm2 restart license-dashboard"
echo ""
echo " To enable pm2 on server reboot, run the command pm2 just printed"
echo " above when it ran 'pm2 save' (or run 'pm2 startup' manually and"
echo " copy/run the line it gives you)."
echo "============================================="

# ---------- 7. Remind about mailbox mapping ----------
if [[ "$CONFIGURE_NOW" =~ ^[Yy]$ ]]; then
  echo ""
  echo "NOTE: Sent Items sync still needs mailbox mapping."
  echo "Edit: $BACKEND_DIR/services/sentItemsSync.js"
  echo "Fill in MAILBOX_MAP with { zohoAccountId, msUserPrincipalName } pairs,"
  echo "then run: pm2 restart license-dashboard"
fi
