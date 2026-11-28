#!/bin/bash
# Glass Loupe · 一键安装到 PowerPoint for Mac
#   ① 复制加载项网页文件到 ~/Library/Application Support/GlassLoupe
#   ② 生成本地 HTTPS 证书（仅 localhost）
#   ③ 把本地证书加入「登录」钥匙串信任（会弹出一次系统密码框）
#   ④ 注册开机自启的本地服务（launchd，仅监听 127.0.0.1 / ::1）
#   ⑤ 把清单文件放进 PowerPoint 的侧载目录
# 重复运行即可更新；卸载请运行 scripts/uninstall.sh
set -euo pipefail

cd "$(dirname "$0")/.."
PROJECT="$(pwd)"
APP_DIR="$HOME/Library/Application Support/GlassLoupe"
WWW="$APP_DIR/www"
CERTS="$APP_DIR/certs"
PORT=3077
LABEL="com.glassloupe.addin"
PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"
WEF="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
KEYCHAIN="$HOME/Library/Keychains/login.keychain-db"
CA_NAME="Glass Loupe Local CA"

say() { printf "\n\033[1m%s\033[0m\n" "$1"; }

NODE_BIN="$(command -v node || true)"
if [ -z "$NODE_BIN" ]; then
  echo "未找到 Node.js（需要 18 以上）。请先安装：https://nodejs.org" >&2
  exit 1
fi
NODE_BIN="$(readlink -f "$NODE_BIN" 2>/dev/null || echo "$NODE_BIN")"

say "① 复制加载项文件 → $WWW"
mkdir -p "$WWW" "$CERTS" "$APP_DIR/logs"
rsync -a --delete "$PROJECT/src/" "$WWW/"
cp "$PROJECT/server.mjs" "$APP_DIR/server.mjs"

say "② 本地 HTTPS 证书"
if [ ! -f "$CERTS/ca.crt" ] || [ ! -f "$CERTS/ca.key" ]; then
  openssl req -x509 -new -nodes -newkey rsa:2048 -sha256 -days 3650 \
    -keyout "$CERTS/ca.key" -out "$CERTS/ca.crt" -subj "/CN=$CA_NAME" \
    -addext "basicConstraints=critical,CA:TRUE" \
    -addext "keyUsage=critical,keyCertSign,cRLSign" 2>/dev/null
  rm -f "$CERTS/localhost.crt"
  echo "已生成本地根证书：${CA_NAME}（10 年）"
fi
if [ ! -f "$CERTS/localhost.crt" ] || ! openssl x509 -checkend 2592000 -noout -in "$CERTS/localhost.crt" >/dev/null; then
  cat > "$CERTS/ext.cnf" <<EOF
basicConstraints=CA:FALSE
keyUsage=critical,digitalSignature,keyEncipherment
extendedKeyUsage=serverAuth
subjectAltName=DNS:localhost,IP:127.0.0.1,IP:::1
EOF
  openssl req -new -nodes -newkey rsa:2048 -keyout "$CERTS/localhost.key" \
    -out "$CERTS/localhost.csr" -subj "/CN=localhost" 2>/dev/null
  openssl x509 -req -in "$CERTS/localhost.csr" -CA "$CERTS/ca.crt" -CAkey "$CERTS/ca.key" \
    -CAcreateserial -out "$CERTS/localhost.crt" -days 820 -sha256 -extfile "$CERTS/ext.cnf" 2>/dev/null
  echo "已生成 localhost 证书（820 天，过期前重新运行本脚本即可续期）"
fi
chmod 600 "$CERTS"/*.key

say "③ 信任本地证书"
if security verify-cert -c "$CERTS/localhost.crt" -p ssl -s localhost -k "$KEYCHAIN" >/dev/null 2>&1; then
  echo "证书已受信任"
else
  echo "macOS 会弹出对话框，请输入登录密码以信任「${CA_NAME}」（只用于本机 localhost）。"
  security add-trusted-cert -r trustRoot -p ssl -k "$KEYCHAIN" "$CERTS/ca.crt"
fi

say "④ 本地服务（开机自启）"
if lsof -iTCP:$PORT -sTCP:LISTEN -P >/dev/null 2>&1 && ! launchctl print "gui/$(id -u)/$LABEL" >/dev/null 2>&1; then
  echo "端口 $PORT 已被其他程序占用，请先关闭它：" >&2
  lsof -iTCP:$PORT -sTCP:LISTEN -P >&2
  exit 1
fi
mkdir -p "$HOME/Library/LaunchAgents"
cat > "$PLIST" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key><string>$LABEL</string>
  <key>ProgramArguments</key>
  <array><string>$NODE_BIN</string><string>$APP_DIR/server.mjs</string></array>
  <key>EnvironmentVariables</key>
  <dict>
    <key>GLASS_LOUPE_WWW</key><string>$WWW</string>
    <key>GLASS_LOUPE_CERTS</key><string>$CERTS</string>
    <key>GLASS_LOUPE_PORT</key><string>$PORT</string>
  </dict>
  <key>RunAtLoad</key><true/>
  <key>KeepAlive</key><true/>
  <key>StandardOutPath</key><string>$APP_DIR/logs/server.log</string>
  <key>StandardErrorPath</key><string>$APP_DIR/logs/server.log</string>
</dict>
</plist>
EOF
launchctl bootout "gui/$(id -u)/$LABEL" 2>/dev/null || true
sleep 0.5
launchctl bootstrap "gui/$(id -u)" "$PLIST"

say "⑤ 侧载到 PowerPoint"
mkdir -p "$WEF"
cp "$PROJECT/manifest.xml" "$WEF/glass-loupe.xml"
echo "清单已放入：$WEF/glass-loupe.xml"

say "⑥ 自检"
ok=0
for _ in $(seq 1 20); do
  if curl -fsS --cacert "$CERTS/ca.crt" "https://localhost:$PORT/taskpane.html" -o /dev/null 2>/dev/null; then ok=1; break; fi
  sleep 0.5
done
if [ "$ok" = 1 ]; then
  echo "✅ 本地服务正常：https://localhost:$PORT"
  if security verify-cert -c "$CERTS/localhost.crt" -p ssl -s localhost -k "$KEYCHAIN" >/dev/null 2>&1; then
    echo "✅ 证书已被系统信任"
  else
    echo "⚠️ 证书尚未被系统信任，PowerPoint 将无法加载面板。请重新运行本脚本并在弹窗中输入密码。" >&2
  fi
else
  echo "⚠️ 本地服务未通过自检，日志：$APP_DIR/logs/server.log" >&2
  tail -n 20 "$APP_DIR/logs/server.log" >&2 || true
  exit 1
fi

cat <<EOF

安装完成。接下来：
  1. 完全退出并重新打开 PowerPoint
  2. 「插入」→「加载项」→「我的加载项」，在「开发人员加载项」里点「玻璃放大镜」
  3. 之后在「开始」选项卡右侧点「玻璃放大镜」按钮打开面板
EOF
