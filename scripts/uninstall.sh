#!/bin/bash
# Glass Loupe · 卸载：停止本地服务、移除侧载清单、移除本地证书信任与文件
set -uo pipefail
APP_DIR="$HOME/Library/Application Support/GlassLoupe"
LABEL="com.glassloupe.addin"
PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"
WEF="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
KEYCHAIN="$HOME/Library/Keychains/login.keychain-db"

launchctl bootout "gui/$(id -u)/$LABEL" 2>/dev/null && echo "已停止本地服务"
rm -f "$PLIST"
rm -f "$WEF/glass-loupe.xml" && echo "已移除 PowerPoint 侧载清单"
if [ -f "$APP_DIR/certs/ca.crt" ]; then
  security remove-trusted-cert "$APP_DIR/certs/ca.crt" 2>/dev/null
  security delete-certificate -c "Glass Loupe Local CA" "$KEYCHAIN" 2>/dev/null && echo "已移除本地证书"
fi
rm -rf "$APP_DIR"
echo "卸载完成。已插入到演示文稿里的放大镜是普通图片和形状，不受影响。"
