#!/bin/sh
# Writes runtime configuration from environment variables so the same image can be
# deployed anywhere without rebuilding, and without baking settings into the image.
set -e
esc() { printf '%s' "$1" | sed 's/\\/\\\\/g; s/"/\\"/g'; }
cat > /usr/share/nginx/html/config.json <<JSON
{
  "tenantId": "$(esc "${ENTRA_TENANT_ID:-}")",
  "clientId": "$(esc "${ENTRA_CLIENT_ID:-}")",
  "sharePointFolderUrl": "$(esc "${SHAREPOINT_FOLDER_URL:-}")",
  "redirectUri": "$(esc "${REDIRECT_URI:-}")",
  "appName": "$(esc "${APP_NAME:-AI Photo Finder}")",
  "photoFolderLink": "$(esc "${PHOTO_FOLDER_LINK:-}")",
  "photoApiUrl": "$(esc "${PHOTO_API_URL:-}")"
}
JSON
exec nginx -g 'daemon off;'
