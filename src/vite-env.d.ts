/// <reference types="vite/client" />
interface ImportMetaEnv {
  readonly VITE_ENTRA_TENANT_ID?: string;
  readonly VITE_ENTRA_CLIENT_ID?: string;
  readonly VITE_SHAREPOINT_FOLDER_URL?: string;
  readonly VITE_REDIRECT_URI?: string;
  readonly VITE_APP_NAME?: string;
  readonly VITE_PHOTO_FOLDER_LINK?: string;
  readonly VITE_PHOTO_API_URL?: string;
  readonly VITE_BASE_PATH?: string;
}
interface ImportMeta {
  readonly env: ImportMetaEnv;
}
