/// <reference types="vite/client" />

interface ImportMetaEnv {
  readonly VITE_MSAL_CLIENT_ID?: string
  readonly VITE_MSAL_TENANT?: string
  readonly VITE_MSAL_REDIRECT_URI?: string
  readonly VITE_MOCK_GRAPH?: string
  readonly VITE_ONEDRIVE_DRIVE_ID?: string
  readonly VITE_ONEDRIVE_ITEM_ID?: string
}
