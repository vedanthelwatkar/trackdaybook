/**
 * Which OneDrive file is the workbook. Both IDs come from `.env`; they identify your file, so
 * they're configuration, not code. See README → "Finding your drive and item IDs". Optional:
 * without them, or for any other account, Daybook uses MyTracker.xlsx at the top of the signed-in
 * account's OneDrive and creates it there if needed.
 */
let target = {
  driveId: import.meta.env.VITE_ONEDRIVE_DRIVE_ID?.trim() ?? '',
  itemId: import.meta.env.VITE_ONEDRIVE_ITEM_ID?.trim() ?? '',
}

export const fileTarget = () => target

/** Mock mode and tests point the app at a fake file. */
export function setFileTarget(next: { driveId: string; itemId: string }) {
  target = next
}

export const WORKBOOK_LABEL = 'MyTracker.xlsx'

export function configError(): string | null {
  if (!import.meta.env.VITE_MSAL_CLIENT_ID) {
    return 'VITE_MSAL_CLIENT_ID is not set. Copy .env.example to .env and add your Entra app registration.'
  }
  return null
}
