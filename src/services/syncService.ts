import { ISyncPayload } from '../models/ISyncPayload';

const SYNC_PATH = '/api/sync/sharepoint';

/**
 * Handles backend API synchronization when SharePoint list items change.
 *
 * Sync strategies:
 *  1. Preferred: Power Automate flow on SP item change → calls backend API (no code needed here).
 *  2. Alternative: Backend polls SharePoint using GetListItemChangesSinceToken.
 *  3. SPFx-initiated: After a CRUD operation in SPFx, call this service to push the change.
 *
 * This service implements strategy #3. Configure `baseUrl` to point at your backend.
 */
export class SyncService {
  private _baseUrl: string;

  constructor(baseUrl: string) {
    this._baseUrl = baseUrl;
  }

  /** Posts a sync payload to the backend API. */
  public async syncItem(payload: ISyncPayload): Promise<void> {
    const url = `${this._baseUrl}${SYNC_PATH}`;
    const response = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });

    if (!response.ok) {
      throw new Error(`Sync failed: ${response.status} ${response.statusText}`);
    }
  }

  /** Convenience wrapper for CREATE actions. */
  public async syncCreate(listName: string, itemId: number, itemData: any): Promise<void> {
    return this.syncItem({
      listName,
      action: 'CREATE',
      itemId,
      itemData,
      timestamp: new Date().toISOString()
    });
  }

  /** Convenience wrapper for UPDATE actions. */
  public async syncUpdate(listName: string, itemId: number, itemData: any): Promise<void> {
    return this.syncItem({
      listName,
      action: 'UPDATE',
      itemId,
      itemData,
      timestamp: new Date().toISOString()
    });
  }

  /** Convenience wrapper for DELETE actions. */
  public async syncDelete(listName: string, itemId: number): Promise<void> {
    return this.syncItem({
      listName,
      action: 'DELETE',
      itemId,
      itemData: null,
      timestamp: new Date().toISOString()
    });
  }
}
