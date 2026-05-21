export interface ISyncPayload {
  listName: string;
  action: 'CREATE' | 'UPDATE' | 'DELETE';
  itemId: number;
  itemData: any;
  timestamp: string;
}
