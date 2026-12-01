export type City = 'Bangalore' | 'Chennai' | 'Hyderabad';
export type ServiceType = 'Hub' | 'Onroad';
export type NavTab = 'entry' | 'records' | 'analytics' | 'masters';
export type SyncStatus = 'connected' | 'syncing' | 'disconnected' | 'error';

export interface ServiceRecord {
  sNo: number;
  dateOfService: string;
  city: string;
  vehicleNumber: string;
  serviceType: ServiceType | string;
  issueDetails: string;
  sparesUsed: string;
  odoMeter: string;
  location: string;
  loggedInUser: string;
  imageUrl: string;
  pendingSync?: boolean;
}

export interface LocationMaster {
  city: string;
  location: string;
}

export interface PendingMutation {
  id: string;
  action: 'ADD_RECORD' | 'UPDATE_RECORD' | 'DELETE_RECORD' | 'ADD_MASTER';
  payload: Record<string, unknown>;
  createdAt: string;
}

export interface ToastNotice {
  type: 'success' | 'warning' | 'error';
  text: string;
}
