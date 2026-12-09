export type RequestStatus = 'New' | 'In Review' | 'In Progress' | 'Resolved' | 'Rejected';
export type RequestPriority = 'Low' | 'Normal' | 'High' | 'Urgent';
export type RequestCategory = 'Facilities' | 'IT' | 'HR' | 'Other';

export const STATUSES: RequestStatus[] = ['New', 'In Review', 'In Progress', 'Resolved', 'Rejected'];
export const PRIORITIES: RequestPriority[] = ['Low', 'Normal', 'High', 'Urgent'];
export const CATEGORIES: RequestCategory[] = ['Facilities', 'IT', 'HR', 'Other'];

/** Which status a triager may move a request to next. */
export const TRANSITIONS: Record<RequestStatus, RequestStatus[]> = {
  'New': ['In Review', 'Rejected'],
  'In Review': ['In Progress', 'Rejected'],
  'In Progress': ['Resolved'],
  'Resolved': [],
  'Rejected': []
};

export interface IPerson { id: number; title: string; email: string; }

export interface IRequest {
  id: number;
  title: string;
  description: string;
  category: RequestCategory;
  priority: RequestPriority;
  status: RequestStatus;
  dueDate?: string;          // ISO
  assignedTo?: IPerson;
  resolutionNotes?: string;
  createdBy: IPerson;
  created: string;
  modified: string;          // used for the overwrite check
}

export interface IRequestInput {
  title?: string;
  description?: string;
  category?: RequestCategory;
  priority?: RequestPriority;
  status?: RequestStatus;
  dueDate?: string | null;
  assignedToId?: number | null;
  resolutionNotes?: string;
}

export interface IRequestQuery {
  status?: RequestStatus;
  category?: RequestCategory;
  mineOnly?: boolean;
  search?: string;
}

export interface ICurrentUser extends IPerson { isTriager: boolean; }

export class ConflictError extends Error {
  constructor() {
    super('This request was changed by someone else. Reload and try again.');
    Object.setPrototypeOf(this, ConflictError.prototype);
  }
}