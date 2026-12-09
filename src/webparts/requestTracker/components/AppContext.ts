import * as React from 'react';
import { RequestService } from '../../../services/RequestService';
import { ICurrentUser } from '../../../models/Request';

export interface IAppContext {
  service: RequestService;
  user: ICurrentUser;
  triageGroup: string;
}

export const AppContext = React.createContext<IAppContext | undefined>(undefined);

export const useApp = (): IAppContext => {
  const ctx = React.useContext(AppContext);
  if (!ctx) throw new Error('useApp must be used inside <AppContext.Provider>');
  return ctx;
};

export const errorText = (e: unknown): string =>
  e instanceof Error ? e.message : String(e);