import * as React from 'react';
import { HashRouter, Routes, Route, Navigate } from 'react-router-dom';
import { Spinner, MessageBar, MessageBarType } from '@fluentui/react';
import { RequestService } from '../../../services/RequestService';
import { ICurrentUser } from '../../../models/Request';
import { AppContext, errorText } from './AppContext';
import Shell from './Shell';
import RequestListPage from './pages/RequestListPage';
import RequestDetailPage from './pages/RequestDetailPage';
import RequestFormPage from './pages/RequestFormPage';

export interface IAppProps { listTitle: string; triageGroup: string; }

export default function App({ listTitle, triageGroup }: IAppProps): JSX.Element {
  const service = React.useMemo(() => new RequestService(listTitle), [listTitle]);
  const [user, setUser] = React.useState<ICurrentUser>();
  const [error, setError] = React.useState<string>();

  React.useEffect(() => {
    let live = true;
    service.getCurrentUser(triageGroup)
      .then(u => { if (live) setUser(u); })
      .catch(e => { if (live) setError(errorText(e)); });
    return () => { live = false; };
  }, [service, triageGroup]);

  if (error) return <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>;
  if (!user) return <Spinner label="Loading…" />;

  return (
    <AppContext.Provider value={{ service, user, triageGroup }}>
      <HashRouter>
        <Shell>
          <Routes>
            <Route path="/" element={<RequestListPage />} />
            <Route path="/new" element={<RequestFormPage />} />
            <Route path="/item/:id" element={<RequestDetailPage />} />
            <Route path="/item/:id/edit" element={<RequestFormPage />} />
            <Route path="*" element={<Navigate to="/" replace />} />
          </Routes>
        </Shell>
      </HashRouter>
    </AppContext.Provider>
  );
}