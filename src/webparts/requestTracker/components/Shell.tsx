import * as React from 'react';
import { useNavigate, useLocation } from 'react-router-dom';
import { Stack, Text, PrimaryButton, DefaultButton } from '@fluentui/react';
import { useApp } from './AppContext';

export default function Shell({ children }: { children: React.ReactNode }): JSX.Element {
  const navigate = useNavigate();
  const { pathname } = useLocation();
  const { user } = useApp();

  return (
    <Stack tokens={{ childrenGap: 16 }} styles={{ root: { padding: '8px 0', maxWidth: 1200 } }}>
      <Stack horizontal verticalAlign="center" horizontalAlign="space-between" wrap>
        <Stack>
          <Text variant="xLarge" as="h1">Request Tracker</Text>
          <Text variant="small">{user.title}{user.isTriager ? ' · Triage' : ''}</Text>
        </Stack>
        <Stack horizontal tokens={{ childrenGap: 8 }}>
          <DefaultButton text="All requests" disabled={pathname === '/'} onClick={() => navigate('/')} />
          <PrimaryButton text="New request" iconProps={{ iconName: 'Add' }} onClick={() => navigate('/new')} />
        </Stack>
      </Stack>
      <main>{children}</main>
    </Stack>
  );
}