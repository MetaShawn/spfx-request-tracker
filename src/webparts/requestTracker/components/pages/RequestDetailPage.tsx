import * as React from 'react';
import { useParams, useNavigate } from 'react-router-dom';
import {
  Stack, Text, Spinner, MessageBar, MessageBarType, PrimaryButton, DefaultButton, TextField, Label
} from '@fluentui/react';
import { useApp, errorText } from '../AppContext';
import StatusBadge from '../common/StatusBadge';
import { IRequest, RequestStatus, TRANSITIONS, ConflictError } from '../../../../models/Request';

const Field = ({ label, children }: { label: string; children: React.ReactNode }): JSX.Element => (
  <Stack><Label>{label}</Label><Text>{children}</Text></Stack>
);

export default function RequestDetailPage(): JSX.Element {
  const { id } = useParams();
  const navigate = useNavigate();
  const { service, user } = useApp();
  const [item, setItem] = React.useState<IRequest>();
  const [error, setError] = React.useState<string>();
  const [notes, setNotes] = React.useState('');
  const [busy, setBusy] = React.useState(false);

  const reload = React.useCallback(async () => {
    setError(undefined);
    try {
      const r = await service.get(Number(id));
      setItem(r);
      setNotes(r.resolutionNotes ?? '');
    } catch (e) { setError(errorText(e)); }
  }, [service, id]);

  React.useEffect(() => { reload().catch(() => undefined); }, [reload]);

  if (error && !item) return <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>;
  if (!item) return <Spinner label="Loading request…" />;

  const isOwner = item.createdBy.id === user.id;
  const canEdit = user.isTriager || (isOwner && item.status === 'New');
  const nextStatuses = user.isTriager ? TRANSITIONS[item.status] : [];

  const move = async (to: RequestStatus): Promise<void> => {
    if ((to === 'Resolved' || to === 'Rejected') && !notes.trim()) {
      setError('Add resolution notes before resolving or rejecting.');
      return;
    }
    setBusy(true);
    try {
      await service.update(item.id, { status: to, resolutionNotes: notes }, item.modified);
      await reload();
    } catch (e) {
      setError(e instanceof ConflictError ? e.message : errorText(e));
    } finally { setBusy(false); }
  };

  return (
    <Stack tokens={{ childrenGap: 16 }}>
      <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 12 }}>
        <Text variant="xLarge">#{item.id} {item.title}</Text>
        <StatusBadge status={item.status} />
      </Stack>
      {error && <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError(undefined)}>{error}</MessageBar>}

      <Stack horizontal wrap tokens={{ childrenGap: 32 }}>
        <Field label="Category">{item.category}</Field>
        <Field label="Priority">{item.priority}</Field>
        <Field label="Due">{item.dueDate ? new Date(item.dueDate).toLocaleDateString() : '—'}</Field>
        <Field label="Assigned to">{item.assignedTo?.title ?? 'Unassigned'}</Field>
        <Field label="Requested by">{item.createdBy.title}, {new Date(item.created).toLocaleString()}</Field>
      </Stack>
      <Field label="Description"><span style={{ whiteSpace: 'pre-wrap' }}>{item.description || '—'}</span></Field>

      {user.isTriager && nextStatuses.length > 0 && (
        <Stack tokens={{ childrenGap: 8 }}>
          <TextField label="Resolution notes" multiline rows={3} value={notes} onChange={(_, v) => setNotes(v ?? '')} />
          <Stack horizontal tokens={{ childrenGap: 8 }}>
            {nextStatuses.map(s => (
              <PrimaryButton key={s} text={`Move to ${s}`} disabled={busy} onClick={() => move(s)} />
            ))}
          </Stack>
        </Stack>
      )}
      {!user.isTriager && item.resolutionNotes && <Field label="Resolution notes">{item.resolutionNotes}</Field>}

      <Stack horizontal tokens={{ childrenGap: 8 }}>
        {canEdit && <DefaultButton text="Edit" iconProps={{ iconName: 'Edit' }} onClick={() => navigate(`/item/${item.id}/edit`)} />}
        <DefaultButton text="Back to list" onClick={() => navigate('/')} />
      </Stack>
    </Stack>
  );
}