import * as React from 'react';
import { useParams, useNavigate } from 'react-router-dom';
import {
  Stack, TextField, Dropdown, DatePicker, PrimaryButton, DefaultButton,
  Spinner, MessageBar, MessageBarType, IDropdownOption
} from '@fluentui/react';
import { useApp, errorText } from '../AppContext';
import {
  CATEGORIES, PRIORITIES, IRequestInput, IPerson, RequestCategory, RequestPriority, ConflictError
} from '../../../../models/Request';

interface IFormState {
  title: string; description: string; category?: RequestCategory;
  priority: RequestPriority; dueDate?: Date; assignedToId?: number | null;
}

/** Date-only column: send local noon so time zones can't shift it to the previous day. */
const toDateOnlyIso = (d?: Date): string | null =>
  d ? new Date(d.getFullYear(), d.getMonth(), d.getDate(), 12).toISOString() : null;

export default function RequestFormPage(): JSX.Element {
  const { id } = useParams();
  const isEdit = id !== undefined;
  const navigate = useNavigate();
  const { service, user, triageGroup } = useApp();

  const [form, setForm] = React.useState<IFormState>({ title: '', description: '', priority: 'Normal' });
  const [loadedModified, setLoadedModified] = React.useState<string>();
  const [triagers, setTriagers] = React.useState<IPerson[]>([]);
  const [loading, setLoading] = React.useState(isEdit);
  const [saving, setSaving] = React.useState(false);
  const [submitted, setSubmitted] = React.useState(false);
  const [error, setError] = React.useState<string>();

  React.useEffect(() => {
    if (user.isTriager) service.getTriagers(triageGroup).then(setTriagers).catch(() => undefined);
    if (!isEdit) return;
    service.get(Number(id)).then(r => {
      setForm({
        title: r.title, description: r.description, category: r.category, priority: r.priority,
        dueDate: r.dueDate ? new Date(r.dueDate) : undefined, assignedToId: r.assignedTo?.id ?? null
      });
      setLoadedModified(r.modified);
    }).catch(e => setError(errorText(e))).finally(() => setLoading(false));
  }, [service, id, isEdit, user.isTriager, triageGroup]);

  const titleError = submitted && !form.title.trim() ? 'Title is required' : undefined;
  const categoryError = submitted && !form.category ? 'Pick a category' : undefined;

  const save = async (): Promise<void> => {
    setSubmitted(true);
    if (!form.title.trim() || !form.category) return;
    const input: IRequestInput = {
      title: form.title.trim(), description: form.description, category: form.category,
      priority: form.priority, dueDate: toDateOnlyIso(form.dueDate),
      ...(user.isTriager ? { assignedToId: form.assignedToId ?? null } : {})
    };
    setSaving(true);
    setError(undefined);
    try {
      if (isEdit) {
        await service.update(Number(id), input, loadedModified!);
        navigate(`/item/${id}`);
      } else {
        const newId = await service.create(input);
        navigate(`/item/${newId}`);
      }
    } catch (e) {
      setError(e instanceof ConflictError ? e.message : errorText(e));
    } finally { setSaving(false); }
  };

  if (loading) return <Spinner label="Loading…" />;

  const triagerOptions: IDropdownOption[] =
    [{ key: 0, text: 'Unassigned' }, ...triagers.map(t => ({ key: t.id, text: t.title }))];

  return (
    <Stack tokens={{ childrenGap: 12 }} styles={{ root: { maxWidth: 640 } }}>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <TextField label="Title" required maxLength={255} value={form.title} errorMessage={titleError}
        onChange={(_, v) => setForm(f => ({ ...f, title: v ?? '' }))} />
      <TextField label="Description" multiline rows={5} value={form.description}
        onChange={(_, v) => setForm(f => ({ ...f, description: v ?? '' }))} />
      <Stack horizontal tokens={{ childrenGap: 12 }}>
        <Dropdown label="Category" required placeholder="Select…" errorMessage={categoryError}
          styles={{ root: { width: 200 } }}
          options={CATEGORIES.map(c => ({ key: c, text: c }))} selectedKey={form.category ?? null}
          onChange={(_, o) => setForm(f => ({ ...f, category: o!.key as RequestCategory }))} />
        <Dropdown label="Priority" styles={{ root: { width: 200 } }}
          options={PRIORITIES.map(p => ({ key: p, text: p }))} selectedKey={form.priority}
          onChange={(_, o) => setForm(f => ({ ...f, priority: o!.key as RequestPriority }))} />
      </Stack>
      <DatePicker label="Due date" value={form.dueDate} minDate={isEdit ? undefined : new Date()}
        onSelectDate={d => setForm(f => ({ ...f, dueDate: d ?? undefined }))} />
      {user.isTriager && (
        <Dropdown label="Assigned to" options={triagerOptions} selectedKey={form.assignedToId ?? 0}
          onChange={(_, o) => setForm(f => ({ ...f, assignedToId: o!.key === 0 ? null : Number(o!.key) }))} />
      )}
      <Stack horizontal tokens={{ childrenGap: 8 }}>
        <PrimaryButton text={isEdit ? 'Save changes' : 'Submit request'} disabled={saving} onClick={save} />
        <DefaultButton text="Cancel" disabled={saving} onClick={() => navigate(-1)} />
      </Stack>
    </Stack>
  );
}