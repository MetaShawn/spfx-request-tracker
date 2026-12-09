import * as React from 'react';
import { Text, useTheme } from '@fluentui/react';
import { RequestStatus } from '../../../../models/Request';

export default function StatusBadge({ status }: { status: RequestStatus }): JSX.Element {
  const { palette, semanticColors } = useTheme();
  const color: Record<RequestStatus, string> = {
    'New': palette.themePrimary,
    'In Review': palette.orange,
    'In Progress': palette.blue,
    'Resolved': palette.green,
    'Rejected': semanticColors.errorText
  };
  return (
    <Text variant="small" styles={{ root: {
      border: `1px solid ${color[status]}`, color: color[status],
      borderRadius: 12, padding: '2px 8px', whiteSpace: 'nowrap'
    } }}>{status}</Text>
  );
}