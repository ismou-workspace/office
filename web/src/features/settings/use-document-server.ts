import { OFFICE_TOPICS } from '@ismou-workspace/office-contracts';
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query';
import {
  fetchDocumentServerSettings,
  removeDocumentServer,
  saveDocumentServer,
} from '../../api/settings.api';

/** Its topic: the server reports it when an administrator changes it, wherever. */
export const DOCUMENT_SERVER_QUERY_KEY = [OFFICE_TOPICS.documentServer] as const;

/** The Document Server Office uses, as administrators see it (the secret's end only). */
export function useDocumentServer() {
  return useQuery({
    queryKey: DOCUMENT_SERVER_QUERY_KEY,
    queryFn: ({ signal }) => fetchDocumentServerSettings(signal),
  });
}

function useRefresh() {
  const queryClient = useQueryClient();
  return () => queryClient.invalidateQueries({ queryKey: DOCUMENT_SERVER_QUERY_KEY });
}

export function useSaveDocumentServer() {
  const refresh = useRefresh();
  return useMutation({ mutationFn: saveDocumentServer, onSuccess: refresh });
}

export function useRemoveDocumentServer() {
  const refresh = useRefresh();
  return useMutation({ mutationFn: removeDocumentServer, onSuccess: refresh });
}
