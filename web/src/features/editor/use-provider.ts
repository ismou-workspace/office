import { useEntityProviders } from '@ismou-workspace/app-react';
import { DRIVE_ITEM_TYPE_ID } from '@ismou-workspace/drive-contracts';

/** Where files come from: the first app the person allowed, as the core names it. */
export function useFileProvider() {
  return useEntityProviders()?.find(
    (one) => one.type === DRIVE_ITEM_TYPE_ID && one.provider.consented,
  )?.provider;
}
