import { useSyncExternalStore } from 'react';

const PHONE = '(max-width: 640px)';

/** A narrow screen: the editor is asked for its touch interface. */
export function usePhone(): boolean {
  return useSyncExternalStore(
    (onChange) => {
      const query = window.matchMedia?.(PHONE);
      query?.addEventListener('change', onChange);
      return () => query?.removeEventListener('change', onChange);
    },
    () => window.matchMedia?.(PHONE).matches ?? false,
  );
}
