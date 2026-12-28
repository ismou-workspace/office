import { useAppSession } from '@ismou-workspace/app-react';
import { navigateToUrl } from '@ismou-workspace/web-kit';

/** The part of a host name its apps share: `drive.example.org` and `office.example.org`. */
const siteOf = (hostname: string) => {
  const labels = hostname.split('.');
  const address = /^[\d.]+$|:/.test(hostname);
  return !address && labels.length > 2 ? labels.slice(1).join('.') : hostname;
};

export const sameSite = (referrer: string, here: string) => {
  const from = URL.parse(referrer);
  return !!from && siteOf(from.hostname) === siteOf(new URL(here).hostname);
};

/** Back: the previous page when it is of this site, else where the file is shown, else the core. */
export function useBack(backUrl: string | null) {
  const { coreUrl } = useAppSession();
  return () => {
    if (window.history.length > 1 && sameSite(document.referrer, window.location.href)) {
      window.history.back();
    } else navigateToUrl(backUrl ?? coreUrl);
  };
}
