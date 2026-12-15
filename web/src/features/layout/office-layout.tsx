import { AppAccountMenu, useAppSession, useLauncherApps } from '@ismou-workspace/app-react';
import { AppFrame, AppIcon, SidebarNav, SidebarNavItem } from '@ismou-workspace/ui';
import { FileTextIcon, GearSixIcon } from '@phosphor-icons/react';
import { Link, Outlet, useLocation, useMatch, useNavigationType } from 'react-router';
import { OFFICE_WEB_PATHS } from '../../app.paths';
import { useMessages } from '../../translations';

/** Office's frame around its own pages: what it is, and the settings for administrators. */
export function OfficeLayout() {
  const t = useMessages().layout;
  const { administrator } = useAppSession();
  const apps = useLauncherApps();
  const inSettings = useMatch(OFFICE_WEB_PATHS.settings) !== null;
  // A page entered by a link comes from the right, one reached by the history's back from the left.
  const { pathname } = useLocation();
  const navigation = useNavigationType();
  return (
    <AppFrame
      appIcon={<AppIcon brand="office" />}
      appName={t.appName}
      brandLink={<Link to={OFFICE_WEB_PATHS.home} />}
      navigation={
        <SidebarNav label={t.navigation}>
          <SidebarNavItem asChild active={!inSettings} icon={<FileTextIcon />}>
            <Link to={OFFICE_WEB_PATHS.home}>{t.home}</Link>
          </SidebarNavItem>
        </SidebarNav>
      }
      sidebarFooter={
        administrator && (
          <SidebarNav label={t.navigation}>
            <SidebarNavItem asChild active={inSettings} icon={<GearSixIcon />}>
              <Link to={OFFICE_WEB_PATHS.settings}>{t.settings}</Link>
            </SidebarNavItem>
          </SidebarNav>
        )
      }
      apps={apps}
      account={<AppAccountMenu />}
      pageKey={pathname}
      pageDirection={navigation === 'POP' ? 'back' : 'forward'}
    >
      <Outlet />
    </AppFrame>
  );
}
