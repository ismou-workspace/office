import type { RouteObject } from 'react-router';
import { OFFICE_WEB_PATHS } from './app.paths';
import { ErrorPage, NotFoundPage } from './pages/error.page';
import { HomePage } from './pages/home.page';
import { OpenDocumentPage } from './pages/open-document.page';

export const appRoutes: RouteObject[] = [
  {
    ErrorBoundary: ErrorPage,
    children: [
      { path: OFFICE_WEB_PATHS.home, Component: HomePage },
      { path: OFFICE_WEB_PATHS.open, Component: OpenDocumentPage },
      { path: '*', Component: NotFoundPage },
    ],
  },
];
