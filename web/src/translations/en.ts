/**
 * Every text of Office's web client, in English (the source). Shared texts (`common`, the
 * design system's) come from `@ismou-workspace/translations`.
 */
export const en = {
  appName: 'Office',
  home: {
    text: 'Office opens your documents, spreadsheets and presentations from the apps where they’re stored. It doesn’t store any files itself.',
    supported: 'Supported files',
    documents: 'Documents',
    spreadsheets: 'Spreadsheets',
    presentations: 'Presentations',
    forms: 'PDFs and forms',
    viewOnly: 'View only',
    viewOnlyDetail: (types: string, older: string) => `${types}, and older ${older} files`,
    and: 'and',
  },
  header: {
    opening: 'Opening…',
    saving: 'Saving…',
    saved: 'Saved automatically',
    viewOnly: 'View only',
    notSaved: 'Not saved: the connection was lost',
    ask: 'Ask Artemis',
    readsSaved: 'Artemis reads the last saved version.',
  },
  states: {
    openingTitle: (name: string | undefined) => (name ? `Opening “${name}”` : 'Opening the file'),
    openingText: 'This only takes a moment.',
    notRespondingTitle: 'The document server isn’t responding',
    notRespondingText:
      'Try again in a moment. If the problem continues, ask an administrator to check it.',
    unsupportedTitle: 'Office can’t open this type of file',
    unsupportedText: 'You can download it and open it in another app.',
    download: 'Download',
    missingTitle: 'No document to open',
    missingText: 'This link doesn’t lead to a file.',
    goTo: (name: string) => `Go to ${name}`,
    notSetUpTitle: 'Office isn’t set up yet',
    notSetUpAdmin: 'It needs a document server. You only set it up once, for everyone.',
    notSetUpText: 'Ask an administrator to add a document server.',
    forbiddenTitle: 'Office can’t read your files',
    forbiddenText: 'Allow it in your settings.',
    openSettings: 'Open settings',
    notFound: 'This page doesn’t exist',
    home: 'Back to Office',
    brokenTitle: 'Something went wrong',
  },
};

export type OfficeMessages = typeof en;
