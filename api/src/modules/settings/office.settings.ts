import type { SettingsActionContext, SettingsDefinition } from '@ismou-workspace/app-server';
import type {
  Locale,
  SettingsAction,
  SettingsBlock,
  SettingsField,
  SettingsForm,
  SettingsPage,
  SettingsValues,
} from '@ismou-workspace/contracts';
import { DOCUMENT_SERVER_SECRET_MIN_LENGTH } from '@ismou-workspace/office-contracts';
import { FieldError } from '@ismou-workspace/server-kit';
import { z } from 'zod';
import { probeDocumentServer } from '../documents/document-server.probe';
import type { DocumentServerSettingsService } from './document-server-settings.service';

const WORDS = {
  en: {
    title: 'Office',
    server: 'Document server',
    address: 'Address',
    addressHint: 'The one browsers use',
    secret: 'Secret',
    secretEnds: (end: string) => `Ends in ${end}`,
    secretHint: `It won’t be shown again. Use at least ${DOCUMENT_SERVER_SECRET_MIN_LENGTH} characters.`,
    inPlace: 'In place',
    missing: 'Missing',
    internal: 'Internal addresses',
    internalUrl: 'Document server address for Ismou',
    callbackUrl: 'Ismou address for the document server',
    sameHint: 'Leave empty if it’s the same',
    noneTitle: 'Documents can’t be opened yet',
    noneText: 'Add an ONLYOFFICE server and its secret.',
    add: 'Add a server',
    change: 'Change',
    save: 'Save',
    test: 'Test the connection',
    answers: (version: string) => `The server answers. Version ${version}.`,
    remove: 'Remove this server',
    removeTitle: 'Remove the document server?',
    removeText: 'Documents won’t open and files won’t have previews until you add another server.',
    removeConfirm: 'Remove',
    wrongUrl: 'This address isn’t answering.',
    wrongSecret: 'The server refused this secret.',
    needed: 'This is needed.',
    short: 'This is too short.',
    saved: 'Document server saved',
    removed: 'Document server removed',
    notSetUp: 'Not set up',
    toSetUp: 'To set up',
  },
  fr: {
    title: 'Office',
    server: 'Serveur de documents',
    address: 'Adresse',
    addressHint: 'Celle qu’utilisent les navigateurs',
    secret: 'Secret',
    secretEnds: (end: string) => `Se termine par ${end}`,
    secretHint: `Il ne sera plus affiché. ${DOCUMENT_SERVER_SECRET_MIN_LENGTH} caractères au moins.`,
    inPlace: 'En place',
    missing: 'Manquant',
    internal: 'Adresses internes',
    internalUrl: 'Adresse du serveur de documents pour Ismou',
    callbackUrl: 'Adresse d’Ismou pour le serveur de documents',
    sameHint: 'Laissez vide si c’est la même',
    noneTitle: 'Les documents ne s’ouvrent pas encore',
    noneText: 'Ajoutez un serveur ONLYOFFICE et son secret.',
    add: 'Ajouter un serveur',
    change: 'Modifier',
    save: 'Enregistrer',
    test: 'Tester la connexion',
    answers: (version: string) => `Le serveur répond. Version ${version}.`,
    remove: 'Retirer ce serveur',
    removeTitle: 'Retirer le serveur de documents ?',
    removeText:
      'Les documents ne s’ouvriront plus et les fichiers n’auront plus d’aperçu tant que vous n’en ajoutez pas un autre.',
    removeConfirm: 'Retirer',
    wrongUrl: 'Cette adresse ne répond pas.',
    wrongSecret: 'Le serveur a refusé ce secret.',
    needed: 'Il faut le remplir.',
    short: 'C’est trop court.',
    saved: 'Serveur de documents enregistré',
    removed: 'Serveur de documents retiré',
    notSetUp: 'Pas configuré',
    toSetUp: 'À configurer',
  },
} satisfies Record<Locale, unknown>;

/** How many last characters of the secret administrators see, to recognize it. */
const SECRET_HINT_LENGTH = 4;

/** A base URL: its path kept (a server behind a prefix), without trailing slash. */
const BaseUrlSchema = z
  .url({ protocol: /^https?$/ })
  .max(2_000)
  .transform((value) => {
    const url = new URL(value);
    return `${url.origin}${url.pathname.replace(/\/+$/, '')}`;
  });

export interface OfficeSettingsOptions {
  documentServer: DocumentServerSettingsService;
  /** Outbound HTTP to the Document Server (tests). Defaults to the global `fetch`. */
  fetch?: typeof globalThis.fetch;
}

const textOf = (input: SettingsValues, id: string) => {
  const value = input[id];
  return typeof value === 'string' ? value.trim() : '';
};

/** Office's settings (scope `administration`): the Document Server it uses. */
export function createOfficeSettings({
  documentServer,
  fetch = globalThis.fetch,
}: OfficeSettingsOptions): SettingsDefinition {
  /** The secret is only shown as kept, never sent back. */
  function secretState() {
    const secret = documentServer.stored()?.secret;
    return secret === undefined
      ? { set: false }
      : { set: true, lastCharacters: secret.slice(-SECRET_HINT_LENGTH) };
  }

  function form(
    locale: Locale,
    values: { url: string; internalUrl: string; callbackUrl: string },
    notice?: SettingsBlock,
  ): SettingsForm {
    const words = WORDS[locale];
    const address = (id: string, label: string, value: string): SettingsField => ({
      kind: 'text',
      id,
      label,
      value,
      format: 'url',
      hint: words.sameHint,
    });
    const secret = secretState();
    return {
      title: words.server,
      blocks: [
        ...(notice ? [notice] : []),
        {
          block: 'section',
          fields: [
            {
              kind: 'text',
              id: 'url',
              label: words.address,
              hint: words.addressHint,
              value: values.url,
              format: 'url',
              required: true,
            },
            {
              kind: 'secret',
              id: 'secret',
              label: words.secret,
              hint: words.secretHint,
              ...secret,
              required: !secret.set,
              minLength: DOCUMENT_SERVER_SECRET_MIN_LENGTH,
            },
          ],
          blocks: [
            {
              block: 'more',
              label: words.internal,
              blocks: [
                {
                  block: 'section',
                  fields: [
                    address('internal-url', words.internalUrl, values.internalUrl),
                    address('callback-url', words.callbackUrl, values.callbackUrl),
                  ],
                },
              ],
            },
          ],
        },
      ],
      submit: words.save,
      actions: [{ id: 'test-server', label: words.test }],
    };
  }

  function setAction(locale: Locale, label: string): SettingsAction {
    const stored = documentServer.stored();
    return {
      id: 'set-server',
      label,
      form: form(locale, {
        url: stored?.url ?? '',
        internalUrl: stored?.internalUrl ?? '',
        callbackUrl: stored?.callbackUrl ?? '',
      }),
    };
  }

  function main(locale: Locale): SettingsPage {
    const words = WORDS[locale];
    const stored = documentServer.stored();
    if (!stored) {
      return {
        title: words.title,
        blocks: [
          {
            block: 'notice',
            tone: 'warning',
            title: words.noneTitle,
            text: words.noneText,
            action: setAction(locale, words.add),
          },
        ],
      };
    }
    const { set, lastCharacters } = secretState();
    const internal = [stored.internalUrl, stored.callbackUrl].filter((url) => url !== null);
    return {
      title: words.title,
      blocks: [
        {
          block: 'section',
          title: words.server,
          fields: [
            {
              kind: 'info',
              id: 'address',
              label: words.address,
              value: stored.url,
              copyable: true,
            },
            {
              kind: 'info',
              id: 'secret-kept',
              label: words.secret,
              value: lastCharacters ? words.secretEnds(lastCharacters) : words.missing,
              status: set
                ? { tone: 'success', label: words.inPlace }
                : { tone: 'warning', label: words.missing },
            },
            ...(internal.length > 0
              ? [
                  {
                    kind: 'info' as const,
                    id: 'internal-addresses',
                    label: words.internal,
                    value: internal.join(', '),
                  },
                ]
              : []),
          ],
          actions: [
            setAction(locale, words.change),
            {
              id: 'remove-server',
              label: words.remove,
              tone: 'danger',
              confirm: {
                title: words.removeTitle,
                text: words.removeText,
                label: words.removeConfirm,
              },
            },
          ],
        },
      ],
    };
  }

  /**
   * What was typed, tried against the server: the address and the secret are only worth saving
   * together. A refusal says which of the two is wrong.
   */
  async function tried({ input, locale }: SettingsActionContext) {
    const words = WORDS[locale];
    const errors: Record<string, string> = {};
    const address = (id: string) => {
      const typed = textOf(input, id);
      if (!typed) return null;
      const parsed = BaseUrlSchema.safeParse(typed);
      if (!parsed.success) errors[id] = words.wrongUrl;
      return parsed.data ?? null;
    };
    const url = address('url');
    if (!textOf(input, 'url')) errors.url = words.needed;
    const internalUrl = address('internal-url');
    const callbackUrl = address('callback-url');
    const typed = textOf(input, 'secret');
    if (typed && typed.length < DOCUMENT_SERVER_SECRET_MIN_LENGTH) errors.secret = words.short;
    const secret = typed || documentServer.stored()?.secret;
    if (!secret) errors.secret = words.needed;
    if (Object.keys(errors).length > 0 || !url || !secret) throw new FieldError(errors);

    const probe = await probeDocumentServer(fetch, internalUrl ?? url, secret);
    if ('wrong' in probe) {
      throw new FieldError(
        probe.wrong === 'secret'
          ? { secret: words.wrongSecret }
          : { [internalUrl ? 'internal-url' : 'url']: words.wrongUrl },
      );
    }
    return { server: { url, internalUrl, callbackUrl, secret }, version: probe.version };
  }

  return {
    overview({ locale }) {
      const words = WORDS[locale];
      const stored = documentServer.stored();
      return {
        summary: stored ? stored.url.slice(0, 200) : words.notSetUp,
        ...(!documentServer.usable() && {
          attention: { tone: 'warning' as const, label: words.toSetUp },
        }),
        entries: [{ label: words.server, page: 'main' }],
      };
    },

    pages: { main: { page: ({ locale }) => main(locale) } },

    actions: {
      'set-server': async (call) => {
        const { server } = await tried(call);
        documentServer.save(server, call.accountId);
        return { message: WORDS[call.locale].saved };
      },

      'test-server': async (call) => {
        const { version } = await tried(call);
        return {
          form: form(
            call.locale,
            {
              url: textOf(call.input, 'url'),
              internalUrl: textOf(call.input, 'internal-url'),
              callbackUrl: textOf(call.input, 'callback-url'),
            },
            { block: 'notice', tone: 'success', title: WORDS[call.locale].answers(version) },
          ),
        };
      },

      'remove-server': ({ locale }) => {
        documentServer.clear();
        return { message: WORDS[locale].removed };
      },
    },
  };
}
