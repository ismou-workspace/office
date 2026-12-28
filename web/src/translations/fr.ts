import type { Translation } from '@ismou-workspace/translations';
import type { OfficeMessages } from './en';

export const fr: Translation<OfficeMessages> = {
  appName: 'Office',
  home: {
    text: 'Office ouvre vos documents, feuilles de calcul et présentations depuis les applications où ils sont rangés. Il ne garde aucun fichier.',
    supported: 'Fichiers pris en charge',
    documents: 'Documents',
    spreadsheets: 'Feuilles de calcul',
    presentations: 'Présentations',
    forms: 'PDF et formulaires',
    viewOnly: 'Lecture seule',
    viewOnlyDetail: (types: string, older: string) => `${types}, et les anciens fichiers ${older}`,
    and: 'et',
  },
  header: {
    opening: 'Ouverture…',
    saving: 'Enregistrement…',
    saved: 'Enregistré automatiquement',
    viewOnly: 'Lecture seule',
    notSaved: 'Non enregistré : la connexion a été perdue',
    ask: 'Demander à Artemis',
    readsSaved: 'Artemis lit la dernière version enregistrée.',
  },
  states: {
    openingTitle: (name: string | undefined) =>
      name ? `Ouverture de « ${name} »` : 'Ouverture du fichier',
    openingText: 'Un instant.',
    notRespondingTitle: 'Le serveur de documents ne répond pas',
    notRespondingText:
      'Réessayez dans un instant. Si le problème continue, demandez à un administrateur de le vérifier.',
    unsupportedTitle: 'Office ne peut pas ouvrir ce type de fichier',
    unsupportedText: 'Téléchargez-le pour l’ouvrir dans une autre application.',
    download: 'Télécharger',
    missingTitle: 'Aucun document à ouvrir',
    missingText: 'Ce lien ne mène pas à un fichier.',
    goTo: (name: string) => `Aller dans ${name}`,
    notSetUpTitle: 'Office n’est pas encore configuré',
    notSetUpAdmin: 'Il lui faut un serveur de documents. On le règle une fois, pour tout le monde.',
    notSetUpText: 'Demandez à un administrateur d’ajouter un serveur de documents.',
    forbiddenTitle: 'Office ne peut pas lire vos fichiers',
    forbiddenText: 'Autorisez-le dans vos réglages.',
    openSettings: 'Ouvrir les réglages',
    notFound: 'Cette page n’existe pas',
    home: 'Retour à Office',
    brokenTitle: 'Un problème est survenu',
  },
};
