export type Problem =
  | 'setup'
  | 'unsupported'
  | 'auth'
  | 'tenant'
  | 'identity'
  | 'shared'
  | 'sender'
  | 'graph'
  | 'busy'
  | 'missingName'
  | 'size'
  | 'outlook'
  | 'timeout'
  | 'changed'
  | 'cancelled'
  | 'validation'
  | 'staleShared';

export class AddinError extends Error {
  readonly code: Problem;
  constructor(code: Problem) {
    super(code);
    this.name = 'AddinError';
    this.code = code;
  }
}

export function codeOf(error: unknown, fallback: Problem = 'outlook'): Problem {
  return error instanceof AddinError ? error.code : fallback;
}

// Only fixed messages may cross an Office UI, dialog, or diagnostic boundary.
export const messages: Record<Problem, string> = {
  setup: 'De toepassing is nog niet ingesteld. Neem contact op met de ICT-helpdesk.',
  unsupported:
    'Deze versie van Outlook ondersteunt de vereiste functies niet. Open je bericht in Outlook op het web.',
  auth: 'Meld je aan met je werkaccount om je handtekening te gebruiken.',
  tenant: 'Dit account behoort niet tot de organisatie. Meld je aan met je werkaccount van De Oever.',
  identity: 'Je profiel komt niet overeen met je postvak. Controleer je account en meld je opnieuw aan.',
  shared:
    'Je verstuurt vanuit een ander of gedeeld postvak. Controleer zelf de handtekening voor je verzendt.',
  sender: 'We kunnen de afzender niet bevestigen. Controleer het veld Van en probeer opnieuw.',
  graph: 'Je profiel kon niet worden opgehaald. Controleer je verbinding en probeer opnieuw.',
  busy: 'De profielservice is tijdelijk overbelast. Probeer het over enkele ogenblikken opnieuw.',
  missingName: 'Je naam ontbreekt in je werkprofiel. Neem contact op met de ICT-helpdesk.',
  size: 'Je handtekening is te lang voor Outlook. Neem contact op met de ICT-helpdesk.',
  outlook:
    'Outlook kon de handtekening niet verwerken. Probeer opnieuw of open je bericht in Outlook op het web.',
  timeout: 'De controle duurde te lang. Controleer je verbinding en probeer opnieuw.',
  changed: 'De afzender of de ontvangers zijn gewijzigd. Vernieuw het voorbeeld en probeer opnieuw.',
  cancelled: 'Je bent niet aangemeld. Kies Aanmelden om het opnieuw te proberen.',
  validation:
    'De juiste handtekening ontbreekt of is gewijzigd. Open Handtekeningen en voeg de voorgestelde versie in.',
  staleShared:
    'Dit bericht bevat mogelijk nog je persoonlijke handtekening. Controleer de afzender en verwijder die handtekening indien nodig.',
};
