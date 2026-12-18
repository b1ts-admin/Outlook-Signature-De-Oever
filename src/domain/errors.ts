export type Problem =
  | 'setup'
  | 'unsupported'
  | 'missingItem'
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
  | 'calendarSelection'
  | 'calendarDuplicate'
  | 'sharedChoice'
  | 'badPeriod'
  | 'badBooking'
  | 'badText'
  | 'badSettings'
  | 'listAccess'
  | 'listUnsupported'
  | 'listOffline'
  | 'listConflict'
  | 'listOwner'
  | 'listReview'
  | 'listSave'
  | 'campaignData'
  | 'sharedData'
  | 'personalData'
  | 'settingsCheck'
  | 'reviewShared'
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
    'Deze versie van Outlook ondersteunt de vereiste functies niet. Gebruik Outlook op het web of het nieuwe Outlook voor Windows.',
  missingItem:
    'Outlook geeft geen toegang tot dit item. Open de e-mail of afspraak in een volledig venster. Lukt het nog niet? Vraag de ICT-helpdesk om je toegang te controleren.',
  auth: 'Meld je aan met je werkaccount om je handtekening te gebruiken.',
  tenant: 'Dit account behoort niet tot de organisatie. Meld je aan met je werkaccount van De Oever.',
  identity: 'Je profiel komt niet overeen met je postvak. Controleer je account en meld je opnieuw aan.',
  shared:
    'Je verstuurt vanuit een ander of gedeeld postvak. Controleer zelf de handtekening voor je verzendt.',
  sender:
    'We kunnen de afzender of organisator niet bevestigen. Controleer het gekozen postvak en probeer opnieuw.',
  graph: 'Je profiel kon niet worden opgehaald. Controleer je verbinding en probeer opnieuw.',
  busy: 'De profielservice is tijdelijk overbelast. Probeer het over enkele ogenblikken opnieuw.',
  missingName: 'Je naam ontbreekt in je werkprofiel. Neem contact op met de ICT-helpdesk.',
  size: 'Je handtekening is te lang voor Outlook. Neem contact op met de ICT-helpdesk.',
  outlook:
    'Outlook kon de handtekening niet verwerken. Probeer opnieuw of open je e-mail of afspraak in Outlook op het web.',
  timeout: 'De controle duurde te lang. Controleer je verbinding en probeer opnieuw.',
  changed:
    'Het postvak of de gegevens van het item zijn gewijzigd. Vernieuw het voorbeeld en probeer opnieuw.',
  calendarSelection:
    'Klik in de beschrijving waar je de handtekening wilt invoegen. Laat geen tekst of afbeelding geselecteerd.',
  calendarDuplicate:
    'Er staat al een handtekening in de beschrijving. Verwijder die eerst als je ze wilt vervangen.',
  sharedChoice:
    'Kies in Handtekeningen de handtekening van het gedeelde postvak of je eigen handtekening.',
  badPeriod: 'Vul een geldige begin- en einddatum in. Het einde mag niet vóór het begin liggen.',
  badBooking: 'Vul een geldige HTTPS-link naar een goedgekeurde boekingspagina in.',
  badText: 'Gebruik korte tekst zonder HTML of webadressen. Vul je boekingslink in het aparte veld in.',
  badSettings: 'Controleer je instellingen en probeer opnieuw.',
  listAccess:
    'We hebben geen toegang tot alle handtekeninggegevens. Meld je opnieuw aan met je werkaccount. Lukt het nog niet? Neem contact op met de ICT-helpdesk.',
  listUnsupported:
    'Je kunt de basishandtekening gebruiken. Open Outlook op het web of het nieuwe Outlook voor Windows om ook de SharePoint-gegevens te gebruiken.',
  listOffline: 'We kunnen de extra gegevens niet ophalen. Controleer het voorbeeld en kies Vernieuwen.',
  listConflict:
    'Je instellingen zijn intussen gewijzigd. Vernieuw het voorbeeld en controleer de gegevens voor je opnieuw opslaat.',
  listReview:
    'Sommige aanvullingen zijn niet meer geldig. Controleer de lege velden en de ontvangers bij Mijn instellingen. Bij het opslaan vervang je de ongeldige waarden.',
  listOwner:
    'Je persoonlijke instellingen konden niet veilig worden gekoppeld. Neem contact op met de ICT-helpdesk.',
  listSave: 'We konden het opslaan niet bevestigen. Vernieuw je instellingen voor je opnieuw probeert.',
  campaignData:
    'Een campagne kon niet worden geladen. Controleer het voorbeeld en verwittig zo nodig de ICT-helpdesk.',
  sharedData:
    'Er zijn geen bruikbare contactgegevens voor dit postvak. Je ziet alleen de gegevens uit Outlook.',
  personalData:
    'Je persoonlijke aanvullingen zijn niet beschikbaar. Controleer je handtekening en kies Vernieuwen.',
  settingsCheck:
    'De extra handtekeninggegevens konden niet volledig worden gecontroleerd. Kijk je handtekening na voor je verzendt.',
  reviewShared:
    'Controleer je handtekening voor dit postvak. Open Handtekeningen en kies zo nodig een andere versie.',
  cancelled: 'Je bent niet aangemeld. Kies Aanmelden om het opnieuw te proberen.',
  validation:
    'De juiste handtekening ontbreekt of is gewijzigd. Open Handtekeningen en voeg de voorgestelde versie in.',
  staleShared:
    'Dit bericht bevat mogelijk nog je persoonlijke handtekening. Controleer de afzender en verwijder die handtekening indien nodig.',
};
