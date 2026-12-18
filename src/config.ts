export interface SharePointSettings {
  siteId: string;
  personalListId: string;
  sharedListId: string;
  campaignListId: string;
}

export type PersonalFeature = 'hours' | 'absence' | 'bookings' | 'note';

export interface Settings {
  ENTRA_TENANT_ID: string;
  ENTRA_CLIENT_ID: string;
  ADDIN_ID: string;
  PUBLIC_BASE_URL: string;
  INTERNAL_EMAIL_DOMAINS: string[];
  SHAREPOINT: SharePointSettings | null;
  PERSONAL_FEATURES: PersonalFeature[];
  CAMPAIGN_IMAGE_HOSTS: string[];
  CAMPAIGN_LINK_HOSTS: string[];
  BOOKING_HOSTS: string[];
  HELPDESK_EMAIL: string;
  SEND_VALIDATION_ENABLED: boolean;
  SEND_VALIDATION_MODE: 'PromptUser' | 'SoftBlock' | 'Block';
  AUTO_SIGNATURE_ENABLED: boolean;
  /** In seconds. Zero disables profile reuse. */
  PROFILE_CACHE_DURATION: number;
  SIGNATURE_TEMPLATE_VERSION: string;
  MANIFEST_VERSION: string;
  CONTACT_LABELS: Record<string, string>;
  BANNER_WIDTH_PT: number;
}

export type Configuration = Readonly<Settings & { configured: boolean }>;
declare const __SETTINGS__: Configuration;
export const config = __SETTINGS__;
