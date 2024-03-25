import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IPickerTerms } from "@pnp/spfx-controls-react/lib/TaxonomyPicker";

export interface IUsaCitizenshipFormProps {
  description: string;
  context: WebPartContext;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}

export interface IPlayWithTaxonomyState {
  terms?: IPickerTerms;
  dateToReview?: string;
  department?: IPickerTerms;
  successMessage?: string;
  documentType?: IPickerTerms;
}