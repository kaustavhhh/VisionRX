import { DisplayMode } from '@microsoft/sp-core-library';
import { SharePointService } from '../../../services/sharepointService';

export interface IReferralProps {
  listTitle: string;
  title: string;
  displayMode: DisplayMode;
  onTitleUpdate: (value: string) => void;
  onConfigure?: () => void;
  service: SharePointService;
}
