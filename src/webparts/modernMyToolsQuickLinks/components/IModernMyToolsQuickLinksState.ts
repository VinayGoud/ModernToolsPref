import { IToolItem } from '../../../models/IToolItem';

export interface IModernMyToolsQuickLinksState {
  masterLoading: boolean;
  masterError: string;
  personalizationLoading: boolean;
  personalizationError: string;
  defaultTools: IToolItem[];
  selectedTools: IToolItem[];
}
