export interface IToolItem {
  itemId: number;
  title: string;
  description: string;
  linkUrl: string;
  imageUrl: string;
  sequence: number;
  isDefault: boolean;
  isVisible: boolean;
  goLocation: string;
  alertStartDate?: string;
  alertEndDate?: string;
}
