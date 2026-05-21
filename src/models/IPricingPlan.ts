export interface IPricingPlan {
  ID: number;
  Title: string;
  MonthlyPrice: number;
  YearlyPrice: number;
  Description: string;
  Features: string;
  Recommended: boolean;
  Active: boolean;
  SortOrder: number;
}
