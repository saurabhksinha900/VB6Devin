export const APP_NAME = 'Inventory Management System';
export const APP_VERSION = '1.0.0';
export const APP_COMPANY = 'Sample Corp';

export const MAX_PRODUCT_NAME_LEN = 100;
export const MAX_DESCRIPTION_LEN = 500;
export const MIN_PRICE = 0.01;
export const MAX_PRICE = 999999.99;
export const MIN_QUANTITY = 0;
export const MAX_QUANTITY = 999999;
export const LOW_STOCK_THRESHOLD = 10;

export enum ProductCategory {
  Electronics = 1,
  Clothing = 2,
  Food = 3,
  Furniture = 4,
  OfficeSupplies = 5,
  Other = 6
}

export const CATEGORY_NAMES: Record<ProductCategory, string> = {
  [ProductCategory.Electronics]: 'Electronics',
  [ProductCategory.Clothing]: 'Clothing',
  [ProductCategory.Food]: 'Food & Beverages',
  [ProductCategory.Furniture]: 'Furniture',
  [ProductCategory.OfficeSupplies]: 'Office Supplies',
  [ProductCategory.Other]: 'Other'
};

export enum UserRole {
  Admin = 1,
  Manager = 2,
  Clerk = 3
}

export const ROLE_NAMES: Record<UserRole, string> = {
  [UserRole.Admin]: 'Administrator',
  [UserRole.Manager]: 'Manager',
  [UserRole.Clerk]: 'Clerk'
};

export enum SortOrder {
  Ascending = 1,
  Descending = 2
}
