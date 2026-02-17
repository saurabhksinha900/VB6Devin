import { ProductCategory, LOW_STOCK_THRESHOLD } from './constants';

export interface Product {
  productId: number;
  sku: string;
  productName: string;
  description: string;
  category: ProductCategory;
  unitPrice: number;
  quantityInStock: number;
  reorderLevel: number;
  dateAdded: Date;
  lastModified: Date;
  isActive: boolean;
}

export function createDefaultProduct(): Product {
  return {
    productId: 0,
    sku: '',
    productName: '',
    description: '',
    category: ProductCategory.Other,
    unitPrice: 0,
    quantityInStock: 0,
    reorderLevel: LOW_STOCK_THRESHOLD,
    dateAdded: new Date(),
    lastModified: new Date(),
    isActive: true
  };
}

export function isLowStock(product: Product): boolean {
  return product.quantityInStock <= product.reorderLevel;
}

export function totalValue(product: Product): number {
  return product.unitPrice * product.quantityInStock;
}
