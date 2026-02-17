import { Injectable } from '@angular/core';
import { MIN_PRICE, MAX_PRICE, MIN_QUANTITY, MAX_QUANTITY } from '../models/constants';

@Injectable({ providedIn: 'root' })
export class UtilityService {
  formatCurrency(value: number): string {
    return new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD' }).format(value);
  }

  isValidSKU(sku: string): boolean {
    if (sku.length < 3 || sku.length > 20) return false;
    return /^[A-Z0-9-]+$/.test(sku);
  }

  isValidPrice(value: number): boolean {
    return !isNaN(value) && value >= MIN_PRICE && value <= MAX_PRICE;
  }

  isValidQuantity(value: number): boolean {
    return !isNaN(value) && Number.isInteger(value) && value >= MIN_QUANTITY && value <= MAX_QUANTITY;
  }
}
