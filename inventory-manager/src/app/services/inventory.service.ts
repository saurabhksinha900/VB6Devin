import { Injectable } from '@angular/core';
import { BehaviorSubject, Observable } from 'rxjs';
import { map } from 'rxjs/operators';
import { Product, createDefaultProduct, isLowStock, totalValue } from '../models/product.model';
import { ProductCategory, CATEGORY_NAMES } from '../models/constants';

@Injectable({ providedIn: 'root' })
export class InventoryService {
  private productsSubject = new BehaviorSubject<Product[]>([]);
  products$: Observable<Product[]> = this.productsSubject.asObservable();
  private nextId = 1;

  constructor() {
    this.seedData();
  }

  private seedData(): void {
    const seedProducts: Product[] = [
      {
        productId: this.nextId++, sku: 'EL-20240101-1001', productName: 'Wireless Bluetooth Headphones',
        description: 'Premium noise-cancelling over-ear headphones with 30-hour battery life.',
        category: ProductCategory.Electronics, unitPrice: 79.99, quantityInStock: 45,
        reorderLevel: 10, dateAdded: new Date('2024-01-15'), lastModified: new Date(), isActive: true
      },
      {
        productId: this.nextId++, sku: 'EL-20240102-1002', productName: 'USB-C Charging Cable',
        description: '6ft braided USB-C to USB-C fast charging cable.',
        category: ProductCategory.Electronics, unitPrice: 12.99, quantityInStock: 200,
        reorderLevel: 50, dateAdded: new Date('2024-01-20'), lastModified: new Date(), isActive: true
      },
      {
        productId: this.nextId++, sku: 'CL-20240201-2001', productName: 'Cotton T-Shirt (Large)',
        description: '100% organic cotton crew neck t-shirt. Color: Navy Blue.',
        category: ProductCategory.Clothing, unitPrice: 24.99, quantityInStock: 8,
        reorderLevel: 15, dateAdded: new Date('2024-02-01'), lastModified: new Date(), isActive: true
      },
      {
        productId: this.nextId++, sku: 'FD-20240210-3001', productName: 'Organic Green Tea (100 bags)',
        description: 'Imported Japanese green tea bags. Individually wrapped.',
        category: ProductCategory.Food, unitPrice: 18.50, quantityInStock: 120,
        reorderLevel: 20, dateAdded: new Date('2024-02-10'), lastModified: new Date(), isActive: true
      },
      {
        productId: this.nextId++, sku: 'FR-20240215-4001', productName: 'Ergonomic Office Chair',
        description: 'Adjustable lumbar support, mesh back, 5-year warranty.',
        category: ProductCategory.Furniture, unitPrice: 349.99, quantityInStock: 5,
        reorderLevel: 3, dateAdded: new Date('2024-02-15'), lastModified: new Date(), isActive: true
      },
      {
        productId: this.nextId++, sku: 'OS-20240220-5001', productName: 'A4 Copy Paper (500 sheets)',
        description: 'Premium 80gsm white copy paper. For inkjet and laser printers.',
        category: ProductCategory.OfficeSupplies, unitPrice: 8.99, quantityInStock: 3,
        reorderLevel: 25, dateAdded: new Date('2024-02-20'), lastModified: new Date(), isActive: true
      },
      {
        productId: this.nextId++, sku: 'EL-20240301-1003', productName: 'Mechanical Keyboard',
        description: 'Cherry MX Blue switches, RGB backlit, full-size layout.',
        category: ProductCategory.Electronics, unitPrice: 89.99, quantityInStock: 30,
        reorderLevel: 10, dateAdded: new Date('2024-03-01'), lastModified: new Date(), isActive: true
      },
      {
        productId: this.nextId++, sku: 'FD-20240305-3002', productName: 'Premium Dark Chocolate Bar',
        description: '70% cocoa dark chocolate. Fair trade certified. 100g.',
        category: ProductCategory.Food, unitPrice: 4.99, quantityInStock: 0,
        reorderLevel: 10, dateAdded: new Date('2024-03-05'), lastModified: new Date(), isActive: true
      },
      {
        productId: this.nextId++, sku: 'OS-20240310-5002', productName: 'Ballpoint Pens (Pack of 12)',
        description: 'Medium point blue ink. Comfortable rubber grip.',
        category: ProductCategory.OfficeSupplies, unitPrice: 6.49, quantityInStock: 75,
        reorderLevel: 20, dateAdded: new Date('2024-03-10'), lastModified: new Date(), isActive: true
      },
      {
        productId: this.nextId++, sku: 'FR-20240315-4002', productName: 'Standing Desk Converter',
        description: 'Height adjustable sit-stand desk riser. Fits dual monitors.',
        category: ProductCategory.Furniture, unitPrice: 199.99, quantityInStock: 12,
        reorderLevel: 5, dateAdded: new Date('2024-03-15'), lastModified: new Date(), isActive: true
      }
    ];

    this.productsSubject.next(seedProducts);
  }

  getAll(activeOnly: boolean = true): Product[] {
    const products = this.productsSubject.value;
    return activeOnly ? products.filter(p => p.isActive) : products;
  }

  getById(productId: number): Product | undefined {
    return this.productsSubject.value.find(p => p.productId === productId);
  }

  searchByName(searchTerm: string): Product[] {
    const term = searchTerm.toLowerCase();
    return this.getAll().filter(p => p.productName.toLowerCase().includes(term));
  }

  searchByCategory(category: ProductCategory): Product[] {
    return this.getAll().filter(p => p.category === category);
  }

  getLowStockProducts(): Product[] {
    return this.getAll().filter(p => isLowStock(p)).sort((a, b) => a.quantityInStock - b.quantityInStock);
  }

  getTotalInventoryValue(): number {
    return this.getAll().reduce((sum, p) => sum + totalValue(p), 0);
  }

  getProductCount(): number {
    return this.getAll().length;
  }

  save(product: Product): boolean {
    const products = [...this.productsSubject.value];
    product.lastModified = new Date();

    if (product.productId === 0) {
      product.productId = this.nextId++;
      product.dateAdded = new Date();
      products.push(product);
    } else {
      const index = products.findIndex(p => p.productId === product.productId);
      if (index === -1) return false;
      products[index] = { ...product };
    }

    this.productsSubject.next(products);
    return true;
  }

  delete(productId: number): boolean {
    const products = this.productsSubject.value.map(p =>
      p.productId === productId ? { ...p, isActive: false } : p
    );
    this.productsSubject.next(products);
    return true;
  }

  getCategoryName(category: ProductCategory): string {
    return CATEGORY_NAMES[category] || 'Unknown';
  }

  generateSKU(category: ProductCategory): string {
    const prefixes: Record<number, string> = {
      [ProductCategory.Electronics]: 'EL',
      [ProductCategory.Clothing]: 'CL',
      [ProductCategory.Food]: 'FD',
      [ProductCategory.Furniture]: 'FR',
      [ProductCategory.OfficeSupplies]: 'OS',
      [ProductCategory.Other]: 'OT'
    };
    const prefix = prefixes[category] || 'OT';
    const date = new Date();
    const dateStr = `${date.getFullYear()}${String(date.getMonth() + 1).padStart(2, '0')}${String(date.getDate()).padStart(2, '0')}`;
    const rand = String(Math.floor(Math.random() * 9000) + 1000);
    return `${prefix}-${dateStr}-${rand}`;
  }
}
