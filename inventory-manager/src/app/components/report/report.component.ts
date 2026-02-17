import { Component, EventEmitter, Output } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { InventoryService } from '../../services/inventory.service';
import { UtilityService } from '../../services/utility.service';
import { Product, isLowStock, totalValue } from '../../models/product.model';
import { ProductCategory, CATEGORY_NAMES, APP_NAME } from '../../models/constants';

@Component({
  selector: 'app-report',
  standalone: true,
  imports: [CommonModule, FormsModule],
  templateUrl: './report.component.html',
  styleUrls: ['./report.component.scss']
})
export class ReportComponent {
  @Output() close = new EventEmitter<void>();

  appName = APP_NAME;
  reportType = 'summary';
  reportContent = 'Select a report type and click Generate.';

  private categoryKeys: ProductCategory[] = [
    ProductCategory.Electronics,
    ProductCategory.Clothing,
    ProductCategory.Food,
    ProductCategory.Furniture,
    ProductCategory.OfficeSupplies,
    ProductCategory.Other
  ];

  constructor(
    private inventoryService: InventoryService,
    private utilityService: UtilityService
  ) {}

  onGenerate(): void {
    switch (this.reportType) {
      case 'summary': this.generateSummary(); break;
      case 'category': this.generateCategory(); break;
      case 'lowstock': this.generateLowStock(); break;
      case 'value': this.generateValue(); break;
    }
  }

  private generateSummary(): void {
    const count = this.inventoryService.getProductCount();
    const total = this.inventoryService.getTotalInventoryValue();
    const low = this.inventoryService.getLowStockProducts();
    const now = new Date().toLocaleString();
    const sep = '='.repeat(60);
    const dash = '-'.repeat(60);

    let r = `${sep}\n        INVENTORY SUMMARY REPORT\n        Generated: ${now}\n${sep}\n\n`;
    r += `Total Active Products:    ${count}\n`;
    r += `Total Inventory Value:    ${this.utilityService.formatCurrency(total)}\n\n`;
    r += `Low Stock Items:          ${low.length}\n${dash}\n`;

    if (low.length > 0) {
      r += `\nLOW STOCK ITEMS:\n`;
      low.forEach(p => {
        r += `  - ${p.productName} (Qty: ${p.quantityInStock})\n`;
      });
    }
    r += `\n${sep}\nEnd of Report`;
    this.reportContent = r;
  }

  private generateCategory(): void {
    const now = new Date().toLocaleString();
    const sep = '='.repeat(60);
    const dash = '-'.repeat(40);

    let r = `${sep}\n        CATEGORY REPORT\n        Generated: ${now}\n${sep}\n\n`;

    this.categoryKeys.forEach(cat => {
      const products = this.inventoryService.searchByCategory(cat);
      const catName = CATEGORY_NAMES[cat];
      r += `${catName} (${products.length} items)\n${dash}\n`;

      if (products.length > 0) {
        products.forEach(p => {
          r += `  ${p.sku}  ${p.productName.padEnd(30).substring(0, 30)}${this.utilityService.formatCurrency(p.unitPrice)}  Qty: ${p.quantityInStock}\n`;
        });
      } else {
        r += `  (No products)\n`;
      }
      r += `\n`;
    });

    r += `${sep}\nEnd of Report`;
    this.reportContent = r;
  }

  private generateLowStock(): void {
    const low = this.inventoryService.getLowStockProducts();
    const now = new Date().toLocaleString();
    const sep = '='.repeat(60);
    const dash = '-'.repeat(60);

    let r = `${sep}\n        LOW STOCK ALERT REPORT\n        Generated: ${now}\n${sep}\n\n`;

    if (low.length === 0) {
      r += `No low stock items found. All items are above reorder levels.\n`;
    } else {
      r += `WARNING: ${low.length} item(s) at or below reorder level!\n\n`;
      r += `${'SKU'.padEnd(20)}${'Product Name'.padEnd(25)}${'Stock'.padEnd(8)}Reorder Lvl\n${dash}\n`;
      low.forEach(p => {
        r += `${p.sku.padEnd(20)}${p.productName.padEnd(25).substring(0, 25)}${String(p.quantityInStock).padEnd(8)}${p.reorderLevel}\n`;
      });
    }

    r += `\n${sep}\nEnd of Report`;
    this.reportContent = r;
  }

  private generateValue(): void {
    const products = this.inventoryService.getAll();
    const now = new Date().toLocaleString();
    const sep = '='.repeat(70);
    const dash = '-'.repeat(70);

    let r = `${sep}\n        INVENTORY VALUE REPORT\n        Generated: ${now}\n${sep}\n\n`;
    r += `${'Product'.padEnd(25)}${'Price'.padEnd(14)}${'Qty'.padEnd(8)}Total Value\n${dash}\n`;

    let grandTotal = 0;
    products.forEach(p => {
      const val = totalValue(p);
      grandTotal += val;
      r += `${p.productName.padEnd(25).substring(0, 25)}${this.utilityService.formatCurrency(p.unitPrice).padEnd(14)}${String(p.quantityInStock).padEnd(8)}${this.utilityService.formatCurrency(val)}\n`;
    });

    r += `${dash}\n${'GRAND TOTAL'.padEnd(47)}${this.utilityService.formatCurrency(grandTotal)}\n`;
    r += `\n${sep}\nEnd of Report`;
    this.reportContent = r;
  }

  onExport(): void {
    if (!this.reportContent || this.reportContent.startsWith('Select')) return;
    const blob = new Blob([this.reportContent], { type: 'text/plain' });
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Report_${new Date().toISOString().replace(/[:.]/g, '').substring(0, 15)}.txt`;
    a.click();
    window.URL.revokeObjectURL(url);
  }

  onClose(): void {
    this.close.emit();
  }
}
