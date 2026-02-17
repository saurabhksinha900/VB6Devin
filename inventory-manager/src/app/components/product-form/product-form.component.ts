import { Component, OnInit } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { ActivatedRoute, Router } from '@angular/router';
import { InventoryService } from '../../services/inventory.service';
import { UtilityService } from '../../services/utility.service';
import { Product, createDefaultProduct } from '../../models/product.model';
import {
  ProductCategory, CATEGORY_NAMES, APP_NAME,
  MIN_PRICE, MAX_PRICE, MIN_QUANTITY, MAX_QUANTITY, LOW_STOCK_THRESHOLD
} from '../../models/constants';

@Component({
  selector: 'app-product-form',
  standalone: true,
  imports: [CommonModule, FormsModule],
  templateUrl: './product-form.component.html',
  styleUrls: ['./product-form.component.scss']
})
export class ProductFormComponent implements OnInit {
  appName = APP_NAME;
  isEditMode = false;
  product: Product = createDefaultProduct();
  errorMessage = '';
  categories = CATEGORY_NAMES;
  categoryKeys: ProductCategory[] = [
    ProductCategory.Electronics,
    ProductCategory.Clothing,
    ProductCategory.Food,
    ProductCategory.Furniture,
    ProductCategory.OfficeSupplies,
    ProductCategory.Other
  ];

  constructor(
    private inventoryService: InventoryService,
    private utilityService: UtilityService,
    private route: ActivatedRoute,
    private router: Router
  ) {}

  ngOnInit(): void {
    const idParam = this.route.snapshot.paramMap.get('id');
    if (idParam && idParam !== 'new') {
      this.isEditMode = true;
      const existing = this.inventoryService.getById(Number(idParam));
      if (existing) {
        this.product = { ...existing };
      } else {
        this.errorMessage = 'Product not found.';
      }
    } else {
      this.product.reorderLevel = LOW_STOCK_THRESHOLD;
    }
  }

  get title(): string {
    return this.isEditMode ? 'Edit Product' : 'Add New Product';
  }

  onGenerateSKU(): void {
    this.product.sku = this.inventoryService.generateSKU(this.product.category);
  }

  onSave(): void {
    this.errorMessage = '';

    if (!this.product.sku.trim()) {
      this.errorMessage = 'Please enter a SKU.';
      return;
    }
    if (!this.utilityService.isValidSKU(this.product.sku.toUpperCase())) {
      this.errorMessage = 'Invalid SKU format. Use uppercase letters, numbers, and hyphens (3-20 characters).';
      return;
    }
    if (!this.product.productName.trim()) {
      this.errorMessage = 'Please enter a product name.';
      return;
    }
    if (!this.utilityService.isValidPrice(this.product.unitPrice)) {
      this.errorMessage = `Please enter a valid price between $${MIN_PRICE} and $${MAX_PRICE}.`;
      return;
    }
    if (!this.utilityService.isValidQuantity(this.product.quantityInStock)) {
      this.errorMessage = `Please enter a valid quantity between ${MIN_QUANTITY} and ${MAX_QUANTITY}.`;
      return;
    }
    if (!this.utilityService.isValidQuantity(this.product.reorderLevel)) {
      this.errorMessage = 'Please enter a valid reorder level.';
      return;
    }

    this.product.sku = this.product.sku.toUpperCase();

    if (this.inventoryService.save(this.product)) {
      this.router.navigate(['/dashboard']);
    } else {
      this.errorMessage = 'Error saving product. Please try again.';
    }
  }

  onCancel(): void {
    this.router.navigate(['/dashboard']);
  }
}
