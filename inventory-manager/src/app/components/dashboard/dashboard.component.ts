import { Component, OnInit } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { Router } from '@angular/router';
import { InventoryService } from '../../services/inventory.service';
import { AuthService } from '../../services/auth.service';
import { UtilityService } from '../../services/utility.service';
import { Product, isLowStock, totalValue } from '../../models/product.model';
import { User, canEditProducts, canDeleteProducts } from '../../models/user.model';
import { ProductCategory, CATEGORY_NAMES, APP_NAME } from '../../models/constants';
import { ReportComponent } from '../report/report.component';
import { AboutComponent } from '../about/about.component';
import { ThemeService } from '../../services/theme.service';

@Component({
  selector: 'app-dashboard',
  standalone: true,
  imports: [CommonModule, FormsModule, ReportComponent, AboutComponent],
  templateUrl: './dashboard.component.html',
  styleUrls: ['./dashboard.component.scss']
})
export class DashboardComponent implements OnInit {
  appName = APP_NAME;
  products: Product[] = [];
  searchTerm = '';
  selectedCategory = 0;
  categories = CATEGORY_NAMES;
  categoryKeys: ProductCategory[] = [
    ProductCategory.Electronics,
    ProductCategory.Clothing,
    ProductCategory.Food,
    ProductCategory.Furniture,
    ProductCategory.OfficeSupplies,
    ProductCategory.Other
  ];

  totalProducts = 0;
  totalInventoryValue = 0;
  lastRefresh = new Date();
  showAbout = false;
  showReport = false;

  constructor(
    public inventoryService: InventoryService,
    public authService: AuthService,
    public utilityService: UtilityService,
    public themeService: ThemeService,
    private router: Router
  ) {}

  get currentUser(): User | null {
    return this.authService.currentUser;
  }

  get canEdit(): boolean {
    return this.currentUser ? canEditProducts(this.currentUser) : false;
  }

  get canDelete(): boolean {
    return this.currentUser ? canDeleteProducts(this.currentUser) : false;
  }

  ngOnInit(): void {
    this.loadProducts();
  }

  loadProducts(): void {
    this.products = this.inventoryService.getAll();
    this.updateStats();
    this.lastRefresh = new Date();
  }

  updateStats(): void {
    this.totalProducts = this.inventoryService.getProductCount();
    this.totalInventoryValue = this.inventoryService.getTotalInventoryValue();
  }

  onSearch(): void {
    if (!this.searchTerm.trim() && this.selectedCategory === 0) {
      this.loadProducts();
      return;
    }
    if (this.selectedCategory > 0) {
      this.products = this.inventoryService.searchByCategory(this.selectedCategory as ProductCategory);
    } else {
      this.products = this.inventoryService.searchByName(this.searchTerm);
    }
  }

  onRefresh(): void {
    this.searchTerm = '';
    this.selectedCategory = 0;
    this.loadProducts();
  }

  onAddProduct(): void {
    this.router.navigate(['/product', 'new']);
  }

  onEditProduct(product: Product): void {
    if (this.canEdit) {
      this.router.navigate(['/product', product.productId]);
    }
  }

  onDeleteProduct(product: Product): void {
    if (!this.canDelete) return;
    if (confirm(`Are you sure you want to delete '${product.productName}'?`)) {
      this.inventoryService.delete(product.productId);
      this.loadProducts();
    }
  }

  onShowReport(): void {
    this.showReport = true;
  }

  onCloseReport(): void {
    this.showReport = false;
  }

  onShowAbout(): void {
    this.showAbout = true;
  }

  onCloseAbout(): void {
    this.showAbout = false;
  }

  onLogout(): void {
    if (confirm('Are you sure you want to exit?')) {
      this.authService.logout();
      this.router.navigate(['/login']);
    }
  }

  isLowStock(product: Product): boolean {
    return isLowStock(product);
  }

  getProductValue(product: Product): number {
    return totalValue(product);
  }

  getCategoryName(category: ProductCategory): string {
    return this.inventoryService.getCategoryName(category);
  }

  formatCurrency(value: number): string {
    return this.utilityService.formatCurrency(value);
  }
}
