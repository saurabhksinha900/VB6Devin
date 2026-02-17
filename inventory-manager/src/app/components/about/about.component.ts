import { Component, EventEmitter, Output } from '@angular/core';
import { APP_NAME, APP_VERSION, APP_COMPANY } from '../../models/constants';

@Component({
  selector: 'app-about',
  standalone: true,
  templateUrl: './about.component.html',
  styleUrls: ['./about.component.scss']
})
export class AboutComponent {
  @Output() close = new EventEmitter<void>();

  appName = APP_NAME;
  appVersion = APP_VERSION;
  appCompany = APP_COMPANY;
  currentYear = new Date().getFullYear();

  onClose(): void {
    this.close.emit();
  }
}
