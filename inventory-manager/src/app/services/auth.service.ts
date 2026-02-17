import { Injectable } from '@angular/core';
import { BehaviorSubject, Observable } from 'rxjs';
import { User } from '../models/user.model';
import { UserRole, ROLE_NAMES } from '../models/constants';

@Injectable({ providedIn: 'root' })
export class AuthService {
  private currentUserSubject = new BehaviorSubject<User | null>(null);
  currentUser$: Observable<User | null> = this.currentUserSubject.asObservable();
  private loginAttempts = 0;
  private readonly MAX_ATTEMPTS = 3;

  private users: Array<{ username: string; passwordHash: string; user: User }> = [
    {
      username: 'admin',
      passwordHash: this.simpleHash('admin123'),
      user: {
        userId: 1,
        username: 'admin',
        fullName: 'System Administrator',
        role: UserRole.Admin,
        isActive: true,
        lastLogin: new Date()
      }
    },
    {
      username: 'manager',
      passwordHash: this.simpleHash('manager123'),
      user: {
        userId: 2,
        username: 'manager',
        fullName: 'Store Manager',
        role: UserRole.Manager,
        isActive: true,
        lastLogin: new Date()
      }
    },
    {
      username: 'clerk',
      passwordHash: this.simpleHash('clerk123'),
      user: {
        userId: 3,
        username: 'clerk',
        fullName: 'Store Clerk',
        role: UserRole.Clerk,
        isActive: true,
        lastLogin: new Date()
      }
    }
  ];

  get currentUser(): User | null {
    return this.currentUserSubject.value;
  }

  get isLoggedIn(): boolean {
    return this.currentUserSubject.value !== null;
  }

  get remainingAttempts(): number {
    return this.MAX_ATTEMPTS - this.loginAttempts;
  }

  get isLocked(): boolean {
    return this.loginAttempts >= this.MAX_ATTEMPTS;
  }

  authenticate(username: string, password: string): { success: boolean; message: string } {
    if (this.isLocked) {
      return { success: false, message: 'Too many failed login attempts. Please restart the application.' };
    }

    const hashedPassword = this.simpleHash(password);
    const found = this.users.find(
      u => u.username.toLowerCase() === username.toLowerCase() && u.passwordHash === hashedPassword
    );

    if (found) {
      this.loginAttempts = 0;
      found.user.lastLogin = new Date();
      this.currentUserSubject.next({ ...found.user });
      return { success: true, message: 'Login successful.' };
    }

    this.loginAttempts++;
    const remaining = this.remainingAttempts;
    if (remaining <= 0) {
      return { success: false, message: 'Too many failed login attempts. Please restart the application.' };
    }
    return {
      success: false,
      message: `Invalid username or password. You have ${remaining} attempt(s) remaining.`
    };
  }

  logout(): void {
    this.currentUserSubject.next(null);
    this.loginAttempts = 0;
  }

  getRoleName(role: UserRole): string {
    return ROLE_NAMES[role] || 'Unknown';
  }

  private simpleHash(input: string): string {
    let hash = 5381;
    for (let i = 0; i < input.length; i++) {
      hash = ((hash * 33) ^ input.charCodeAt(i)) & 0x7fffffff;
    }
    return hash.toString(16).toUpperCase();
  }
}
