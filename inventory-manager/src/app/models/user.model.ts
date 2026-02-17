import { UserRole } from './constants';

export interface User {
  userId: number;
  username: string;
  fullName: string;
  role: UserRole;
  isActive: boolean;
  lastLogin: Date;
}

export function canEditProducts(user: User): boolean {
  return user.role === UserRole.Admin || user.role === UserRole.Manager;
}

export function canDeleteProducts(user: User): boolean {
  return user.role === UserRole.Admin;
}

export function canManageUsers(user: User): boolean {
  return user.role === UserRole.Admin;
}
