# Inventory Management System (VB6)

A complete sample Visual Basic 6.0 application demonstrating common VB6 patterns and architecture for an Inventory Management System.

## Project Structure

```
VB6Devin/
├── InventoryManager.vbp          # VB6 Project file
├── Forms/
│   ├── frmLogin.frm              # Login form with authentication
│   ├── frmMain.frm               # Main dashboard with product list
│   ├── frmProduct.frm            # Add/Edit product form
│   ├── frmReport.frm             # Report generation form
│   └── frmAbout.frm              # About dialog
├── Modules/
│   ├── modConstants.bas           # Application constants and enums
│   ├── modDatabase.bas            # ADO database operations
│   └── modUtilities.bas           # Utility functions
├── Classes/
│   ├── clsProduct.cls             # Product business object
│   ├── clsInventory.cls           # Inventory collection/manager
│   └── clsUser.cls                # User authentication and roles
└── Resources/                     # Resource files (icons, etc.)
```

## Features

- **User Authentication**: Login system with role-based access control (Admin, Manager, Clerk)
- **Product Management**: Full CRUD operations for inventory products
- **SKU Generation**: Automatic SKU generation based on category
- **Search & Filter**: Search by product name or filter by category
- **Stock Alerts**: Low stock detection and visual indicators
- **Reporting**: Summary, Category, Low Stock, and Inventory Value reports
- **CSV Export**: Export reports to text files
- **Audit Logging**: Database-level audit trail
- **Input Validation**: Comprehensive validation for all user inputs
- **Error Handling**: Centralized error logging to file

## VB6 Patterns Demonstrated

- **Class Modules**: Encapsulated business objects with properties, methods, and validation
- **Standard Modules**: Shared utility functions and database operations
- **ADO Data Access**: Microsoft ActiveX Data Objects for database connectivity
- **Collection Pattern**: Custom collection class for managing product lists
- **Form Communication**: Modal forms with public properties for data exchange
- **Error Handling**: Structured `On Error GoTo` patterns with centralized logging
- **Enumerations**: Type-safe constants for categories, roles, and sort orders
- **Input Validation**: Reusable validation functions
- **String Manipulation**: Safe string handling and formatting

## Prerequisites

- Microsoft Visual Basic 6.0 (SP6 recommended)
- Microsoft Data Access Components (MDAC) 2.8+
- Microsoft Windows Common Controls 6.0 (MSCOMCTL.OCX)
- Microsoft Jet 4.0 OLE DB Provider

## How to Open

1. Open Visual Basic 6.0 IDE
2. File > Open Project
3. Select `InventoryManager.vbp`
4. Press F5 to run

## Database

The application uses Microsoft Access (Jet 4.0) database. Tables are auto-created on first run:
- **Products** - Inventory items with SKU, pricing, stock levels
- **Users** - User accounts with hashed passwords and roles
- **AuditLog** - Action audit trail

## Default Credentials

On first run, you'll need to seed the Users table with an admin account. The password hashing uses a simple hash function defined in `modUtilities.bas`.
