# Shop Kiosk

A self-service ordering kiosk for a coffee shop, built as a Windows desktop app. Customers build their order on the kiosk, the cashier takes payment, the kitchen prepares it, and a status board shows when each order is ready.

Built with VB.NET (Windows Forms, .NET Framework 4.5.2) and a Microsoft Access database.

## Features

- **Kiosk:** browse products, add them to a cart and place an order with a ticket number
- **Cashier:** take payment and print a receipt
- **Prep screen:** the kitchen's queue of orders to make
- **Status board:** shows which orders are being prepared and which are ready
- **Admin:** add, edit and remove products, and view order history

## Requirements

- Windows
- Visual Studio 2015 or later, with Visual Basic
- .NET Framework 4.5.2

## Running it

1. Open `shop_Kiosk.sln` in Visual Studio.
2. Set the platform to **x86**, because the Microsoft Jet 4.0 database engine is 32-bit only.
3. Press **F5**. On the first run the app creates the database (`LocaDeMocha.mdb`) and fills it with sample products.
4. The admin login password is set in `AdminLoginForm.vb`. Change it before you use the app for real.

## Project structure

| File | Purpose |
|---|---|
| `SelectionForm.vb`, `CartManager.vb`, `CartItem.vb` | Kiosk ordering and cart |
| `CashierForm.vb`, `ReceiptForm.vb`, `OrderReceipt.vb` | Payment and receipts |
| `PrepForm.vb`, `OrderQueueManager.vb`, `OrderTicketForm.vb` | Kitchen queue and order tickets |
| `StatusBoardForm.vb` | Order status display |
| `AdminForm.vb`, `AdminLoginForm.vb`, `ProductEditForm.vb` | Admin and product management |
| `OrderHistoryForm.vb`, `OrderHistoryManager.vb` | Order history |
| `DatabaseHelper.vb`, `DatabaseInitializer.vb` | Database access, and creating the database on first run |
| `UITheme.vb` | Colors and fonts |
