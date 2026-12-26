# Inventory Management System

## Project Overview

The Inventory Management System is a Python-based application designed to manage product records and maintain inventory details efficiently. It allows users to add, view, search, modify, and delete product information.

The system uses an Excel workbook to store records permanently with the help of the OpenPyXL library.

## Technologies Used

- **Programming Language:** Python
- **Library:** OpenPyXL
- **Data Storage:** Microsoft Excel (.xlsx)
- **Modules:** OS, MSVCRT

## Features

1. **Add Product:** Add new products with details such as Product ID, Product Name, Category, Brand, Price, Supplier Name, Supplier Contact, and Quantity.
2. **Show Products:** Display all available product records.
3. **Search Product:** Search for a particular product using its unique Product ID.
4. **Modify Product:** Update existing product information.
5. **Delete Product:** Remove product records from the inventory.
6. **Update Stock:** Increase or decrease the quantity of an existing product.
7. **Low-Stock Alert:** Automatically display a warning when the available product quantity falls below 10.
8. **Automatic Product ID:** Generate unique Product IDs automatically whenever a new product is added.

## Project Structure

```text
Inventory-Management-System/
│
├── Inventory.py
├── Inventory.xlsx
└── README.md
```

**Note:** The `Inventory.xlsx` file is automatically created when the program runs for the first time.

## Installation and Setup

### 1. Install Python

Make sure Python is installed on your system.

### 2. Install Required Library

Open the terminal and execute:

```bash
pip install openpyxl
```

### 3. Download or Clone the Project

Place the project files inside a folder on your computer.

### 4. Run the Program

Open the project folder in VS Code and execute:

```bash
python Inventory.py
```

## How to Use

After running the program, the main menu will appear with the following options:

| Option | Operation |
|---|---|
| 1 | Add Product |
| 2 | Show Products |
| 3 | Search Product |
| 4 | Modify Product |
| 5 | Delete Product |
| 6 | Update Stock |
| 7 | Exit |

Select the desired option to perform the corresponding operation.

## Low-Stock Alert

The system includes a low-stock alert feature to help users identify products that need restocking.

Whenever a product's quantity falls below 10, the program displays a warning message.

For example:

```text
LOW STOCK ALERT!
Product quantity is below 10.
Please restock this product.
```

## Data Storage

All product information is stored in an Excel workbook named `Inventory.xlsx`.

The workbook contains two worksheets:

- **Inventory_info:** Stores all product details.
- **RECORD_INFO:** Maintains record numbers used for automatic Product ID generation.

## Requirements

- Python 3.x
- OpenPyXL library
- Windows Operating System

**Note:** The program uses the `msvcrt` module for keyboard input and is therefore designed for Windows.

## Conclusion

The Inventory Management System provides a simple and efficient way to maintain product records and manage stock quantities. It reduces manual record-keeping efforts through automated Product ID generation, Excel-based data storage, stock updates, and low-stock notifications.

This project demonstrates the practical implementation of Python functions, conditional statements, loops, file handling, and Excel operations using the OpenPyXL library.
