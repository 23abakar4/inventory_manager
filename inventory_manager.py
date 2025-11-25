#!/usr/bin/env python3
"""
Shop Inventory Manager (SIM)
Requirements: Python 3.13, openpyxl

Save this file as inventory_manager.py
"""

import json
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

DATA_JSON = "inventory.json"
DATA_XLSX = "inventory.xlsx"
LOW_STOCK_THRESHOLD = 5   # default threshold for alerts (can be changed per item)

def load_inventory(path=DATA_JSON):
    if not os.path.exists(path):
        return {}
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)

def save_inventory(inventory, path=DATA_JSON):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(inventory, f, indent=2, ensure_ascii=False)

def add_item(inventory):
    sku = input("Enter item SKU/code (unique): ").strip()
    if sku in inventory:
        print("SKU already exists. Use update to change quantity or price.")
        return
    name = input("Item name: ").strip()
    try:
        quantity = int(input("Initial quantity: ").strip())
    except:
        print("Invalid quantity, defaulting to 0.")
        quantity = 0
    try:
        price = float(input("Price per item (GHS): ").strip())
    except:
        print("Invalid price, defaulting to 0.0")
        price = 0.0
    try:
        threshold = int(input(f"Low stock threshold (default {LOW_STOCK_THRESHOLD}): ").strip() or LOW_STOCK_THRESHOLD)
    except:
        threshold = LOW_STOCK_THRESHOLD
    inventory[sku] = {
        "name": name,
        "quantity": quantity,
        "price": price,
        "threshold": threshold,
        "history": []  # list of events for sales/restock with timestamps
    }
    save_inventory(inventory)
    print(f"Added {name} (SKU: {sku}).")

def update_stock(inventory):
    sku = input("Enter SKU to update: ").strip()
    if sku not in inventory:
        print("SKU not found.")
        return
    try:
        change = int(input("Enter quantity change (positive to add stock, negative to reduce): ").strip())
    except:
        print("Invalid number.")
        return
    note = input("Note (optional): ").strip()
    inventory[sku]["quantity"] += change
    event = {
        "type": "restock" if change > 0 else "adjust",
        "change": change,
        "note": note,
        "time": datetime.now().isoformat()
    }
    inventory[sku]["history"].append(event)
    save_inventory(inventory)
    print(f"Updated {inventory[sku]['name']}: new quantity {inventory[sku]['quantity']}.")

def record_sale(inventory):
    sku = input("Enter SKU sold: ").strip()
    if sku not in inventory:
        print("SKU not found.")
        return
    try:
        sold = int(input("Quantity sold: ").strip())
    except:
        print("Invalid number.")
        return
    if sold <= 0:
        print("Enter a number greater than 0.")
        return
    if sold > inventory[sku]["quantity"]:
        confirm = input("Not enough stock. Sell anyway and set negative stock? (y/N): ").strip().lower() == "y"
        if not confirm:
            return
    inventory[sku]["quantity"] -= sold
    revenue = round(sold * inventory[sku]["price"], 2)
    event = {
        "type": "sale",
        "change": -sold,
        "sold": sold,
        "revenue": revenue,
        "time": datetime.now().isoformat()
    }
    inventory[sku]["history"].append(event)
    save_inventory(inventory)
    print(f"Recorded sale: {sold} x {inventory[sku]['name']} (Revenue: GHS {revenue:.2f}).")
    if inventory[sku]["quantity"] <= inventory[sku].get("threshold", LOW_STOCK_THRESHOLD):
        print(f"ALERT: {inventory[sku]['name']} (SKU:{sku}) is low on stock -> {inventory[sku]['quantity']} left.")

def list_items(inventory):
    if not inventory:
        print("Inventory is empty.")
        return
    print(f"{'SKU':10} {'Name':25} {'Qty':>5} {'Price':>8} {'Threshold':>10}")
    print("-"*62)
    for sku, item in inventory.items():
        print(f"{sku:10} {item['name'][:25]:25} {item['quantity']:5d} {item['price']:8.2f} {item.get('threshold', LOW_STOCK_THRESHOLD):10d}")

def export_to_excel(inventory, path=DATA_XLSX):
    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory Report"
    headers = ["SKU", "Name", "Quantity", "Price per Item", "Stock Value", "Low Threshold", "Last Activity", "Total Revenue"]
    ws.append(headers)

    for sku, item in inventory.items():
        total_revenue = sum(ev.get("revenue", 0) for ev in item.get("history", []))
        last_activity = item.get("history", [])[-1]["time"] if item.get("history") else ""
        stock_value = round(item["quantity"] * item["price"], 2)
        row = [sku, item["name"], item["quantity"], item["price"], stock_value, item.get("threshold", LOW_STOCK_THRESHOLD), last_activity, round(total_revenue,2)]
        ws.append(row)

    # Auto-width columns
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                length = len(str(cell.value))
                if length > max_length:
                    max_length = length
            except:
                pass
        ws.column_dimensions[col_letter].width = max_length + 2

    wb.save(path)
    print(f"Excel report saved to {path}")

def import_from_existing_excel(filepath, inventory):
    """
    Optional helper to import starting inventory from an Excel file structured like:
    Month | Item Sold | Quantity | Price per Item | Total Sale | Expenses | Profit
    We'll pick unique item names from the "Item Sold" column and sum quantities as initial stock.
    """
    try:
        from openpyxl import load_workbook
    except Exception as e:
        print("openpyxl is required for importing from Excel. Install with: pip install openpyxl")
        return inventory

    if not os.path.exists(filepath):
        print("Excel file not found at", filepath)
        return inventory

    wb = load_workbook(filepath, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows or len(rows) < 2:
        print("Excel seems empty or not in expected format.")
        return inventory
    header = [str(h).strip().lower() for h in rows[0]]
    try:
        idx_name = header.index("item sold")
        idx_qty = header.index("quantity")
        idx_price = header.index("price per item")
    except ValueError:
        print("Excel columns not recognized. Expected headers: 'Item Sold', 'Quantity', 'Price per Item'.")
        return inventory

    temp = {}
    for r in rows[1:]:
        name = str(r[idx_name]).strip()
        try:
            qty = int(r[idx_qty])
        except:
            qty = 0
        try:
            price = float(r[idx_price])
        except:
            price = 0.0
        # create a simple SKU from name
        sku = name.lower().replace(" ", "_")[:12]
        if sku not in temp:
            temp[sku] = {"name": name, "quantity": 0, "price": price, "threshold": LOW_STOCK_THRESHOLD, "history": []}
        temp[sku]["quantity"] += qty
        if temp[sku]["price"] == 0 and price > 0:
            temp[sku]["price"] = price

    # Merge into existing inventory
    for sku, item in temp.items():
        if sku in inventory:
            inventory[sku]["quantity"] += item["quantity"]
        else:
            inventory[sku] = item

    save_inventory(inventory)
    print("Imported inventory from Excel.")
    return inventory

def show_history(inventory, sku):
    if sku not in inventory:
        print("SKU not found.")
        return
    print(f"History for {inventory[sku]['name']} (SKU: {sku}):")
    for ev in inventory[sku].get("history", []):
        t = ev.get("time", "")
        typ = ev.get("type", "")
        change = ev.get("change", 0)
        note = ev.get("note", "")
        revenue = ev.get("revenue", 0)
        print(f"- {t}: {typ}, change {change}, revenue {revenue}, note: {note}")

def main_menu():
    inventory = load_inventory()
    while True:
        print("\n--- Shop Inventory Manager (SIM) ---")
        print("1) Add new item")
        print("2) Update stock / restock")
        print("3) Record a sale")
        print("4) List items")
        print("5) Show item history")
        print("6) Export to Excel")
        print("7) Import from existing Excel (optional)")
        print("8) Exit")
        choice = input("Choose (1-8): ").strip()
        if choice == "1":
            add_item(inventory)
        elif choice == "2":
            update_stock(inventory)
        elif choice == "3":
            record_sale(inventory)
        elif choice == "4":
            list_items(inventory)
        elif choice == "5":
            sku = input("Enter SKU to view history: ").strip()
            show_history(inventory, sku)
        elif choice == "6":
            export_to_excel(inventory)
        elif choice == "7":
            # Suggestion: place your Excel file in repo and give its path
            filepath = input("Enter path to Excel file (e.g. /mnt/data/Improved_Shop_Tracker.xlsx): ").strip()
            inventory = import_from_existing_excel(filepath, inventory)
        elif choice == "8":
            print("Goodbye.")
            break
        else:
            print("Invalid choice. Please choose 1-8.")

if __name__ == "__main__":
    try:
        main_menu()
    except KeyboardInterrupt:
        print("\nInterrupted. Bye.")
