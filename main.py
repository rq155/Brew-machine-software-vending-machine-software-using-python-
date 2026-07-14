from openpyxl import Workbook, load_workbook
import datetime
import os
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
from typing import List, Dict, Optional

DATA_FOLDER = "enter your location "
os.makedirs(DATA_FOLDER, exist_ok=True)



class ExcelDataManager:
    def __init__(self, filename="vending_data.xlsx"):
        self.filename = os.path.join(DATA_FOLDER, filename)
        self._ensure_file()

    def _ensure_file(self):
        if not os.path.exists(self.filename):
            wb = Workbook()
            ws = wb.active
            ws.append(["Code", "Name", "Price", "Quantity"])
            wb.save(self.filename)

    def load_products(self) -> List[Dict]:
        wb = load_workbook(self.filename)
        ws = wb.active
        data = []

        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] and row[1]:  # Ensure code and name exist
                try:
                    data.append({
                        "Code": str(row[0]).strip(),
                        "Name": str(row[1]).strip(),
                        "Price": int(row[2]) if row[2] is not None else 0,
                        "Quantity": int(row[3]) if row[3] is not None else 0
                    })
                except (ValueError, TypeError):
                    continue
        return data

    def update_quantity(self, code: str, qty: int):
        wb = load_workbook(self.filename)
        ws = wb.active
        for row in ws.iter_rows(min_row=2):
            if str(row[0].value).strip() == code:
                row[3].value = qty
                break
        wb.save(self.filename)

    def add_product(self, product: Dict):
        wb = load_workbook(self.filename)
        ws = wb.active
        ws.append([
            product["Code"],
            product["Name"],
            product["Price"],
            product["Quantity"]
        ])
        wb.save(self.filename)

    def delete_product(self, code: str) -> bool:
        wb = load_workbook(self.filename)
        ws = wb.active
        found = False
        
        for row in ws.iter_rows(min_row=2):
            if str(row[0].value).strip() == code:
                ws.delete_rows(row[0].row)
                found = True
                break
        
        if found:
            wb.save(self.filename)
        return found

    def create_backup(self):
        backup_folder = os.path.join(DATA_FOLDER, "backup")
        os.makedirs(backup_folder, exist_ok=True)
        backup_name = f"vending_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        backup_path = os.path.join(backup_folder, backup_name)

        wb = load_workbook(self.filename)
        wb.save(backup_path)
        return backup_path


class Product:
    def __init__(self, code: str, name: str, price: int, quantity: int):
        self.code = code
        self.name = name
        self.price = price
        self.quantity = quantity

    @classmethod
    def from_dict(cls, data: Dict):
        return cls(
            code=str(data["Code"]).strip(),
            name=str(data["Name"]).strip(),
            price=int(data["Price"]),
            quantity=int(data["Quantity"])
        )

    def to_dict(self) -> Dict:
        return {
            "Code": self.code,
            "Name": self.name,
            "Price": self.price,
            "Quantity": self.quantity
        }


class VendingBrewUI:
    """Handles the user interface components"""
    
    COLORS = {
        'primary': '#2E86C1',
        'secondary': '#28B463',
        'accent': '#E74C3C',
        'light': '#F8F9F9',
        'dark': '#2C3E50',
        'bg': '#ECF0F1'
    }
    
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Vending Brew")
        self.root.geometry("900x650")
        
        # Main frames
        self.main_container = None
        self.products_frame = None
        self.admin_tab = None
        
        # Variables
        self.balance_var = tk.StringVar(value="Rs: 0")
        self.status_var = tk.StringVar(value="Ready to serve! 👋")
        self.selected_label = None
        self.buy_btn = None
        self.pass_var = tk.StringVar()
        
    def setup_main_container(self):
        """Setup main container frame"""
        self.main_container = tk.Frame(self.root, bg=self.COLORS['bg'])
        self.main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
    
    def create_header(self):
        """Create header section with title and balance"""
        header_frame = tk.Frame(self.main_container, bg='white', 
                               relief=tk.RAISED, bd=2)
        header_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Title
        title_frame = tk.Frame(header_frame, bg='white')
        title_frame.pack(side=tk.LEFT, padx=15, pady=10)
        
        tk.Label(title_frame, text="🚀", font=('Arial', 24), 
                bg='white').pack(side=tk.LEFT)
        tk.Label(title_frame, text="VENDING BREW", 
                font=('Arial', 18, 'bold'),
                bg='white', fg=self.COLORS['primary']).pack(side=tk.LEFT, padx=8)
        
        # Balance display
        balance_frame = tk.Frame(header_frame, bg='white')
        balance_frame.pack(side=tk.RIGHT, padx=15, pady=10)
        
        tk.Label(balance_frame, text="Balance:", font=('Arial', 12),
                bg='white').pack(side=tk.LEFT)
        tk.Label(balance_frame, textvariable=self.balance_var,
                font=('Arial', 14, 'bold'), bg='white',
                fg=self.COLORS['secondary']).pack(side=tk.LEFT, padx=8)
    
    def create_notebook_tabs(self):
        """Create notebook with tabs"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # Configure notebook style
        style.configure('TNotebook', background=self.COLORS['bg'])
        style.configure('TNotebook.Tab', 
                       font=('Arial', 11, 'bold'), 
                       padding=[15, 8])
        
        notebook = ttk.Notebook(self.main_container)
        notebook.pack(fill=tk.BOTH, expand=True)
        
        self.products_tab = tk.Frame(notebook, bg=self.COLORS['bg'])
        self.admin_tab = tk.Frame(notebook, bg=self.COLORS['bg'])
        
        notebook.add(self.products_tab, text="🛍️ BUY PRODUCTS")
        notebook.add(self.admin_tab, text="⚙️ ADMIN")
    
    def create_status_bar(self):
        """Create status bar at bottom"""
        status_frame = tk.Frame(self.main_container, bg='white', 
                               relief=tk.SUNKEN, bd=1)
        status_frame.pack(fill=tk.X, pady=(10, 0))
        
        tk.Label(status_frame, textvariable=self.status_var,
                font=('Arial', 10), bg='white', fg='#666').pack(side=tk.LEFT, padx=10)
        tk.Label(status_frame, text="🟢 ONLINE", font=('Arial', 9),
                bg='white', fg='green').pack(side=tk.RIGHT, padx=10)


class VendingBrew:
    """Main vending Brew application"""
    
    ADMIN_PASSWORD = "admin123"
    
    def __init__(self, root: tk.Tk):
        self.root = root
        self.balance = 0
        self.selected_product: Optional[Product] = None
        
        # Initialize components
        self.data_manager = ExcelDataManager("vending_data.xlsx")
        self.ui = VendingBrewUI(root)
        self.inventory = self.data_manager.load_products()
        
        # Setup UI
        self.setup_ui()
    
    def _bind_resize(self):
        self.root.bind("<Configure>", self._on_resize)

    def _on_resize(self, event):
        if event.widget == self.root:
            self.refresh_products()

    def setup_ui(self):
        """Setup complete user interface"""
        self.ui.setup_main_container()
        self.ui.create_header()
        self.ui.create_notebook_tabs()
        self.setup_products_tab()
        self.setup_admin_tab()
        self.ui.create_status_bar()
        self.refresh_products()
        #its for resize 
        self.root.after(300, self._bind_resize)    
    def setup_products_tab(self):
        """Setup products tab layout"""
        # Main frame
        main_frame = tk.Frame(self.ui.products_tab, bg=self.ui.COLORS['bg'])
        main_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Products section (Left 70%)
        products_section = self._create_products_section(main_frame)
        
        # Controls section (Right 30%)
        controls_section = self._create_controls_section(main_frame)
        
        # Configure grid weights
        main_frame.columnconfigure(0, weight=3)
        main_frame.columnconfigure(1, weight=1)
    
    def _create_products_section(self, parent: tk.Frame) -> tk.Frame:
        """Create products display section"""
        products_section = tk.Frame(parent, bg=self.ui.COLORS['bg'])
        products_section.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        
        tk.Label(products_section, text="AVAILABLE PRODUCTS",
                font=('Arial', 14, 'bold'), bg=self.ui.COLORS['bg'],
                fg=self.ui.COLORS['dark']).pack(pady=(5, 10))
        
        # Scrollable products container
        container = tk.Frame(products_section, bg=self.ui.COLORS['bg'])
        container.pack(fill=tk.BOTH, expand=True)
        
        canvas = tk.Canvas(container, bg=self.ui.COLORS['bg'], 
                          highlightthickness=0)
        scrollbar = tk.Scrollbar(container, orient="vertical", 
                                command=canvas.yview)
        
        self.ui.products_frame = tk.Frame(canvas, bg=self.ui.COLORS['bg'])
        self.ui.products_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.ui.products_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        return products_section
    
    def _create_controls_section(self, parent: tk.Frame) -> tk.Frame:
        """Create right-side controls section"""
        controls_section = tk.Frame(parent, bg='white')
        controls_section.grid(row=0, column=1, sticky="nsew")
        
        # Money buttons
        self._create_money_buttons(controls_section)
        
        # Action buttons
        self._create_action_buttons(controls_section)
        
        # Selected product display
        self.ui.selected_label = tk.Label(controls_section,
                                         text="No product selected",
                                         font=('Arial', 10), bg='white',
                                         fg='#666', pady=10, wraplength=230)
        self.ui.selected_label.pack(pady=10)
        
        return controls_section
    
    def _create_money_buttons(self, parent: tk.Frame):
        """Create money insertion buttons"""
        money_frame = tk.LabelFrame(parent, text="💰 ADD MONEY",
                                   font=('Arial', 12, 'bold'),
                                   bg='white', fg=self.ui.COLORS['primary'],
                                   padx=10, pady=10)
        money_frame.pack(fill=tk.X, padx=8, pady=(8, 5))
        
        money_amounts = [10, 20, 50, 100, 200, 500]
        for amount in money_amounts:
            btn = tk.Button(money_frame, text=f"Rs: {amount}",
                          font=('Arial', 10, 'bold'),
                          bg=self.ui.COLORS['primary'], fg='white',
                          bd=0, height=1, width=10,
                          command=lambda a=amount: self.insert_money(a))
            btn.pack(fill=tk.X, pady=2)
    
    def _create_action_buttons(self, parent: tk.Frame):
        """Create action buttons"""
        actions_frame = tk.LabelFrame(parent, text="🛒 ACTIONS",
                                     font=('Arial', 12, 'bold'),
                                     bg='white', fg=self.ui.COLORS['primary'],
                                     padx=10, pady=10)
        actions_frame.pack(fill=tk.X, padx=8, pady=10)
        
        self.ui.buy_btn = tk.Button(actions_frame, text="BUY SELECTED",
                                   font=('Arial', 11, 'bold'),
                                   bg=self.ui.COLORS['secondary'], fg='white',
                                   bd=0, height=2,
                                   command=self.buy_product, state='disabled')
        self.ui.buy_btn.pack(fill=tk.X, pady=5)
        
        tk.Button(actions_frame, text="🔄 GET CHANGE",
                 font=('Arial', 10, 'bold'),
                 bg='#FF9800', fg='white', bd=0, height=2,
                 command=self.return_change).pack(fill=tk.X, pady=3)
    
    def get_max_columns(self):
        width = self.ui.products_tab.winfo_width()

        if width < 600:
            return 2
        elif width < 900:
            return 3
        else:
            return 4


    def setup_admin_tab(self):
        """Setup admin tab with login"""
        for widget in self.ui.admin_tab.winfo_children():
            widget.destroy()
            
        admin_frame = tk.Frame(self.ui.admin_tab, bg=self.ui.COLORS['bg'])
        admin_frame.pack(fill=tk.BOTH, expand=True, padx=30, pady=30)
        
        login_card = tk.Frame(admin_frame, bg='white', 
                             relief=tk.RAISED, bd=2)
        login_card.pack(fill=tk.X, pady=(0, 20))
        
        tk.Label(login_card, text="🔐 ADMIN ACCESS",
                font=('Arial', 14, 'bold'), bg='white',
                fg=self.ui.COLORS['primary']).pack(pady=(20, 10))
        
        pass_frame = tk.Frame(login_card, bg='white')
        pass_frame.pack(pady=10, padx=20)
        
        tk.Label(pass_frame, text="Password:", font=('Arial', 11),
                bg='white').pack(side=tk.LEFT)
        
        pass_entry = tk.Entry(pass_frame, textvariable=self.ui.pass_var,
                            show="*", font=('Arial', 11), width=20,
                            bd=1, relief=tk.SOLID)
        pass_entry.pack(side=tk.LEFT, padx=10)
        
        tk.Button(login_card, text="LOGIN", font=('Arial', 11, 'bold'),
                 bg=self.ui.COLORS['primary'], fg='white', bd=0,
                 command=self.admin_login).pack(pady=20)
        
        # Bind Enter key to login
        pass_entry.bind('<Return>', lambda e: self.admin_login())
    
    def refresh_products(self):
        MAX_COLS = self.get_max_columns()

        if self.ui.products_frame:
            for widget in self.ui.products_frame.winfo_children():
                widget.destroy()

        self.inventory = self.data_manager.load_products()

        if not self.inventory:
            tk.Label(
                self.ui.products_frame,
                text="No products available",
                font=('Arial', 14),
                bg=self.ui.COLORS['bg'],
                fg=self.ui.COLORS['dark']
            ).pack(pady=50)
            return

        for index, data in enumerate(self.inventory):
            try:
                product = Product.from_dict(data)
                card = self._create_product_card(product)

                row = index // MAX_COLS
                col = index % MAX_COLS

                card.grid(row=row, column=col, padx=10, pady=10, sticky="nsew")

            except (ValueError, KeyError):
                continue

        for i in range(MAX_COLS):
            self.ui.products_frame.columnconfigure(i, weight=1)
            
    def _create_product_card(self, product: Product) -> tk.Frame:
        """Create individual product card"""
        card = tk.Frame(self.ui.products_frame, bg="white",
                        relief=tk.RAISED, bd=1, width=180, height=150)
        card.grid_propagate(False)

        tk.Label(card, text=product.name,
                font=("Arial", 11, "bold"),
                bg="white", wraplength=160).pack(pady=(10, 3))

        tk.Label(card, text=f"Code: {product.code}",
                font=("Arial", 9), bg="white").pack()

        tk.Label(card, text=f"Price: Rs: {product.price}",
                font=("Arial", 10, "bold"),
                bg="white", fg=self.ui.COLORS["primary"]).pack(pady=3)

        stock_color = "#28B463" if product.quantity > 0 else "#E74C3C"
        stock_text = f"Stock: {product.quantity}" if product.quantity > 0 else "SOLD OUT"

        tk.Label(card, text=stock_text,
                font=("Arial", 9),
                bg="white", fg=stock_color).pack(pady=3)

        state = "normal" if product.quantity > 0 else "disabled"
        bg = self.ui.COLORS["primary"] if product.quantity > 0 else "#CCCCCC"

        tk.Button(card, text="SELECT",
                font=("Arial", 9, "bold"),
                bg=bg, fg="white", bd=0,
                state=state,
                command=lambda p=product: self.select_product(p)
                ).pack(fill=tk.X, padx=10, pady=8, side=tk.BOTTOM)

        return card

    def select_product(self, product: Product):
        """Select a product for purchase"""
        self.selected_product = product
        self.ui.selected_label.config(
            text=f"Selected: {product.name}\nPrice: Rs: {product.price}",
            fg=self.ui.COLORS['dark']
        )
        self.ui.buy_btn.config(state='normal')
        self.ui.status_var.set(f"Selected: {product.name} - Rs: {product.price}")
    
    def insert_money(self, amount: int):
        self.balance += amount
        self.ui.balance_var.set(f"Rs: {self.balance}")
        self.ui.status_var.set(f"💰 Added Rs: {amount}! Total: Rs: {self.balance}")

        if self.selected_product and self.balance >= self.selected_product.price:
            self.ui.buy_btn.config(state='normal')

    
    def buy_product(self):
        """Buy selected product"""
        if not self.selected_product:
            messagebox.showwarning("No Selection",
                                 "Please select a product first!")
            return
        
        product = self.selected_product
        
        if product.quantity <= 0:
            messagebox.showwarning("Out of Stock",
                                 f"{product.name} is out of stock!")
            return
        
        if self.balance < product.price:
            needed = product.price - self.balance
            messagebox.showwarning("Insufficient Balance",
                                 f"You need Rs: {needed} more!\n\n"
                                 f"Current Balance: Rs: {self.balance}\n"
                                 f"Product Price: Rs: {product.price}")
            return
        
        confirm = messagebox.askyesno(
            "Confirm Purchase",
            f"BUY: {product.name}\n\n"
            f"Price: Rs: {product.price}\n"
            f"Your Balance: Rs: {self.balance}\n"
            f"Remaining: Rs: {self.balance - product.price}\n\n"
            f"Proceed with purchase?"
        )
        
        if confirm:
            self._process_purchase(product)
    
    def _process_purchase(self, product: Product):
        """Process purchase transaction"""
        try:
            self.balance -= product.price
            self.ui.balance_var.set(f"Rs: {self.balance}")

            # Update inventory
            for item in self.inventory:
                if item["Code"] == product.code:
                    item["Quantity"] -= 1
                    self.data_manager.update_quantity(
                        product.code, item["Quantity"]
                    )
                    break

            messagebox.showinfo(
                "Success",
                f"✅ PURCHASE COMPLETE!\n\n"
                f"Product: {product.name}\n"
                f"Remaining Balance: Rs: {self.balance}"
            )

            self._reset_selection()
            self.refresh_products()
            
        except Exception as e:
            messagebox.showerror("Error", f"Purchase failed: {str(e)}")
    
    def _reset_selection(self):
        """Reset product selection"""
        self.selected_product = None
        self.ui.selected_label.config(text="No product selected", fg='#666')
        self.ui.buy_btn.config(state='disabled')
    
    def return_change(self):
        """Return change to user"""
        if self.balance > 0:
            messagebox.showinfo("Change Returned",
                              f"Returning Rs: {self.balance} in change.")
            self.balance = 0
            self.ui.balance_var.set(f"Rs: {self.balance}")
            self.ui.status_var.set("Change returned. Balance: Rs: 0")
        else:
            messagebox.showinfo("No Change", "No balance to return.")
    
    def admin_login(self):
        """Admin login handler"""
        password = self.ui.pass_var.get()
        if password == self.ADMIN_PASSWORD:
            self.inventory = self.data_manager.load_products()
            self.show_admin_controls()
            self.ui.status_var.set("🔓 Admin mode activated")
            messagebox.showinfo("Welcome", "Admin panel unlocked!")
            self.ui.pass_var.set("")
        else:
            messagebox.showerror("Access Denied", "Wrong password!")
            self.ui.pass_var.set("")
    
    def show_admin_controls(self):
        """Show admin controls after login"""
        # Clear the admin tab
        for widget in self.ui.admin_tab.winfo_children():
            widget.destroy()
        
        # Create main frame
        main_frame = tk.Frame(self.ui.admin_tab, bg=self.ui.COLORS['bg'])
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Header
        tk.Label(main_frame, text="ADMIN DASHBOARD", 
                font=('Arial', 16, 'bold'), bg=self.ui.COLORS['bg'],
                fg=self.ui.COLORS['primary']).pack(pady=(0, 20))
        
        # Buttons frame
        button_frame = tk.Frame(main_frame, bg=self.ui.COLORS['bg'])
        button_frame.pack(fill=tk.BOTH, expand=True)
        
        # Admin buttons
        buttons = [
            ("📊 View Inventory", self.view_inventory),
            ("📦 Restock Product", self.restock_product),
            ("➕ Add New Product", self.add_product),
            ("🗑️ Delete Product", self.delete_product),
            ("📈 View Statistics", self.view_stats),
            ("💾 Backup Data", self.backup_data),
            ("🔄 Refresh Products", self.refresh_products),
            ("🚪 Logout", self.admin_logout)
        ]
        
        # Create buttons in a grid
        for i, (text, cmd) in enumerate(buttons):
            row = i // 2
            col = i % 2
            
            btn = tk.Button(button_frame, text=text, font=('Arial', 11), 
                          bg='white', fg=self.ui.COLORS['dark'],
                          command=cmd, width=20, height=2)
            btn.grid(row=row, column=col, padx=10, pady=10, sticky='nsew')
            btn.config(relief=tk.RAISED, bd=1)
        
        # Configure grid weights
        button_frame.columnconfigure(0, weight=1)
        button_frame.columnconfigure(1, weight=1)
        for i in range((len(buttons) + 1) // 2):
            button_frame.rowconfigure(i, weight=1)

    def admin_logout(self):
        """Logout from admin mode"""
        self.setup_admin_tab()  # Re-add login form
        self.ui.status_var.set("Admin mode deactivated")

    def view_inventory(self):
        """Display inventory report"""
        self.inventory = self.data_manager.load_products()  # Reload from file
        
        if not self.inventory:
            messagebox.showinfo("Inventory", "No products in inventory")
            return
            
        text = "📦 INVENTORY REPORT\n"
        text += "=" * 45 + "\n\n"

        total_value = 0
        total_qty = 0

        for item in self.inventory:
            value = item["Price"] * item["Quantity"]
            total_value += value
            total_qty += item["Quantity"]

            text += (
                f"Code: {item['Code']}\n"
                f"Name: {item['Name']}\n"
                f"Price: Rs: {item['Price']}\n"
                f"Quantity: {item['Quantity']}\n"
                f"Value: Rs: {value}\n"
                + "-" * 40 + "\n"
            )

        text += f"\n💰 TOTAL VALUE: Rs: {total_value}\n"
        text += f"📦 TOTAL ITEMS: {total_qty}"

        self._show_text_dialog("Inventory Report", text)
    
    def restock_product(self):
        """Restock a product"""
        self.inventory = self.data_manager.load_products()  # Reload from file
        
        if not self.inventory:
            messagebox.showinfo("Info", "No products available to restock")
            return
            
        # Ask for product code
        code = simpledialog.askstring("Restock", "Enter product code:")
        if not code:
            return  # User cancelled

        code = str(code).strip().upper()

        # Search for the product
        for item in self.inventory:
            item_code = str(item["Code"]).strip().upper()
            if item_code == code:
                # Ask for quantity to add
                qty = simpledialog.askinteger(
                    "Restock",
                    f"{item['Name']} (Current: {item['Quantity']})\nAdd quantity:",
                    minvalue=1, maxvalue=1000
                )
                if qty is None:
                    return  # User cancelled
                item["Quantity"] += qty
                self.data_manager.update_quantity(item["Code"], item["Quantity"])
                self.refresh_products()
                messagebox.showinfo("Success", f"Added {qty} units!\nNew stock: {item['Quantity']}")
                return

        messagebox.showerror("Error", f"Product code '{code}' not found!")
    
    def delete_product(self):
        """Delete a product from inventory"""
        self.inventory = self.data_manager.load_products()  # Reload from file
        
        if not self.inventory:
            messagebox.showinfo("Info", "No products to delete!")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("🗑️ Delete Product")
        dialog.geometry("400x250")
        dialog.configure(bg="white")
        dialog.grab_set()

        tk.Label(dialog, text="Delete a Product", 
                font=("Arial", 14, "bold"), bg="white").pack(pady=10)

        # Dropdown with all product codes and names
        options = [f"{item['Code']} - {item['Name']}" for item in self.inventory]
        selected_var = tk.StringVar(value=options[0] if options else "")
        tk.Label(dialog, text="Select Product:", 
                font=("Arial", 11), bg="white").pack(pady=5)
        
        dropdown = ttk.Combobox(dialog, textvariable=selected_var, 
                               values=options, state="readonly", 
                               font=("Arial", 11))
        dropdown.pack(pady=5)

        def delete_action():
            selection = selected_var.get()
            if not selection:
                messagebox.showwarning("Warning", "Please select a product!")
                return

            code = selection.split(" - ")[0]  # Extract code from selection

            confirm = messagebox.askyesno(
                "Confirm Delete", 
                f"Are you sure you want to delete product:\n{selection}?"
            )
            
            if confirm:
                success = self.data_manager.delete_product(code)
                if success:
                    # Update in-memory inventory
                    self.inventory = self.data_manager.load_products()
                    self.refresh_products()
                    messagebox.showinfo("Success", 
                                      f"Product {code} deleted successfully!")
                    dialog.destroy()
                else:
                    messagebox.showerror("Error", "Failed to delete product!")

        tk.Button(dialog, text="DELETE", font=("Arial", 11, "bold"),
                bg=self.ui.COLORS["accent"], fg="white",
                command=delete_action).pack(pady=20)
    
    def add_product(self):
        """Add a new product"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Add New Product")
        dialog.geometry("350x350")
        dialog.configure(bg="white")
        dialog.grab_set()

        tk.Label(dialog, text="ADD NEW PRODUCT", 
                font=("Arial", 14, "bold"), 
                bg="white", fg=self.ui.COLORS["primary"]).pack(pady=10)

        fields = {}
        for label in ["Code", "Name", "Price (Rs: )", "Quantity"]:
            frame = tk.Frame(dialog, bg="white")
            frame.pack(pady=5)
            
            tk.Label(frame, text=f"{label}:", width=12, 
                    anchor="w", bg="white").pack(side=tk.LEFT)
            entry = tk.Entry(frame, width=20)
            entry.pack(side=tk.LEFT)
            fields[label] = entry

        def save():
            try:
                product = {
                    "Code": fields["Code"].get().strip(),
                    "Name": fields["Name"].get().strip(),
                    "Price": int(fields["Price (Rs: )"].get()),
                    "Quantity": int(fields["Quantity"].get())
                }

                # Validation
                if not product["Code"] or not product["Name"]:
                    messagebox.showwarning("Warning", "Code and Name are required!")
                    return
                
                if product["Price"] <= 0:
                    messagebox.showwarning("Warning", "Price must be positive!")
                    return
                
                if product["Quantity"] < 0:
                    messagebox.showwarning("Warning", "Quantity cannot be negative!")
                    return

                # Check for duplicate code
                for item in self.inventory:
                    if str(item["Code"]).strip() == product["Code"]:
                        messagebox.showwarning("Warning", 
                                             f"Product code {product['Code']} already exists!")
                        return

                self.inventory.append(product)
                self.data_manager.add_product(product)
                self.refresh_products()
                dialog.destroy()
                messagebox.showinfo("Success", "Product added successfully!")
                
            except ValueError:
                messagebox.showerror("Error", "Invalid input! Price and Quantity must be numbers.")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to add product: {str(e)}")

        btn_frame = tk.Frame(dialog, bg="white")
        btn_frame.pack(pady=20)

        tk.Button(btn_frame, text="SAVE",
                bg=self.ui.COLORS["secondary"],
                fg="white", padx=20,
                command=save).pack(side=tk.LEFT, padx=5)
        
        tk.Button(btn_frame, text="CANCEL",
                bg=self.ui.COLORS["accent"],
                fg="white", padx=20,
                command=dialog.destroy).pack(side=tk.LEFT, padx=5)
    
    def view_stats(self):
        """Display statistics"""
        self.inventory = self.data_manager.load_products()  # Reload from file
        
        if not self.inventory:
            messagebox.showinfo("Statistics", "No products available")
            return
            
        total_items = sum(item["Quantity"] for item in self.inventory)
        total_value = sum(item["Price"] * item["Quantity"] for item in self.inventory)
        low_stock = [i for i in self.inventory if i["Quantity"] < 5]

        stats = "📊 VENDING Brew STATISTICS\n"
        stats += "=" * 45 + "\n\n"
        stats += f"Total Products: {len(self.inventory)}\n"
        stats += f"Total Items in Stock: {total_items}\n"
        stats += f"Total Inventory Value: Rs: {total_value}\n"
        stats += f"Average Price: Rs: {total_value/total_items:.2f}\n\n" if total_items > 0 else "\n"

        if low_stock:
            stats += "⚠️ LOW STOCK ITEMS:\n"
            for item in low_stock:
                stats += f"• {item['Code']} - {item['Name']} ({item['Quantity']} left)\n"

        self._show_text_dialog("Statistics", stats)
    
    def backup_data(self):
        """Create data backup"""
        try:
            path = self.data_manager.create_backup()
            messagebox.showinfo(
                "Backup Created",
                f"✅ Backup saved successfully:\n\n{path}"
            )
        except Exception as e:
            messagebox.showerror("Backup Failed", f"Failed to create backup: {str(e)}")
    
    def _show_text_dialog(self, title: str, text: str):
        """Display text in a dialog window"""
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("500x400")
        dialog.configure(bg='white')
        
        # Make dialog modal
        dialog.transient(self.root)
        dialog.grab_set()
        
        text_widget = tk.Text(dialog, wrap=tk.WORD, font=('Consolas', 10),
                            bg='#f8f9fa', fg='#333', padx=10, pady=10)
        text_widget.insert(tk.END, text)
        text_widget.config(state=tk.DISABLED)
        text_widget.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        tk.Button(dialog, text="CLOSE", font=('Arial', 11, 'bold'),
                 bg=self.ui.COLORS['primary'], fg='white', bd=0,
                 command=dialog.destroy).pack(pady=10)


def main():
    """Main application entry point"""
    root = tk.Tk()
    app = VendingBrew(root)
    
    # Center window on screen
    root.update_idletasks()
    width = root.winfo_width()
    height = root.winfo_height()
    x = (root.winfo_screenwidth() // 2) - (width // 2)
    y = (root.winfo_screenheight() // 2) - (height // 2)
    root.geometry(f'{width}x{height}+{x}+{y}')
    
    root.mainloop()


if __name__ == "__main__":
    main()