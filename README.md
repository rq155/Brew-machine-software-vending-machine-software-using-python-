# Brew-machine-software-vending-machine-software-using-python-
# ☕ Vending Brew

Vending Brew is a desktop-based vending machine simulator developed in **Python** using **Tkinter** for the graphical interface and **OpenPyXL** for data storage. The project was created to simulate the basic operations of a real vending machine while also providing an admin panel for inventory management.

Instead of using a traditional database, all product information is stored in an Excel file, making the project lightweight, easy to understand, and beginner-friendly.

---

## 🚀 Features

### Customer Side

- Browse available products
- Insert virtual money
- Select and purchase products
- Receive change after purchases
- Real-time stock updates
- Clean and responsive graphical interface
- Purchase confirmation dialogs

### Admin Side

- Secure admin login
- Add new products
- Delete products
- Restock inventory
- View complete inventory
- View inventory statistics
- Create Excel backups
- Refresh inventory instantly

---

## 🛠 Technologies Used

- Python 3
- Tkinter
- OpenPyXL
- Object-Oriented Programming (OOP)

---

## 📁 Project Structure

```
Vending Brew
│
├── main.py
├── vending_data.xlsx
├── backup/
└── README.md
```

---

## 💾 Data Storage

All product information is stored inside an Excel spreadsheet (`vending_data.xlsx`).

Each product contains:

- Product Code
- Product Name
- Price
- Available Quantity

This approach removes the need for SQL or other database systems while still allowing data to persist between sessions.

---

## ⚙ Installation

### 1. Clone the repository

```bash
git clone https://github.com/yourusername/Vending-Brew.git
```

### 2. Install the required package

```bash
pip install openpyxl
```

Tkinter is included with most Python installations.

### 3. Configure the data folder

Inside the code, change

```python
DATA_FOLDER = "enter your location"
```

to the folder where you want the Excel file to be stored.

Example:

```python
DATA_FOLDER = "C:/Users/Alian/Documents/VendingBrew"
```

### 4. Run the application

```bash
python main.py
```

---

## 🔐 Admin Login

Default password:

```
admin123
```

You can change it directly in the source code if needed.

---

## 📊 What the Admin Can Do

After logging in, the administrator can:

- View all products
- Add new products
- Restock existing products
- Delete products
- Check inventory statistics
- Backup inventory data
- Refresh product list

---

## 📈 Statistics

The application provides useful inventory information, including:

- Total number of products
- Total stock available
- Total inventory value
- Average product price
- Low-stock alerts

---

## 💡 Project Highlights

This project helped me practice and improve my understanding of:

- Object-Oriented Programming
- GUI development with Tkinter
- Excel file handling using OpenPyXL
- File management
- Data validation
- Error handling
- Responsive layouts
- Python application design

---

## 🔮 Future Improvements

Some features that could be added in the future include:

- SQLite or MySQL database support
- QR code and online payment integration
- Product images
- Sales history
- Customer accounts
- Receipt generation
- Dark mode
- Search and filter products
- Barcode scanner support

---

## 👨‍💻 About This Project

This project was developed as a learning project to strengthen my Python programming skills and gain practical experience in GUI development and inventory management systems.

Feedback and suggestions are always welcome!

---

## ⭐ If you like this project

If you found this project useful or interesting, consider giving it a ⭐ on GitHub. It really helps and motivates me to keep building new projects.

---

## 👤 Author

**Muhammad Alian Javed**

Robotics & Intelligent Systems Student

Passionate about Python, Robotics, Artificial Intelligence, and Software Development.
