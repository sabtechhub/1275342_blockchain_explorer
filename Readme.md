# Bitcoin Network Explorer

## 1.0 Overview of the App
This Bitcoin Network Explorer is a Python desktop application built with Tkinter. It allows users to analyze Bitcoin addresses by fetching their transaction history using the Block Cypher API. The system calculates detailed metrics for both sent and received transactions, displays them in a user-friendly interface, and provides the option to export results into Excel for offline analysis.

---

## 2.0 Key Features
- 🎨 Modern GUI with custom colors, progress bar, and status bar  
- 🔍 **Address Analysis**: fetches and processes transactions for multiple Bitcoin addresses  
- 📊 **Detailed Metrics** for Sent and Received transactions:
  - Number of transactions  
  - Total, unique, average, min, max, and std dev of senders/recipients  
  - BTC amounts (total, average, min, max, std dev)  
- 📑 **Excel Export**: results are saved in two sheets (Sent Transactions, Received Transactions)  
- ⚡ Multithreaded operation to keep the interface responsive  
- 🛡️ Error handling for API and network failures  

---

## 3.0 Technology Stack
- **Python**: 3.13.3  
- **Libraries**: Tkinter, Requests, Pandas, Numpy, OpenPyXL  
- **API**: BlockCypher Bitcoin API  

---

## 4.0 How It Works  

### Initialization  
- The program launches a Tkinter window with input, results, and status sections  
- Default Bitcoin addresses are preloaded  
- Buttons and progress bar are configured  

### Core Functionality  
- **Post Exploration**:  
  - Enter or paste Bitcoin addresses  
  - Click **“Explore Addresses”** to fetch transactions  
  - Data is processed and results displayed in the GUI  
- **Exporting**:  
  - Click **“Export to Excel”** to save the results into `.xlsx`  
  - Results are separated into **Sent Transactions** and **Received Transactions**  
- **Clearing**:  
  - Click **“Clear Results”** to reset the result display  

---

## 5.0 Setup Instructions
1. Clone the project from the GitHub repo:  
   👉 [1275342_blockchain_explorer](https://github.com/sabtechhub/1275342_blockchain_explorer.git)  
2. Install dependencies:  
   ```bash
   pip install requests pandas numpy openpyxl
