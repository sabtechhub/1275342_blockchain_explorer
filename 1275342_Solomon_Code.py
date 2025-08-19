# bitcoin_explorer_gui.py
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
import requests
import time
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import threading

SATOSHI = 100_000_000

# Vibrant color scheme
COLORS = {
    'background': '#1E1E2E', 
    'secondary_bg': '#252536',
    'text': '#E6E6FA', 
    'button': '#6A5ACD',  
    'button_text': '#FFFFFF',  
    'button_hover': '#7B68EE', 
    'button_active': '#9370DB', 
    'entry': '#363646',
    'highlight': '#00BFFF',  
    'success': '#32CD32', 
    'error': '#FF4500',  
    'warning': '#FFD700',  
    'accent1': '#FF6B6B', 
    'accent2': '#4ECDC4', 
    'accent3': '#FFA726',  
    'progress_bg': '#4A4A5A'
}

class BitcoinExplorerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("🚀 Bitcoin Network Explorer")
        self.root.geometry("1000x800")
        self.root.configure(bg=COLORS['background'])
        
        # Make the window resizable
        self.root.minsize(900, 700)
        self.root.grid_rowconfigure(0, weight=1)
        self.root.grid_columnconfigure(0, weight=1)
        
        self.running = False
        
        self.setup_ui()
        
    def setup_ui(self):
        # Create a custom style
        style = ttk.Style()
        style.theme_use('clam')
        
        # Configure styles
        style.configure("TFrame", background=COLORS['background'])
        style.configure("TLabel", background=COLORS['background'], foreground=COLORS['text'])
        style.configure("Custom.TButton", 
                       background=COLORS['button'], 
                       foreground=COLORS['button_text'],
                       borderwidth=1,
                       focusthickness=3,
                       focuscolor=COLORS['button'],
                       font=('Helvetica', 10, 'bold'))
        style.map("Custom.TButton",
                 background=[('active', COLORS['button_hover']), ('pressed', COLORS['button_active'])])
        
        # Configure progress bar style
        style.configure("TProgressbar",
            thickness=20,
            troughcolor=COLORS['progress_bg'],
            background=COLORS['highlight'],
            bordercolor=COLORS['background'],
            lightcolor=COLORS['highlight'],
            darkcolor=COLORS['highlight']
        )
        
        # Main container
        main_frame = tk.Frame(self.root, bg=COLORS['background'])
        main_frame.pack(fill='both', expand=True, padx=15, pady=15)
        
        # Header with decorative elements
        header_frame = tk.Frame(main_frame, bg=COLORS['background'])
        header_frame.pack(fill='x', pady=(0, 15))
        
        # Decorative line
        canvas = tk.Canvas(header_frame, height=2, bg=COLORS['background'], highlightthickness=0)
        canvas.pack(fill='x', pady=(0, 10))
        canvas.create_line(0, 1, 1000, 1, fill=COLORS['highlight'], width=2)
        
        # Title with emoji and styling
        title_frame = tk.Frame(header_frame, bg=COLORS['background'])
        title_frame.pack()
        
        tk.Label(
            title_frame,
            text="🔍 ",
            font=('Helvetica', 24),
            fg=COLORS['accent2'],
            bg=COLORS['background']
        ).pack(side='left')
        
        tk.Label(
            title_frame,
            text="BITCOIN NETWORK EXPLORER",
            font=('Helvetica', 20, 'bold'),
            fg=COLORS['highlight'],
            bg=COLORS['background']
        ).pack(side='left')
        
        tk.Label(
            title_frame,
            text=" 🔗",
            font=('Helvetica', 24),
            fg=COLORS['accent2'],
            bg=COLORS['background']
        ).pack(side='left')
        
        # Subtitle
        tk.Label(
            header_frame,
            text="Comprehensive Bitcoin Address Analysis Tool",
            font=('Helvetica', 10),
            fg=COLORS['text'],
            bg=COLORS['background']
        ).pack()
        
        # Address Input Section with modern card design
        input_frame = tk.Frame(
            main_frame,
            bg=COLORS['secondary_bg'],
            relief=tk.FLAT,
            borderwidth=0
        )
        input_frame.pack(fill='x', pady=10)
        
        # Card header
        card_header = tk.Frame(input_frame, bg=COLORS['accent1'], height=5)
        card_header.pack(fill='x')
        
        tk.Label(
            input_frame,
            text="Addresses to Explore",
            font=('Helvetica', 12, 'bold'),
            fg=COLORS['text'],
            bg=COLORS['secondary_bg'],
            pady=10
        ).pack()
        
        self.addr_text = scrolledtext.ScrolledText(
            input_frame,
            width=80,
            height=8,
            font=('Consolas', 10),
            bg=COLORS['entry'],
            fg=COLORS['text'],
            insertbackground=COLORS['text'],
            relief=tk.FLAT,
            padx=10,
            pady=10,
            selectbackground=COLORS['highlight'],
            selectforeground=COLORS['text']
        )
        self.addr_text.pack(pady=(0, 10), padx=10, fill='x')
        
        # Default addresses
        default_addrs = [
            "3QWru6iBuMUHnooh4LNw5r9DTDhZyCfsKf",
            "33eU1zeB2S4x3p4ccSsnAChXcGJgtMrMtZ",
            "bc1qul68d3qeqhxa2kq8yrs0l85awu8v7hp2l3pdag",
            "31vGTThPybgTLC2k2DLZjBoYYnMNAXYdhx",
            "3QoB69kxfQx2xxCmLmqYLR3G1AvtBJ3H44",
            "1MtUMTqtdrpT6Rar5fgWoyrzAevatssej5",
            "1DP3VYwN6ozHXDDaETbvNFLd86CAXfaewi",
            "1GUfWdZQoo2pQ4BKHsiegxuZPnheY5ueTm",
            "bc1qsmxgprvcj8y4qcs59w48qxqachgakukmwsgk48",
            "3JzJtHrWgKswmsWB4owpvXFw47bU2d1GQc"
        ]
        self.addr_text.insert(tk.END, "\n".join(default_addrs))
        
        # Controls Frame
        controls_frame = tk.Frame(main_frame, bg=COLORS['background'])
        controls_frame.pack(fill='x', pady=10)
        
        # Buttons with modern styling
        button_frame = tk.Frame(controls_frame, bg=COLORS['background'])
        button_frame.pack(fill='x', pady=10)
        
        # Create custom buttons with better icons
        self.explore_btn = ttk.Button(
            button_frame,
            text="🌐 Explore Addresses",
            command=self.start_exploration,
            style="Custom.TButton"
        )
        self.explore_btn.pack(side='left', padx=5, ipadx=10, ipady=5)
        
        self.export_btn = ttk.Button(
            button_frame,
            text="💾 Export to Excel",
            command=self.export_results,
            style="Custom.TButton"
        )
        self.export_btn.pack(side='left', padx=5, ipadx=10, ipady=5)
        self.export_btn.config(state=tk.DISABLED)
        
        # Clear button
        clear_btn = ttk.Button(
            button_frame,
            text="🗑️ Clear Results",
            command=self.clear_results,
            style="Custom.TButton"
        )
        clear_btn.pack(side='left', padx=5, ipadx=10, ipady=5)
        
        # Progress Bar with label
        progress_frame = tk.Frame(main_frame, bg=COLORS['background'])
        progress_frame.pack(fill='x', pady=10)
        
        self.progress_label = tk.Label(
            progress_frame,
            text="Ready",
            font=('Helvetica', 9),
            fg=COLORS['text'],
            bg=COLORS['background']
        )
        self.progress_label.pack()
        
        self.progress = ttk.Progressbar(
            progress_frame,
            orient=tk.HORIZONTAL,
            length=600,
            mode='determinate',
            style="TProgressbar"
        )
        self.progress.pack(fill='x', pady=(5, 0))
        
        # Results Display with card design
        results_frame = tk.Frame(
            main_frame,
            bg=COLORS['secondary_bg'],
            relief=tk.FLAT,
            borderwidth=0
        )
        results_frame.pack(fill='both', expand=True, pady=10)
        
        # Card header
        card_header2 = tk.Frame(results_frame, bg=COLORS['accent2'], height=5)
        card_header2.pack(fill='x')
        
        tk.Label(
            results_frame,
            text="Exploration Results",
            font=('Helvetica', 12, 'bold'),
            fg=COLORS['text'],
            bg=COLORS['secondary_bg'],
            pady=10
        ).pack()
        
        self.results_text = scrolledtext.ScrolledText(
            results_frame,
            width=100,
            height=20,
            font=('Consolas', 9),  # Smaller font to fit more content
            bg=COLORS['entry'],
            fg=COLORS['text'],
            insertbackground=COLORS['text'],
            relief=tk.FLAT,
            padx=10,
            pady=10,
            wrap=tk.WORD,
            selectbackground=COLORS['highlight'],
            selectforeground=COLORS['text']
        )
        self.results_text.pack(fill='both', expand=True, padx=10, pady=(0, 10))
        
        # Status Bar with color coding
        self.status_var = tk.StringVar()
        self.status_var.set("Ready")
        self.status_bar = tk.Label(
            main_frame,
            textvariable=self.status_var,
            bd=1,
            relief=tk.SUNKEN,
            anchor=tk.W,
            font=('Helvetica', 9),
            fg=COLORS['text'],
            bg=COLORS['secondary_bg'],
            padx=5
        )
        self.status_bar.pack(side=tk.BOTTOM, fill='x', pady=(10, 0))
        
        # Configure text tags for colored output
        self.results_text.tag_config("highlight", foreground=COLORS['highlight'], font=('Consolas', 9, 'bold'))
        self.results_text.tag_config("success", foreground=COLORS['success'], font=('Consolas', 9, 'bold'))
        self.results_text.tag_config("error", foreground=COLORS['error'], font=('Consolas', 9, 'bold'))
        self.results_text.tag_config("warning", foreground=COLORS['warning'], font=('Consolas', 9, 'bold'))
        self.results_text.tag_config("accent1", foreground=COLORS['accent1'])
        self.results_text.tag_config("accent2", foreground=COLORS['accent2'])
        self.results_text.tag_config("accent3", foreground=COLORS['accent3'])
        
    def start_exploration(self):
        if self.running:
            return
            
        addresses = self.addr_text.get("1.0", tk.END).strip().split("\n")
        addresses = [addr.strip() for addr in addresses if addr.strip()]
        
        if not addresses:
            self.show_message("Warning", "Please enter at least one Bitcoin address", "warning")
            return
            
        self.results_text.config(state=tk.NORMAL)
        self.results_text.delete(1.0, tk.END)
        self.results_text.config(state=tk.DISABLED)
        self.export_btn.config(state=tk.DISABLED)
        self.running = True
        self.progress["maximum"] = len(addresses)
        self.progress["value"] = 0
        
        # Disable explore button during operation
        self.explore_btn.config(state=tk.DISABLED)
        
        # Run exploration in a separate thread
        threading.Thread(
            target=self.run_exploration,
            args=(addresses,),
            daemon=True
        ).start()
        
    def run_exploration(self, addresses):
        self.results = []
        
        for i, addr in enumerate(addresses, 1):
            if not self.running:
                break
                
            self.update_status(f"Exploring {addr[:6]}...{addr[-4:]}")
            self.append_result(f"\n🔍 Exploring address: {addr}", "highlight")
            
            try:
                start_time = time.time()
                txs = self.get_all_transactions(addr)
                elapsed = time.time() - start_time
                
                if not txs:
                    self.append_result("No transactions found", "warning")
                    continue
                    
                input_metrics, output_metrics = self.calculate_address_metrics(addr, txs)
                
                # Display all input metrics
                self.append_result("\n📤 SENT TRANSACTIONS:", "accent1")
                self.append_result(f" 1. No. of in. transactions: {input_metrics['count']}")
                self.append_result(f" 2. Total recipient addresses: {input_metrics['total_recipients']}")
                self.append_result(f" 3. Unique recipient addresses: {input_metrics['unique_recipients']}")
                self.append_result(f" 4. Avg recipients per transaction: {input_metrics['avg_recipients']:.2f}")
                self.append_result(f" 5. Max recipients in a transaction: {input_metrics['max_recipients']}")
                self.append_result(f" 6. Min recipients in a transaction: {input_metrics['min_recipients']}")
                self.append_result(f" 7. Std dev of recipients: {input_metrics['std_recipients']:.2f}")
                self.append_result(f" 8. Total sender addresses: {input_metrics['total_senders']}")
                self.append_result(f" 9. Unique sender addresses: {input_metrics['unique_senders']}")
                self.append_result(f"10. Avg senders per transaction: {input_metrics['avg_senders']:.2f}")
                self.append_result(f"11. Max senders in a transaction: {input_metrics['max_senders']}")
                self.append_result(f"12. Min senders in a transaction: {input_metrics['min_senders']}")
                self.append_result(f"13. Std dev of senders: {input_metrics['std_senders']:.2f}")
                self.append_result(f"14. Total coins transferred: {input_metrics['btc_total']:.8f} BTC")
                self.append_result(f"15. Avg coins per transaction: {input_metrics['btc_avg']:.8f} BTC")
                self.append_result(f"16. Min coins in a transaction: {input_metrics['btc_min']:.8f} BTC")
                self.append_result(f"17. Max coins in a transaction: {input_metrics['btc_max']:.8f} BTC")
                self.append_result(f"18. Std dev of coins: {input_metrics['btc_std']:.8f} BTC")
                self.append_result(f"19. Avg coins per receiver: {input_metrics['btc_per_recipient']:.8f} BTC")
                self.append_result(f"20. Avg coins per unique receiver: {input_metrics['btc_per_unique_recipient']:.8f} BTC")
                
                # Display all output metrics
                self.append_result("\n📥 RECEIVED TRANSACTIONS:", "accent2")
                self.append_result(f" 1. No. of out. transactions: {output_metrics['count']}")
                self.append_result(f" 2. Total sender addresses: {output_metrics['total_senders']}")
                self.append_result(f" 3. Unique sender addresses: {output_metrics['unique_senders']}")
                self.append_result(f" 4. Avg senders per transaction: {output_metrics['avg_senders']:.2f}")
                self.append_result(f" 5. Max senders in a transaction: {output_metrics['max_senders']}")
                self.append_result(f" 6. Min senders in a transaction: {output_metrics['min_senders']}")
                self.append_result(f" 7. Std dev of senders: {output_metrics['std_senders']:.2f}")
                self.append_result(f" 8. Total recipient addresses: {output_metrics['total_recipients']}")
                self.append_result(f" 9. Unique recipient addresses: {output_metrics['unique_recipients']}")
                self.append_result(f"10. Avg recipients per transaction: {output_metrics['avg_recipients']:.2f}")
                self.append_result(f"11. Max recipients in a transaction: {output_metrics['max_recipients']}")
                self.append_result(f"12. Min recipients in a transaction: {output_metrics['min_recipients']}")
                self.append_result(f"13. Std dev of recipients: {output_metrics['std_recipients']:.2f}")
                self.append_result(f"14. Total coins received: {output_metrics['btc_total']:.8f} BTC")
                self.append_result(f"15. Avg coins per transaction: {output_metrics['btc_avg']:.8f} BTC")
                self.append_result(f"16. Min coins in a transaction: {output_metrics['btc_min']:.8f} BTC")
                self.append_result(f"17. Max coins in a transaction: {output_metrics['btc_max']:.8f} BTC")
                self.append_result(f"18. Std dev of coins: {output_metrics['btc_std']:.8f} BTC")
                self.append_result(f"19. Avg coins per sender: {output_metrics['btc_per_sender']:.8f} BTC")
                
                self.append_result(f"\n⏱️ Processed {len(txs)} transactions in {elapsed:.2f}s")
                
                self.results.append((addr, input_metrics, output_metrics))
                self.append_result("\n✅ Exploration complete", "success")
                
            except requests.exceptions.RequestException as e:
                self.append_result(f"\n❌ Network error: {str(e)}", "error")
            except Exception as e:
                self.append_result(f"\n❌ Error: {str(e)}", "error")
                
            self.progress["value"] = i
            self.update_ui()
            
        self.running = False
        self.update_status("Exploration complete")
        self.explore_btn.config(state=tk.NORMAL)
        self.export_btn.config(state=tk.NORMAL if self.results else tk.DISABLED)
        
    def get_all_transactions(self, addr, delay=0.3):
        base_url = "https://api.blockcypher.com/v1/btc/main"
        params = {"limit": 3000}

        transactions, last_block = [], None

        while self.running:
            try:
                if last_block is not None:
                    params["before"] = last_block
                url = f"{base_url}/addrs/{addr}/full"
                response = requests.get(url, params=params, timeout=30)
                response.raise_for_status()

                data = response.json()
                tx_list = data.get("txs", [])
                transactions.extend(tx_list)

                if not data.get("hasMore"):
                    break

                heights = [tx.get("block_height") for tx in tx_list if tx.get("block_height")]
                if not heights:
                    break
                last_block = min(heights)
                time.sleep(delay)
            except requests.exceptions.RequestException as e:
                raise Exception(f"API request failed: {str(e)}")

        return transactions
        
    def calculate_address_metrics(self, address, transactions):
        sent_txs, received_txs = [], []

        for tx in transactions:
            input_addrs = set(self.extract_input_addresses(tx))
            output_addrs = {a for outs, _ in self.extract_outputs_and_values(tx) for a in outs}

            if address in input_addrs:
                sent_txs.append(tx)
            if address in output_addrs:
                received_txs.append(tx)

        def summarize_input_side(tx_group, address):
            if not tx_group:
                return {
                    "count": 0,
                    "total_recipients": 0,
                    "unique_recipients": 0,
                    "avg_recipients": 0,
                    "max_recipients": 0,
                    "min_recipients": 0,
                    "std_recipients": 0,
                    "total_senders": 0,
                    "unique_senders": 0,
                    "avg_senders": 0,
                    "max_senders": 0,
                    "min_senders": 0,
                    "std_senders": 0,
                    "btc_total": 0.0,
                    "btc_avg": 0.0,
                    "btc_min": 0.0,
                    "btc_max": 0.0,
                    "btc_std": 0.0,
                    "btc_per_recipient": 0.0,
                    "btc_per_unique_recipient": 0.0
                }

            recipient_counts, sender_counts, btc_amounts = [], [], []
            all_recipients, all_senders = [], []

            for tx in tx_group:
                # Inputs (senders)
                inputs = list(set(self.extract_input_addresses(tx)))
                sender_counts.append(len(inputs))
                all_senders.extend(inputs)

                # Outputs (recipients) - exclude change address (if it's the same as our address)
                outputs = self.extract_outputs_and_values(tx)
                tx_total_btc = 0
                tx_recipients = []
                for outs, value in outputs:
                    if address in outs:  # skip change addresses
                        continue
                    tx_total_btc += value
                    tx_recipients.extend(outs)

                recipient_counts.append(len(tx_recipients))
                all_recipients.extend(tx_recipients)
                btc_amounts.append(tx_total_btc / SATOSHI)

            # Basic stats function
            def stats(arr):
                if not arr:
                    return {"mean": 0, "std": 0, "min": 0, "max": 0}
                return {
                    "mean": float(np.mean(arr)),
                    "std": float(np.std(arr, ddof=0)),
                    "min": float(min(arr)),
                    "max": float(max(arr))
                }

            # Calculate metrics
            total_btc = sum(btc_amounts)
            total_recipients = sum(recipient_counts)
            unique_recipients = len(set(all_recipients))
            total_senders = sum(sender_counts)
            unique_senders = len(set(all_senders))

            recipient_stats = stats(recipient_counts)
            sender_stats = stats(sender_counts)
            btc_stats = stats(btc_amounts)

            return {
                "count": len(tx_group),
                "total_recipients": total_recipients,
                "unique_recipients": unique_recipients,
                "avg_recipients": recipient_stats["mean"],
                "max_recipients": recipient_stats["max"],
                "min_recipients": recipient_stats["min"],
                "std_recipients": recipient_stats["std"],
                "total_senders": total_senders,
                "unique_senders": unique_senders,
                "avg_senders": sender_stats["mean"],
                "max_senders": sender_stats["max"],
                "min_senders": sender_stats["min"],
                "std_senders": sender_stats["std"],
                "btc_total": total_btc,
                "btc_avg": btc_stats["mean"],
                "btc_min": btc_stats["min"],
                "btc_max": btc_stats["max"],
                "btc_std": btc_stats["std"],
                "btc_per_recipient": total_btc / total_recipients if total_recipients else 0,
                "btc_per_unique_recipient": total_btc / unique_recipients if unique_recipients else 0
            }

        def summarize_output_side(tx_group, address):
            if not tx_group:
                return {
                    "count": 0,
                    "total_senders": 0,
                    "unique_senders": 0,
                    "avg_senders": 0,
                    "max_senders": 0,
                    "min_senders": 0,
                    "std_senders": 0,
                    "total_recipients": 0,
                    "unique_recipients": 0,
                    "avg_recipients": 0,
                    "max_recipients": 0,
                    "min_recipients": 0,
                    "std_recipients": 0,
                    "btc_total": 0.0,
                    "btc_avg": 0.0,
                    "btc_min": 0.0,
                    "btc_max": 0.0,
                    "btc_std": 0.0,
                    "btc_per_sender": 0.0
                }

            sender_counts, recipient_counts, btc_amounts = [], [], []
            all_senders, all_recipients = [], []

            for tx in tx_group:
                # Inputs (senders) - exclude change address (if it's the same as our address)
                inputs = self.extract_input_addresses(tx)
                tx_senders = [addr for addr in inputs if addr != address]
                sender_counts.append(len(tx_senders))
                all_senders.extend(tx_senders)

                # Outputs (recipients)
                outputs = self.extract_outputs_and_values(tx)
                tx_total_btc = 0
                tx_recipients = []
                for outs, value in outputs:
                    if address in outs:
                        tx_total_btc += value
                    tx_recipients.extend(outs)

                recipient_counts.append(len(tx_recipients))
                all_recipients.extend(tx_recipients)
                btc_amounts.append(tx_total_btc / SATOSHI)

            # Basic stats function
            def stats(arr):
                if not arr:
                    return {"mean": 0, "std": 0, "min": 0, "max": 0}
                return {
                    "mean": float(np.mean(arr)),
                    "std": float(np.std(arr, ddof=0)),
                    "min": float(min(arr)),
                    "max": float(max(arr))
                }

            # Calculate metrics
            total_btc = sum(btc_amounts)
            total_senders = sum(sender_counts)
            unique_senders = len(set(all_senders))
            total_recipients = sum(recipient_counts)
            unique_recipients = len(set(all_recipients))

            sender_stats = stats(sender_counts)
            recipient_stats = stats(recipient_counts)
            btc_stats = stats(btc_amounts)

            return {
                "count": len(tx_group),
                "total_senders": total_senders,
                "unique_senders": unique_senders,
                "avg_senders": sender_stats["mean"],
                "max_senders": sender_stats["max"],
                "min_senders": sender_stats["min"],
                "std_senders": sender_stats["std"],
                "total_recipients": total_recipients,
                "unique_recipients": unique_recipients,
                "avg_recipients": recipient_stats["mean"],
                "max_recipients": recipient_stats["max"],
                "min_recipients": recipient_stats["min"],
                "std_recipients": recipient_stats["std"],
                "btc_total": total_btc,
                "btc_avg": btc_stats["mean"],
                "btc_min": btc_stats["min"],
                "btc_max": btc_stats["max"],
                "btc_std": btc_stats["std"],
                "btc_per_sender": total_btc / total_senders if total_senders else 0
            }

        input_metrics = summarize_input_side(sent_txs, address)
        output_metrics = summarize_output_side(received_txs, address)

        return input_metrics, output_metrics
        
    def extract_input_addresses(self, tx):
        return [addr for vin in tx.get("inputs", []) for addr in vin.get("addresses", []) or []]

    def extract_outputs_and_values(self, tx):
        return [
            (out.get("addresses", []) or [], int(out.get("value", 0)))
            for out in tx.get("outputs", [])
        ]
        
    def export_results(self):
        if not hasattr(self, 'results') or not self.results:
            self.show_message("Warning", "No results to export", "warning")
            return
            
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            title="Save Exploration Results"
        )
        
        if not file_path:
            return
            
        try:
            wb = Workbook()
            wb.remove(wb.active)
            
            # Input sheet
            ws_input = wb.create_sheet("Sent Transactions")
            input_data = []
            for addr, inp, out in self.results:
                input_data.append({
                    "Address": addr,
                    "No. of in. transactions": inp["count"],
                    "Total recipient addresses": inp["total_recipients"],
                    "Unique recipient addresses": inp["unique_recipients"],
                    "Avg recipients per transaction": inp["avg_recipients"],
                    "Max recipients in a transaction": inp["max_recipients"],
                    "Min recipients in a transaction": inp["min_recipients"],
                    "Std dev of recipients": inp["std_recipients"],
                    "Total sender addresses": inp["total_senders"],
                    "Unique sender addresses": inp["unique_senders"],
                    "Avg senders per transaction": inp["avg_senders"],
                    "Max senders in a transaction": inp["max_senders"],
                    "Min senders in a transaction": inp["min_senders"],
                    "Std dev of senders": inp["std_senders"],
                    "Total coins transferred": inp["btc_total"],
                    "Avg coins per transaction": inp["btc_avg"],
                    "Min coins in a transaction": inp["btc_min"],
                    "Max coins in a transaction": inp["btc_max"],
                    "Std dev of coins": inp["btc_std"],
                    "Avg coins per receiver": inp["btc_per_recipient"],
                    "Avg coins per unique receiver": inp["btc_per_unique_recipient"]
                })
            df_input = pd.DataFrame(input_data)
            for r in dataframe_to_rows(df_input, index=False, header=True):
                ws_input.append(r)
            
            # Output sheet
            ws_output = wb.create_sheet("Received Transactions")
            output_data = []
            for addr, inp, out in self.results:
                output_data.append({
                    "Address": addr,
                    "No. of out. transactions": out["count"],
                    "Total sender addresses": out["total_senders"],
                    "Unique sender addresses": out["unique_senders"],
                    "Avg senders per transaction": out["avg_senders"],
                    "Max senders in a transaction": out["max_senders"],
                    "Min senders in a transaction": out["min_senders"],
                    "Std dev of senders": out["std_senders"],
                    "Total recipient addresses": out["total_recipients"],
                    "Unique recipient addresses": out["unique_recipients"],
                    "Avg recipients per transaction": out["avg_recipients"],
                    "Max recipients in a transaction": out["max_recipients"],
                    "Min recipients in a transaction": out["min_recipients"],
                    "Std dev of recipients": out["std_recipients"],
                    "Total coins received": out["btc_total"],
                    "Avg coins per transaction": out["btc_avg"],
                    "Min coins in a transaction": out["btc_min"],
                    "Max coins in a transaction": out["btc_max"],
                    "Std dev of coins": out["btc_std"],
                    "Avg coins per sender": out["btc_per_sender"]
                })
            df_output = pd.DataFrame(output_data)
            for r in dataframe_to_rows(df_output, index=False, header=True):
                ws_output.append(r)
            
            wb.save(file_path)
            self.show_message("Success", f"Results exported to:\n{file_path}", "success")
            
        except Exception as e:
            self.show_message("Error", f"Export failed:\n{str(e)}", "error")
    
    def clear_results(self):
        self.results_text.config(state=tk.NORMAL)
        self.results_text.delete(1.0, tk.END)
        self.results_text.config(state=tk.DISABLED)
        self.export_btn.config(state=tk.DISABLED)
        if hasattr(self, 'results'):
            del self.results
        
    def append_result(self, text, tag=None):
        self.results_text.config(state=tk.NORMAL)
        
        if tag:
            self.results_text.insert(tk.END, text + "\n", tag)
        else:
            self.results_text.insert(tk.END, text + "\n")
            
        self.results_text.config(state=tk.DISABLED)
        self.results_text.see(tk.END)
        
    def show_message(self, title, message, msg_type="info"):
        """Show a styled message box"""
        if msg_type == "error":
            messagebox.showerror(title, message)
        elif msg_type == "warning":
            messagebox.showwarning(title, message)
        elif msg_type == "success":
            messagebox.showinfo(title, message)
        else:
            messagebox.showinfo(title, message)
        
    def update_status(self, message):
        self.status_var.set(message)
        self.progress_label.config(text=message)
        self.update_ui()
        
    def update_ui(self):
        """Force UI update from any thread"""
        try:
            self.root.update()
        except:
            pass
        
    def on_closing(self):
        if self.running:
            if messagebox.askokcancel("Quit", "Exploration in progress. Are you sure you want to quit?"):
                self.running = False
                self.root.destroy()
        else:
            self.root.destroy()

if __name__ == "__main__":
    root = tk.Tk()
    app = BitcoinExplorerGUI(root)
    root.protocol("WM_DELETE_WINDOW", app.on_closing)
    root.mainloop()