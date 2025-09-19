import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import threading
import time
import os
import webbrowser
from datetime import datetime
import jdatetime
import subprocess
import sys

class PriceComparisonDashboard:
    def __init__(self, root):
        self.root = root
        self.root.title("Price Comparison Dashboard - Softmenu vs Rinokala")
        self.root.geometry("1400x900")
        self.root.configure(bg='#f0f0f0')
        
        # Variables
        self.is_running = False
        self.current_data = pd.DataFrame()
        self.progress_var = tk.StringVar()
        self.status_var = tk.StringVar()
        self.status_var.set("Ready to start")
        
        # Create GUI
        self.create_widgets()
        
    def create_widgets(self):
        # Main title
        title_frame = tk.Frame(self.root, bg='#2c3e50', height=80)
        title_frame.pack(fill='x', padx=10, pady=10)
        title_frame.pack_propagate(False)
        
        title_label = tk.Label(title_frame, text="🛒 Price Comparison Dashboard", 
                              font=('Arial', 24, 'bold'), fg='white', bg='#2c3e50')
        title_label.pack(expand=True)
        
        subtitle_label = tk.Label(title_frame, text="Softmenu vs Rinokala - Real-time Price Monitoring", 
                                 font=('Arial', 12), fg='#ecf0f1', bg='#2c3e50')
        subtitle_label.pack()
        
        # Control panel
        control_frame = tk.Frame(self.root, bg='#ecf0f1', relief='raised', bd=2)
        control_frame.pack(fill='x', padx=10, pady=5)
        
        # Buttons
        button_frame = tk.Frame(control_frame, bg='#ecf0f1')
        button_frame.pack(pady=10)
        
        self.start_btn = tk.Button(button_frame, text="🚀 Start Full Process", 
                                  command=self.start_full_process, bg='#27ae60', fg='white',
                                  font=('Arial', 12, 'bold'), padx=20, pady=10)
        self.start_btn.pack(side='left', padx=5)
        
        self.stop_btn = tk.Button(button_frame, text="⏹️ Stop", 
                                 command=self.stop_process, bg='#e74c3c', fg='white',
                                 font=('Arial', 12, 'bold'), padx=20, pady=10, state='disabled')
        self.stop_btn.pack(side='left', padx=5)
        
        self.refresh_btn = tk.Button(button_frame, text="🔄 Refresh Data", 
                                    command=self.refresh_data, bg='#3498db', fg='white',
                                    font=('Arial', 12, 'bold'), padx=20, pady=10)
        self.refresh_btn.pack(side='left', padx=5)
        
        self.export_btn = tk.Button(button_frame, text="📊 Export Excel", 
                                   command=self.export_excel, bg='#9b59b6', fg='white',
                                   font=('Arial', 12, 'bold'), padx=20, pady=10)
        self.export_btn.pack(side='left', padx=5)
        
        # Status and progress
        status_frame = tk.Frame(control_frame, bg='#ecf0f1')
        status_frame.pack(fill='x', padx=10, pady=5)
        
        tk.Label(status_frame, text="Status:", font=('Arial', 10, 'bold'), bg='#ecf0f1').pack(side='left')
        self.status_label = tk.Label(status_frame, textvariable=self.status_var, 
                                    font=('Arial', 10), bg='#ecf0f1', fg='#2c3e50')
        self.status_label.pack(side='left', padx=10)
        
        tk.Label(status_frame, text="Progress:", font=('Arial', 10, 'bold'), bg='#ecf0f1').pack(side='right')
        self.progress_label = tk.Label(status_frame, textvariable=self.progress_var, 
                                      font=('Arial', 10), bg='#ecf0f1', fg='#2c3e50')
        self.progress_label.pack(side='right', padx=10)
        
        # Progress bar
        self.progress_bar = ttk.Progressbar(control_frame, mode='indeterminate')
        self.progress_bar.pack(fill='x', padx=10, pady=5)
        
        # Data table
        table_frame = tk.Frame(self.root, bg='#ecf0f1', relief='raised', bd=2)
        table_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        tk.Label(table_frame, text="📋 Price Comparison Results", 
                font=('Arial', 16, 'bold'), bg='#ecf0f1', fg='#2c3e50').pack(pady=10)
        
        # Create treeview for data display
        columns = ('Product ID', 'Product Name', 'Softmenu Price', 'Rinokala Price', 
                  'Price Difference', 'Difference %', 'Status', 'Last Check')
        
        self.tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=15)
        
        # Configure columns
        self.tree.heading('Product ID', text='Product ID')
        self.tree.heading('Product Name', text='Product Name')
        self.tree.heading('Softmenu Price', text='Softmenu Price (Toman)')
        self.tree.heading('Rinokala Price', text='Rinokala Price (Toman)')
        self.tree.heading('Price Difference', text='Price Difference (Toman)')
        self.tree.heading('Difference %', text='Difference (%)')
        self.tree.heading('Status', text='Status')
        self.tree.heading('Last Check', text='Last Check')
        
        # Set column widths
        self.tree.column('Product ID', width=80)
        self.tree.column('Product Name', width=200)
        self.tree.column('Softmenu Price', width=120)
        self.tree.column('Rinokala Price', width=120)
        self.tree.column('Price Difference', width=120)
        self.tree.column('Difference %', width=100)
        self.tree.column('Status', width=100)
        self.tree.column('Last Check', width=120)
        
        # Add scrollbar
        scrollbar = ttk.Scrollbar(table_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side='left', fill='both', expand=True, padx=10, pady=10)
        scrollbar.pack(side='right', fill='y', pady=10)
        
        # Statistics panel
        stats_frame = tk.Frame(self.root, bg='#34495e', relief='raised', bd=2)
        stats_frame.pack(fill='x', padx=10, pady=5)
        
        tk.Label(stats_frame, text="📊 Statistics", font=('Arial', 14, 'bold'), 
                fg='white', bg='#34495e').pack(pady=5)
        
        stats_inner = tk.Frame(stats_frame, bg='#34495e')
        stats_inner.pack(pady=5)
        
        self.total_products_var = tk.StringVar(value="Total Products: 0")
        self.found_products_var = tk.StringVar(value="Found on Rinokala: 0")
        self.avg_difference_var = tk.StringVar(value="Average Difference: 0%")
        self.last_update_var = tk.StringVar(value="Last Update: Never")
        
        tk.Label(stats_inner, textvariable=self.total_products_var, 
                font=('Arial', 10, 'bold'), fg='white', bg='#34495e').pack(side='left', padx=20)
        tk.Label(stats_inner, textvariable=self.found_products_var, 
                font=('Arial', 10, 'bold'), fg='white', bg='#34495e').pack(side='left', padx=20)
        tk.Label(stats_inner, textvariable=self.avg_difference_var, 
                font=('Arial', 10, 'bold'), fg='white', bg='#34495e').pack(side='left', padx=20)
        tk.Label(stats_inner, textvariable=self.last_update_var, 
                font=('Arial', 10, 'bold'), fg='white', bg='#34495e').pack(side='left', padx=20)
        
    def start_full_process(self):
        """Start the full price comparison process"""
        if self.is_running:
            return
            
        self.is_running = True
        self.start_btn.config(state='disabled')
        self.stop_btn.config(state='normal')
        self.progress_bar.start()
        
        # Start process in separate thread
        thread = threading.Thread(target=self.run_full_process)
        thread.daemon = True
        thread.start()
        
    def run_full_process(self):
        """Run the full process: Softmenu scraping + Rinokala comparison"""
        try:
            # Step 1: Run Softmenu scraper
            self.update_status("Step 1: Running Softmenu scraper...")
            self.update_progress("Starting Softmenu scraper...")
            
            if not self.run_softmenu_scraper():
                self.update_status("Error: Softmenu scraper failed")
                return
            
            # Step 2: Run Rinokala comparison
            self.update_status("Step 2: Running Rinokala price comparison...")
            self.update_progress("Starting Rinokala comparison...")
            
            if not self.run_rinokala_comparison():
                self.update_status("Error: Rinokala comparison failed")
                return
            
            # Step 3: Load and display results
            self.update_status("Step 3: Loading results...")
            self.update_progress("Loading comparison results...")
            
            self.load_comparison_results()
            
            self.update_status("✅ Process completed successfully!")
            self.update_progress("All done!")
            
        except Exception as e:
            self.update_status(f"❌ Error: {str(e)}")
            messagebox.showerror("Error", f"Process failed: {str(e)}")
        finally:
            self.is_running = False
            self.start_btn.config(state='normal')
            self.stop_btn.config(state='disabled')
            self.progress_bar.stop()
            
    def run_softmenu_scraper(self):
        """Run the Softmenu scraper"""
        try:
            # Check if Softmenu.py exists
            if not os.path.exists('Softmenu.py'):
                self.update_status("Error: Softmenu.py not found")
                return False
            
            # Run Softmenu scraper
            result = subprocess.run([sys.executable, 'Softmenu.py'], 
                                  capture_output=True, text=True, timeout=300)
            
            if result.returncode == 0:
                self.update_status("✅ Softmenu scraper completed")
                return True
            else:
                self.update_status(f"❌ Softmenu scraper failed: {result.stderr}")
                return False
                
        except subprocess.TimeoutExpired:
            self.update_status("❌ Softmenu scraper timed out")
            return False
        except Exception as e:
            self.update_status(f"❌ Error running Softmenu scraper: {str(e)}")
            return False
            
    def run_rinokala_comparison(self):
        """Run the Rinokala price comparison"""
        try:
            # Check if Rinokala_Price_Comparator.py exists
            if not os.path.exists('Rinokala_Price_Comparator.py'):
                self.update_status("Error: Rinokala_Price_Comparator.py not found")
                return False
            
            # Run Rinokala comparison
            result = subprocess.run([sys.executable, 'Rinokala_Price_Comparator.py'], 
                                  capture_output=True, text=True, timeout=600)
            
            if result.returncode == 0:
                self.update_status("✅ Rinokala comparison completed")
                return True
            else:
                self.update_status(f"❌ Rinokala comparison failed: {result.stderr}")
                return False
                
        except subprocess.TimeoutExpired:
            self.update_status("❌ Rinokala comparison timed out")
            return False
        except Exception as e:
            self.update_status(f"❌ Error running Rinokala comparison: {str(e)}")
            return False
            
    def load_comparison_results(self):
        """Load and display comparison results"""
        try:
            # Find the latest comparison file
            comparison_files = [f for f in os.listdir('.') if f.startswith('Rinokala_Price_Comparison_') and f.endswith('.xlsx')]
            
            if not comparison_files:
                self.update_status("No comparison results found")
                return
            
            # Load the most recent file
            latest_file = max(comparison_files, key=os.path.getctime)
            df = pd.read_excel(latest_file)
            
            # Update the treeview
            self.update_treeview(df)
            
            # Update statistics
            self.update_statistics(df)
            
            self.update_status(f"✅ Results loaded from {latest_file}")
            
        except Exception as e:
            self.update_status(f"❌ Error loading results: {str(e)}")
            
    def update_treeview(self, df):
        """Update the treeview with new data"""
        # Clear existing items
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Add new items
        for index, row in df.iterrows():
            # Format price difference
            price_diff = row.get('Price Difference (Toman)', 'N/A')
            if price_diff != 'N/A' and price_diff != '':
                try:
                    price_diff = f"{int(float(str(price_diff).replace(',', ''))):,}"
                except:
                    pass
            
            # Format percentage
            percentage = row.get('Price Difference (%)', 'N/A')
            if percentage != 'N/A' and percentage != '':
                try:
                    percentage = f"{float(percentage):.2f}%"
                except:
                    pass
            
            # Determine status color
            status = "Found" if row.get('Rinokala URL', '') != 'Not Found' else "Not Found"
            
            # Insert row
            item = self.tree.insert('', 'end', values=(
                row.get('Product ID', ''),
                row.get('Product Name', '')[:50] + '...' if len(str(row.get('Product Name', ''))) > 50 else row.get('Product Name', ''),
                row.get('Softmenu Price (Toman)', ''),
                row.get('Rinokala Price (Toman)', ''),
                price_diff,
                percentage,
                status,
                row.get('Last Check Date', '')
            ))
            
            # Color code based on status
            if status == "Found":
                self.tree.set(item, 'Status', '✅ Found')
            else:
                self.tree.set(item, 'Status', '❌ Not Found')
                
    def update_statistics(self, df):
        """Update statistics display"""
        total_products = len(df)
        found_products = len(df[df['Rinokala URL'] != 'Not Found'])
        
        # Calculate average difference
        differences = []
        for diff in df['Price Difference (%)']:
            if diff != 'N/A' and diff != '':
                try:
                    differences.append(float(str(diff).replace('%', '')))
                except:
                    pass
        
        avg_difference = sum(differences) / len(differences) if differences else 0
        
        # Update variables
        self.total_products_var.set(f"Total Products: {total_products}")
        self.found_products_var.set(f"Found on Rinokala: {found_products}")
        self.avg_difference_var.set(f"Average Difference: {avg_difference:.2f}%")
        self.last_update_var.set(f"Last Update: {datetime.now().strftime('%H:%M:%S')}")
        
    def update_status(self, message):
        """Update status message"""
        self.status_var.set(message)
        self.root.update_idletasks()
        
    def update_progress(self, message):
        """Update progress message"""
        self.progress_var.set(message)
        self.root.update_idletasks()
        
    def stop_process(self):
        """Stop the running process"""
        self.is_running = False
        self.update_status("⏹️ Process stopped by user")
        
    def refresh_data(self):
        """Refresh the data display"""
        self.load_comparison_results()
        
    def export_excel(self):
        """Export current data to Excel"""
        try:
            if self.current_data.empty:
                messagebox.showwarning("Warning", "No data to export")
                return
                
            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                title="Save Excel File"
            )
            
            if filename:
                self.current_data.to_excel(filename, index=False)
                messagebox.showinfo("Success", f"Data exported to {filename}")
                
        except Exception as e:
            messagebox.showerror("Error", f"Export failed: {str(e)}")

def main():
    root = tk.Tk()
    app = PriceComparisonDashboard(root)
    root.mainloop()

if __name__ == "__main__":
    main()
