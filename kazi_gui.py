import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox
import threading
import sys
import os
from datetime import datetime

# Import your existing scraper functions
from scrape_jobs import (
    scrape_brightermonday,
    scrape_other_job_sites,
    send_email_with_attachment,
    workbook,
    sheet,
    today,
    EMAIL_CONFIG
)

class KaziCollectorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Kazi Collector - Job Scraper")
        self.root.geometry("600x700")
        self.root.resizable(True, True)
        
        # Configure style
        style = ttk.Style()
        style.theme_use('clam')
        
        self.create_widgets()
        
    def create_widgets(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        # Title 
        title_label = ttk.Label(main_frame, text=" 🔍 KAZI COLLECTOR", font=("Segoe UI", 24, "bold"))
        title_label.grid(row=0, column=0, columnspan=2, pady=(0, 10))
        
        subtitle_label = ttk.Label(main_frame, text="Kenyan Job Scraper", font=("Segoe UI", 12))
        subtitle_label.grid(row=1, column=0, columnspan=2, pady=(0, 20))
        
        # Job category input
        ttk.Label(main_frame, text="Job Category:", font=("Segoe UI", 12, "bold")).grid(row=2, column=0, sticky=tk.W, pady=(0, 5))
        
        self.job_entry = ttk.Entry(main_frame, font=("Segoe UI", 12), width=30)
        self.job_entry.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 15))
        
        # Popular categories frame
        categories_frame = ttk.LabelFrame(main_frame, text="Popular Categories", padding="10")
        categories_frame.grid(row=4, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 15))
        categories_frame.columnconfigure(0, weight=1)
        categories_frame.columnconfigure(1, weight=1)
        
        # Category buttons
        categories = [
            "marketing", "finance", "nursing", "accounting",
            "sales", "software", "engineering", "customer service"
        ]
        
        for i, category in enumerate(categories):
            row = i // 2
            col = i % 2
            btn = ttk.Button(categories_frame, text=category.title(), 
                           command=lambda c=category: self.set_category(c))
            btn.grid(row=row, column=col, padx=5, pady=2, sticky=(tk.W, tk.E))
        
        # Email options frame
        email_frame = ttk.LabelFrame(main_frame, text="Email Options", padding="10")
        email_frame.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 15))
        email_frame.columnconfigure(1, weight=1)
        
        # Send email checkbox
        self.send_email_var = tk.BooleanVar(value=True)  # Default to True (checked)
        self.email_checkbox = ttk.Checkbutton(email_frame, text="Send results via email", 
                                            variable=self.send_email_var, 
                                            command=self.toggle_email_entry)
        self.email_checkbox.grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 5))
        
        # Email address input
        ttk.Label(email_frame, text="Email:").grid(row=1, column=0, sticky=tk.W, padx=(20, 5))
        self.email_entry = ttk.Entry(email_frame, font=("Segoe UI", 11), state=tk.NORMAL)  # Start enabled
        self.email_entry.grid(row=1, column=1, sticky=(tk.W, tk.E), padx=(0, 5))
        
        # Search button
        self.search_button = ttk.Button(main_frame, text="START", 
                                       command=self.start_search, style="Accent.TButton")
        self.search_button.grid(row=6, column=0, columnspan=2, pady=15, sticky=(tk.W, tk.E))
        
        # Configure button font to be bold
        style = ttk.Style()
        style.configure("Bold.TButton", font=("Segoe UI", 12, "bold"))
        self.search_button.configure(style="Bold.TButton")
        
        # Progress bar
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.grid(row=7, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # Status label
        self.status_label = ttk.Label(main_frame, text="Ready to search", font=("Arial", 10))
        self.status_label.grid(row=8, column=0, columnspan=2, pady=(0, 10))
        
        # Output text area
        output_frame = ttk.LabelFrame(main_frame, text="Search Results", padding="10")
        output_frame.grid(row=9, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 15))
        output_frame.columnconfigure(0, weight=1)
        output_frame.rowconfigure(0, weight=1)
        main_frame.rowconfigure(9, weight=1)
        
        self.output_text = scrolledtext.ScrolledText(output_frame, height=15, width=70, 
                                                    font=("Consolas", 9), state=tk.DISABLED)
        self.output_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Bottom buttons frame 
        buttons_frame = ttk.Frame(main_frame)
        buttons_frame.grid(row=10, column=0, columnspan=2, pady=10, sticky=(tk.W, tk.E))
        buttons_frame.columnconfigure(0, weight=1)
        buttons_frame.columnconfigure(1, weight=1)
        
        self.clear_button = ttk.Button(buttons_frame, text="Clear Output", command=self.clear_output)
        self.clear_button.grid(row=0, column=0, padx=(0, 5), sticky=(tk.W, tk.E))
        
        self.open_file_button = ttk.Button(buttons_frame, text="Open Results", 
                                         command=self.open_results_file, state=tk.DISABLED)
        self.open_file_button.grid(row=0, column=1, padx=(5, 0), sticky=(tk.W, tk.E))
        
        # Bind Enter key to search
        self.job_entry.bind('<Return>', lambda e: self.start_search())
        
        # Focus on entry
        self.job_entry.focus()
        
        # Store the last saved filename for opening results
        self.last_filename = None
        
    def toggle_email_entry(self):
        """Enable/disable email entry based on checkbox"""
        if self.send_email_var.get():
            self.email_entry.config(state=tk.NORMAL)
            self.email_entry.focus()
        else:
            self.email_entry.config(state=tk.DISABLED)
        
    def set_category(self, category):
        """Set job category from button click"""
        self.job_entry.delete(0, tk.END)
        self.job_entry.insert(0, category)
        
    def log_message(self, message):
        """Add message to output text area"""
        self.output_text.config(state=tk.NORMAL)
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.output_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.output_text.see(tk.END)
        self.output_text.config(state=tk.DISABLED)
        self.root.update()
        
    def update_status(self, status):
        """Update status label"""
        self.status_label.config(text=status)
        self.root.update()
        
    def clear_output(self):
        """Clear the output text area"""
        self.output_text.config(state=tk.NORMAL)
        self.output_text.delete(1.0, tk.END)
        self.output_text.config(state=tk.DISABLED)
    
    def open_results_file(self):
        """Open the most recent Excel results file"""
        if self.last_filename and os.path.exists(self.last_filename):
            try:
                if sys.platform == "win32":
                    os.startfile(self.last_filename)
                elif sys.platform == "darwin":  # macOS
                    os.system(f"open '{self.last_filename}'")
                else:  # Linux
                    os.system(f"xdg-open '{self.last_filename}'")
                self.log_message(f" Opened: {self.last_filename}")
            except Exception as e:
                messagebox.showerror("Error", f"Could not open file: {str(e)}")
        else:
            messagebox.showwarning("Warning", "No results file available to open!")
            
    def start_search(self):
        """Start the job search process"""
        job_category = self.job_entry.get().strip()
        
        if not job_category:
            messagebox.showwarning("Warning", "Please enter a job category!")
            return
            
        if len(job_category) < 2:
            messagebox.showwarning("Warning", "Job category must be at least 2 characters long!")
            return
        
        # Get email settings
        send_email = self.send_email_var.get()
        email_address = self.email_entry.get().strip() if send_email else ""
        
        if send_email and not email_address:
            messagebox.showwarning("Warning", "Please enter an email address or uncheck 'Send results via email'!")
            return
        
        # Disable UI during search
        self.search_button.config(state=tk.DISABLED)
        self.job_entry.config(state=tk.DISABLED)
        self.email_checkbox.config(state=tk.DISABLED)
        self.email_entry.config(state=tk.DISABLED)
        self.progress.start()
        
        self.log_message(f"Starting job search for: '{job_category.title()}'")
        if send_email:
            self.log_message(f"Results will be emailed to: {email_address}")
        self.update_status("Searching...")
        
        # Run search in separate thread to prevent UI freezing
        search_thread = threading.Thread(target=self.run_search, args=(job_category, send_email, email_address))
        search_thread.daemon = True
        search_thread.start()
        
    def run_search(self, job_category, send_email, email_address):
        """Run the actual search process"""
        try:
            # Check email configuration
            if EMAIL_CONFIG['sender_email'] == 'YOUR_NEW_GMAIL@gmail.com':
                self.log_message(" WARNING: Email not configured properly!")
                self.log_message("Please update EMAIL_CONFIG in your scraper file.")
            
            self.log_message(" Searching across multiple job sites...")
            
            # Count initial rows
            initial_row_count = sheet.max_row
            
            # Run BrighterMonday scraper
            self.log_message(" Searching BrighterMonday...")
            self.update_status("Searching BrighterMonday...")
            try:
                scrape_brightermonday(job_category)
                self.log_message(" BrighterMonday search completed")
            except Exception as e:
                self.log_message(f" BrighterMonday error: {str(e)}")
            
            # Run other scrapers
            self.log_message(" Searching JobWebKenya and CareerPointKenya...")
            self.update_status("Searching other sites...")
            try:
                scrape_other_job_sites(job_category)
                self.log_message(" All site searches completed")
            except Exception as e:
                self.log_message(f" Other sites error: {str(e)}")
            
            # Calculate total jobs found
            total_jobs = sheet.max_row - initial_row_count
            
            # Save Excel file
            self.log_message(" Saving results to Excel...")
            self.update_status("Saving results...")
            
            try:
                safe_category = job_category.replace(" ", "_").replace("/", "_")
                filename = f"kazi_jobs_{safe_category}_{today}.xlsx"
                workbook.save(filename)
                self.last_filename = filename  # Store for opening later
                self.log_message(f" Results saved to: {filename}")
                
                # Try to send email if requested - FIXED TO USE CUSTOM EMAIL
                if send_email and email_address and total_jobs > 0:
                    self.log_message(f" Sending email to {email_address}...")
                    try:
                        # Pass the custom email address to the function
                        send_email_with_attachment(filename, total_jobs, job_category, email_address)
                        self.log_message(" Email sent successfully!")
                    except Exception as e:
                        self.log_message(f" Email failed: {str(e)}")
                elif send_email and total_jobs == 0:
                    self.log_message(" No email sent - no jobs found")
                
            except PermissionError:
                # If file is open, save with timestamp
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"kazi_jobs_{safe_category}_{timestamp}.xlsx"
                workbook.save(filename)
                self.last_filename = filename
                self.log_message(f" File was open, saved as: {filename}")
            
            # Final results
            self.log_message("=" * 50)
            self.log_message(f" Job scraping completed!")
            self.log_message(f" Total {job_category} jobs found: {total_jobs}")
            self.log_message("=" * 50)
            
            if total_jobs > 0:
                self.update_status(f" Found {total_jobs} jobs! Check the Excel file.")
            else:
                self.update_status(f"No {job_category} jobs found.")
                
        except Exception as e:
            self.log_message(f" An error occurred: {str(e)}")
            self.update_status(" Search failed")
            
        finally:
            # Re-enable UI
            self.root.after(0, self.finish_search)
    
    def finish_search(self):
        """Re-enable UI after search completes"""
        self.progress.stop()
        self.search_button.config(state=tk.NORMAL)
        self.job_entry.config(state=tk.NORMAL)
        self.email_checkbox.config(state=tk.NORMAL)
        if self.send_email_var.get():
            self.email_entry.config(state=tk.NORMAL)
        self.job_entry.focus()
        
        # Enable the "Open Results" button if we have a file
        if self.last_filename:
            self.open_file_button.config(state=tk.NORMAL)

def main():
    root = tk.Tk()
    app = KaziCollectorGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()