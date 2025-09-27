import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from collections import Counter

class FoodDeliveryAnalyticsApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Food Delivery Platform Analytics")
        self.root.geometry("1200x800")
        self.df = None
        
        # Create main container
        self.main_frame = ttk.Frame(root, padding="10")
        self.main_frame.pack(fill=tk.BOTH, expand=True)
        
        # File selection section
        self.create_file_selection_section()
        
        # Visualization selection section
        self.create_visualization_section()
        
        # Status bar
        self.status_var = tk.StringVar()
        self.status_bar = ttk.Label(root, textvariable=self.status_var, relief=tk.SUNKEN)
        self.status_bar.pack(fill=tk.X)
        
    def create_file_selection_section(self):
        file_frame = ttk.LabelFrame(self.main_frame, text="Data File Selection", padding="10")
        file_frame.pack(fill=tk.X, pady=5)
        
        self.file_path_var = tk.StringVar()
        ttk.Label(file_frame, text="Excel File Path:").grid(row=0, column=0, sticky=tk.W)
        ttk.Entry(file_frame, textvariable=self.file_path_var, width=80).grid(row=0, column=1, padx=5)
        ttk.Button(file_frame, text="Browse", command=self.browse_file).grid(row=0, column=2, padx=5)
        
        ttk.Button(file_frame, text="Load Data", command=self.load_data).grid(row=1, column=1, pady=5)
        
    def create_visualization_section(self):
        viz_frame = ttk.LabelFrame(self.main_frame, text="Visualizations", padding="10")
        viz_frame.pack(fill=tk.BOTH, expand=True)
        
        # Create notebook for different visualization categories
        self.notebook = ttk.Notebook(viz_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        
        # Create tabs
        self.create_platform_tab()
        self.create_usage_tab()
        self.create_ratings_tab()
        self.create_issues_tab()
        self.create_comparison_tab()
        self.create_preferences_tab()
        
    def create_platform_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Platform Analysis")
        
        ttk.Button(tab, text="Platform Preferences by Gender", 
                  command=self.plot_platform_by_gender).pack(pady=5, fill=tk.X)
        
    def create_usage_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Usage Patterns")
        
        ttk.Button(tab, text="Order Frequency", 
                  command=self.plot_order_frequency).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="Average Spending Per Order", 
                  command=self.plot_spending_per_order).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="Most Ordered Cuisine Type", 
                  command=self.plot_cuisine_preference).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="Motivation for Ordering", 
                  command=self.plot_ordering_motivation).pack(pady=5, fill=tk.X)
        
    def create_ratings_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Ratings")
        
        ttk.Button(tab, text="Food Quality Ratings", 
                  command=self.plot_food_quality_rating).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="App Usability Ratings", 
                  command=self.plot_app_usability_rating).pack(pady=5, fill=tk.X)
        
    def create_issues_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Issues & Improvements")
        
        ttk.Button(tab, text="Customer Support Issues", 
                  command=self.plot_customer_support_issues).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="Common Delivery Issues", 
                  command=self.plot_delivery_issues).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="Desired Improvements", 
                  command=self.plot_desired_improvements).pack(pady=5, fill=tk.X)
        
    def create_comparison_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Platform Comparison")
        
        ttk.Button(tab, text="Used Both Platforms", 
                  command=self.plot_used_both_platforms).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="Reasons for Platform Preference", 
                  command=self.plot_platform_preference_reasons).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="Faster Delivery Platform", 
                  command=self.plot_faster_delivery_platform).pack(pady=5, fill=tk.X)
        
    def create_preferences_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Preferences")
        
        ttk.Button(tab, text="Healthy Food Preference", 
                  command=self.plot_healthy_food_preference).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="Preferred Payment Method", 
                  command=self.plot_payment_method_preference).pack(pady=5, fill=tk.X)
        ttk.Button(tab, text="Payment Options Influence", 
                  command=self.plot_payment_options_influence).pack(pady=5, fill=tk.X)
        
    def browse_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if file_path:
            self.file_path_var.set(file_path)
            
    def load_data(self):
        file_path = self.file_path_var.get()
        if not file_path:
            messagebox.showerror("Error", "Please select a file first")
            return
            
        try:
            self.df = pd.read_excel(file_path, sheet_name="Sheet1")
            # Clean column names
            self.df.columns = self.df.columns.str.strip().str.replace('\xa0', ' ').str.replace('\n', ' ').str.replace(r'\s+', ' ', regex=True)
            self.df.dropna(inplace=True)
            self.status_var.set(f"Data loaded successfully with {len(self.df)} records")
            messagebox.showinfo("Success", "Data loaded and cleaned successfully!")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load data: {str(e)}")
            self.status_var.set("Error loading data")
            
    def clean_text(self, text):
        if not isinstance(text, str):
            return str(text)
        return text.strip().lower()
    
    def show_plot_in_window(self, fig):
        # Create a new window for the plot
        plot_window = tk.Toplevel(self.root)
        plot_window.title("Visualization")
        
        # Embed the plot in the Tkinter window
        canvas = FigureCanvasTkAgg(fig, master=plot_window)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        
        # Add a close button
        ttk.Button(plot_window, text="Close", command=plot_window.destroy).pack(pady=5)
        
    # All the plotting functions from your original code, modified to use show_plot_in_window
    def plot_platform_by_gender(self):
        if not self.check_data_loaded():
            return
            
        cross_tab = pd.crosstab(self.df['What is your gender?'], 
                               self.df['Which online food delivery platform do you use most frequently?'])
        fig, ax = plt.subplots(figsize=(10, 6))
        cross_tab.plot(kind='bar', stacked=True, ax=ax, colormap='Set2')
        ax.set_title('Platform Preferences by Gender', pad=20)
        ax.set_xlabel('Gender')
        ax.set_ylabel('Count')
        ax.legend(title='Platform', bbox_to_anchor=(1.05, 1))
        plt.tight_layout()
        self.show_plot_in_window(fig)
        
    def plot_order_frequency(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['How often do you order food online?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Pastel1.colors)
        ax.set_title('How often do you order food online?')
        self.show_plot_in_window(fig)
        
    def plot_spending_per_order(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['On average, how much do you spend per order?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Pastel2.colors)
        ax.set_title('Average Spending Per Order')
        self.show_plot_in_window(fig)
        
    def plot_cuisine_preference(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['What type of cuisine do you order the most?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Set3.colors)
        ax.set_title('Most Ordered Cuisine Type')
        self.show_plot_in_window(fig)
        
    def plot_platform_preference_reasons(self):
        if not self.check_data_loaded():
            return
            
        responses = self.df['Why do you prefer the platform you selected? (Select all that apply)'].apply(self.clean_text)
        keywords = {
            'Discounts/Offers': ['discount', 'offer', 'coupon', 'cashback'],
            'Delivery Time': ['delivery', 'time', 'fast', 'quick'],
            'User-Friendly': ['user', 'friendly', 'app', 'interface', 'easy'],
            'Variety': ['variety', 'options', 'restaurants', 'range'],
            'Customer Support': ['support', 'customer', 'help'],
            'Other': []
        }
        
        def map_to_group(text):
            text = str(text).lower()
            for group, terms in keywords.items():
                for term in terms:
                    if term in text:
                        return group
            return 'Other'
        
        grouped = responses.apply(map_to_group)
        counts = grouped.value_counts()
        
        fig, ax = plt.subplots(figsize=(10, 6))
        counts.plot(kind='bar', color=plt.cm.tab20.colors, ax=ax)
        ax.set_title('Reasons for Platform Preference')
        ax.set_xlabel('Reason')
        ax.set_ylabel('Count')
        plt.xticks(rotation=45, ha='right')
        plt.tight_layout()
        self.show_plot_in_window(fig)
        
    def plot_ordering_motivation(self):
        if not self.check_data_loaded():
            return
            
        responses = self.df['What motivates you to order food online? (Select all that apply)'].apply(self.clean_text)
        keywords = {
            'Time-Saving': ['time', 'saving', 'busy', 'convenience'],
            'Food Quality': ['quality', 'tasty', 'fresh', 'good'],
            'Variety': ['variety', 'options', 'different'],
            'Discounts': ['discount', 'offer', 'coupon'],
            'Other': []
        }
        
        def map_to_group(text):
            text = str(text).lower()
            for group, terms in keywords.items():
                for term in terms:
                    if term in text:
                        return group
            return 'Other'
        
        grouped = responses.apply(map_to_group)
        counts = grouped.value_counts()
        
        fig, ax = plt.subplots(figsize=(10, 6))
        counts.plot(kind='bar', color=plt.cm.tab20b.colors, ax=ax)
        ax.set_title('Motivation for Ordering Food Online')
        ax.set_xlabel('Motivation')
        ax.set_ylabel('Count')
        plt.xticks(rotation=45, ha='right')
        plt.tight_layout()
        self.show_plot_in_window(fig)
        
    def plot_food_quality_rating(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['How would you rate the quality of food delivered?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Pastel1.colors)
        ax.set_title('Food Quality Ratings')
        self.show_plot_in_window(fig)
        
    def plot_app_usability_rating(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['How would you rate the usability of the app?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Pastel2.colors)
        ax.set_title('App Usability Ratings')
        self.show_plot_in_window(fig)
        
    def plot_customer_support_issues(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['Have you faced any issues with customer support? ( If yes, please describe.)'].value_counts()
        fig, ax = plt.subplots(figsize=(10, 6))
        counts.plot(kind='bar', color=plt.cm.Set2.colors, ax=ax)
        ax.set_title('Customer Support Issues')
        ax.set_xlabel('Response')
        ax.set_ylabel('Count')
        plt.xticks(rotation=45, ha='right')
        plt.tight_layout()
        self.show_plot_in_window(fig)
        
    def plot_delivery_issues(self):
        if not self.check_data_loaded():
            return
            
        responses = self.df['What issues have you experienced with online food delivery services? (Select all that apply)'].apply(self.clean_text)
        keywords = {
            'Delayed Delivery': ['delay', 'late', 'time'],
            'Incorrect Orders': ['incorrect', 'wrong', 'missing'],
            'Poor Packaging': ['packaging', 'spilled', 'damage'],
            'Payment Issues': ['payment', 'charge', 'refund'],
            'Other': []
        }
        
        def map_to_group(text):
            text = str(text).lower()
            for group, terms in keywords.items():
                for term in terms:
                    if term in text:
                        return group
            return 'Other'
        
        grouped = responses.apply(map_to_group)
        counts = grouped.value_counts()
        
        fig, ax = plt.subplots(figsize=(10, 6))
        counts.plot(kind='bar', color=plt.cm.tab20c.colors, ax=ax)
        ax.set_title('Common Delivery Issues')
        ax.set_xlabel('Issue Type')
        ax.set_ylabel('Count')
        plt.xticks(rotation=45, ha='right')
        plt.tight_layout()
        self.show_plot_in_window(fig)
        
    def plot_used_both_platforms(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['Have you used both Zomato and Swiggy?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Set3.colors)
        ax.set_title('Have you used both Zomato and Swiggy?')
        self.show_plot_in_window(fig)
        
    def plot_preferred_platform_reasons(self):
        if not self.check_data_loaded():
            return
            
        responses = self.df['If yes, which one do you prefer most and why?'].apply(self.clean_text)
        keywords = {
            'Discounts/Offers': ['discount', 'offer', 'coupon'],
            'Delivery Speed': ['fast', 'quick', 'delivery'],
            'User-Friendly': ['app', 'interface', 'easy'],
            'Variety': ['variety', 'options', 'restaurants'],
            'Other': []
        }
        
        def map_to_group(text):
            text = str(text).lower()
            for group, terms in keywords.items():
                for term in terms:
                    if term in text:
                        return group
            return 'Other'
        
        grouped = responses.apply(map_to_group)
        counts = grouped.value_counts()
        
        fig, ax = plt.subplots(figsize=(10, 6))
        counts.plot(kind='bar', color=plt.cm.tab20.colors, ax=ax)
        ax.set_title('Preferred Platform and Reasons')
        ax.set_xlabel('Reason')
        ax.set_ylabel('Count')
        plt.xticks(rotation=45, ha='right')
        plt.tight_layout()
        self.show_plot_in_window(fig)
        
    def plot_faster_delivery_platform(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['Which platform delivers food faster on average?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Pastel1.colors)
        ax.set_title('Which platform delivers food faster on average?')
        self.show_plot_in_window(fig)
        
    def plot_desired_improvements(self):
        if not self.check_data_loaded():
            return
            
        responses = self.df['What improvements would you like to see in online food delivery services?'].apply(self.clean_text)
        keywords = {
            'Delivery Speed': ['fast', 'quick', 'time'],
            'Food Quality': ['quality', 'fresh', 'tasty'],
            'Packaging': ['packaging', 'container'],
            'Discounts': ['discount', 'offer', 'price'],
            'Other': []
        }
        
        def map_to_group(text):
            text = str(text).lower()
            for group, terms in keywords.items():
                for term in terms:
                    if term in text:
                        return group
            return 'Other'
        
        grouped = responses.apply(map_to_group)
        counts = grouped.value_counts()
        
        fig, ax = plt.subplots(figsize=(10, 6))
        counts.plot(kind='bar', color=plt.cm.Set2.colors, ax=ax)
        ax.set_title('Desired Improvements in Food Delivery Services')
        ax.set_xlabel('Improvement Area')
        ax.set_ylabel('Count')
        plt.xticks(rotation=45, ha='right')
        plt.tight_layout()
        self.show_plot_in_window(fig)
        
    def plot_healthy_food_preference(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['Do you prefer ordering healthy food options?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Pastel2.colors)
        ax.set_title('Preference for Healthy Food Options')
        self.show_plot_in_window(fig)
        
    def plot_payment_method_preference(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['What is your preferred mode of payment for online food orders?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Set3.colors)
        ax.set_title('Preferred Payment Method')
        self.show_plot_in_window(fig)
        
    def plot_payment_options_influence(self):
        if not self.check_data_loaded():
            return
            
        counts = self.df['Does the availability of multiple payment options influence your choice of food delivery platform?'].value_counts()
        fig, ax = plt.subplots(figsize=(8, 8))
        ax.pie(counts, labels=counts.index, autopct='%1.1f%%', startangle=90, colors=plt.cm.Pastel1.colors)
        ax.set_title('Does multiple payment options influence platform choice?')
        self.show_plot_in_window(fig)
        
    def check_data_loaded(self):
        if self.df is None:
            messagebox.showerror("Error", "Please load data first")
            return False
        return True

if __name__ == "__main__":
    root = tk.Tk()
    app = FoodDeliveryAnalyticsApp(root)
    root.mainloop()