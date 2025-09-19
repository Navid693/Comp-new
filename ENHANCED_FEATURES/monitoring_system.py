import pandas as pd
import os
import json
import jdatetime
from datetime import datetime
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

class ProductMonitoringSystem:
    """سیستم مانیتورینگ محصولات و اطلاع‌رسانی تغییرات"""
    
    def __init__(self):
        self.today = jdatetime.date.today()
        self.today_str = self.today.strftime("%Y-%m-%d")
        self.monitoring_file = f"product_monitoring_{self.today_str}.json"
        self.previous_data_file = f"previous_products_{self.today_str}.json"
        
    def load_previous_data(self):
        """بارگذاری داده‌های قبلی"""
        if os.path.exists(self.previous_data_file):
            try:
                with open(self.previous_data_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return {}
        return {}
    
    def save_current_data(self, products_data):
        """ذخیره داده‌های فعلی"""
        try:
            with open(self.previous_data_file, 'w', encoding='utf-8') as f:
                json.dump(products_data, f, ensure_ascii=False, indent=2)
            print(f"✅ Current data saved to {self.previous_data_file}")
        except Exception as e:
            print(f"❌ Error saving current data: {e}")
    
    def compare_products(self, current_products, previous_products):
        """مقایسه محصولات فعلی با قبلی"""
        changes = {
            'new_products': [],
            'removed_products': [],
            'price_changes': [],
            'spec_changes': []
        }
        
        # تبدیل به dictionary برای مقایسه آسان‌تر
        current_dict = {f"{p['Category Path']}_{p['Product Name']}": p for p in current_products}
        previous_dict = {f"{p['Category Path']}_{p['Product Name']}": p for p in previous_products}
        
        # پیدا کردن محصولات جدید
        for key, product in current_dict.items():
            if key not in previous_dict:
                changes['new_products'].append(product)
        
        # پیدا کردن محصولات حذف شده
        for key, product in previous_dict.items():
            if key not in current_dict:
                changes['removed_products'].append(product)
        
        # پیدا کردن تغییرات قیمت
        for key, current_product in current_dict.items():
            if key in previous_dict:
                previous_product = previous_dict[key]
                current_price = self.extract_price(current_product.get('Live Price (Raw)', 'N/A'))
                previous_price = self.extract_price(previous_product.get('Live Price (Raw)', 'N/A'))
                
                if current_price != previous_price and current_price != 'N/A' and previous_price != 'N/A':
                    price_change = {
                        'product': current_product['Product Name'],
                        'category': current_product['Category Path'],
                        'previous_price': previous_price,
                        'current_price': current_price,
                        'change_percent': self.calculate_price_change_percent(previous_price, current_price)
                    }
                    changes['price_changes'].append(price_change)
        
        return changes
    
    def extract_price(self, price_text):
        """استخراج قیمت عددی از متن"""
        if not price_text or price_text == 'N/A':
            return 'N/A'
        
        # حذف "تومان" و کاما
        price_clean = price_text.replace("تومان", "").replace(",", "").strip()
        
        try:
            return int(price_clean)
        except:
            return 'N/A'
    
    def calculate_price_change_percent(self, old_price, new_price):
        """محاسبه درصد تغییر قیمت"""
        if old_price == 'N/A' or new_price == 'N/A':
            return 0
        
        try:
            change_percent = ((new_price - old_price) / old_price) * 100
            return round(change_percent, 2)
        except:
            return 0
    
    def generate_change_report(self, changes):
        """تولید گزارش تغییرات"""
        report = []
        report.append("="*70)
        report.append("📊 PRODUCT MONITORING REPORT")
        report.append("="*70)
        report.append(f"📅 Date: {self.today_str}")
        report.append(f"⏰ Time: {datetime.now().strftime('%H:%M:%S')}")
        report.append("")
        
        # محصولات جدید
        if changes['new_products']:
            report.append(f"🆕 NEW PRODUCTS ({len(changes['new_products'])}):")
            for product in changes['new_products']:
                report.append(f"   • {product['Product Name']} - {product['Category Path']}")
            report.append("")
        
        # محصولات حذف شده
        if changes['removed_products']:
            report.append(f"❌ REMOVED PRODUCTS ({len(changes['removed_products'])}):")
            for product in changes['removed_products']:
                report.append(f"   • {product['Product Name']} - {product['Category Path']}")
            report.append("")
        
        # تغییرات قیمت
        if changes['price_changes']:
            report.append(f"💰 PRICE CHANGES ({len(changes['price_changes'])}):")
            for change in changes['price_changes']:
                change_symbol = "📈" if change['change_percent'] > 0 else "📉"
                report.append(f"   {change_symbol} {change['product']} - {change['change_percent']:+.2f}%")
                report.append(f"      Previous: {change['previous_price']:,} تومان")
                report.append(f"      Current: {change['current_price']:,} تومان")
            report.append("")
        
        if not any(changes.values()):
            report.append("✅ No changes detected!")
        
        return "\n".join(report)
    
    def save_monitoring_report(self, report):
        """ذخیره گزارش مانیتورینگ"""
        report_file = f"monitoring_report_{self.today_str}.txt"
        try:
            with open(report_file, 'w', encoding='utf-8') as f:
                f.write(report)
            print(f"📄 Monitoring report saved: {report_file}")
        except Exception as e:
            print(f"❌ Error saving report: {e}")
    
    def send_email_alert(self, report, email_config):
        """ارسال ایمیل اطلاع‌رسانی"""
        if not email_config.get('enabled', False):
            return
        
        try:
            msg = MIMEMultipart()
            msg['From'] = email_config['from_email']
            msg['To'] = email_config['to_email']
            msg['Subject'] = f"Softmenu Product Monitoring Report - {self.today_str}"
            
            msg.attach(MIMEText(report, 'plain', 'utf-8'))
            
            server = smtplib.SMTP(email_config['smtp_server'], email_config['smtp_port'])
            server.starttls()
            server.login(email_config['from_email'], email_config['password'])
            server.send_message(msg)
            server.quit()
            
            print("📧 Email alert sent successfully!")
        except Exception as e:
            print(f"❌ Error sending email: {e}")
    
    def monitor_products(self, current_products, email_config=None):
        """مانیتورینگ کامل محصولات"""
        print("🔍 Starting product monitoring...")
        
        # بارگذاری داده‌های قبلی
        previous_products = self.load_previous_data()
        
        if not previous_products:
            print("ℹ️  No previous data found. This is the first run.")
            self.save_current_data(current_products)
            return
        
        # مقایسه محصولات
        changes = self.compare_products(current_products, previous_products)
        
        # تولید گزارش
        report = self.generate_change_report(changes)
        print(report)
        
        # ذخیره گزارش
        self.save_monitoring_report(report)
        
        # ارسال ایمیل (اگر تنظیم شده باشد)
        if email_config:
            self.send_email_alert(report, email_config)
        
        # ذخیره داده‌های فعلی
        self.save_current_data(current_products)
        
        return changes

# مثال استفاده
if __name__ == "__main__":
    # تنظیمات ایمیل (اختیاری)
    email_config = {
        'enabled': False,  # True برای فعال کردن
        'smtp_server': 'smtp.gmail.com',
        'smtp_port': 587,
        'from_email': 'your_email@gmail.com',
        'password': 'your_password',
        'to_email': 'admin@softmenu.ir'
    }
    
    # ایجاد سیستم مانیتورینگ
    monitor = ProductMonitoringSystem()
    
    # مثال داده‌های محصولات
    sample_products = [
        {
            'Category Path': 'Monitors/G',
            'Product Name': 'G244PF E2',
            'Live Price (Raw)': '14,300,000 تومان'
        }
    ]
    
    # اجرای مانیتورینگ
    changes = monitor.monitor_products(sample_products, email_config)
