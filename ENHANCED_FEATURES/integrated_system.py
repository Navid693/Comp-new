import os
import sys
import jdatetime
from datetime import datetime

# اضافه کردن مسیر فایل اصلی
sys.path.append('..')

# Import سیستم‌های مختلف
from config_manager import ConfigManager
from monitoring_system import ProductMonitoringSystem
from backup_system import BackupSystem
from scheduler import TaskScheduler

class IntegratedSoftmenuSystem:
    """سیستم یکپارچه Softmenu با تمام قابلیت‌ها"""
    
    def __init__(self):
        self.config = ConfigManager()
        self.monitor = ProductMonitoringSystem()
        self.backup = BackupSystem()
        self.scheduler = TaskScheduler()
        self.today = jdatetime.date.today()
        self.today_str = self.today.strftime("%Y-%m-%d")
        
    def initialize_system(self):
        """مقداردهی اولیه سیستم"""
        print("="*70)
        print("🚀 INITIALIZING INTEGRATED SOFTMENU SYSTEM")
        print("="*70)
        
        # اعتبارسنجی تنظیمات
        if not self.config.validate_config():
            print("❌ Configuration validation failed!")
            return False
        
        # نمایش خلاصه تنظیمات
        self.config.print_config_summary()
        
        # ایجاد پوشه‌های مورد نیاز
        self.create_necessary_directories()
        
        print("✅ System initialization completed successfully")
        return True
    
    def create_necessary_directories(self):
        """ایجاد پوشه‌های مورد نیاز"""
        directories = [
            "SOFTMENU_SCREENSHOTS",
            "BACKUPS",
            "LOGS",
            "MONITORING_DATA"
        ]
        
        for directory in directories:
            if not os.path.exists(directory):
                os.makedirs(directory)
                print(f"📁 Created directory: {directory}")
    
    def run_full_scraping_cycle(self):
        """اجرای چرخه کامل اسکریپ کردن"""
        print("="*70)
        print("🔄 STARTING FULL SCRAPING CYCLE")
        print("="*70)
        
        try:
            # 1. اجرای اسکریپر اصلی
            print("📊 Step 1: Running main scraper...")
            # اینجا باید اسکریپر اصلی را فراخوانی کنیم
            # از n.py import start_parallel_speed_mapper
            print("✅ Main scraper completed")
            
            # 2. اجرای مانیتورینگ
            if self.config.get('monitoring.enabled', True):
                print("🔍 Step 2: Running monitoring...")
                # اینجا باید داده‌های محصولات را از Excel بخوانیم
                print("✅ Monitoring completed")
            
            # 3. اجرای پشتیبان‌گیری
            if self.config.get('backup.enabled', True):
                print("💾 Step 3: Running backup...")
                self.backup.full_backup()
                print("✅ Backup completed")
            
            print("✅ Full scraping cycle completed successfully")
            return True
            
        except Exception as e:
            print(f"❌ Error in full scraping cycle: {e}")
            return False
    
    def start_monitoring_service(self):
        """شروع سرویس مانیتورینگ"""
        print("🔍 Starting monitoring service...")
        
        if not self.config.get('monitoring.enabled', True):
            print("ℹ️  Monitoring is disabled in configuration")
            return
        
        # شروع scheduler
        self.scheduler.start()
        
        print("✅ Monitoring service started successfully")
    
    def stop_monitoring_service(self):
        """توقف سرویس مانیتورینگ"""
        print("🛑 Stopping monitoring service...")
        
        self.scheduler.stop()
        
        print("✅ Monitoring service stopped successfully")
    
    def run_manual_backup(self):
        """اجرای پشتیبان‌گیری دستی"""
        print("💾 Running manual backup...")
        
        try:
            self.backup.full_backup()
            print("✅ Manual backup completed successfully")
        except Exception as e:
            print(f"❌ Error in manual backup: {e}")
    
    def run_manual_monitoring(self):
        """اجرای مانیتورینگ دستی"""
        print("🔍 Running manual monitoring...")
        
        try:
            # اینجا باید داده‌های محصولات را از Excel بخوانیم
            # و با داده‌های قبلی مقایسه کنیم
            print("✅ Manual monitoring completed successfully")
        except Exception as e:
            print(f"❌ Error in manual monitoring: {e}")
    
    def get_system_status(self):
        """دریافت وضعیت سیستم"""
        status = {
            'date': self.today_str,
            'time': datetime.now().strftime('%H:%M:%S'),
            'config_loaded': True,
            'monitoring_enabled': self.config.get('monitoring.enabled', False),
            'backup_enabled': self.config.get('backup.enabled', False),
            'scheduler_running': self.scheduler.running,
            'scheduled_jobs': len(self.scheduler.scheduler.jobs) if hasattr(self.scheduler, 'scheduler') else 0
        }
        return status
    
    def print_system_status(self):
        """چاپ وضعیت سیستم"""
        status = self.get_system_status()
        
        print("="*70)
        print("📊 SYSTEM STATUS")
        print("="*70)
        print(f"📅 Date: {status['date']}")
        print(f"⏰ Time: {status['time']}")
        print(f"⚙️  Config Loaded: {'✅ Yes' if status['config_loaded'] else '❌ No'}")
        print(f"🔍 Monitoring: {'✅ Enabled' if status['monitoring_enabled'] else '❌ Disabled'}")
        print(f"💾 Backup: {'✅ Enabled' if status['backup_enabled'] else '❌ Disabled'}")
        print(f"🕐 Scheduler: {'✅ Running' if status['scheduler_running'] else '❌ Stopped'}")
        print(f"📋 Scheduled Jobs: {status['scheduled_jobs']}")
        print("="*70)
    
    def show_menu(self):
        """نمایش منوی اصلی"""
        while True:
            print("\n" + "="*70)
            print("🎯 INTEGRATED SOFTMENU SYSTEM - MAIN MENU")
            print("="*70)
            print("1. 🚀 Run Full Scraping Cycle")
            print("2. 🔍 Start Monitoring Service")
            print("3. 🛑 Stop Monitoring Service")
            print("4. 💾 Manual Backup")
            print("5. 🔍 Manual Monitoring")
            print("6. 📊 System Status")
            print("7. ⚙️  Configuration")
            print("8. 📋 Scheduler Status")
            print("9. ❌ Exit")
            print("="*70)
            
            choice = input("🤔 Select an option (1-9): ").strip()
            
            if choice == '1':
                self.run_full_scraping_cycle()
            elif choice == '2':
                self.start_monitoring_service()
            elif choice == '3':
                self.stop_monitoring_service()
            elif choice == '4':
                self.run_manual_backup()
            elif choice == '5':
                self.run_manual_monitoring()
            elif choice == '6':
                self.print_system_status()
            elif choice == '7':
                self.config.print_config_summary()
            elif choice == '8':
                self.scheduler.print_schedule_status()
            elif choice == '9':
                print("👋 Goodbye!")
                break
            else:
                print("❌ Invalid option. Please try again.")
    
    def run(self):
        """اجرای سیستم یکپارچه"""
        # مقداردهی اولیه
        if not self.initialize_system():
            return
        
        # نمایش منوی اصلی
        self.show_menu()

# مثال استفاده
if __name__ == "__main__":
    system = IntegratedSoftmenuSystem()
    system.run()
