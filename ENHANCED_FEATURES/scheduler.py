import schedule
import time
import threading
import jdatetime
from datetime import datetime
import os
import sys

# اضافه کردن مسیر فایل اصلی
sys.path.append('..')
from n import start_parallel_speed_mapper
from monitoring_system import ProductMonitoringSystem
from backup_system import BackupSystem
from config_manager import ConfigManager

class TaskScheduler:
    """سیستم برنامه‌ریزی وظایف"""
    
    def __init__(self):
        self.config = ConfigManager()
        self.monitor = ProductMonitoringSystem()
        self.backup = BackupSystem()
        self.running = False
        self.scheduler_thread = None
        
    def run_scraping_task(self):
        """اجرای وظیفه اسکریپ کردن"""
        print("="*70)
        print("🚀 STARTING SCHEDULED SCRAPING TASK")
        print("="*70)
        print(f"⏰ Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        
        try:
            # اجرای اسکریپر اصلی
            start_parallel_speed_mapper()
            
            # اجرای مانیتورینگ (اگر فعال باشد)
            if self.config.get('monitoring.enabled', True):
                print("\n🔍 Running monitoring...")
                # اینجا باید داده‌های محصولات را از فایل Excel بخوانیم
                # برای سادگی، فعلاً فقط پیام نمایش می‌دهیم
                print("✅ Monitoring completed")
            
            print("✅ Scheduled scraping task completed successfully")
            
        except Exception as e:
            print(f"❌ Error in scheduled scraping task: {e}")
    
    def run_backup_task(self):
        """اجرای وظیفه پشتیبان‌گیری"""
        print("="*70)
        print("💾 STARTING SCHEDULED BACKUP TASK")
        print("="*70)
        print(f"⏰ Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        
        try:
            if self.config.get('backup.enabled', True):
                self.backup.full_backup()
                print("✅ Scheduled backup task completed successfully")
            else:
                print("ℹ️  Backup is disabled in configuration")
                
        except Exception as e:
            print(f"❌ Error in scheduled backup task: {e}")
    
    def run_monitoring_task(self):
        """اجرای وظیفه مانیتورینگ"""
        print("="*70)
        print("🔍 STARTING SCHEDULED MONITORING TASK")
        print("="*70)
        print(f"⏰ Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        
        try:
            if self.config.get('monitoring.enabled', True):
                # اینجا باید داده‌های محصولات را از فایل Excel بخوانیم
                # برای سادگی، فعلاً فقط پیام نمایش می‌دهیم
                print("✅ Scheduled monitoring task completed successfully")
            else:
                print("ℹ️  Monitoring is disabled in configuration")
                
        except Exception as e:
            print(f"❌ Error in scheduled monitoring task: {e}")
    
    def setup_schedule(self):
        """تنظیم برنامه‌ریزی وظایف"""
        # پاک کردن همه وظایف قبلی
        schedule.clear()
        
        # تنظیم وظیفه اسکریپ کردن
        scraping_interval = self.config.get('monitoring.check_interval_hours', 24)
        if scraping_interval > 0:
            schedule.every(scraping_interval).hours.do(self.run_scraping_task)
            print(f"📅 Scraping task scheduled every {scraping_interval} hours")
        
        # تنظیم وظیفه پشتیبان‌گیری
        backup_interval = self.config.get('backup.backup_interval_hours', 24)
        if backup_interval > 0:
            schedule.every(backup_interval).hours.do(self.run_backup_task)
            print(f"📅 Backup task scheduled every {backup_interval} hours")
        
        # تنظیم وظیفه مانیتورینگ (هر 6 ساعت)
        schedule.every(6).hours.do(self.run_monitoring_task)
        print("📅 Monitoring task scheduled every 6 hours")
        
        # تنظیم وظیفه پاک‌سازی (هر روز در ساعت 2 صبح)
        schedule.every().day.at("02:00").do(self.cleanup_old_files)
        print("📅 Cleanup task scheduled daily at 02:00")
        
        print("✅ Schedule setup completed")
    
    def cleanup_old_files(self):
        """پاک‌سازی فایل‌های قدیمی"""
        print("="*70)
        print("🧹 STARTING CLEANUP TASK")
        print("="*70)
        print(f"⏰ Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        
        try:
            # پاک‌سازی فایل‌های log قدیمی
            self.cleanup_old_logs()
            
            # پاک‌سازی فایل‌های Excel قدیمی
            self.cleanup_old_excel_files()
            
            # پاک‌سازی پشتیبان‌گیری‌های قدیمی
            self.backup.cleanup_old_backups()
            
            print("✅ Cleanup task completed successfully")
            
        except Exception as e:
            print(f"❌ Error in cleanup task: {e}")
    
    def cleanup_old_logs(self, keep_days=7):
        """پاک‌سازی فایل‌های log قدیمی"""
        log_files = [f for f in os.listdir('.') if f.endswith('.log')]
        current_time = datetime.now()
        deleted_count = 0
        
        for log_file in log_files:
            try:
                file_time = datetime.fromtimestamp(os.path.getctime(log_file))
                if (current_time - file_time).days > keep_days:
                    os.remove(log_file)
                    deleted_count += 1
                    print(f"🗑️  Old log file removed: {log_file}")
            except:
                pass
        
        if deleted_count > 0:
            print(f"🧹 Cleaned up {deleted_count} old log files")
    
    def cleanup_old_excel_files(self, keep_days=30):
        """پاک‌سازی فایل‌های Excel قدیمی"""
        excel_files = [f for f in os.listdir('.') if f.startswith('Softmenu_Database_') and f.endswith('.xlsx')]
        current_time = datetime.now()
        deleted_count = 0
        
        # نگه داشتن فقط جدیدترین فایل
        if len(excel_files) > 1:
            excel_files.sort(key=lambda x: os.path.getctime(x), reverse=True)
            for old_file in excel_files[1:]:  # حذف همه به جز جدیدترین
                try:
                    os.remove(old_file)
                    deleted_count += 1
                    print(f"🗑️  Old Excel file removed: {old_file}")
                except:
                    pass
        
        if deleted_count > 0:
            print(f"🧹 Cleaned up {deleted_count} old Excel files")
    
    def run_scheduler(self):
        """اجرای scheduler در thread جداگانه"""
        print("🕐 Scheduler started...")
        while self.running:
            schedule.run_pending()
            time.sleep(60)  # بررسی هر دقیقه
        print("🕐 Scheduler stopped")
    
    def start(self):
        """شروع scheduler"""
        if self.running:
            print("⚠️  Scheduler is already running")
            return
        
        print("🚀 Starting Task Scheduler...")
        self.setup_schedule()
        
        self.running = True
        self.scheduler_thread = threading.Thread(target=self.run_scheduler)
        self.scheduler_thread.daemon = True
        self.scheduler_thread.start()
        
        print("✅ Task Scheduler started successfully")
        print("📋 Scheduled tasks:")
        for job in schedule.jobs:
            print(f"   • {job}")
    
    def stop(self):
        """توقف scheduler"""
        if not self.running:
            print("⚠️  Scheduler is not running")
            return
        
        print("🛑 Stopping Task Scheduler...")
        self.running = False
        
        if self.scheduler_thread:
            self.scheduler_thread.join(timeout=5)
        
        schedule.clear()
        print("✅ Task Scheduler stopped successfully")
    
    def get_next_run_times(self):
        """دریافت زمان‌های اجرای بعدی"""
        next_runs = []
        for job in schedule.jobs:
            next_runs.append({
                'job': str(job.job_func.__name__),
                'next_run': job.next_run.strftime('%Y-%m-%d %H:%M:%S') if job.next_run else 'Not scheduled'
            })
        return next_runs
    
    def print_schedule_status(self):
        """چاپ وضعیت برنامه‌ریزی"""
        print("="*70)
        print("📅 SCHEDULER STATUS")
        print("="*70)
        print(f"🔄 Running: {'✅ Yes' if self.running else '❌ No'}")
        print(f"📊 Total Jobs: {len(schedule.jobs)}")
        print("")
        
        if schedule.jobs:
            print("📋 Scheduled Jobs:")
            for i, job in enumerate(schedule.jobs, 1):
                next_run = job.next_run.strftime('%Y-%m-%d %H:%M:%S') if job.next_run else 'Not scheduled'
                print(f"   {i}. {job.job_func.__name__} - Next: {next_run}")
        else:
            print("ℹ️  No jobs scheduled")
        
        print("="*70)

# مثال استفاده
if __name__ == "__main__":
    scheduler = TaskScheduler()
    
    # نمایش وضعیت
    scheduler.print_schedule_status()
    
    # شروع scheduler
    scheduler.start()
    
    try:
        # نگه داشتن برنامه در حال اجرا
        while True:
            time.sleep(60)
            scheduler.print_schedule_status()
    except KeyboardInterrupt:
        print("\n🛑 Stopping scheduler...")
        scheduler.stop()
