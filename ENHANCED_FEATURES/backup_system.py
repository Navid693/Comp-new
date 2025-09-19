import os
import shutil
import zipfile
import jdatetime
from datetime import datetime
import json

class BackupSystem:
    """سیستم پشتیبان‌گیری از داده‌ها و فایل‌ها"""
    
    def __init__(self):
        self.today = jdatetime.date.today()
        self.today_str = self.today.strftime("%Y-%m-%d")
        self.backup_dir = "BACKUPS"
        self.current_backup_dir = os.path.join(self.backup_dir, f"backup_{self.today_str}")
        
    def create_backup_directory(self):
        """ایجاد پوشه پشتیبان‌گیری"""
        if not os.path.exists(self.backup_dir):
            os.makedirs(self.backup_dir)
        
        if not os.path.exists(self.current_backup_dir):
            os.makedirs(self.current_backup_dir)
        
        print(f"📁 Backup directory created: {self.current_backup_dir}")
    
    def backup_excel_files(self):
        """پشتیبان‌گیری از فایل‌های Excel"""
        excel_files = [f for f in os.listdir('.') if f.startswith('Softmenu_Database_') and f.endswith('.xlsx')]
        
        if not excel_files:
            print("⚠️  No Excel files found to backup")
            return
        
        excel_backup_dir = os.path.join(self.current_backup_dir, "excel_files")
        os.makedirs(excel_backup_dir, exist_ok=True)
        
        for excel_file in excel_files:
            try:
                shutil.copy2(excel_file, excel_backup_dir)
                print(f"✅ Excel file backed up: {excel_file}")
            except Exception as e:
                print(f"❌ Error backing up {excel_file}: {e}")
    
    def backup_screenshots(self):
        """پشتیبان‌گیری از اسکرین‌شات‌ها"""
        screenshots_dir = "SOFTMENU_SCREENSHOTS"
        
        if not os.path.exists(screenshots_dir):
            print("⚠️  No screenshots directory found")
            return
        
        screenshots_backup_dir = os.path.join(self.current_backup_dir, "screenshots")
        
        try:
            shutil.copytree(screenshots_dir, screenshots_backup_dir)
            print(f"✅ Screenshots backed up: {screenshots_dir}")
        except Exception as e:
            print(f"❌ Error backing up screenshots: {e}")
    
    def backup_configuration_files(self):
        """پشتیبان‌گیری از فایل‌های تنظیمات"""
        config_files = ['n.py', 'screenshot_importer.py', 'README.md']
        config_backup_dir = os.path.join(self.current_backup_dir, "config_files")
        os.makedirs(config_backup_dir, exist_ok=True)
        
        for config_file in config_files:
            if os.path.exists(config_file):
                try:
                    shutil.copy2(config_file, config_backup_dir)
                    print(f"✅ Config file backed up: {config_file}")
                except Exception as e:
                    print(f"❌ Error backing up {config_file}: {e}")
    
    def backup_monitoring_data(self):
        """پشتیبان‌گیری از داده‌های مانیتورینگ"""
        monitoring_files = [f for f in os.listdir('.') if f.startswith(('monitoring_', 'previous_products_')) and f.endswith('.json')]
        
        if not monitoring_files:
            print("ℹ️  No monitoring data found")
            return
        
        monitoring_backup_dir = os.path.join(self.current_backup_dir, "monitoring_data")
        os.makedirs(monitoring_backup_dir, exist_ok=True)
        
        for monitoring_file in monitoring_files:
            try:
                shutil.copy2(monitoring_file, monitoring_backup_dir)
                print(f"✅ Monitoring data backed up: {monitoring_file}")
            except Exception as e:
                print(f"❌ Error backing up {monitoring_file}: {e}")
    
    def create_backup_info(self):
        """ایجاد فایل اطلاعات پشتیبان‌گیری"""
        backup_info = {
            'backup_date': self.today_str,
            'backup_time': datetime.now().strftime('%H:%M:%S'),
            'backup_type': 'full_backup',
            'files_backed_up': {
                'excel_files': len([f for f in os.listdir(os.path.join(self.current_backup_dir, "excel_files")) if f.endswith('.xlsx')]) if os.path.exists(os.path.join(self.current_backup_dir, "excel_files")) else 0,
                'screenshots': len([f for f in os.listdir(os.path.join(self.current_backup_dir, "screenshots")) if f.endswith('.png')]) if os.path.exists(os.path.join(self.current_backup_dir, "screenshots")) else 0,
                'config_files': len([f for f in os.listdir(os.path.join(self.current_backup_dir, "config_files")) if f.endswith(('.py', '.md'))]) if os.path.exists(os.path.join(self.current_backup_dir, "config_files")) else 0,
                'monitoring_files': len([f for f in os.listdir(os.path.join(self.current_backup_dir, "monitoring_data")) if f.endswith('.json')]) if os.path.exists(os.path.join(self.current_backup_dir, "monitoring_data")) else 0
            }
        }
        
        info_file = os.path.join(self.current_backup_dir, "backup_info.json")
        try:
            with open(info_file, 'w', encoding='utf-8') as f:
                json.dump(backup_info, f, ensure_ascii=False, indent=2)
            print(f"📄 Backup info saved: {info_file}")
        except Exception as e:
            print(f"❌ Error saving backup info: {e}")
    
    def create_zip_backup(self):
        """ایجاد فایل ZIP از پشتیبان‌گیری"""
        zip_filename = f"softmenu_backup_{self.today_str}.zip"
        zip_path = os.path.join(self.backup_dir, zip_filename)
        
        try:
            with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
                for root, dirs, files in os.walk(self.current_backup_dir):
                    for file in files:
                        file_path = os.path.join(root, file)
                        arcname = os.path.relpath(file_path, self.current_backup_dir)
                        zipf.write(file_path, arcname)
            
            print(f"📦 ZIP backup created: {zip_path}")
            
            # حذف پوشه موقت
            shutil.rmtree(self.current_backup_dir)
            print(f"🗑️  Temporary backup directory removed")
            
        except Exception as e:
            print(f"❌ Error creating ZIP backup: {e}")
    
    def cleanup_old_backups(self, keep_days=30):
        """پاک‌سازی پشتیبان‌گیری‌های قدیمی"""
        if not os.path.exists(self.backup_dir):
            return
        
        current_time = datetime.now()
        deleted_count = 0
        
        for item in os.listdir(self.backup_dir):
            item_path = os.path.join(self.backup_dir, item)
            
            if os.path.isdir(item_path):
                # پوشه‌های backup_YYYY-MM-DD
                if item.startswith('backup_'):
                    try:
                        item_date = datetime.strptime(item.split('_')[1], '%Y-%m-%d')
                        if (current_time - item_date).days > keep_days:
                            shutil.rmtree(item_path)
                            deleted_count += 1
                            print(f"🗑️  Old backup removed: {item}")
                    except:
                        pass
            
            elif item.endswith('.zip'):
                # فایل‌های ZIP
                try:
                    file_time = datetime.fromtimestamp(os.path.getctime(item_path))
                    if (current_time - file_time).days > keep_days:
                        os.remove(item_path)
                        deleted_count += 1
                        print(f"🗑️  Old ZIP backup removed: {item}")
                except:
                    pass
        
        if deleted_count > 0:
            print(f"🧹 Cleanup completed: {deleted_count} old backups removed")
        else:
            print("ℹ️  No old backups to clean up")
    
    def full_backup(self):
        """پشتیبان‌گیری کامل"""
        print("="*70)
        print("💾 STARTING FULL BACKUP")
        print("="*70)
        
        # ایجاد پوشه پشتیبان‌گیری
        self.create_backup_directory()
        
        # پشتیبان‌گیری از فایل‌های مختلف
        self.backup_excel_files()
        self.backup_screenshots()
        self.backup_configuration_files()
        self.backup_monitoring_data()
        
        # ایجاد فایل اطلاعات
        self.create_backup_info()
        
        # ایجاد ZIP
        self.create_zip_backup()
        
        # پاک‌سازی پشتیبان‌گیری‌های قدیمی
        self.cleanup_old_backups()
        
        print("="*70)
        print("✅ FULL BACKUP COMPLETED")
        print("="*70)
    
    def restore_from_backup(self, backup_zip_path):
        """بازیابی از پشتیبان‌گیری"""
        if not os.path.exists(backup_zip_path):
            print(f"❌ Backup file not found: {backup_zip_path}")
            return
        
        try:
            with zipfile.ZipFile(backup_zip_path, 'r') as zipf:
                zipf.extractall('.')
            print(f"✅ Backup restored from: {backup_zip_path}")
        except Exception as e:
            print(f"❌ Error restoring backup: {e}")

# مثال استفاده
if __name__ == "__main__":
    backup = BackupSystem()
    backup.full_backup()
