import json
import os
import jdatetime
from datetime import datetime

class ConfigManager:
    """مدیریت تنظیمات سیستم"""
    
    def __init__(self):
        self.config_file = "softmenu_config.json"
        self.default_config = self.get_default_config()
        self.config = self.load_config()
    
    def get_default_config(self):
        """تنظیمات پیش‌فرض سیستم"""
        return {
            "scraping": {
                "parallel_workers": 8,
                "page_timeout": 3,
                "implicit_wait": 1,
                "screenshot_timeout": 5,
                "retry_attempts": 3,
                "delay_between_requests": 0.5
            },
            "monitoring": {
                "enabled": True,
                "check_interval_hours": 24,
                "price_change_threshold": 10,
                "alert_on_new_products": True,
                "alert_on_removed_products": True,
                "alert_on_price_changes": True
            },
            "backup": {
                "enabled": True,
                "backup_interval_hours": 24,
                "keep_backups_days": 30,
                "backup_screenshots": True,
                "backup_excel_files": True,
                "backup_monitoring_data": True,
                "create_zip_backup": True
            },
            "email": {
                "enabled": False,
                "smtp_server": "smtp.gmail.com",
                "smtp_port": 587,
                "from_email": "",
                "password": "",
                "to_email": "",
                "send_on_new_products": True,
                "send_on_price_changes": True,
                "send_daily_report": False
            },
            "excel": {
                "auto_fit_columns": True,
                "auto_fit_rows": True,
                "center_alignment": True,
                "header_color": "366092",
                "header_text_color": "FFFFFF",
                "wrap_text": True,
                "max_column_width": 50,
                "max_row_height": 200
            },
            "screenshots": {
                "enabled": True,
                "max_width": 200,
                "max_height": 150,
                "quality": 95,
                "format": "PNG",
                "organize_by_category": True,
                "include_timestamp": True
            },
            "logging": {
                "enabled": True,
                "level": "INFO",
                "log_to_file": True,
                "log_to_console": True,
                "max_log_size_mb": 10,
                "backup_count": 5
            },
            "performance": {
                "disable_images": True,
                "disable_css": True,
                "disable_javascript": True,
                "disable_plugins": True,
                "disable_extensions": True,
                "headless_mode": True,
                "memory_optimization": True
            },
            "sitemap": {
                "auto_update": False,
                "update_interval_hours": 168,  # 1 week
                "validate_urls": True,
                "timeout_per_url": 10
            },
            "data_processing": {
                "validate_product_data": True,
                "clean_specifications": True,
                "standardize_prices": True,
                "remove_duplicates": True,
                "sort_by_category": True
            }
        }
    
    def load_config(self):
        """بارگذاری تنظیمات از فایل"""
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    loaded_config = json.load(f)
                
                # ادغام با تنظیمات پیش‌فرض
                config = self.merge_configs(self.default_config, loaded_config)
                print(f"✅ Configuration loaded from {self.config_file}")
                return config
            except Exception as e:
                print(f"❌ Error loading config: {e}")
                print("🔄 Using default configuration")
                return self.default_config.copy()
        else:
            print("ℹ️  No config file found, using default configuration")
            return self.default_config.copy()
    
    def merge_configs(self, default, loaded):
        """ادغام تنظیمات پیش‌فرض با تنظیمات بارگذاری شده"""
        merged = default.copy()
        
        for key, value in loaded.items():
            if key in merged:
                if isinstance(value, dict) and isinstance(merged[key], dict):
                    merged[key] = self.merge_configs(merged[key], value)
                else:
                    merged[key] = value
            else:
                merged[key] = value
        
        return merged
    
    def save_config(self):
        """ذخیره تنظیمات در فایل"""
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, ensure_ascii=False, indent=2)
            print(f"✅ Configuration saved to {self.config_file}")
        except Exception as e:
            print(f"❌ Error saving config: {e}")
    
    def get(self, key_path, default=None):
        """دریافت مقدار تنظیمات با مسیر کلید"""
        keys = key_path.split('.')
        value = self.config
        
        try:
            for key in keys:
                value = value[key]
            return value
        except (KeyError, TypeError):
            return default
    
    def set(self, key_path, value):
        """تنظیم مقدار با مسیر کلید"""
        keys = key_path.split('.')
        config = self.config
        
        for key in keys[:-1]:
            if key not in config:
                config[key] = {}
            config = config[key]
        
        config[keys[-1]] = value
    
    def update_section(self, section, updates):
        """به‌روزرسانی بخشی از تنظیمات"""
        if section in self.config:
            self.config[section].update(updates)
        else:
            self.config[section] = updates
    
    def reset_to_default(self):
        """بازگردانی به تنظیمات پیش‌فرض"""
        self.config = self.default_config.copy()
        print("🔄 Configuration reset to default")
    
    def validate_config(self):
        """اعتبارسنجی تنظیمات"""
        errors = []
        
        # اعتبارسنجی تنظیمات scraping
        scraping = self.config.get('scraping', {})
        if scraping.get('parallel_workers', 0) < 1:
            errors.append("parallel_workers must be at least 1")
        if scraping.get('page_timeout', 0) < 1:
            errors.append("page_timeout must be at least 1")
        
        # اعتبارسنجی تنظیمات email
        email = self.config.get('email', {})
        if email.get('enabled', False):
            if not email.get('from_email'):
                errors.append("from_email is required when email is enabled")
            if not email.get('to_email'):
                errors.append("to_email is required when email is enabled")
        
        # اعتبارسنجی تنظیمات backup
        backup = self.config.get('backup', {})
        if backup.get('keep_backups_days', 0) < 1:
            errors.append("keep_backups_days must be at least 1")
        
        if errors:
            print("❌ Configuration validation errors:")
            for error in errors:
                print(f"   • {error}")
            return False
        else:
            print("✅ Configuration validation passed")
            return True
    
    def export_config(self, export_file=None):
        """صادرات تنظیمات به فایل"""
        if not export_file:
            today = jdatetime.date.today()
            export_file = f"config_export_{today.strftime('%Y-%m-%d')}.json"
        
        try:
            with open(export_file, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, ensure_ascii=False, indent=2)
            print(f"📤 Configuration exported to {export_file}")
        except Exception as e:
            print(f"❌ Error exporting config: {e}")
    
    def import_config(self, import_file):
        """واردات تنظیمات از فایل"""
        if not os.path.exists(import_file):
            print(f"❌ Import file not found: {import_file}")
            return False
        
        try:
            with open(import_file, 'r', encoding='utf-8') as f:
                imported_config = json.load(f)
            
            self.config = self.merge_configs(self.default_config, imported_config)
            print(f"📥 Configuration imported from {import_file}")
            return True
        except Exception as e:
            print(f"❌ Error importing config: {e}")
            return False
    
    def get_config_summary(self):
        """دریافت خلاصه تنظیمات"""
        summary = {
            'scraping_workers': self.get('scraping.parallel_workers'),
            'monitoring_enabled': self.get('monitoring.enabled'),
            'backup_enabled': self.get('backup.enabled'),
            'email_enabled': self.get('email.enabled'),
            'screenshots_enabled': self.get('screenshots.enabled'),
            'logging_enabled': self.get('logging.enabled')
        }
        return summary
    
    def print_config_summary(self):
        """چاپ خلاصه تنظیمات"""
        summary = self.get_config_summary()
        
        print("="*50)
        print("📋 CONFIGURATION SUMMARY")
        print("="*50)
        print(f"🔧 Scraping Workers: {summary['scraping_workers']}")
        print(f"🔍 Monitoring: {'✅ Enabled' if summary['monitoring_enabled'] else '❌ Disabled'}")
        print(f"💾 Backup: {'✅ Enabled' if summary['backup_enabled'] else '❌ Disabled'}")
        print(f"📧 Email Alerts: {'✅ Enabled' if summary['email_enabled'] else '❌ Disabled'}")
        print(f"📸 Screenshots: {'✅ Enabled' if summary['screenshots_enabled'] else '❌ Disabled'}")
        print(f"📝 Logging: {'✅ Enabled' if summary['logging_enabled'] else '❌ Disabled'}")
        print("="*50)

# مثال استفاده
if __name__ == "__main__":
    config = ConfigManager()
    
    # نمایش خلاصه تنظیمات
    config.print_config_summary()
    
    # تغییر تنظیمات
    config.set('scraping.parallel_workers', 12)
    config.set('monitoring.price_change_threshold', 15)
    
    # ذخیره تنظیمات
    config.save_config()
    
    # اعتبارسنجی
    config.validate_config()
