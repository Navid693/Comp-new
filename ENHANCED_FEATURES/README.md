# 🚀 Enhanced Features for Softmenu Scraper

## 📋 **Overview**
This directory contains advanced features and enhancements for the Softmenu scraper system, including monitoring, backup, scheduling, and configuration management.

## 🎯 **Features**

### 1. 📊 **Monitoring System** (`monitoring_system.py`)
- **Product Change Detection**: Automatically detects new, removed, and modified products
- **Price Change Tracking**: Monitors price changes with configurable thresholds
- **Email Alerts**: Sends notifications for important changes
- **Detailed Reports**: Generates comprehensive change reports

### 2. 💾 **Backup System** (`backup_system.py`)
- **Automatic Backups**: Scheduled backup of all data and files
- **ZIP Compression**: Creates compressed backup files
- **Cleanup Management**: Automatically removes old backups
- **Restore Functionality**: Easy restoration from backup files

### 3. ⚙️ **Configuration Manager** (`config_manager.py`)
- **Centralized Settings**: All system settings in one place
- **Validation**: Ensures configuration integrity
- **Import/Export**: Easy configuration management
- **Default Fallbacks**: Safe defaults for all settings

### 4. 🕐 **Task Scheduler** (`scheduler.py`)
- **Automated Execution**: Runs tasks at specified intervals
- **Multiple Schedules**: Different schedules for different tasks
- **Background Processing**: Non-blocking task execution
- **Status Monitoring**: Real-time scheduler status

### 5. 🔗 **Integrated System** (`integrated_system.py`)
- **Unified Interface**: Single entry point for all features
- **Menu-Driven**: Easy-to-use command-line interface
- **Status Monitoring**: Real-time system status
- **Error Handling**: Comprehensive error management

## 🛠️ **Installation**

### Prerequisites
```bash
pip install -r requirements.txt
```

### Required Files
- `monitoring_system.py` - Product monitoring and alerts
- `backup_system.py` - Data backup and restore
- `config_manager.py` - Configuration management
- `scheduler.py` - Task scheduling
- `integrated_system.py` - Unified system interface

## 🚀 **Usage**

### **Option 1: Integrated System (Recommended)**
```bash
python integrated_system.py
```
This provides a menu-driven interface for all features.

### **Option 2: Individual Components**
```bash
# Configuration Management
python config_manager.py

# Monitoring System
python monitoring_system.py

# Backup System
python backup_system.py

# Task Scheduler
python scheduler.py
```

## ⚙️ **Configuration**

### **Default Configuration**
The system comes with sensible defaults, but you can customize:

```json
{
  "scraping": {
    "parallel_workers": 8,
    "page_timeout": 3,
    "implicit_wait": 1
  },
  "monitoring": {
    "enabled": true,
    "check_interval_hours": 24,
    "price_change_threshold": 10
  },
  "backup": {
    "enabled": true,
    "backup_interval_hours": 24,
    "keep_backups_days": 30
  }
}
```

### **Email Configuration**
To enable email alerts, configure in `config_manager.py`:

```json
{
  "email": {
    "enabled": true,
    "smtp_server": "smtp.gmail.com",
    "smtp_port": 587,
    "from_email": "your_email@gmail.com",
    "password": "your_password",
    "to_email": "admin@softmenu.ir"
  }
}
```

## 📊 **Monitoring Features**

### **Product Change Detection**
- ✅ **New Products**: Automatically detects newly added products
- ✅ **Removed Products**: Identifies products no longer available
- ✅ **Price Changes**: Tracks price fluctuations
- ✅ **Specification Changes**: Monitors product specification updates

### **Alert System**
- 📧 **Email Notifications**: Configurable email alerts
- 📄 **Detailed Reports**: Comprehensive change reports
- 📊 **Statistics**: Change statistics and trends

## 💾 **Backup Features**

### **Automatic Backups**
- 📁 **Excel Files**: All database files
- 📸 **Screenshots**: All product images
- ⚙️ **Configuration**: System settings
- 📊 **Monitoring Data**: Change history

### **Backup Management**
- 📦 **ZIP Compression**: Efficient storage
- 🗑️ **Automatic Cleanup**: Removes old backups
- 🔄 **Restore Function**: Easy data recovery

## 🕐 **Scheduling Features**

### **Automated Tasks**
- 🚀 **Scraping**: Regular product updates
- 💾 **Backup**: Scheduled data backups
- 🔍 **Monitoring**: Continuous change detection
- 🧹 **Cleanup**: Automatic file maintenance

### **Flexible Scheduling**
- ⏰ **Custom Intervals**: Configurable time intervals
- 📅 **Multiple Schedules**: Different tasks, different schedules
- 🔄 **Background Processing**: Non-blocking execution

## 📈 **Performance Benefits**

### **Automation**
- ⚡ **24/7 Operation**: Continuous monitoring
- 🤖 **Zero Manual Intervention**: Fully automated
- 📊 **Real-time Alerts**: Immediate notifications
- 💾 **Data Protection**: Automatic backups

### **Efficiency**
- 🔄 **Scheduled Execution**: Optimal resource usage
- 📦 **Compressed Storage**: Efficient backup storage
- 🧹 **Automatic Cleanup**: Maintains system performance
- ⚙️ **Centralized Config**: Easy management

## 🚨 **Troubleshooting**

### **Common Issues**
1. **Configuration Errors**: Use `config_manager.py` to validate settings
2. **Scheduler Issues**: Check system status with `integrated_system.py`
3. **Backup Failures**: Verify disk space and permissions
4. **Email Problems**: Check SMTP settings and credentials

### **Error Handling**
- ✅ **Graceful Degradation**: System continues with reduced functionality
- 📝 **Comprehensive Logging**: Detailed error logs
- 🔄 **Automatic Retry**: Failed tasks are retried
- 🛡️ **Data Protection**: Backup before major operations

## 🔮 **Future Enhancements**

### **Planned Features**
- 🌐 **Web Dashboard**: Browser-based interface
- 📱 **Mobile Notifications**: Push notifications
- 🔗 **API Integration**: REST API for external access
- 📊 **Advanced Analytics**: Trend analysis and predictions

### **Integration Possibilities**
- 🗄️ **Database Support**: PostgreSQL, MySQL integration
- ☁️ **Cloud Storage**: AWS S3, Google Drive backup
- 🔔 **Slack Integration**: Team notifications
- 📈 **Business Intelligence**: Advanced reporting

---

## 🎉 **Ready to Use!**

Your enhanced Softmenu scraper system is now ready for production use with advanced monitoring, backup, and scheduling capabilities!

### **Quick Start**
1. Install dependencies: `pip install -r requirements.txt`
2. Run integrated system: `python integrated_system.py`
3. Configure settings as needed
4. Start monitoring service
5. Enjoy automated operation!

### **Support**
For questions or issues, refer to the main README.md or check the individual component documentation.
