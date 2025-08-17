# Weekly Financial Automation - Production Deployment

This automation generates weekly financial summaries from Shopify orders and low-margin products, producing Excel reports and sending them via Telegram.

## 🚀 Quick Start

### Prerequisites
- Docker and Docker Compose installed
- Digital Ocean droplet (or any Linux server)
- Shopify API credentials
- Telegram bot token and chat ID

### 1. Clone/Upload Files
Upload all files to your Digital Ocean droplet, including:
- `weekly_financial_automation.py` - Main automation script
- `low margin products_updated.csv` - Product cost data
- `Dockerfile` - Container configuration
- `docker-compose.yml` - Service orchestration
- `deploy.sh` - Deployment script

### 2. Configure Environment
```bash
# Copy example environment file
cp env.example .env

# Edit with your actual credentials
nano .env
```

Required environment variables:
- `SHOPIFY_API_KEY` - Your Shopify API key
- `SHOPIFY_API_PASSWORD` - Your Shopify API password
- `TELEGRAM_BOT_TOKEN` - Your Telegram bot token
- `TELEGRAM_CHAT_ID` - Your Telegram chat ID

### 3. Deploy
```bash
# Make deploy script executable
chmod +x deploy.sh

# Run deployment
./deploy.sh
```

## 📋 What Gets Deployed

### Services
- **weekly-automation**: Main Python automation container
- **cron**: Scheduling service (runs every Sunday at 00:00 Kuwait time)

### Volumes
- `./logs` → Container logs directory
- `./reports` → Generated Excel reports
- `./low margin products_updated.csv` → Product cost data (read-only)

## ⏰ Scheduling

The automation runs automatically every **Sunday at 00:00 Kuwait time** (Saturday 21:00 UTC).

## 📊 Output

### Excel Report
Generated weekly with three sheets:
1. **Orders**: Order details with adjusted shipping
2. **Low Margin Sales**: Low-margin product analysis
3. **Summary**: Financial calculations and 18% commission

### Telegram
- Excel report sent as document
- Summary caption with key figures
- Automatic delivery to specified chat

## 🔧 Management Commands

```bash
# View logs
docker-compose logs -f weekly-automation

# Test manually
docker exec weekly-financial-automation python weekly_financial_automation.py

# Restart services
docker-compose restart

# Stop services
docker-compose down

# Update and redeploy
docker-compose down
docker-compose build --no-cache
docker-compose up -d
```

## 📁 File Structure
```
.
├── weekly_financial_automation.py    # Main automation script
├── low margin products_updated.csv   # Product cost data
├── Dockerfile                        # Container configuration
├── docker-compose.yml               # Service orchestration
├── requirements.txt                 # Python dependencies
├── deploy.sh                       # Deployment script
├── crontab                         # Scheduling configuration
├── logs/                           # Application logs
└── reports/                        # Generated Excel reports
```

## 🚨 Troubleshooting

### Common Issues
1. **CSV file not found**: Ensure `low margin products_updated.csv` is in the project directory
2. **API errors**: Check Shopify API credentials and permissions
3. **Telegram errors**: Verify bot token and chat ID
4. **Timezone issues**: Container uses Asia/Kuwait timezone

### Logs
```bash
# View application logs
docker-compose logs weekly-automation

# View cron logs
docker-compose logs cron

# View system logs
docker system logs
```

## 🔒 Security Notes

- API credentials stored in `.env` file (never commit to version control)
- Container runs as non-root user
- CSV file mounted as read-only
- Network isolated using Docker networks

## 📞 Support

For issues or questions:
1. Check logs: `docker-compose logs weekly-automation`
2. Verify configuration in `.env` file
3. Test manually: `docker exec weekly-financial-automation python weekly_financial_automation.py`

## 🎯 Production Checklist

- [ ] Environment variables configured in `.env`
- [ ] CSV file uploaded and accessible
- [ ] Docker services running: `docker-compose ps`
- [ ] Manual test successful
- [ ] Logs directory writable
- [ ] Reports directory accessible
- [ ] Cron service running
- [ ] Timezone set to Asia/Kuwait
