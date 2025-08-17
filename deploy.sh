#!/bin/bash

echo "🚀 Deploying Weekly Financial Automation to Production"

# Check if Docker is running
if ! docker info > /dev/null 2>&1; then
    echo "❌ Docker is not running. Please start Docker first."
    exit 1
fi

# Create necessary directories
echo "📁 Creating directories..."
mkdir -p logs reports

# Check if .env file exists
if [ ! -f .env ]; then
    echo "⚠️  .env file not found. Creating from example..."
    cp env.example .env
    echo "📝 Please edit .env file with your actual credentials before continuing."
    echo "🔑 Required: Shopify API keys, Telegram bot token, and chat ID"
    read -p "Press Enter after updating .env file..."
fi

# Check if CSV file exists
if [ ! -f "low margin products_updated.csv" ]; then
    echo "❌ low margin products_updated.csv not found!"
    echo "Please ensure the CSV file is in the current directory."
    exit 1
fi

# Build and start services
echo "🔨 Building Docker image..."
docker-compose build

echo "🚀 Starting services..."
docker-compose up -d

# Check if services are running
echo "🔍 Checking service status..."
sleep 5
docker-compose ps

echo "✅ Deployment complete!"
echo ""
echo "📋 Next steps:"
echo "1. Check logs: docker-compose logs -f weekly-automation"
echo "2. Test manually: docker exec weekly-financial-automation python weekly_financial_automation.py"
echo "3. View reports in ./reports directory"
echo "4. Check logs in ./logs directory"
echo ""
echo "⏰ The automation will run automatically every Sunday at 00:00 Kuwait time"
echo "📱 Reports will be sent to your Telegram chat"
