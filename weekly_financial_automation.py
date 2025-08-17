#!/usr/bin/env python3
"""
Weekly Financial Summary Automation
Automates weekly financial summary from Shopify orders and low-margin products,
producing an Excel report and sending it via Telegram.

Schedule: Run every Sunday at 00:00 (Kuwait timezone +3 GMT)
"""

import os
import json
import requests
import pandas as pd
from datetime import datetime, timedelta
import pytz
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
import logging
from typing import List, Dict, Any, Tuple

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('weekly_automation.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

class WeeklyFinancialAutomation:
    def __init__(self):
        # Import configuration
        try:
            import config
            self.shopify_store = config.SHOPIFY_STORE
            self.shopify_api_key = config.SHOPIFY_API_KEY
            self.shopify_api_password = config.SHOPIFY_API_PASSWORD
            self.telegram_bot_token = config.TELEGRAM_BOT_TOKEN
            self.telegram_chat_id = config.TELEGRAM_CHAT_ID
            self.timezone = pytz.timezone(config.TIMEZONE)
            self.low_margin_csv_file = config.LOW_MARGIN_CSV_FILE
            self.log_file = config.LOG_FILE
            self.shipping_adjustments = config.SHIPPING_ADJUSTMENTS
            self.commission_rate = config.COMMISSION_RATE
            self.shopify_api_version = config.SHOPIFY_API_VERSION
            self.shopify_orders_limit = config.SHOPIFY_ORDERS_LIMIT
        except ImportError:
            # Fallback to hardcoded values if config.py is not available
            self.shopify_store = "atlaslibrary.myshopify.com"
            self.shopify_api_key = os.getenv('SHOPIFY_API_KEY')
            self.shopify_api_password = os.getenv('SHOPIFY_API_PASSWORD')
            self.telegram_bot_token = os.getenv('TELEGRAM_BOT_TOKEN')
            self.telegram_chat_id = "7825590267"
            self.timezone = pytz.timezone('Asia/Kuwait')
            self.low_margin_csv_file = "low margin products_updated.csv"
            self.log_file = "weekly_automation.log"
            self.shipping_adjustments = {2.00: 1.00, 3.00: 1.50, 5.00: 1.50, 0.00: 0.00}
            self.commission_rate = 0.18
            self.shopify_api_version = "2024-04"
            self.shopify_orders_limit = 250
        
        # API endpoints
        self.shopify_orders_url = f"https://{self.shopify_store}/admin/api/{self.shopify_api_version}/orders.json"
        self.shopify_variants_url = f"https://{self.shopify_store}/admin/api/{self.shopify_api_version}/variants.json"
        
        # Load low margin products
        self.low_margin_products = self.load_low_margin_products()
        
    def load_low_margin_products(self) -> List[str]:
        """Load low margin product titles from CSV file"""
        try:
            logger.info(f"Loading low margin products from: {self.low_margin_csv_file}")
            df = pd.read_csv(self.low_margin_csv_file)
            # Extract product titles and convert to lowercase for case-insensitive matching
            titles = df['Title'].dropna().str.lower().tolist()
            logger.info(f"Loaded {len(titles)} low margin products from {self.low_margin_csv_file}")
            
            # Debug: Check for specific items
            mobile_items = [title for title in titles if 'mobile content creation' in title]
            texas_items = [title for title in titles if 'texas instruments' in title]
            logger.info(f"Found {len(mobile_items)} mobile content creation items")
            logger.info(f"Found {len(texas_items)} Texas Instruments items")
            
            return titles
        except Exception as e:
            logger.error(f"Error loading low margin products: {e}")
            return []
    
    def get_week_date_range(self) -> Tuple[str, str]:
        """Get the date range for the previous week (Sunday 00:00 to Saturday 23:59)"""
        # Get current date in Kuwait timezone
        now = datetime.now(self.timezone)
        
        # Find the most recent Sunday (0 = Monday, 6 = Sunday)
        days_since_sunday = (now.weekday() + 1) % 7
        if days_since_sunday == 0:  # Today is Sunday
            days_since_sunday = 7
        
        # Calculate start date (previous Sunday 00:00)
        start_date = now - timedelta(days=days_since_sunday)
        start_date = start_date.replace(hour=0, minute=0, second=0, microsecond=0)
        
        # Calculate end date (previous Saturday 23:59:59)
        end_date = start_date + timedelta(days=6, hours=23, minutes=59, seconds=59)
        
        # Format as ISO8601 with timezone
        start_iso = start_date.strftime('%Y-%m-%dT%H:%M:%S%z')
        end_iso = end_date.strftime('%Y-%m-%dT%H:%M:%S%z')
        
        logger.info(f"PRODUCTION DATE RANGE: {start_date.strftime('%Y-%m-%d %H:%M')} to {end_date.strftime('%Y-%m-%d %H:%M')}")
        return start_iso, end_iso
    
    def fetch_shopify_orders(self, start_date: str, end_date: str) -> List[Dict]:
        """Fetch all orders from Shopify API for the given date range"""
        orders = []
        page_info = None
        
        while True:
            # Prepare query parameters
            params = {
                'status': 'any',  # We'll filter by financial_status in processing
                'financial_status': 'any',  # Include both paid and unpaid (COD) orders
                'created_at_min': start_date,
                'created_at_max': end_date,
                'limit': self.shopify_orders_limit  # Maximum allowed by Shopify
            }
            
            if page_info:
                params['page_info'] = page_info
            
            # Make API request
            response = requests.get(
                self.shopify_orders_url,
                params=params,
                auth=(self.shopify_api_key, self.shopify_api_password),
                headers={'Content-Type': 'application/json'}
            )
            
            if response.status_code != 200:
                logger.error(f"Shopify API error: {response.status_code} - {response.text}")
                break
            
            data = response.json()
            orders.extend(data.get('orders', []))
            
            # Check for pagination
            link_header = response.headers.get('Link', '')
            if 'rel="next"' in link_header:
                # Extract next page info
                next_link = [link for link in link_header.split(',') if 'rel="next"' in link][0]
                page_info = next_link.split('page_info=')[1].split('>')[0]
            else:
                break
        
        logger.info(f"Fetched {len(orders)} orders from Shopify")
        
        # Sort orders by order number to match the expected sequence
        # Extract order number from 'name' field (e.g., '#54153' -> 54153)
        def extract_order_number(order):
            name = order.get('name', '')
            if name.startswith('#'):
                try:
                    return int(name[1:])  # Remove '#' and convert to int
                except ValueError:
                    return 0
            return 0
        
        # Sort orders by order number in descending order (newest first, matching your sequence)
        orders.sort(key=extract_order_number, reverse=True)
        logger.info(f"Sorted {len(orders)} orders by order number")
        
        return orders
    
    def get_product_variant_cost(self, product_title: str) -> float:
        """Get the actual cost of a product from the CSV file using the product title"""
        try:
            logger.info(f"Looking for cost for product: '{product_title}'")
            
            # Load the CSV file and search for matching titles
            csv_df = pd.read_csv(self.low_margin_csv_file)
            logger.info(f"Loaded CSV with {len(csv_df)} rows for cost lookup")
            
            # Search for exact matches first
            exact_matches = csv_df[csv_df['Title'].str.lower() == product_title.lower()]
            logger.info(f"Found {len(exact_matches)} exact matches for '{product_title}'")
            
            if len(exact_matches) > 0:
                cost = float(exact_matches.iloc[0]['Cost per item'])
                if cost > 0:
                    logger.info(f"Found exact cost in CSV for '{product_title}': {cost}")
                    return cost
            
            # If no exact match, try to find partial matches
            partial_matches = 0
            for _, row in csv_df.iterrows():
                csv_title = str(row['Title']).lower()
                if product_title.lower() in csv_title or csv_title in product_title.lower():
                    partial_matches += 1
                    cost = float(row['Cost per item'])
                    if cost > 0:
                        logger.info(f"Found partial match in CSV for '{product_title}': {cost}")
                        return cost
            
            logger.info(f"Found {partial_matches} partial matches for '{product_title}'")
            logger.warning(f"No cost found in CSV for '{product_title}', using 0")
            return 0.0
            
        except Exception as e:
            logger.error(f"Error fetching cost for '{product_title}': {e}")
            return 0.0
    
    def calculate_shipping_adjusted(self, shipping_original: float) -> float:
        """Calculate adjusted shipping based on business rules"""
        # Round to 2 decimal places to handle floating point precision
        shipping_rounded = round(shipping_original, 2)
        
        # Check exact matches first
        if shipping_rounded in self.shipping_adjustments:
            return self.shipping_adjustments[shipping_rounded]
        
        # Handle common variations (e.g., 3.5 should become 1.50)
        if abs(shipping_rounded - 3.5) < 0.01:  # 3.5 or close to it
            return 1.50
        elif abs(shipping_rounded - 2.0) < 0.01:  # 2.0 or close to it
            return 1.00
        elif abs(shipping_rounded - 5.0) < 0.01:  # 5.0 or close to it
            return 1.50
        elif abs(shipping_rounded - 0.0) < 0.01:  # 0.0 or close to it
            return 0.00
        
        # If no match found, return original value
        return shipping_original
    
    def process_orders(self, orders: List[Dict]) -> Tuple[List[Dict], List[Dict], Dict]:
        """Process orders and extract relevant data"""
        orders_data = []
        low_margin_sales = []
        summary_data = {
            'orders_total': 0.0,
            'low_sales_sum': 0.0,
            'low_cost_sum': 0.0,
            'low_profit_sum': 0.0
        }
        
        skipped_orders = 0
        paid_orders = 0
        unpaid_orders = 0
        for order in orders:
            try:
                # Extract order details
                order_id = order.get('id')
                order_status = order.get('financial_status', 'unknown')
                order_fulfillment_status = order.get('fulfillment_status', 'unknown')
                
                # Skip completely refunded orders, but include partially refunded orders
                if order_status == 'refunded':
                    skipped_orders += 1
                    continue
                
                # Skip voided/canceled orders (check multiple possible statuses)
                if order_fulfillment_status in ['cancelled', 'voided', 'declined']:
                    skipped_orders += 1
                    continue
                
                # Also check if order is marked as voided in other fields
                if order.get('cancelled_at') or order.get('voided_at'):
                    skipped_orders += 1
                    continue
                
                # For partially refunded orders, use net amount after refund
                # For other orders, use original subtotal
                if order_status == 'partially_refunded':
                    subtotal = float(order.get('total_price', 0))  # Net amount after refund
                else:
                    subtotal = float(order.get('subtotal_price', 0))  # Original amount
                
                # Count order types for logging
                if order_status == 'paid':
                    paid_orders += 1
                elif order_status == 'pending' or order_status == 'unpaid':
                    unpaid_orders += 1
                
                # Get shipping information - use adjusted shipping amount
                shipping_lines = order.get('shipping_lines', [])
                shipping_original = float(shipping_lines[0].get('price', 0)) if shipping_lines else 0.0
                shipping_amount = self.calculate_shipping_adjusted(shipping_original)
                
                # Calculate total (subtotal + adjusted shipping)
                order_total = subtotal + shipping_amount
                
                # Store order data
                orders_data.append({
                    'Name': order.get('name', order_id),  # Use order name (e.g., #1001) instead of ID
                    'Subtotal': subtotal,
                    'Shipping': shipping_amount,
                    'Total': order_total
                })
                
                summary_data['orders_total'] += order_total
                
                # Process line items for low margin analysis
                line_items = order.get('line_items', [])
                for item in line_items:
                    product_title = item.get('title', '').lower()
                    variant_id = item.get('variant_id')
                    quantity = int(item.get('quantity', 1))
                    price = float(item.get('price', 0))
                    sale_price = price * quantity
                    
                    # Check if this is a low margin product
                    # Fix: Check if product_title matches any low margin title (not the other way around)
                    is_low_margin = any(product_title in low_title for low_title in self.low_margin_products)
                    
                    # Debug logging
                    logger.info(f"Product: '{product_title}' - Low margin check: {is_low_margin}")
                    if is_low_margin:
                        logger.info(f"  Matched with low margin products")
                    
                    if is_low_margin:
                        # Get cost per item from CSV using product title
                        cost_per_item = self.get_product_variant_cost(product_title)
                        cost_total = cost_per_item * quantity
                        profit = sale_price - cost_total
                        
                        low_margin_sales.append({
                            'Product Title': item.get('title', ''),
                            'Quantity': quantity,
                            'Sale Price': sale_price,
                            'Cost Price': cost_total,
                            'Profit': profit
                        })
                        
                        summary_data['low_sales_sum'] += sale_price
                        summary_data['low_cost_sum'] += cost_total
                        summary_data['low_profit_sum'] += profit
                        
            except Exception as e:
                logger.error(f"Error processing order {order.get('id', 'unknown')}: {e}")
                continue
        
        logger.info(f"Processed {len(orders_data)} orders ({paid_orders} paid, {unpaid_orders} COD) and {len(low_margin_sales)} low margin items (skipped {skipped_orders} refunded/canceled orders)")
        
        # Log the first and last order numbers for verification
        if orders_data:
            first_order = orders_data[0]['Name']
            last_order = orders_data[-1]['Name']
            logger.info(f"Order sequence: {first_order} to {last_order}")
        
        return orders_data, low_margin_sales, summary_data
    
    def calculate_final_summary(self, summary_data: Dict) -> Dict:
        """Calculate final summary with commission calculations"""
        result_without_low_margin = summary_data['orders_total'] - summary_data['low_sales_sum']
        
        commission_amount = result_without_low_margin * self.commission_rate
        low_margin_commission_amount = summary_data['low_profit_sum'] * self.commission_rate
        
        final_total = commission_amount + low_margin_commission_amount
        
        return {
            **summary_data,
            'result_without_low_margin': result_without_low_margin,
            'commission_amount': commission_amount,
            'low_margin_commission_amount': low_margin_commission_amount,
            'final_total': final_total
        }
    
    def create_excel_report(self, orders_data: List[Dict], low_margin_sales: List[Dict], 
                           final_summary: Dict, start_date: str, end_date: str) -> str:
        """Create Excel report with three sheets"""
        wb = Workbook()
        
        # Remove default sheet
        wb.remove(wb.active)
        
        # Create Orders sheet
        ws_orders = wb.create_sheet("Orders")
        orders_df = pd.DataFrame(orders_data)
        
        # Add headers
        for col_num, col_name in enumerate(orders_df.columns, 1):
            cell = ws_orders.cell(row=1, column=col_num, value=col_name)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
        
        # Add data
        for row_num, row_data in enumerate(orders_df.values, 2):
            for col_num, value in enumerate(row_data, 1):
                ws_orders.cell(row=row_num, column=col_num, value=value)
        
        # Auto-adjust column widths
        for column in ws_orders.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws_orders.column_dimensions[column_letter].width = adjusted_width
        
        # Create Low Margin Sales sheet
        ws_low_margin = wb.create_sheet("Low Margin Sales")
        low_margin_df = pd.DataFrame(low_margin_sales)
        
        # Add headers
        for col_num, col_name in enumerate(low_margin_df.columns, 1):
            cell = ws_low_margin.cell(row=1, column=col_num, value=col_name)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
        
        # Add data
        for row_num, row_data in enumerate(low_margin_df.values, 2):
            for col_num, value in enumerate(row_data, 1):
                ws_low_margin.cell(row=row_num, column=col_num, value=value)
        
        # Auto-adjust column widths
        for column in ws_low_margin.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws_low_margin.column_dimensions[column_letter].width = adjusted_width
        
        # Create Summary sheet
        ws_summary = wb.create_sheet("Summary")
        
        # Add summary data
        summary_items = [
            ("Orders Total", final_summary['orders_total']),
            ("Low-Margin Sales Total", final_summary['low_sales_sum']),
            ("Low-Margin Cost Total", final_summary['low_cost_sum']),
            ("Low-Margin Profit", final_summary['low_profit_sum']),
            ("Result (Orders Total - Low Sales)", final_summary['result_without_low_margin']),
            (f"{int(self.commission_rate * 100)}% of Result", final_summary['commission_amount']),
            (f"{int(self.commission_rate * 100)}% of Low-Margin Profit", final_summary['low_margin_commission_amount']),
            ("Final Total", final_summary['final_total'])
        ]
        
        # Add headers
        ws_summary.cell(row=1, column=1, value="Metric").font = Font(bold=True)
        ws_summary.cell(row=1, column=2, value="Value").font = Font(bold=True)
        ws_summary.cell(row=1, column=1).fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
        ws_summary.cell(row=1, column=2).fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
        
        # Add data
        for row_num, (metric, value) in enumerate(summary_items, 2):
            ws_summary.cell(row=row_num, column=1, value=metric)
            ws_summary.cell(row=row_num, column=2, value=round(value, 2))
        
        # Auto-adjust column widths
        ws_summary.column_dimensions['A'].width = 30
        ws_summary.column_dimensions['B'].width = 15
        
        # Generate filename with date range
        start_date_obj = datetime.fromisoformat(start_date.replace('Z', '+00:00'))
        end_date_obj = datetime.fromisoformat(end_date.replace('Z', '+00:00'))
        
        filename = f"weekly_report_{start_date_obj.strftime('%Y-%m-%d')}_to_{end_date_obj.strftime('%Y-%m-%d')}.xlsx"
        
        # Save file
        wb.save(filename)
        logger.info(f"Excel report created: {filename}")
        
        return filename
    
    def send_telegram_report(self, filename: str, final_summary: Dict) -> bool:
        """Send the Excel report via Telegram"""
        try:
            # Create summary caption
            commission_percentage = int(self.commission_rate * 100)
            caption = f"""📊 Weekly Financial Summary Report

💰 Orders Total: KD {final_summary['orders_total']:.2f}
📦 Low-Margin Sales: KD {final_summary['low_sales_sum']:.2f}
💸 Low-Margin Cost: KD {final_summary['low_cost_sum']:.2f}
📈 Low-Margin Profit: KD {final_summary['low_profit_sum']:.2f}
🎯 Result (Orders - Low Sales): KD {final_summary['result_without_low_margin']:.2f}
💼 {commission_percentage}% Commission: KD {final_summary['commission_amount']:.2f}
💼 {commission_percentage}% Low-Margin Commission: KD {final_summary['low_margin_commission_amount']:.2f}
🏆 Final Total: KD {final_summary['final_total']:.2f}

📅 Report generated on {datetime.now(self.timezone).strftime('%Y-%m-%d %H:%M')} Kuwait time"""
            
            # Prepare file upload
            with open(filename, 'rb') as file:
                files = {'document': (filename, file, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')}
                data = {
                    'chat_id': self.telegram_chat_id,
                    'caption': caption
                }
                
                response = requests.post(
                    f"https://api.telegram.org/bot{self.telegram_bot_token}/sendDocument",
                    files=files,
                    data=data
                )
            
            if response.status_code == 200:
                logger.info("Report sent successfully via Telegram")
                return True
            else:
                logger.error(f"Telegram API error: {response.status_code} - {response.text}")
                return False
                
        except Exception as e:
            logger.error(f"Error sending Telegram report: {e}")
            return False
    
    def run_automation(self):
        """Main automation workflow"""
        try:
            logger.info("Starting weekly financial automation...")
            
            # Get date range for previous week
            start_date, end_date = self.get_week_date_range()
            
            # Fetch orders from Shopify
            orders = self.fetch_shopify_orders(start_date, end_date)
            
            if not orders:
                logger.warning("No orders found for the specified date range")
                return
            
            # Process orders and extract data
            orders_data, low_margin_sales, summary_data = self.process_orders(orders)
            
            # Calculate final summary
            final_summary = self.calculate_final_summary(summary_data)
            
            # Create Excel report
            filename = self.create_excel_report(orders_data, low_margin_sales, final_summary, start_date, end_date)
            
            # Send via Telegram
            telegram_success = self.send_telegram_report(filename, final_summary)
            
            if telegram_success:
                logger.info("Weekly financial automation completed successfully!")
            else:
                logger.error("Automation completed but failed to send Telegram report")
                
        except Exception as e:
            logger.error(f"Automation failed: {e}")
            raise

def main():
    """Main entry point"""
    automation = WeeklyFinancialAutomation()
    automation.run_automation()

if __name__ == "__main__":
    main()
