#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
استخراج ساده لیست شرکت‌ها بدون دسترسی به صفحات جزئیات
"""

import sys
import subprocess
import os
import time

# نصب پکیج‌های مورد نیاز
def install_packages():
    packages = ['requests', 'beautifulsoup4', 'pandas', 'openpyxl']
    for package in packages:
        try:
            if package == 'beautifulsoup4':
                import bs4
            else:
                __import__(package.replace('-', '_'))
        except ImportError:
            print(f"📦 نصب {package}...")
            try:
                subprocess.check_call([sys.executable, "-m", "pip", "install", package])
                print(f"✅ {package} نصب شد")
            except:
                print(f"⚠️ نصب {package} ناموفق")

install_packages()

import requests
from bs4 import BeautifulSoup
import pandas as pd

class SimpleListExtractor:
    def __init__(self, category_id):
        self.category_id = category_id
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
        })
        
        # ساختار پوشه اصلی
        self.base_dir = f"ITPNews_Category_{category_id}"
        
        if not os.path.exists(self.base_dir):
            os.makedirs(self.base_dir)
    
    def clean_filename(self, filename):
        """پاک‌سازی نام فایل از کاراکترهای غیرمجاز"""
        import re
        filename = re.sub(r'[<>:"/\\|?*]', '_', filename)
        if len(filename) > 50:
            filename = filename[:50]
        return filename.strip()
    
    def create_company_directory(self, company_row, company_name):
        """ایجاد پوشه مخصوص یک شرکت"""
        safe_name = self.clean_filename(company_name)
        company_dir = os.path.join(self.base_dir, f"Company_{company_row:03d}_{safe_name}")
        
        if not os.path.exists(company_dir):
            os.makedirs(company_dir)
        
        return company_dir
    
    def get_companies_list(self):
        """دریافت لیست شرکت‌های دسته"""
        url = f"https://itpnews.com/companies/show/{self.category_id}"
        
        try:
            print(f"🔍 دریافت لیست شرکت‌های دسته {self.category_id}...")
            r = self.session.get(url, timeout=15)
            
            if len(r.text) < 1000:
                print("❌ دسته خالی یا نامعتبر")
                return []
            
            soup = BeautifulSoup(r.text, "html.parser")
            links = soup.find_all("a", string="اطلاعات بیشتر")
            
            if not links:
                print("❌ هیچ شرکتی پیدا نشد!")
                return []
            
            companies = []
            
            for i, link in enumerate(links, 1):
                href = link.get("href")
                if not href or "/companies/details/" not in href:
                    continue
                
                # نام شرکت
                parent = link.find_parent()
                company_name = "نامشخص"
                
                if parent:
                    text = parent.get_text(strip=True)
                    lines = [line.strip() for line in text.split('\n') if line.strip()]
                    if lines:
                        company_name = lines[0].replace("اطلاعات بیشتر", "").strip()
                
                # لینک کامل
                full_link = href if href.startswith('http') else "https://itpnews.com" + href
                
                # ایجاد پوشه شرکت
                company_dir = self.create_company_directory(i, company_name)
                
                companies.append({
                    "ردیف": i,
                    "نام شرکت": company_name,
                    "لینک جزئیات": full_link,
                    "پوشه شرکت": os.path.basename(company_dir),
                    "وضعیت": "لیست شده - صفحه جزئیات غیرقابل دسترس",
                    "کد شرکت در ITPNews": "غیرقابل دسترس",
                    "نام مدیر عامل": "غیرقابل دسترس",
                    "محصولات": "غیرقابل دسترس",
                    "شماره تماس": "غیرقابل دسترس",
                    "آدرس": "غیرقابل دسترس",
                    "ایمیل": "غیرقابل دسترس",
                    "وب سایت": "غیرقابل دسترس"
                })
                
                print(f"  [{i:2d}] {company_name[:60]}...")
            
            print(f"✅ {len(companies)} شرکت پیدا شد")
            return companies
            
        except Exception as e:
            print(f"❌ خطا: {e}")
            return []
    
    def save_to_excel(self, companies_data):
        """ذخیره در فایل Excel"""
        if not companies_data:
            print("❌ هیچ داده‌ای برای ذخیره وجود ندارد!")
            return
        
        df = pd.DataFrame(companies_data)
        excel_file = os.path.join(self.base_dir, f"Companies_Category_{self.category_id}.xlsx")
        df.to_excel(excel_file, index=False, engine='openpyxl')
        
        print(f"\n✅ فایل Excel ساخته شد: {excel_file}")
        return excel_file
    
    def print_summary(self, companies_data):
        """نمایش خلاصه نتایج"""
        if not companies_data:
            return
        
        total = len(companies_data)
        
        print(f"\n📊 خلاصه نتایج:")
        print(f"   📝 کل شرکت‌ها: {total}")
        print(f"   📁 پوشه اصلی: {self.base_dir}")
        
        # شمارش پوشه‌های شرکت‌ها
        company_dirs = [d for d in os.listdir(self.base_dir) if os.path.isdir(os.path.join(self.base_dir, d)) and d.startswith("Company_")]
        print(f"   🏢 پوشه‌های شرکت: {len(company_dirs)}")
        
        # نمایش نمونه شرکت‌ها
        print(f"\n📋 نمونه شرکت‌ها:")
        for i, company in enumerate(companies_data[:10], 1):
            print(f"   {i:2d}. {company['نام شرکت']}")
        
        if total > 10:
            print(f"   ... و {total - 10} شرکت دیگر")
    
    def extract_all(self):
        """استخراج کامل لیست"""
        print(f"🚀 شروع استخراج لیست دسته {self.category_id}")
        print("=" * 60)
        
        # دریافت لیست شرکت‌ها
        companies = self.get_companies_list()
        
        if not companies:
            print("❌ هیچ شرکتی پیدا نشد!")
            return
        
        # ذخیره در Excel
        excel_file = self.save_to_excel(companies)
        
        # نمایش خلاصه
        self.print_summary(companies)
        
        return excel_file

def main():
    print("📋 استخراج لیست شرکت‌های ITPNews")
    print("=" * 50)
    print("ویژگی‌ها:")
    print("• استخراج فقط لیست شرکت‌ها")
    print("• ایجاد پوشه برای هر شرکت")
    print("• فایل Excel با اطلاعات پایه")
    print("• بدون دسترسی به صفحات جزئیات")
    print("=" * 50)
    
    try:
        category = input("\nشماره دسته (مثل 55): ").strip()
        
        if not category.isdigit():
            print("❌ فقط عدد وارد کنید!")
            return
        
        # شروع استخراج
        extractor = SimpleListExtractor(category)
        excel_file = extractor.extract_all()
        
        if excel_file:
            print(f"\n🎉 استخراج لیست کامل شد!")
            print(f"📄 فایل Excel: {excel_file}")
            print(f"\n💡 نکته: صفحات جزئیات شرکت‌ها قابل دسترس نیستند")
            print(f"   ولی لیست کامل شرکت‌ها و پوشه‌هایشان ایجاد شده است.")
        
    except KeyboardInterrupt:
        print("\n⏹️ عملیات متوقف شد")
    except Exception as e:
        print(f"❌ خطای کلی: {e}")

if __name__ == "__main__":
    main()