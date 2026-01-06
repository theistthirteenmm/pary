#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
استخراج کامل شرکت‌های ITPNews
ساختار مرتب با پوشه‌بندی جداگانه برای هر فیلد
"""

import sys
import subprocess
import os
import time

# نصب پکیج‌های مورد نیاز
def install_packages():
    packages = ['requests', 'beautifulsoup4', 'pandas', 'openpyxl', 'Pillow', 'pytesseract']
    for package in packages:
        try:
            if package == 'beautifulsoup4':
                import bs4
            elif package == 'Pillow':
                import PIL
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

# OCR setup
try:
    from PIL import Image
    import pytesseract
    
    # تنظیم مسیر tesseract برای Windows
    tesseract_path = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
    if os.path.exists(tesseract_path):
        pytesseract.pytesseract.tesseract_cmd = tesseract_path
    
    OCR_AVAILABLE = True
    print("✅ OCR فعال است")
except ImportError:
    OCR_AVAILABLE = False
    print("⚠️ OCR غیرفعال")

class ITPNewsExtractor:
    def __init__(self, category_id):
        self.category_id = category_id
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
        })
        
        # ساختار پوشه اصلی
        self.base_dir = f"ITPNews_Category_{category_id}"
        
        # ایجاد پوشه اصلی
        if not os.path.exists(self.base_dir):
            os.makedirs(self.base_dir)
        
        # فیلدهای مورد نظر
        self.fields = {
            "کد شرکت در ITPNews": "company_code",
            "نام شرکت": "company_name", 
            "نام مدیر عامل": "manager_name",
            "محصولات": "products",
            "شماره تماس": "phone",
            "آدرس": "address",
            "ایمیل": "email",
            "وب سایت": "website"
        }
    
    def create_company_directory(self, company_row, company_name):
        """ایجاد پوشه مخصوص یک شرکت"""
        # پاک‌سازی نام شرکت برای استفاده در نام پوشه
        safe_name = self.clean_filename(company_name)
        company_dir = os.path.join(self.base_dir, f"Company_{company_row:03d}_{safe_name}")
        
        if not os.path.exists(company_dir):
            os.makedirs(company_dir)
        
        return company_dir
    
    def clean_filename(self, filename):
        """پاک‌سازی نام فایل از کاراکترهای غیرمجاز"""
        # حذف کاراکترهای غیرمجاز
        import re
        filename = re.sub(r'[<>:"/\\|?*]', '_', filename)
        # محدود کردن طول
        if len(filename) > 50:
            filename = filename[:50]
        return filename.strip()
    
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
                
                # لینک کامل - بدون encoding اضافی
                full_link = href if href.startswith('http') else "https://itpnews.com" + href
                
                # اگر لینک قبلاً encoded هست، decode کن
                import urllib.parse
                if '%' in full_link:
                    # قبلاً encoded هست
                    pass
                else:
                    # نیاز به encoding ندارد
                    pass
                
                companies.append({
                    "row": i,
                    "name": company_name,
                    "detail_link": full_link
                })
            
            print(f"✅ {len(companies)} شرکت پیدا شد")
            return companies
            
        except Exception as e:
            print(f"❌ خطا: {e}")
            return []
    
    def download_image(self, image_url, filename, directory):
        """دانلود تصویر"""
        try:
            if not image_url.startswith('http'):
                image_url = "https://itpnews.com" + image_url
            
            response = self.session.get(image_url, timeout=10)
            if response.status_code == 200:
                filepath = os.path.join(directory, filename)
                with open(filepath, 'wb') as f:
                    f.write(response.content)
                return filepath
            return None
        except Exception as e:
            print(f"      ❌ خطا در دانلود: {e}")
            return None
    
    def extract_text_with_ocr(self, image_path):
        """استخراج متن با OCR"""
        if not OCR_AVAILABLE:
            return "OCR در دسترس نیست"
        
        try:
            image = Image.open(image_path)
            
            # تنظیمات OCR
            try:
                # فارسی + انگلیسی
                text = pytesseract.image_to_string(image, lang='fas+eng', config='--psm 6')
            except:
                try:
                    # فقط انگلیسی
                    text = pytesseract.image_to_string(image, config='--psm 6')
                except:
                    return "خطا در OCR"
            
            # پاک‌سازی متن
            text = text.strip()
            import re
            text = re.sub(r'\s+', ' ', text)
            
            return text if text else "متن خوانده نشد"
            
        except Exception as e:
            return f"خطا: {str(e)}"
    
    def extract_company_details(self, company_info):
        """استخراج جزئیات یک شرکت"""
        row = company_info["row"]
        name = company_info["name"]
        detail_link = company_info["detail_link"]
        
        print(f"\n[{row}] {name[:50]}...")
        
        # ایجاد پوشه مخصوص این شرکت
        company_dir = self.create_company_directory(row, name)
        print(f"  📁 پوشه شرکت: {os.path.basename(company_dir)}")
        
        try:
            detail_response = self.session.get(detail_link, timeout=15)
            
            # بررسی دسترسی
            if "مدیر مسئول و صاحب امتیاز" in detail_response.text or len(detail_response.text) < 5000:
                print("  ❌ صفحه جزئیات در دسترس نیست")
                return self.create_empty_record(row, name, detail_link, "صفحه غیرقابل دسترس")
            
            print("  ✅ دسترسی موفق - استخراج فیلدها...")
            
            soup = BeautifulSoup(detail_response.text, "html.parser")
            
            company_data = {
                "ردیف": row,
                "نام شرکت": name,
                "لینک جزئیات": detail_link,
                "پوشه شرکت": os.path.basename(company_dir)
            }
            
            # استخراج هر فیلد
            for field_name, field_key in self.fields.items():
                print(f"    🔍 {field_name}...")
                
                # اگر فیلد "نام شرکت" است، از نام استخراج شده استفاده کن
                if field_name == "نام شرکت":
                    company_data[field_name] = name
                    company_data[f"{field_name} - فایل تصویر"] = "از لیست استخراج شد"
                    print(f"      ✅ نام شرکت: {name}")
                    continue
                
                # پیدا کردن h4 با این متن
                h4_element = soup.find("h4", string=field_name)
                if not h4_element:
                    h4_element = soup.find("h4", string=lambda text: text and field_name in text)
                
                if h4_element:
                    # پیدا کردن li والد
                    li_parent = h4_element.find_parent("li")
                    if li_parent:
                        # پیدا کردن img
                        img_tag = li_parent.find("img")
                        if img_tag:
                            img_src = img_tag.get("src")
                            if img_src:
                                # نام فایل تصویر
                                image_filename = f"{field_key}.jpg"
                                
                                print(f"      📷 دانلود تصویر...")
                                image_path = self.download_image(img_src, image_filename, company_dir)
                                
                                if image_path:
                                    if OCR_AVAILABLE:
                                        print(f"      🔍 OCR...")
                                        extracted_text = self.extract_text_with_ocr(image_path)
                                        
                                        if "خطا" not in extracted_text and extracted_text != "متن خوانده نشد":
                                            company_data[field_name] = extracted_text
                                            company_data[f"{field_name} - فایل تصویر"] = image_filename
                                            print(f"      ✅ متن: {extracted_text[:30]}...")
                                        else:
                                            company_data[field_name] = f"OCR ناموفق"
                                            company_data[f"{field_name} - فایل تصویر"] = image_filename
                                            print(f"      ⚠️ OCR ناموفق - تصویر ذخیره شد")
                                    else:
                                        company_data[field_name] = "OCR غیرفعال"
                                        company_data[f"{field_name} - فایل تصویر"] = image_filename
                                        print(f"      ✅ تصویر ذخیره شد")
                                else:
                                    company_data[field_name] = f"خطا در دانلود"
                                    company_data[f"{field_name} - فایل تصویر"] = "دانلود نشد"
                            else:
                                company_data[field_name] = "آدرس تصویر پیدا نشد"
                                company_data[f"{field_name} - فایل تصویر"] = "ندارد"
                        else:
                            company_data[field_name] = "تصویر پیدا نشد"
                            company_data[f"{field_name} - فایل تصویر"] = "ندارد"
                    else:
                        company_data[field_name] = "المان والد پیدا نشد"
                        company_data[f"{field_name} - فایل تصویر"] = "ندارد"
                else:
                    company_data[field_name] = "فیلد پیدا نشد"
                    company_data[f"{field_name} - فایل تصویر"] = "ندارد"
            
            company_data["وضعیت"] = "استخراج موفق"
            return company_data
            
        except Exception as e:
            print(f"  ❌ خطا: {e}")
            return self.create_empty_record(row, name, detail_link, f"خطا: {str(e)}")
    
    def create_empty_record(self, row, name, link, status):
        """ایجاد رکورد خالی برای شرکت‌های غیرقابل دسترس"""
        record = {
            "ردیف": row,
            "نام شرکت": name,  # نام شرکت از لیست
            "لینک جزئیات": link,
            "پوشه شرکت": "ایجاد نشد"
        }
        
        for field_name in self.fields.keys():
            if field_name == "نام شرکت":
                record[field_name] = name  # نام شرکت از لیست
                record[f"{field_name} - فایل تصویر"] = "از لیست استخراج شد"
            else:
                record[field_name] = "در دسترس نیست"
                record[f"{field_name} - فایل تصویر"] = "ندارد"
        
        record["وضعیت"] = status
        return record
    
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
        successful = len([d for d in companies_data if d["وضعیت"] == "استخراج موفق"])
        accessible = len([d for d in companies_data if d["وضعیت"] != "صفحه غیرقابل دسترس"])
        
        print(f"\n📊 خلاصه نتایج:")
        print(f"   📝 کل شرکت‌ها: {total}")
        print(f"   🌐 قابل دسترس: {accessible}")
        print(f"   ✅ استخراج موفق: {successful}")
        print(f"   📁 پوشه اصلی: {self.base_dir}")
        
        # شمارش پوشه‌های شرکت‌ها
        company_dirs = [d for d in os.listdir(self.base_dir) if os.path.isdir(os.path.join(self.base_dir, d)) and d.startswith("Company_")]
        print(f"   🏢 پوشه‌های شرکت: {len(company_dirs)}")
        
        # شمارش کل تصاویر
        total_images = 0
        for company_dir in company_dirs:
            company_path = os.path.join(self.base_dir, company_dir)
            images = [f for f in os.listdir(company_path) if f.endswith('.jpg')]
            total_images += len(images)
        
        print(f"   🖼️ کل تصاویر دانلود شده: {total_images}")
        
        # نمایش نمونه پوشه‌ها
        if company_dirs:
            print(f"\n📂 نمونه پوشه‌های شرکت:")
            for company_dir in company_dirs[:3]:
                company_path = os.path.join(self.base_dir, company_dir)
                images = [f for f in os.listdir(company_path) if f.endswith('.jpg')]
                print(f"   📁 {company_dir}: {len(images)} تصویر")
    
    def extract_all(self, test_limit=None):
        """استخراج کامل"""
        print(f"🚀 شروع استخراج دسته {self.category_id}")
        print("=" * 60)
        
        # دریافت لیست شرکت‌ها
        companies = self.get_companies_list()
        
        if not companies:
            print("❌ هیچ شرکتی پیدا نشد!")
            return
        
        # محدود کردن برای تست
        if test_limit:
            companies = companies[:test_limit]
            print(f"🔬 حالت تست: فقط {test_limit} شرکت اول")
        
        print(f"📋 شروع استخراج {len(companies)} شرکت...")
        print("=" * 60)
        
        all_data = []
        
        for company in companies:
            company_data = self.extract_company_details(company)
            all_data.append(company_data)
            
            # فاصله بین درخواست‌ها
            time.sleep(1)
        
        # ذخیره در Excel
        excel_file = self.save_to_excel(all_data)
        
        # نمایش خلاصه
        self.print_summary(all_data)
        
        return excel_file

def main():
    print("🎯 استخراج کامل شرکت‌های ITPNews")
    print("=" * 50)
    print("ویژگی‌ها:")
    print("• پوشه جداگانه برای هر شرکت")
    print("• تصاویر فیلدها در پوشه شرکت")
    print("• OCR برای استخراج متن")
    print("• فایل Excel کامل با لینک تصاویر")
    print("=" * 50)
    
    try:
        category = input("\nشماره دسته (مثل 55): ").strip()
        
        if not category.isdigit():
            print("❌ فقط عدد وارد کنید!")
            return
        
        test = input("حالت تست؟ فقط 2 شرکت اول (y/n): ").strip().lower()
        limit = 2 if test == 'y' else None
        
        # شروع استخراج
        extractor = ITPNewsExtractor(category)
        excel_file = extractor.extract_all(limit)
        
        if excel_file:
            print(f"\n🎉 استخراج کامل شد!")
            print(f"📄 فایل Excel: {excel_file}")
        
    except KeyboardInterrupt:
        print("\n⏹️ عملیات متوقف شد")
    except Exception as e:
        print(f"❌ خطای کلی: {e}")

if __name__ == "__main__":
    main()