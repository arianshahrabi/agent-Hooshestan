#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Product-Focused Site Scraper (GUI)
Author: You
Purpose:
 - Enter a site and a *product/part number* (e.g., "C9300-24T-E")
 - Optionally add a brand keyword (e.g., "cisco") to narrow down
 - Crawl within the site; prioritize pages that match product string (URL/title/text)
 - Extract contact info and prices; compute min/max overall
 - Export 2 sheets (Pages & Sellers) to Excel (+ CSV of Sellers)
Notes:
 - Does NOT bypass logins/captchas/paywalls. Best-effort HTML extraction only.
 - For pages that render via JS, results may be partial.
"""

import re
import time
import math
import queue
import json
import threading
import urllib.parse as up
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
from collections import defaultdict, deque

import requests
from bs4 import BeautifulSoup
import pandas as pd
import tldextract
import urllib.robotparser as robotparser

HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"}

# Price & contacts
PRICE_TOKEN = r'(?:تومان|ریال|Rial|IRT|﷼)'
PRICE_NUM = r'(?:\d{1,3}(?:[,\u066C]\d{3})+|\d+)'
PRICE_PAT  = re.compile(rf'({PRICE_NUM})\s*{PRICE_TOKEN}', re.IGNORECASE)
EMAIL_PAT  = re.compile(r'[\w\.-]+@[\w\.-]+\.\w+')
PHONE_PAT  = re.compile(r'(?:\+?98|0)?\s?(?:\(?0?21\)?|9\d{2}|2\d{2}|3\d{2}|[1-9]\d{1,2})[\s\-]?\d{3,4}[\s\-]?\d{4}')
WHATSAPP_PAT = re.compile(r'(?:wa\.me/\d+|api\.whatsapp\.com/send\?phone=\d+)', re.IGNORECASE)
TELEGRAM_PAT = re.compile(r'(?:t\.me/[A-Za-z0-9_]+)', re.IGNORECASE)

def normalize_part(s: str) -> str:
    s = s.strip().lower()
    # remove spaces and common separators for robust match
    return re.sub(r'[\s_\-]+', '', s)

def domain_root(url):
    ext = tldextract.extract(url)
    return f"{ext.domain}.{ext.suffix}" if ext.suffix else ext.domain

def same_domain(url, root):
    try:
        ext = tldextract.extract(url)
        r = f"{ext.domain}.{ext.suffix}" if ext.suffix else ext.domain
        return r == root
    except:
        return False

def join_url(base, href):
    try:
        return up.urljoin(base, href.split('#')[0])
    except:
        return None

def extract_prices(text):
    vals = []
    for m in PRICE_PAT.finditer(text):
        num_txt = m.group(1).replace(',', '').replace('\u066C','')
        try:
            v = int(num_txt)
        except:
            continue
        # Heuristic: detect Rial by presence; default is Toman
        frag = m.group(0)
        if any(tok in frag for tok in ['ریال','Rial','﷼']):
            v = v // 10  # convert Rial→Toman approx
        vals.append(v)
    return vals

def extract_contacts(text, soup):
    emails = sorted(set(EMAIL_PAT.findall(text)))
    phones = sorted(set(re.sub(r'[\s\-]','',p) for p in PHONE_PAT.findall(text)))
    whats  = sorted(set(WHATSAPP_PAT.findall(text)))
    teles  = sorted(set(TELEGRAM_PAT.findall(text)))

    # crude seller names detection
    names = set()
    for tag in soup.find_all(['h1','h2','h3','strong','b','title']):
        t = (tag.get_text(strip=True) or '')
        if 2 <= len(t) <= 80:
            if any(k in t.lower() for k in ['cisco','سیسکو','shop','store','فروشگاه','شبکه','network','net','ارتباط']):
                names.add(t)
    return {
        'emails': emails,
        'phones': phones,
        'whatsapp': whats,
        'telegram': teles,
        'names': sorted(names)
    }

class ProductCrawler:
    def __init__(self, start_url, product, brand_kw='', max_pages=200, max_depth=2, timeout=20, delay=1.0):
        self.start_url = start_url if start_url.startswith('http') else ('https://' + start_url)
        self.product = product.strip()
        self.brand_kw = brand_kw.strip()
        self.root = domain_root(self.start_url)
        self.max_pages = max_pages
        self.max_depth = max_depth
        self.timeout = timeout
        self.delay = delay

        self.session = requests.Session()
        self.session.headers.update(HEADERS)

        self.rp = robotparser.RobotFileParser()
        try:
            self.rp.set_url(up.urljoin(self.start_url, '/robots.txt'))
            self.rp.read()
        except:
            pass

        self.visited = set()
        self.queue = deque([(self.start_url, 0)])
        self.matches = []

        self.product_norm = normalize_part(self.product)

    def allowed(self, url):
        try:
            return self.rp.can_fetch(HEADERS['User-Agent'], url)
        except:
            return True

    def prod_match_score(self, url, title, text):
        score = 0
        pn = self.product_norm
        url_norm = normalize_part(url)
        title_norm = normalize_part(title or '')
        # Title and URL boosts
        if pn and pn in url_norm:
            score += 5
        if pn and pn in title_norm:
            score += 7
        # brand keyword helps
        if self.brand_kw and (self.brand_kw.lower() in (title or '').lower() or self.brand_kw.lower() in (text or '').lower()):
            score += 2
        # text hit
        text_norm = normalize_part(text[:5000] if text else '')
        if pn and pn in text_norm:
            score += 3
        return score

    def crawl(self, progress=None, stop_flag=lambda: False):
        pages_scanned = 0
        while self.queue and pages_scanned < self.max_pages and not stop_flag():
            url, depth = self.queue.popleft()
            if url in self.visited or depth > self.max_depth:
                continue
            if not same_domain(url, self.root):
                continue
            if not self.allowed(url):
                continue

            self.visited.add(url)
            pages_scanned += 1
            if progress:
                progress(f"اسکن: {url} (عمق {depth})")

            try:
                r = self.session.get(url, timeout=self.timeout)
                time.sleep(self.delay)
                if r.status_code != 200 or 'text/html' not in r.headers.get('content-type','').lower():
                    continue
                soup = BeautifulSoup(r.text, 'html.parser')
            except Exception as e:
                if progress:
                    progress(f"خطا: {e}")
                continue

            title = soup.title.get_text(strip=True) if soup.title else ''
            text = soup.get_text(separator=' ', strip=True)
            score = self.prod_match_score(url, title, text)

            if score >= 5:  # threshold for likely product page
                contacts = extract_contacts(text, soup)
                prices = extract_prices(text)
                page_min = min(prices) if prices else None
                page_max = max(prices) if prices else None

                # Seller heuristic rows (one row per phone/email found)
                sellers = []
                base_name = (contacts['names'][0] if contacts['names'] else title or url)
                if contacts['phones'] or contacts['emails']:
                    sellers.append({
                        'seller_name': base_name,
                        'url': url,
                        'phones': ', '.join(contacts['phones']),
                        'emails': ', '.join(contacts['emails']),
                        'whatsapp': ', '.join(contacts['whatsapp']),
                        'telegram': ', '.join(contacts['telegram'])
                    })

                self.matches.append({
                    'url': url,
                    'title': title,
                    'score': score,
                    'phones': '; '.join(contacts['phones']),
                    'emails': '; '.join(contacts['emails']),
                    'names': '; '.join(contacts['names']),
                    'page_min_toman': page_min,
                    'page_max_toman': page_max,
                    'prices_found': ', '.join(map(str, prices[:12]))
                })

            # enqueue links
            for a in soup.find_all('a', href=True):
                nu = join_url(url, a['href'])
                if nu and nu not in self.visited and same_domain(nu, self.root):
                    self.queue.append((nu, depth+1))

        # compute overall
        all_prices = []
        for m in self.matches:
            if m['page_min_toman'] is not None: all_prices.append(m['page_min_toman'])
            if m['page_max_toman'] is not None: all_prices.append(m['page_max_toman'])
        overall_min = min(all_prices) if all_prices else None
        overall_max = max(all_prices) if all_prices else None
        return self.matches, overall_min, overall_max

class GUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Product Scraper (Exact Model)")
        self.geometry("760x540")
        self._build()
        self.thread = None
        self.stop_flag = False
        self.results = []
        self.overall_min = None
        self.overall_max = None

    def _build(self):
        pad = {'padx':8, 'pady':6}
        f = ttk.Frame(self); f.pack(fill='x', **pad)

        ttk.Label(f, text="سایت:").grid(row=0, column=0, sticky='w')
        self.site_var = tk.StringVar(value="https://www.itbazar.com")
        ttk.Entry(f, textvariable=self.site_var, width=60).grid(row=0, column=1, sticky='we')

        ttk.Label(f, text="نام دقیق محصول / Part No:").grid(row=1, column=0, sticky='w')
        self.prod_var = tk.StringVar(value="C9300-24T-E")
        ttk.Entry(f, textvariable=self.prod_var, width=60).grid(row=1, column=1, sticky='we')

        ttk.Label(f, text="کلیدواژه برند (اختیاری):").grid(row=2, column=0, sticky='w')
        self.brand_var = tk.StringVar(value="cisco")
        ttk.Entry(f, textvariable=self.brand_var, width=60).grid(row=2, column=1, sticky='we')

        ttk.Label(f, text="حداکثر صفحات:").grid(row=3, column=0, sticky='w')
        self.max_pages = tk.IntVar(value=200)
        ttk.Entry(f, textvariable=self.max_pages, width=10).grid(row=3, column=1, sticky='w')

        ttk.Label(f, text="حداکثر عمق:").grid(row=4, column=0, sticky='w')
        self.max_depth = tk.IntVar(value=2)
        ttk.Entry(f, textvariable=self.max_depth, width=10).grid(row=4, column=1, sticky='w')

        btns = ttk.Frame(self); btns.pack(fill='x', **pad)
        ttk.Button(btns, text="شروع", command=self.start).pack(side='left', padx=5)
        ttk.Button(btns, text="توقف", command=self.stop).pack(side='left', padx=5)
        ttk.Button(btns, text="ذخیره خروجی", command=self.save).pack(side='left', padx=5)

        self.prog = ttk.Progressbar(self, mode='indeterminate'); self.prog.pack(fill='x', **pad)
        self.log = tk.Text(self, height=18, wrap='word'); self.log.pack(fill='both', expand=True, **pad)
        self.status = tk.StringVar(value="آماده")
        ttk.Label(self, textvariable=self.status).pack(side='bottom', anchor='w', padx=8, pady=4)

    def write(self, msg):
        self.log.insert('end', msg+"\n")
        self.log.see('end')
        self.status.set(msg)
        self.update_idletasks()

    def start(self):
        if self.thread and self.thread.is_alive():
            messagebox.showinfo("درحال اجرا", "خزیدن در حال انجام است.")
            return
        site = self.site_var.get().strip()
        prod = self.prod_var.get().strip()
        brand = self.brand_var.get().strip()
        if not site or not prod:
            messagebox.showerror("خطا", "سایت و نام دقیق محصول را وارد کنید.")
            return
        self.stop_flag = False
        self.log.delete('1.0', 'end')
        self.prog.start(50)

        def run():
            try:
                crawler = ProductCrawler(
                    start_url=site, product=prod, brand_kw=brand,
                    max_pages=max(20, int(self.max_pages.get())),
                    max_depth=max(1, int(self.max_depth.get())),
                    timeout=20, delay=1.0
                )
                self.write(f"شروع خزیدن در {site} برای محصول: {prod} (برند: {brand or '—'})")
                matches, overall_min, overall_max = crawler.crawl(progress=self.write, stop_flag=lambda: self.stop_flag)
                self.results = matches
                self.overall_min, self.overall_max = overall_min, overall_max
                self.write(f"✅ پایان. صفحات مرتبط: {len(matches)} | بازه کل (تومان): min={overall_min} max={overall_max}")
            except Exception as e:
                self.write(f"⛔ خطا: {e}")
            finally:
                self.prog.stop()

        self.thread = threading.Thread(target=run, daemon=True)
        self.thread.start()

    def stop(self):
        self.stop_flag = True
        self.write("⏹ توقف درخواست شد.")

    def save(self):
        if not self.results:
            messagebox.showwarning("بدون داده", "نتیجه‌ای برای ذخیره وجود ندارد.")
            return
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        pages_rows = []
        sellers_rows = []

        for m in self.results:
            pages_rows.append({
                'Title': m['title'],
                'URL': m['url'],
                'Score': m['score'],
                'MinPrice_Toman': m['page_min_toman'],
                'MaxPrice_Toman': m['page_max_toman'],
                'PricesFound_Sample': m['prices_found'],
                'Phones': m['phones'],
                'Emails': m['emails'],
                'Names': m['names'],
            })
            # crude split of sellers from page contacts
            if m['phones'] or m['emails']:
                sellers_rows.append({
                    'SellerName/Title': m['title'] or m['names'],
                    'URL': m['url'],
                    'Phones': m['phones'],
                    'Emails': m['emails']
                })

        df_pages = pd.DataFrame(pages_rows)
        df_sellers = pd.DataFrame(sellers_rows)

        folder = filedialog.askdirectory(title="پوشه ذخیره را انتخاب کنید")
        if not folder: return
        xlsx = os.path.join(folder, f"product_scrape_{ts}.xlsx")
        csvs = os.path.join(folder, f"sellers_{ts}.csv")
        try:
            with pd.ExcelWriter(xlsx, engine='xlsxwriter') as w:
                df_pages.to_excel(w, index=False, sheet_name='Pages')
                df_sellers.to_excel(w, index=False, sheet_name='Sellers')
            df_sellers.to_csv(csvs, index=False, encoding='utf-8-sig')
            messagebox.showinfo("ذخیره شد", f"فایل‌ها ذخیره شدند:\n{xlsx}\n{csvs}\nبازه کل (تومان): min={self.overall_min} max={self.overall_max}")
        except Exception as e:
            messagebox.showerror("خطا", f"ذخیره با خطا روبرو شد: {e}")

if __name__ == '__main__':
    gui = GUI()
    gui.mainloop()
