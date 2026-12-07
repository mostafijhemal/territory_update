# Google Sheets Database Setup Guide

এই প্রোজেক্টটি এখন **Firebase**-এর পরিবর্তে **Google Sheets + Google Apps Script Web App** ডাটাবেজ হিসেবে ব্যবহার করে। নিচের ৫টি ধাপ অনুসরণ করলে ২ মিনিটেই সেটআপ হয়ে যাবে।

---

## ধাপ ১: নতুন Google Sheet তৈরি করুন
1. [Google Sheets](https://sheets.google.com)-এ যান এবং একটি নতুন Blank Spreadsheet তৈরি করুন।
2. শিটটির একটি নাম দিন (যেমন: `Customer Territory Change DB`)।
   - *(কোনো ট্যাব বা কলাম নিজে থেকে বানাতে হবে না — স্ক্রিপ্ট প্রথমবার চললেই ৫টি ট্যাব `Depots`, `Signatures`, `Summary`, `Settings`, `UserPins` এবং ডিফল্ট ২৭টি ডিপো অটো তৈরি করে নেবে।)*

## ধাপ ২: Apps Script কোড পেস্ট করুন
1. Google Sheet-এর উপরের মেনু থেকে **`Extensions → Apps Script`** ওপেন করুন।
2. এডিটরে ডিফল্ট `function myFunction() {}` মুছে ফেলুন।
3. এই প্রোজেক্টের [`apps-script/Code.gs`](./apps-script/Code.gs) ফাইলের **সম্পূর্ণ কোড** কপি করে সেখানে পেস্ট করুন।
4. `Ctrl + S` চেপে সেভ করুন।

## ধাপ ৩: প্রথমবার Authorize ও ট্যাব তৈরি (ঐচ্ছিক কিন্তু প্রস্তাবিত)
1. Apps Script এডিটরের উপরের ফাংশন ড্রপডাউন থেকে **`setupSheets`** সিলেক্ট করে **Run** চাপুন।
2. Google অনুমতি (Authorization) চাইলে: **Review Permissions → আপনার Google অ্যাকাউন্ট → Advanced → Go to ... (unsafe) → Allow** দিন।
3. আপনার Google Sheet-এ ফিরে দেখুন — ৫টি ফরম্যাটেড ট্যাব ও ২৭টি ডিপো তৈরি হয়ে গেছে!

## ধাপ ৪: Web App হিসেবে Deploy করুন
1. Apps Script এডিটরের উপরের ডানদিকে **`Deploy → New deployment`** ক্লিক করুন।
2. বাম দিকের গিয়ার আইকনে ক্লিক করে Type সিলেক্ট করুন: **`Web app`**।
3. নিচের সেটিংস দিন:
   - **Description:** `v1`
   - **Execute as:** `Me` (আপনার নিজের অ্যাকাউন্ট)
   - **Who has access:** `Anyone`
4. **`Deploy`** ক্লিক করুন এবং পাওয়া **Web app URL** (`https://script.google.com/macros/s/.../exec`) কপি করুন।

> **নোট:** ভবিষ্যতে কখনো `Code.gs`-এ পরিবর্তন করলে **`Deploy → Manage deployments → Edit (পেন্সিল আইকন) → Version: New version → Deploy`** দিন, তাহলে একই URL থাকবে।

## ধাপ ৫: `index.html`-এ URL যুক্ত করুন
- **টিমের সবার জন্য অটো কানেক্ট করতে (প্রস্তাবিত):**
  `index.html` ফাইলটি খুলে `DEFAULT_SHEETS_API_URL` লাইনে আপনার কপি করা URL পেস্ট করে সেভ/পুশ করুন:
  ```js
  const DEFAULT_SHEETS_API_URL = 'https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec';
  ```
- **দ্রুত লোকাল টেস্ট করতে:**
  `index.html` ব্রাউজারে ওপেন করে লগইন স্ক্রিনের **`Connect Google Sheet`** বাটনে (অথবা Admin লগইনের পর **`Manage & Access → Google Sheet`** ট্যাবে) URL পেস্ট করে **`Connect / Save & Test Connection`** চাপুন।

---

## Google Sheet-এর ৫টি ট্যাবের কাঠামো

| ট্যাব | কলামসমূহ | কাজ |
|---|---|---|
| `Depots` | `Depot Code`, `Depot Name`, `Assign To`, `AG`, `ONCO`, `OPHTHA` | ২৭টি ডিপো ও প্রতিটির চেক স্ট্যাটাস (`Yes` / `No`) |
| `Signatures` | `Safe Key`, `Assign To`, `Signer Name`, `Sign Date` | প্রতিটি অ্যাসাইনি গ্রুপের সিগনেচার |
| `Summary` | `Division`, `Done By`, `Signer Name`, `Sign Date` | `Pharma` ও `DNR` ডিভিশনাল সামারি |
| `Settings` | `Key`, `Value` | `month`, `year`, `adminPinHash` (SHA-256) |
| `UserPins` | `Safe Key`, `Assign To`, `PIN Hash` | কর্মীদের লগইন PIN (SHA-256 হ্যাশ) |
