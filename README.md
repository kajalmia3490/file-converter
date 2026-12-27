# 📁 FileConvert — Free Online File Converter

> **Word ⇄ PDF • PDF ⇄ Excel • Excel ⇄ PDF • Image ⇄ Image • PDF ⇄ Image**
> Python (Flask) দিয়ে তৈরি — কোনো signup নেই, file server-এ store থাকে না।

## 🔄 Supported Conversions

| From | To |
|---|---|
| Word `.docx` | PDF |
| PDF | Word `.docx`, Excel `.xlsx`, JPG, PNG, JPEG, TXT |
| Excel `.xlsx` / `.xls` | PDF, CSV |
| CSV | Excel `.xlsx`, PDF |
| Image (JPG, JPEG, PNG, WebP, BMP, GIF, TIFF) | PNG, JPG, JPEG, WebP, BMP, PDF — যেকোনো format-এ |

PDF → Image: এক page হলে single image, অনেক page হলে ZIP ফাইল আসবে।

---

## 🚀 Local-এ চালাও (নিজের কম্পিউটারে)

```powershell
# 1) dependencies install
pip install -r requirements.txt

# 2) server চালাও
python app.py

# 3) browser-এ খোলো
http://127.0.0.1:5000
```

> কোনো LibreOffice / MS Word / Poppler install লাগবে না — সব pure Python library
> (`PyMuPDF`, `pdf2docx`, `Pillow`, `python-docx`, `openpyxl`, `pdfplumber`, `fpdf2`)।
>
> ✅ **বাংলা support:** PDF তৈরিতে bundled **Hind Siliguri** font + HarfBuzz shaping
> ব্যবহার করা হয়, তাই বাংলা Word/Excel → PDF-এও ঠিকঠাক আসে (যুক্তাক্ষর, ি-কার সব ঠিক)।
>
> 🎨 **Format preservation:** Word → PDF-এ alignment, font size/color, table width/shading/merge,
> list numbering, page break, image size, page size/margin, header/footer ধরে রাখা হয়।
> PDF → Word-এ original indent/alignment রাখা হয়, শুধু table যাতে page-এর বাইরে না যায় সেটা ঠিক করা হয়।
> Server-এ LibreOffice থাকলে Word → PDF-এ সেটাই ব্যবহৃত হয় (সবচেয়ে বিশ্বস্ত fidelity), না থাকলে built-in engine।

---

## 📤 GitHub-এ Deploy করো (Step by Step)

### Step 1: GitHub repo বানাও
1. [github.com](https://github.com) → **New repository** → নাম দাও `file-converter`
2. **Create repository** — README / .gitignore যোগ করো না (empty repo)

### Step 2: এই project এই repo-তে push করো

```powershell
cd "E:\Development\File Converter"
git init
git add .
git commit -m "FileConvert: free online file converter (Word/PDF/Excel/Image)"
git branch -M main
git remote add origin https://github.com/<তোমার-username>/file-converter.git
git push -u origin main
```

> ⚠️ GitHub username: তোমার account অনুযায়ী বদলাও (যেমন `kajalmia3490` হলে
> `https://github.com/kajalmia3490/file-converter.git`)।
> Push করার সময় password চাইলে GitHub-এর **Personal Access Token** ব্যবহার করো
> (Settings → Developer settings → Personal access tokens), সরাসরি account password কাজ করে না।

Push হয়ে গেলে তোমার code GitHub-এ live থাকবে: `github.com/<username>/file-converter`

---

## 🌐 Live Website বানাও (FREE) — Render.com

GitHub শুধু code রাখে, website চালায় না (Python server লাগে)।
তাই GitHub repo থেকে **Render**-এ এক click-এ live করো — সম্পূর্ণ free:

1. [render.com](https://render.com) → **Get Started** → GitHub account দিয়ে login করো
2. **New** → **Blueprint** (অথবা **Web Service** → *Build and deploy from a Git repository*)
3. তোমার `file-converter` repo select করো → এই repo-র `render.yaml` auto detect হবে
4. **Apply / Create Web Service** চাপো — 2–3 মিনিটে build শেষ
5. তোমার live link পাবে: `https://fileconvert-xxxx.onrender.com` — **সবার সাথে *share* করতে পারবে!** 🎉

> Free plan-এ site idle হলে ঘুমিয়ে যায়, প্রথম visit-এ ~30–50 সেকেন্ড লাগতে পারে — এটাই normal।

### অন্য free options
| Platform | কীভাবে |
|---|---|
| **Railway** | railway.app → New Project → Deploy from GitHub repo |
| **PythonAnywhere** | pythonanywhere.com → Web tab → Flask app, path এই repo-র `app.py` |
| **Docker যেকোনো VPS** | `docker build -t fileconvert . && docker run -p 5000:5000 fileconvert` |

---

## 🧱 Project Structure

```
file-converter/
├── app.py               # Flask server (upload → convert → download)
├── converters.py        # সব conversion logic
├── templates/
│   └── index.html       # UI (drag & drop, format select)
├── fonts/               # Hind Siliguri font (বাংলা PDF-এর জন্য, OFL license)
├── requirements.txt
├── render.yaml          # Render.com one-click deploy
├── Dockerfile
└── README.md
```

## ⚙️ Tech Stack
Python 3.11+ • Flask • PyMuPDF • pdf2docx • pdfplumber • Pillow • python-docx • openpyxl • fpdf2 + uharfbuzz (বাংলা shaping)

## 📝 Note
- পুরানো `.doc` format support নেই — Word-এ `.docx` হিসেবে save করে upload করো।
- Max upload size: **100 MB** (`app.py` তে `MAX_CONTENT_LENGTH` বদলে বাড়াতে পারো)।
- PDF → Excel: table detect করে; table না পেলে page-এর text line হিসেবে বসে।

---
Made with ❤️ in Python
