# 🚀 Telegram Card HTML Exporter PRO

**Professional & Fast Telegram HTML Card Data Extractor**

A powerful, secure, and lightning-fast tool to extract full card details (PAN + CVV) from Telegram exported HTML files with beautiful Excel output.

![Python](https://img.shields.io/badge/Python-3.8%2B-blue)
![License](https://img.shields.io/badge/License-MIT-green)
![Performance](https://img.shields.io/badge/Performance-Multiprocessing%20%7C%20Streaming-orange)

---

## ✨ Features

- **Full Data Export** — Extracts complete PAN and CVV (no masking)
- **Date Range Filtering** — Extract only cards from specific date range (`--date-from` & `--date-to`)
- **BIN Filtering** — Support single BIN or BIN list file
- **High Performance** — Multiprocessing + streaming Excel export (low memory usage)
- **Professional UI** — Beautiful progress bar and colored console using Rich
- **Smart Deduplication** — Automatic duplicate removal
- **Detailed Summaries** — Multiple summary sheets in Excel (by BIN, File, Date)
- **Safe Hashing** — Optional SHA256 hashing with salt
- **Recursive Scanning** — Scan main folder + all subfolders

---

## 📸 Preview

<img width="2285" height="488" alt="image" src="https://github.com/user-attachments/assets/11ce6734-959c-47fb-84cb-087a8142f464" />

---

## 🚀 Quick Start

### 1. Installation

```bash
# Clone the repo
git clone https://github.com/yourusername/telegram-card-exporter.git
cd telegram-card-exporter

# Install dependencies
pip install rich openpyxl beautifulsoup4 lxml
```

### 2. Basic Usage

```bash
python safe_card_html_exporter.py --folder ./telegram_exports --recursive
```

### 3. Recommended Full Command

```bash
python safe_card_html_exporter.py \
  --folder ./data \
  --recursive \
  --date-from 2026-01-01 \
  --date-to 2026-06-16 \
  --binlist bins.txt \
  --workers 8 \
  --out my_full_export.xlsx \
  --verbose
```

---

## 📋 All Command Line Options

| Argument          | Description                                      | Default                    |
|-------------------|--------------------------------------------------|----------------------------|
| `--folder`        | Input folder containing HTML files               | **Required**               |
| `--recursive`     | Scan all subfolders                              | False                      |
| `--date-from`     | Start date (YYYY-MM-DD)                          | None (all dates)           |
| `--date-to`       | End date (YYYY-MM-DD)                            | None (all dates)           |
| `--binlist`       | Path to text file with BINs (one per line)       | None                       |
| `--bin`           | Comma separated BINs                             | None                       |
| `--out`           | Output Excel filename                            | `full_card_export.xlsx`    |
| `--hash-salt`     | Salt for card hashing                            | `default_salt_2026`        |
| `--workers`       | Number of parallel workers                       | Auto (up to 8)             |
| `--no-dedupe`     | Disable deduplication                            | False                      |
| `--verbose`, `-v` | Show detailed processing info                    | False                      |

---

## 📊 Output Excel Structure

**Main Sheet: `extracted_full`**
- `full_card`, `cvv`, `exp_month`, `exp_year`
- `date_post`, `date_discovered`
- `bank`, `country`, `info`
- `card_hash_sha256`, etc.

**Summary Sheets:**
- `summary_by_bin`
- `summary_by_file`
- `summary_by_date`
- `errors` (if any)

---

## 🛠️ Sample Commands

**Extract all data:**
```bash
python safe_card_html_exporter.py --folder ./exports --recursive
```

**Filter by date range:**
```bash
python safe_card_html_exporter.py --folder ./exports --date-from 2025-12-01 --date-to 2026-06-16
```

**With BIN filter:**
```bash
python safe_card_html_exporter.py --folder ./exports --binlist mybins.txt --recursive
```

---

## 💡 Tips

- Use `--workers 8` or higher for large folders
- Always use `--recursive` if you have subfolders
- Install `lxml` for faster parsing: `pip install lxml`
- Use a strong `--hash-salt` for better security

---

## ⚠️ Important Notice

This tool saves **full card numbers and CVV**. Use responsibly and only on data you have legal rights to process.

---

## 📝 Powered by

**Afif Hidayatullah**

---

## 📄 License

MIT License - Feel free to use and modify.

---

**Made with ❤️ for speed and professionalism**

**Star the repo if you find it useful!** ⭐
