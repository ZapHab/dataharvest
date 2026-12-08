# dataharvest 🌾

Turn any webpage into a clean **CSV / Excel** file — from the command line.

Built as a portfolio project for the classic freelance order:

> *"I have 5000 products on this website. Make me a spreadsheet."*

## ✨ Features

- **Two extraction modes**
  - `table mode` — auto-detects every HTML `<table>` on the page
  - `block mode` — CSS selectors for any layout (`div.product`, `li.row`, …)
- **Attribute support** — grab `href`, `src` etc. with `field=@href`
- **Data cleaning** — whitespace normalisation, zero-width chars removed
- **Price parser** — understands `$1,299.00`, `1.299,50 €`, `1 299 ₽`
- **Polite scraping** — retries with backoff, configurable delay, real browser headers
- **Exports** — `utf-8-sig` CSV (opens cleanly in Excel) and `.xlsx` via openpyxl

## 🚀 Quick start

```bash
git clone https://github.com/pedrosin/dataharvest.git
cd dataharvest
pip install -r requirements.txt
```

### Table mode (zero config)

```bash
python dataharvest.py --url https://example.com/table-page --format csv
```

### Block mode (any layout)

```bash
python dataharvest.py \
  --url https://quotes.toscrape.com/ \
  --format xlsx \
  --item "div.quote" \
  --field "text=span.text" \
  --field "author=small.author" \
  --field "link=span.text a/@href"
```

### Real-world example: product prices

```bash
python dataharvest.py \
  --url "https://example-shop.com/catalog" \
  --item "div.product-card" \
  --field "name=h2.title" \
  --field "price=span.price" \
  --field "url=a.card-link/@href" \
  --format xlsx --out prices.xlsx --delay 1.5
```

## 📁 CLI reference

| Flag | Description | Default |
|---|---|---|
| `--url` | page to scrape | required |
| `--format` | `csv` or `xlsx` | `csv` |
| `--out` | output file | auto (`host_timestamp.csv`) |
| `--item` | CSS selector per record | *(table mode)* |
| `--field` | `name=selector`, repeatable | `text=#text` |
| `--delay` | seconds between requests | `1.0` |
| `--retries` | download attempts | `3` |

## 🧪 Test it live

The scraping sandbox `quotes.toscrape.com` is perfect for a demo:

```bash
python dataharvest.py --url https://quotes.toscrape.com/ \
  --item "div.quote" --field "text=span.text" --field "author=small.author"
# -> Done: 10 records -> quotes_toscrape_com_20261208_120000.csv
```

## ⚠️ Responsible scraping

- Always check a site's `robots.txt` and Terms of Service
- Keep `--delay` ≥ 1s on production sites
- Don't scrape personal data — it violates GDPR (I'm based in Norway 🇳🇴)

## 🔧 Tech stack

Python 3.11 · requests · BeautifulSoup4 · openpyxl

## 📄 License

MIT
