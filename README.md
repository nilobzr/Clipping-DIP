# 📰 Clipping DIP-BR

A desktop application for automated news research and Word document generation, focused on sustainability, carbon markets, and green industry topics.

---

## Overview

Clipping DIP-BR is a Python/Tkinter GUI tool that searches for news articles via the [NewsAPI](https://newsapi.org/) across multiple languages (English, French, Spanish, and Portuguese) and compiles the results into a formatted `.docx` report. It is designed for use by the **DIP-BR** team to monitor relevant topics in industry competitiveness and environmental policy.

---

## Features

- ✅ **Category-based search** across 9 predefined topics
- 🌍 **Multilingual queries** (EN, FR, ES, PT)
- 📅 **Scheduled search mode** — optimized for Monday/Friday runs
- 🔍 **Free keyword search** — search any term over the last 30 days
- 📄 **Automatic Word document generation** with clickable hyperlinks, source info, and branding

---

## Prerequisites

- Python 3.8+
- A valid [NewsAPI](https://newsapi.org/) API key
- The file `logo_dip.png` in the same directory as the script

---

## Installation

1. **Clone or download** this repository.

2. **Install dependencies:**

```bash
pip install newsapi-python python-docx openpyxl
```

3. **Place your logo** (`logo_dip.png`) in the project root directory.

4. **Set your API key** in the script (line 13):

```python
API_KEY = 'your_newsapi_key_here'
```

---

## Usage

Run the application:

```bash
python clipping_dip_br.py
```

### Scheduled Search (Mon/Fri)

1. Select one or more categories using the checkboxes.
2. Click **"Iniciar Pesquisa (Seg/Sex)"**.
3. The app automatically sets the date range:
   - **Monday** → covers the previous Friday to today (3 days)
   - **Friday** → covers the previous Monday to today (4 days)
4. The output file `Clipping_DIP_BR.docx` is saved in the current directory.

> ⚠️ This button only works on Mondays and Fridays. A warning will appear on other days.

### Free Keyword Search

1. Type any keyword or phrase into the **"Pesquisa Livre"** field.
2. Click **"Pesquisar por Palavras-chave"**.
3. The app searches across all 4 languages for the last 30 days and generates the same `.docx` output.

---

## Predefined Categories

| Category | Description |
|---|---|
| **Aço** | Green and low-carbon steel |
| **Carne** | Sustainable meat and livestock |
| **CBAM** | Carbon Border Adjustment Mechanism |
| **Cimento** | Green cement and concrete |
| **Contas Públicas** | Green public budget and policy |
| **Mercado de Carbono** | Carbon markets and credits |
| **Veículos Elétricos** | Electric vehicles and sustainability |
| **Indústria Naval** | Green shipping and naval industry |
| **GIC-IE** | UFRJ's Industry Competitiveness Group |

---

## Output

The generated file **`Clipping_DIP_BR.docx`** includes:

- DIP-BR logo header
- Today's date
- One section per selected category
- For each article: a **clickable title link**, source name, author (if available), and publication date

---

## Project Structure

```
.
├── clipping_dip_br.py   # Main application
├── logo_dip.png         # Logo used in the Word document header
└── Clipping_DIP_BR.docx # Generated output (created on run)
```

---

## Packaging (Optional)

To distribute as a standalone executable using PyInstaller:

```bash
pyinstaller --onefile --windowed --add-data "logo_dip.png;." clipping_dip_br.py
```

The `resource_path()` function in the script handles asset resolution in both development and packaged environments.

---

## Notes

- NewsAPI free tier limits results to **2 articles per query** (`page_size=2`). Upgrade your plan for more results.
- The `openpyxl` import is present in the code but not currently used — it may be intended for future Excel export functionality.
- Logging is configured at `INFO` level and outputs to the console.
