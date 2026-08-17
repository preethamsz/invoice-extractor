# AI Invoice Extractor

An intelligent document extraction application that leverages Large Language Models (LLMs) and Computer Vision to automatically extract, parse, and structure key financial information from invoice images and PDFs.

## 🚀 Features

- **Automated Data Extraction:** Accurately extracts invoice details such as Invoice Number, Date, Vendor Name, Total Amount, Tax/GST, and itemized lists.
- **Multi-Format Support:** Handles various invoice formats including JPEG, PNG, and PDF.
- **Structured JSON Output:** Formats extracted unstructured data into clean, structured JSON ready for downstream accounting systems.
- **LLM-Powered Understanding:** Utilizes vision-language models to interpret complex, non-standard invoice layouts without predefined templates.

## 🛠️ Tech Stack & Requirements

- **Language:** Python 3.8+
- **Key Libraries:** Streamlit, Google Generative AI / LangChain, PyPDF2, Pillow, python-dotenv

## ⚙️ Installation & Setup

1. **Clone the repository:**
   ```bash
   git clone [https://github.com/preethamsz/invoice-extractor.git](https://github.com/preethamsz/invoice-extractor.git)
   cd invoice-extractor
