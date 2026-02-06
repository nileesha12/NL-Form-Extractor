# Insurance PDF Processing Pipeline 🚀

**High-Fidelity PDF → Word → Excel Converter with NL Form Detection**

Automated pipeline for processing insurance company financial reports (NL forms NL-1 to NL-48) with perfect layout preservation.

## ✨ Features

- **High-Fidelity Conversion**: Preserves table structure, fonts, and layout
- **NL Form Intelligence**: Auto-detects and separates Non-Life insurance forms (NL-1 to NL-48)
- **Smart Downloading**: Handles both direct PDFs and HTML pages with embedded PDFs
- **Comprehensive Logging**: Detailed CSV logs, JSON summaries, error tracking
- **Metadata Rich**: Tracks source URLs, processing statistics, file integrity
- **Batch Processing**: Process hundreds of documents in one run

## 🚀 Quick Start

```bash
# Clone repository
git clone https://github.com/yourusername/insurance-pdf-pipeline.git
cd insurance-pdf-pipeline

# Install dependencies
pip install -r requirements.txt

# Run with sample data
python scripts/run_pipeline.py --input examples/sample_links.txt