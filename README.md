# Beamer2PPT 🎓

> Pixel-perfect LaTeX Beamer → PowerPoint converter

Convert LaTeX Beamer PDF slides into PowerPoint (PPTX) with **pixel-perfect fidelity**.

## 🚀 Features

* Exact slide replication (no distortion)
* High-resolution rendering (300–600 DPI)
* Clean CLI interface with styled output
* Designed for academic presentations

## 🖥 CLI Preview

![CLI](assets/demo.png)

## 📦 Installation

```bash
pip install PyMuPDF python-pptx Pillow
```

## ⚡ Usage

### Basic

```bash
python beamer2ppt.py input.pdf output.pptx
```

### High Quality

```bash
python beamer2ppt.py input.pdf output.pptx --dpi 600
```

## 📊 Mode

| Mode       | Description                                  |
| ---------- | -------------------------------------------- |
| image_only | Pixel-perfect slides (default and only mode) |

## ⚠️ Note

This tool prioritizes **visual fidelity over editability**.

## 👨‍🔬 Author

Yash Mangesh Pawar

Institute of Science, Mumbai

## 📜 License

MIT License

