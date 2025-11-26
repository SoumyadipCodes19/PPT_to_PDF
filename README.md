# 📄 PPT to PDF CLI Tool

![Python](https://img.shields.io/badge/Python-3.x-blue)
![Windows](https://img.shields.io/badge/OS-Windows-only?logo=windows&logoColor=white&color=blue)
![PowerPoint](https://img.shields.io/badge/Requires-Microsoft%20PowerPoint-orange)
![License](https://img.shields.io/badge/License-MIT-green)

A simple command-line automation tool that converts **.ppt** and **.pptx** files into **PDFs** using the Microsoft PowerPoint COM interface.

---

## ⚠️ WARNING: DESTRUCTIVE ACTION

This script **permanently deletes the original PowerPoint files** immediately after a successful PDF conversion.

> **Ensure you have proper backups before using this tool on important directories.**

---

## ✨ Features

- 🖥️ Converts `.ppt` + `.pptx` → `.pdf`
- 🤖 Uses Microsoft PowerPoint COM automation
- 🔄 Batch conversion support
- 🗑️ Deletes original files after successful conversion
- 📂 Works on any folder you point to
- 📌 Zero UI — pure CLI automation

---

## 📁 Project Structure

```
ppt-to-pdf/
│
├── ppt_to_pdf.py        # Main CLI script
└── README.md            # Documentation
```

---

## ✅ Requirements

### **Operating System**
- Windows (PowerPoint COM requires Windows)

### **Software**
- Microsoft PowerPoint (must be installed)

### **Language**
- Python 3.x

### **Python Dependency**
Install required library:

```bash
pip install comtypes
```

---

## 🚀 Installation

1. Clone this repository or download the `ppt_to_pdf.py` file.
2. Install the dependency shown above.
3. Run the script as shown below.

---

## 🧪 Usage

### **Method 1 — Convert files in the current directory**

Place the script in the same folder as your `.ppt` & `.pptx` files and run:

```bash
python ppt_to_pdf.py
```

---

### **Method 2 — Convert files in a specific directory**

Run the script from anywhere and pass a folder path:

```bash
python ppt_to_pdf.py "C:\path\to\your\presentations"
```

---

## 📝 Notes

- Only `.ppt` and `.pptx` files are detected.
- Converted PDFs are stored **in the same directory**.
- Original files are **deleted only after successful conversion**.
- PowerPoint may briefly open in the background due to COM automation.
- Script will skip locked or corrupted files.

---

## 🧯 Troubleshooting

### ❗ "PowerPoint not found"
Ensure Microsoft PowerPoint is installed and opens normally.

### ❗ Script does nothing
Check file permissions and ensure filenames do not contain unusual characters.

### ❗ PDF not generated but file deleted?
This should not happen — the script deletes only if PowerPoint reports a successful export.

---

## 📜 License

This project is licensed under the **MIT License**.  
You are free to modify and distribute the tool.

---
