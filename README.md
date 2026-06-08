# 🎯 PowerPoint Branding Remover

A Windows desktop application to **automatically remove logos, watermarks, and footer text** from PowerPoint presentations — trained from a single sample file.

---

## ✨ Features

- 🖼️ **Visual Training** — Load a sample `.pptx`, click on slide thumbnails and select shapes (logos, text, footers) to mark them for removal.
- 🔍 **Smart Matching** — Uses perceptual image hashing (pHash), text substring matching, position tolerance, and shape size/type rules.
- 👁️ **Live Preview** — Preview what will be removed before processing any files.
- 📂 **Batch Processing** — Process entire folders of `.pptx` files in one click.
- 🗂️ **Slide Masters & Layouts** — Removes branding from slide masters and layouts too, not just individual slides.
- 📊 **Progress & Logging** — Real-time progress bar and log window with a full report at the end.
- 💾 **Profile Save/Load** — Save your training profile as a `.json` file and reload it for future sessions.

---

## 🖥️ Screenshots

> *Coming soon*

---

## 🚀 Getting Started

### Prerequisites

- **Windows 10/11**
- **Python 3.9+**
- **Microsoft PowerPoint** installed (required for COM automation via `pywin32`)

### Installation

1. **Clone the repository:**
   ```bash
   git clone https://github.com/YOUR_USERNAME/ppt-branding-remover.git
   cd ppt-branding-remover
   ```

2. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

3. **Run the application:**
   ```bash
   python main.py
   ```

---

## 📋 Usage Workflow

### Step 1 — Train the System
1. Click **"Load Sample PPT"** and select a `.pptx` file.
2. Slide thumbnails appear on the left panel.
3. Click a thumbnail to see the large preview on the right.
4. **Click on logos, watermarks, or footer text** in the preview to select them (highlighted in red).
5. Selected objects appear in the **"Selected Objects"** list.
6. Click **"Create Training Profile"** to save the selection.

### Step 2 — Preview Removal
- Click **"Preview Deletion"** to see a before/after comparison on the sample file.

### Step 3 — Batch Remove
1. Click **"Select Folder"** and choose a folder containing `.pptx` files.
2. Click **"Process Folder"** to remove all matched branding from every file.
3. Cleaned files are saved with a `_cleaned` suffix (originals untouched).
4. A log and summary report are generated after processing.

---

## 🛠️ Technical Details

| Component | Technology |
|---|---|
| UI Framework | Tkinter |
| PowerPoint Automation | `pywin32` (COM) |
| Image Hashing | `imagehash` (pHash) |
| Image Processing | `Pillow` |
| PPT Structure | `python-pptx` |
| Matching Rules | Position, pHash, Text, Shape Type |

### Matching Rules

- **Images/Logos** — Perceptual hash (pHash) with configurable similarity threshold
- **Text Boxes** — Case-insensitive substring matching
- **Position** — Relative coordinate matching with tolerance bands
- **Shape Type & Size** — Type and bounding box size tolerances

---

## 📦 Dependencies

```
pywin32>=306
Pillow>=10.2.0
imagehash>=4.3.1
python-pptx>=0.6.23
```

---

## 📁 Project Structure

```
ppt-branding-remover/
├── main.py             # Tkinter UI application
├── ppt_processor.py    # PowerPoint COM automation & processing
├── matcher.py          # Shape matching rules engine
├── requirements.txt    # Python dependencies
├── profile.json        # Saved training profile (auto-generated)
└── README.md
```

---

## ⚠️ Notes

- Microsoft PowerPoint must be **installed** on the machine (not just the viewer).
- The application uses **COM automation**, so PowerPoint will briefly open in the background during processing — this is expected.
- Processed files are saved with a `_cleaned` suffix. **Original files are never modified.**

---

## 📄 License

MIT License — see [LICENSE](LICENSE) for details.

---

## 🤝 Contributing

Pull requests are welcome! Please open an issue first to discuss what you'd like to change.
