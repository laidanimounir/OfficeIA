<div align="center">

<img src="https://img.shields.io/badge/OfficeIA-v0.1.0-blue?style=for-the-badge" alt="OfficeIA"/>
<img src="https://img.shields.io/badge/Python-3.10+-yellow?style=for-the-badge&logo=python" alt="Python"/>
<img src="https://img.shields.io/badge/Windows-7%2F10%2F11-0078D6?style=for-the-badge&logo=windows" alt="Windows"/>
<img src="https://img.shields.io/badge/License-MIT-green?style=for-the-badge" alt="MIT License"/>

<br/><br/>

```
  ___  __  __ _          ___ _     
 / _ \/ _|/ _(_) ___ ___| __/_\   
| (_) |  _|  _| |/ __/ -_) _/ _ \  
 \___/|_| |_| |_|\___\___|_/_/ \_\ 
```

### **AI-powered chat assistant that works directly inside Microsoft Office**
### *No subscription. No cloud required. Any Office version. Any Windows PC.*

<br/>

[**Download**](#installation) • [**Features**](#features) • [**Roadmap**](#roadmap) • [**Contributing**](#contributing)

</div>

---

## What is OfficeIA?

**OfficeIA** is a desktop AI assistant that opens as a chat sidebar next to your Microsoft Word, Excel, or PowerPoint window. You type natural language commands, and the AI executes them directly in your open document — in real time, in front of your eyes.

No browser extensions. No Microsoft 365 required. No internet needed (with local models).  
Just install, open Word, and start talking to your documents.

```
┌─────────────────────────────┬──────────────────────┐
│                             │  OfficeIA Chat       │
│    Microsoft Word           │──────────────────────│
│                             │ You: Write 8 sections│
│   [Your document here...]   │   about climate...   │
│                             │──────────────────────│
│                             │ AI: Done! Sections   │
│                             │   added with headers │
│                             │   and summaries ✓    │
│                             │──────────────────────│
│                             │ > Type a command...  │
└─────────────────────────────┴──────────────────────┘
```

---

## Features

### Works on every Windows Office version
| Version | Support |
|---------|---------|
| Word / Excel / PowerPoint 2007 | ✅ |
| Word / Excel / PowerPoint 2010 | ✅ |
| Word / Excel / PowerPoint 2013–2019 | ✅ |
| Microsoft 365 Desktop | ✅ |
| Word Online (browser) | ❌ |

### What you can do with natural language

**In Word:**
- *"Write 8 sections about renewable energy, each with a title, introduction, and conclusion"*
- *"Summarize this document in 5 bullet points"*
- *"Fix all spelling and grammar errors"*
- *"Create a table comparing the top 5 smartphones"*
- *"Rewrite paragraph 3 in a more formal tone"*
- *"Add page numbers and a table of contents"*

**In Excel:**
- *"Analyze the sales data on sheet 2 and highlight the top 10 values"*
- *"Create a formula to calculate monthly growth rate"*
- *"Generate a chart from columns A to D"*
- *"Find and remove all duplicate rows"*

**In PowerPoint:**
- *"Create 6 slides about machine learning basics"*
- *"Add speaker notes to every slide"*
- *"Make the design more professional"*

### AI model support

| Phase | Models |
|-------|--------|
| **v0.1 (now)** | Ollama local (Llama 3, Qwen 2.5, Mistral) |
| **v0.2** | Multiple local models with switcher |
| **v0.3** | Cloud APIs (OpenAI, Anthropic Claude, Gemini) |
| **v1.0** | Unified UI — local + cloud in one click |

---

## Installation

> **Requirements:** Windows 7/10/11 · Microsoft Office (any version) · [Ollama](https://ollama.com) for local AI

### Option 1 — One-click installer (recommended for users)
```
1. Download OfficeIA-Setup.exe from Releases
2. Double-click → Next → Install
3. Open Microsoft Word
4. OfficeIA chat window appears automatically
```

### Option 2 — From source (for developers)
```bash
git clone https://github.com/laidanimounir/OfficeIA.git
cd OfficeIA
pip install -r requirements.txt
python main.py
```

**Install Ollama and pull a model:**
```bash
# Download from https://ollama.com
ollama pull llama3
# or for better Arabic support:
ollama pull qwen2.5
```

---

## Architecture

```
OfficeIA Desktop App (Python + CustomTkinter)
│
├── UI Layer
│   ├── Chat window (snaps alongside Office)
│   ├── Message bubbles
│   └── Settings panel
│
├── Office Layer (win32com / pywin32)
│   ├── Word connector  → read/write documents
│   ├── Excel connector → read/write spreadsheets
│   └── PowerPoint connector → read/write slides
│
├── Agent Layer
│   ├── Command parser (understands natural language)
│   ├── Tool executor  (creates tables, sections, etc.)
│   └── Memory manager (conversation context)
│
└── Provider Layer
    ├── Ollama (local — privacy first)
    ├── OpenAI API (coming soon)
    └── Anthropic Claude API (coming soon)
```

---

## Project Structure

```
OfficeIA/
│
├── main.py                    # Entry point
│
├── ui/
│   ├── chat_window.py         # Main chat UI
│   ├── message_bubble.py      # Chat message components
│   └── settings_dialog.py     # Model & API settings
│
├── office/
│   ├── connector.py           # COM automation core (win32com)
│   ├── reader.py              # Read text, tables, structure
│   └── writer.py              # Write text, tables, sections
│
├── agent/
│   ├── agent.py               # Command understanding & routing
│   ├── tools.py               # Summarize, fix, generate, etc.
│   ├── memory.py              # Conversation context
│   └── prompt_builder.py      # LLM prompt construction
│
├── providers/
│   ├── base.py                # Abstract provider interface
│   ├── ollama_provider.py     # Local model (Ollama)
│   └── cloud_provider.py      # Cloud APIs (OpenAI, Claude...)
│
├── core/
│   ├── window_manager.py      # Auto-snap next to Office window
│   ├── config.py              # App settings
│   └── license.py             # License verification (SaaS)
│
├── assets/
│   ├── icon.ico
│   └── style.qss
│
├── build.spec                 # PyInstaller config → .exe
└── requirements.txt
```

---

## Roadmap

- [x] Project structure & architecture design
- [ ] **v0.1** — Word support with Ollama local model
- [ ] **v0.2** — Excel + PowerPoint support
- [ ] **v0.3** — Multiple local model switcher
- [ ] **v0.4** — Cloud providers (OpenAI, Claude, Gemini)
- [ ] **v0.5** — Arabic language optimization
- [ ] **v1.0** — Windows installer (.exe) + auto-update
- [ ] **v1.1** — SaaS licensing system

---

## Why OfficeIA?

| | OfficeIA | Microsoft Copilot | office-agents |
|---|---|---|---|
| Requires Microsoft 365 | ❌ No | ✅ Yes | ✅ Yes |
| Works on Word 2010 | ✅ Yes | ❌ No | ❌ No |
| Local AI (no internet) | ✅ Yes | ❌ No | Optional |
| Free to use | ✅ Yes | ❌ Paid | ✅ Yes |
| User installs in 1 click | ✅ Yes | N/A | ❌ Dev only |
| Arabic language support | ✅ Focus | Partial | ❌ |

---

## Contributing

Pull requests are welcome. For major changes, open an issue first.

```bash
git clone https://github.com/laidanimounir/OfficeIA.git
cd OfficeIA
pip install -r requirements.txt
```

Please follow the existing code structure and add tests where applicable.

---

## License

[MIT](LICENSE) — free to use, modify, and distribute.

---

<div align="center">

Built with Python · pywin32 · CustomTkinter · Ollama

**[laidanimounir](https://github.com/laidanimounir)** · Give a ⭐ if this project helped you!

</div>
