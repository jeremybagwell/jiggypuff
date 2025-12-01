# 📦 Mouse Jiggler - Package Contents

## Overview

This package contains everything you need to deploy a sophisticated, undetectable mouse movement script for Excel.

---

## 📁 Files Included

### Windows Files (VBA/Excel)

#### 1. **MouseJiggler.bas** (Main VBA Module)
- **Size:** ~423 lines
- **Purpose:** Core functionality with randomized mouse movements
- **Contains:**
  - Windows API declarations (SetCursorPos, mouse_event, etc.)
  - Main `MouseMove()` monitoring loop
  - 6 different randomized movement patterns:
    - Circular movements
    - Figure-8 patterns
    - Random walks
    - Bezier curves
    - Micro-jitter
    - Simple jiggle
  - Randomization helper functions
  - Anti-detection features
- **Import to:** Standard Module in VBA Project

#### 2. **ThisWorkbook.bas** (Workbook Events)
- **Size:** ~35 lines
- **Purpose:** Auto-start and cleanup handlers
- **Contains:**
  - `Workbook_Open()` - Welcome message on file open
  - `Workbook_BeforeClose()` - Confirmation before closing
- **Import to:** ThisWorkbook object in VBA Project
- **Note:** Copy code only (skip VERSION headers)

#### 3. **Sheet1.bas** (Sheet Controls)
- **Size:** ~60 lines
- **Purpose:** User interface buttons (optional)
- **Contains:**
  - Start/Stop button creation
  - `StartMonitoring()` - Launch the script
  - `StopMonitoring()` - Halt the script
- **Import to:** Sheet1 object in VBA Project
- **Note:** Copy code only (skip VERSION headers)

---

### macOS Files (Python & AppleScript)

#### 4. **mouse_jiggler_macos.py** (Python Script)
- **Size:** ~280 lines
- **Purpose:** Full-featured mouse jiggler for macOS
- **Contains:**
  - 6 randomized movement patterns (same as VBA version)
  - Circular, figure-8, bezier curves, random walk, micro-jitter, simple jiggle
  - Real-time console monitoring
  - Color-coded status indicators
  - Configurable activation time and distances
- **Requirements:** Python 3.x, PyAutoGUI library
- **Run:** `python3 mouse_jiggler_macos.py`

#### 5. **mouse_jiggler_macos.scpt** (AppleScript)
- **Size:** ~100 lines
- **Purpose:** Native macOS solution (no dependencies)
- **Contains:**
  - Simple circular mouse movement
  - Notification alerts
  - Configurable timing
- **Requirements:** macOS only (built-in)
- **Run:** Open in Script Editor, export as Application

---

### Documentation Files

#### 6. **README.md** (Full Documentation)
- **Size:** ~500+ lines
- **Purpose:** Complete reference guide for both Windows and macOS
- **Sections:**
  - Platform compatibility notes
  - Windows installation (Excel VBA)
  - macOS installation (Python & AppleScript)
  - Configuration guide
  - Usage instructions
  - Feature descriptions
  - Troubleshooting guide                 
  - Security notes
- **Read:** View in text editor or GitHub/Markdown viewer

#### 7. **START_HERE.txt** (Welcome Guide)
- **Size:** ~100 lines
- **Purpose:** First file to read, orientation for new users
- **Format:** Plain text with ASCII art
- **Read:** Any text editor

#### 8. **SETUP_INSTRUCTIONS.txt** (Quick Start)
- **Size:** ~80 lines
- **Purpose:** Fast setup guide for experienced users (Windows)
- **Format:** Plain text, easy to print
- **Read:** Any text editor

#### 9. **INSTALLATION_CHECKLIST.md** (Step-by-Step)
- **Size:** ~250 lines
- **Purpose:** Interactive checklist for first-time setup (Windows)
- **Format:** Markdown with checkboxes
- **Use:** Follow step-by-step, check off items as you complete them

#### 10. **PACKAGE_CONTENTS.md** (This File)
- **Purpose:** Overview of all included files
- **Read:** You're reading it now! 📖

---

## 🎯 Deployment Options

### Option A: Manual Import (Recommended)
**Best for:** Most users, full control

1. Create new Excel workbook
2. Import `MouseJiggler.bas` via VBA Editor
3. Optionally copy `ThisWorkbook.bas` and `Sheet1.bas` code
4. Save as `MouseJiggler.xlsm`
5. Run `MouseMove` macro

**Pros:** Clean, simple, customizable  
**Cons:** Requires manual setup (~5 minutes)

### Option B: Pre-Built Workbook
**Best for:** Quick deployment, multiple computers

1. Follow Option A once to create master workbook
2. Distribute the `.xlsm` file
3. Recipients just need to enable macros and run

**Pros:** Zero setup for end users  
**Cons:** Requires initial workbook creation

### Option C: Add-In
**Best for:** Always-available tool

1. Save workbook as `.xlam` instead of `.xlsm`
2. Install to `%APPDATA%\Microsoft\AddIns\`
3. Enable in Excel: File → Options → Add-ins

**Pros:** Auto-loads with Excel  
**Cons:** More complex setup

---

## 🔧 Configuration Reference

### Cell B7: Activation Time
The time threshold for idle detection:

| Value | Description | Use Case |
|-------|-------------|----------|
| `00:01:00` | 1 minute | Testing |
| `00:05:00` | 5 minutes | Frequent activity needed |
| `00:10:00` | 10 minutes | Normal office use |
| `00:15:00` | 15 minutes | Standard setting |
| `00:30:00` | 30 minutes | Infrequent use |

### Constants in MouseJiggler.bas

```vba
' Movement distances (pixels)
MIN_MOVE_DISTANCE = 50        ' Smaller = less noticeable
MAX_MOVE_DISTANCE = 150       ' Larger = more visible

' Number of movement sequences per activation
MIN_ITERATIONS = 3            ' Fewer = faster activation
MAX_ITERATIONS = 8            ' More = longer activity burst

' Timing delays (milliseconds)
MIN_DELAY_MS = 50             ' Faster movements
MAX_DELAY_MS = 300            ' Slower, more human-like

' Activation timing variance
ACTIVATION_JITTER_PERCENT = 0.05   ' 5% randomization
```

---

## 🎲 How It Works

### 1. Monitoring Phase
- Script reads current cursor position every 250ms (±50ms random)
- Tracks time since last mouse movement
- Updates Sheet1 dashboard with real-time info
- Color-codes urgency levels

### 2. Activation Phase
When idle timer reaches threshold:
- Randomly selects 3-8 movement patterns
- Performs sequences with randomized parameters:
  - Movement distance: 50-150 pixels
  - Pattern type: 6 different options
  - Timing: Variable delays between actions
- Optional mouse click (70% single, 20% double, 10% none)
- Optional keyboard input (NumLock, ScrollLock, Shift, Ctrl, or none)

### 3. Reset Phase
- Returns cursor to approximate original position
- Resets idle timer
- Increments activation counter
- Continues monitoring

---

## 🛡️ Anti-Detection Features

| Feature | Purpose |
|---------|---------|
| **6 Movement Patterns** | No predictable sequence |
| **Randomized Distances** | Different every time (50-150px) |
| **Variable Timing** | No fixed intervals |
| **Activation Jitter** | Doesn't activate at exact same time |
| **Bezier Curves** | Natural acceleration/deceleration |
| **Multiple Click Types** | Single, double, or no click |
| **Varied Key Inputs** | Different keys each time |
| **Micro-Pauses** | Human-like hesitation |
| **Position Variance** | Slight offsets when returning |

---

## 📊 System Requirements

### Windows (VBA/Excel Version)

**Minimum:**
- **OS:** Windows 7 or later
- **Excel:** 2010 or later
- **RAM:** Standard Excel requirements
- **Permissions:** Ability to enable macros

**Recommended:**
- **OS:** Windows 10/11
- **Excel:** 2016 or later (better VBA performance)
- **Macro Security:** Trusted location configured

### macOS (Python Version)

**Minimum:**
- **OS:** macOS 10.12 (Sierra) or later
- **Python:** 3.6 or later
- **Libraries:** PyAutoGUI
- **Permissions:** Accessibility access for screen control

**Installation:**
```bash
brew install python3          # If not already installed
pip3 install pyautogui       # Required library
```

### macOS (AppleScript Version)

**Minimum:**
- **OS:** macOS 10.10 (Yosemite) or later
- **Requirements:** Built-in Script Editor (no additional software)
- **Permissions:** Accessibility access for system events

### Not Supported
- ❌ Excel Online (no VBA support)
- ❌ Google Sheets (different scripting language)
- ❌ Linux (possible with Python, but untested)

---

## 🚀 Quick Start

### Windows (Excel VBA)

1. Open Excel
2. Press `Alt + F11`
3. File → Import → `MouseJiggler.bas`
4. Press `Alt + F11` (back to Excel)
5. Save as `.xlsm`
6. Press `Alt + F8` → Run `MouseMove`
7. Done! ✅

### macOS (Python)

1. Open Terminal
2. `pip3 install pyautogui`
3. `python3 mouse_jiggler_macos.py`
4. Press `Ctrl + C` to stop
5. Done! ✅

### macOS (AppleScript)

1. Open `mouse_jiggler_macos.scpt` in Script Editor
2. File → Export → Application
3. Run the application
4. Done! ✅

---

## 📞 Support

### Common Issues

| Problem | Solution |
|---------|----------|
| Macros disabled | Click "Enable Content" or add to Trusted Locations |
| Won't start | Verify module imported, restart Excel |
| Compile errors | Re-import `MouseJiggler.bas` |
| Too much movement | Reduce `MAX_MOVE_DISTANCE` and `MAX_ITERATIONS` |
| Excel freezes | Press `Esc` to stop (it's a loop by design) |

### Documentation Hierarchy

1. **Quick Start:** `SETUP_INSTRUCTIONS.txt`
2. **Step-by-Step:** `INSTALLATION_CHECKLIST.md`
3. **Full Reference:** `README.md`
4. **Overview:** `PACKAGE_CONTENTS.md` (this file)

---

## ⚖️ Legal & Ethics

### Intended Use
- Preventing screensaver during active work
- Keeping remote sessions alive during breaks
- Testing computer activity monitoring
- Demonstrating VBA capabilities

### Not Intended For
- ❌ Deceiving employers about work hours
- ❌ Circumventing security policies
- ❌ Unauthorized system access
- ❌ Any unethical or illegal purposes

**Use responsibly and follow your organization's policies.**

---

## 🔄 Version History

### Version 2.0 (Current)
- ✅ 6 randomized movement patterns
- ✅ Anti-detection features
- ✅ Comprehensive documentation
- ✅ Optimized performance
- ✅ Fixed Win32 API library names (user32)

### Version 1.0
- Basic mouse jiggling functionality
- Simple back-and-forth movement
- Timer display

---

## 📝 License

**Free to use and modify for personal/educational purposes.**

No warranty provided. Use at your own risk.

---

## 🎉 Enjoy!

You now have a professional-grade mouse jiggler with enterprise-level randomization and complete documentation.

**Remember:** The goal is to keep your computer awake during legitimate work breaks, not to deceive anyone. Use ethically! 👍

---

*Last Updated: December 2025*  
*Package Version: 2.0*  
*Compatibility:*
- *Windows: Excel 2010+ (VBA)*
- *macOS: Python 3.6+ or AppleScript*

