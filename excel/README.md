# Mouse Jiggler - Installation Guide

A sophisticated, randomized mouse movement script to keep your computer active.

## 📦 What's Included

- `MouseJiggler.bas` - Main VBA module with all mouse movement logic
- `ThisWorkbook.bas` - Workbook event handlers
- `Sheet1.bas` - Sheet controls and buttons
- `README.md` - This file

## 💻 Platform Compatibility

### Windows (Full Support) ✅
- **Excel 2010 or later** with VBA support
- Uses native Win32 API (user32.dll, kernel32.dll)
- All features available
- Follow instructions below

### macOS (Alternative Solutions) 🍎
⚠️ **Important:** The VBA script uses Windows-specific API calls and **will not work on macOS**.

**macOS users have these options:**

1. **Use Python Alternative** (Recommended) - See [macOS Setup](#macos-setup) below
2. **Use AppleScript** - Native macOS scripting
3. **Use Third-Party Apps** - Amphetamine, Caffeine, etc.
4. **Run Windows VM** - Use Parallels/VMware with Windows Excel

Jump to: [macOS Setup Instructions](#macos-setup)

---

## 🚀 Installation Instructions (Windows)

### Method 1: Create New Workbook (Recommended)

1. **Open Excel** and create a new blank workbook

2. **Enable Developer Tab** (if not visible):
   - File → Options → Customize Ribbon
   - Check "Developer" box → OK

3. **Open VBA Editor**:
   - Press `Alt + F11` or click Developer → Visual Basic

4. **Import the modules**:
   
   **a) Import MouseJiggler.bas:**
   - In VBA Editor: File → Import File
   - Select `MouseJiggler.bas`
   - This creates the main module with all functions
   
   **b) Add ThisWorkbook code:**
   - In VBA Project Explorer, double-click `ThisWorkbook`
   - Delete any existing code
   - Open `ThisWorkbook.bas` in a text editor
   - Copy the code (everything AFTER the header lines)
   - Paste into ThisWorkbook module
   
   **c) Add Sheet1 code:**
   - In VBA Project Explorer, double-click `Sheet1`
   - Open `Sheet1.bas` in a text editor
   - Copy the code (everything AFTER the header lines)
   - Paste into Sheet1 module

5. **Setup the worksheet**:
   - Close VBA Editor (or press `Alt + F11` again)
   - You should be on Sheet1
   - The interface will auto-create when you run the script

6. **Enable Macros**:
   - File → Options → Trust Center → Trust Center Settings
   - Macro Settings → "Enable all macros" (or "Disable with notification")
   - OK → OK

7. **Save as Macro-Enabled Workbook**:
   - File → Save As
   - File name: `MouseJiggler.xlsm`
   - Save as type: **Excel Macro-Enabled Workbook (*.xlsm)**
   - Save

### Method 2: Quick Setup (Manual Run)

If you just want to test it quickly:

1. Open Excel → Press `Alt + F11`
2. Insert → Module
3. Copy entire contents of `MouseJiggler.bas`
4. Paste into the module
5. Press `F5` to run `MouseMove`

---

## 🍎 macOS Setup

Since the VBA script uses Windows-specific APIs, macOS users need alternative solutions.

### Option 1: Python Script (Recommended)

**Advantages:** Cross-platform, powerful, easy to customize

**Setup:**

1. **Install Python** (if not already installed):
   ```bash
   # Check if Python is installed
   python3 --version
   
   # If not installed, install via Homebrew
   brew install python3
   ```

2. **Install required package:**
   ```bash
   pip3 install pyautogui
   ```

3. **Create the script:**
   ```bash
   nano mouse_jiggler.py
   ```

4. **Paste this code:**

```python
#!/usr/bin/env python3
"""
Mouse Jiggler for macOS
Randomized mouse movement to prevent sleep/screensaver
"""

import pyautogui
import time
import random
import math
from datetime import datetime

# Configuration
ACTIVATION_TIME_SECONDS = 300  # 5 minutes (adjust as needed)
MIN_MOVE_DISTANCE = 50
MAX_MOVE_DISTANCE = 150
MIN_ITERATIONS = 3
MAX_ITERATIONS = 8

def move_circular(center_x, center_y, radius, steps=30):
    """Move mouse in circular pattern"""
    for i in range(steps):
        angle = (i / steps) * 2 * math.pi
        x = center_x + int(math.cos(angle) * radius)
        y = center_y + int(math.sin(angle) * radius)
        pyautogui.moveTo(x, y, duration=random.uniform(0.01, 0.03))

def move_figure_eight(center_x, center_y, radius, steps=40):
    """Move mouse in figure-8 pattern"""
    for i in range(steps):
        angle = (i / steps) * 4 * math.pi
        x = center_x + int(math.cos(angle) * radius)
        y = center_y + int(math.sin(2 * angle) * radius * 0.5)
        pyautogui.moveTo(x, y, duration=random.uniform(0.01, 0.03))

def move_random_walk(start_x, start_y, steps=10, max_step=20):
    """Random walk pattern"""
    x, y = start_x, start_y
    for _ in range(steps):
        x += random.randint(-max_step, max_step)
        y += random.randint(-max_step, max_step)
        pyautogui.moveTo(x, y, duration=random.uniform(0.02, 0.05))

def micro_jitter(center_x, center_y, duration=0.5):
    """Small random movements (tremor-like)"""
    end_time = time.time() + duration
    while time.time() < end_time:
        x = center_x + random.randint(-3, 3)
        y = center_y + random.randint(-3, 3)
        pyautogui.moveTo(x, y, duration=0.02)
        time.sleep(random.uniform(0.02, 0.05))

def perform_activation():
    """Perform randomized mouse activation"""
    x, y = pyautogui.position()
    iterations = random.randint(MIN_ITERATIONS, MAX_ITERATIONS)
    
    print(f"  Activating! ({iterations} movement sequences)")
    
    for i in range(iterations):
        time.sleep(random.uniform(0.05, 0.3))
        
        pattern = random.randint(1, 4)
        distance = random.randint(MIN_MOVE_DISTANCE, MAX_MOVE_DISTANCE)
        
        if pattern == 1:
            move_circular(x, y, distance // 2)
        elif pattern == 2:
            move_figure_eight(x, y, distance // 3)
        elif pattern == 3:
            move_random_walk(x, y, random.randint(5, 15), distance // 5)
        else:
            micro_jitter(x, y, random.uniform(0.1, 0.5))
    
    # Return to original position
    pyautogui.moveTo(x, y, duration=random.uniform(0.3, 0.6))
    
    # Optional: Random click (70% chance)
    if random.random() < 0.7:
        pyautogui.click()
    
    print(f"  Completed at {datetime.now().strftime('%H:%M:%S')}")

def main():
    """Main monitoring loop"""
    print("=" * 60)
    print("  Mouse Jiggler for macOS")
    print("=" * 60)
    print(f"  Activation time: {ACTIVATION_TIME_SECONDS} seconds")
    print(f"  Press Ctrl+C to stop")
    print("=" * 60)
    
    # Add safety delay (move mouse to corner to abort)
    print("\nStarting in 3 seconds... (move mouse to top-left corner to abort)")
    time.sleep(3)
    
    if pyautogui.position() == (0, 0):
        print("Aborted!")
        return
    
    last_position = pyautogui.position()
    idle_time = 0
    activation_count = 0
    start_time = time.time()
    
    try:
        while True:
            time.sleep(1)
            current_position = pyautogui.position()
            
            # Check if mouse moved manually
            if current_position != last_position:
                idle_time = 0
                last_position = current_position
            else:
                idle_time += 1
            
            # Display status every 10 seconds
            if idle_time % 10 == 0 and idle_time > 0:
                remaining = ACTIVATION_TIME_SECONDS - idle_time
                runtime = int(time.time() - start_time)
                print(f"Idle: {idle_time}s | Remaining: {remaining}s | "
                      f"Activations: {activation_count} | Runtime: {runtime}s")
            
            # Activate if idle time exceeded
            if idle_time >= ACTIVATION_TIME_SECONDS:
                perform_activation()
                idle_time = 0
                activation_count += 1
                last_position = pyautogui.position()
    
    except KeyboardInterrupt:
        runtime = int(time.time() - start_time)
        print("\n" + "=" * 60)
        print(f"  Stopped. Runtime: {runtime}s, Activations: {activation_count}")
        print("=" * 60)

if __name__ == "__main__":
    # Disable PyAutoGUI fail-safe (optional - remove if you want corner abort)
    pyautogui.FAILSAFE = True  # Move to 0,0 (top-left) to abort
    main()
```

5. **Make it executable:**
   ```bash
   chmod +x mouse_jiggler.py
   ```

6. **Run it:**
   ```bash
   python3 mouse_jiggler.py
   ```

7. **Stop it:**
   - Press `Ctrl + C`
   - Or move mouse to top-left corner (if FAILSAFE enabled)

**Configuration:**
Edit these lines in the script:
- `ACTIVATION_TIME_SECONDS = 300` - Change to desired seconds (300 = 5 minutes)
- `MIN_MOVE_DISTANCE = 50` - Minimum movement distance
- `MAX_MOVE_DISTANCE = 150` - Maximum movement distance

---

### Option 2: AppleScript (Native macOS)

**Advantages:** No installation needed, native to macOS

**Setup:**

1. **Open Script Editor** (Applications → Utilities → Script Editor)

2. **Paste this code:**

```applescript
-- Simple Mouse Jiggler for macOS
-- Moves mouse every 5 minutes

set activationSeconds to 300 -- 5 minutes (adjust as needed)
set lastMoveTime to (current date)

display dialog "Mouse Jiggler Started" & return & "Will activate every " & activationSeconds & " seconds" buttons {"OK"} default button 1

repeat
    set currentTime to (current date)
    set elapsedSeconds to (currentTime - lastMoveTime)
    
    if elapsedSeconds ≥ activationSeconds then
        -- Get current position
        set currentPos to do shell script "echo $(osascript -e 'tell application \"System Events\" to return position of mouse')"
        
        -- Move mouse in small circle
        repeat with i from 1 to 20
            set angle to i * 18 -- 360/20 = 18 degrees per step
            set offsetX to 50 * (cos of (angle * pi / 180))
            set offsetY to 50 * (sin of (angle * pi / 180))
            
            do shell script "osascript -e 'tell application \"System Events\" to set position of mouse to {" & offsetX & ", " & offsetY & "}'"
            delay 0.05
        end repeat
        
        -- Optional: Simulate key press
        tell application "System Events"
            key code 63 using {control down} -- Control key
            delay 0.1
        end tell
        
        set lastMoveTime to (current date)
        display notification "Mouse jiggled!" with title "Mouse Jiggler"
    end if
    
    delay 10 -- Check every 10 seconds
end repeat
```

3. **Save as Application:**
   - File → Export
   - File Format: Application
   - Save as: `MouseJiggler.app`

4. **Run:** Double-click `MouseJiggler.app`

5. **Stop:** Force quit the application (Cmd + Q or Force Quit from menu)

---

### Option 3: Third-Party Apps (Easiest)

**Free Apps:**
- **[Amphetamine](https://apps.apple.com/us/app/amphetamine/id937984704)** (Mac App Store) - Highly recommended
- **[Caffeine](https://intelliscapesolutions.com/apps/caffeine)** - Simple menu bar app
- **[KeepingYouAwake](https://github.com/newmarcel/KeepingYouAwake)** - Open source

**Advantages:**
- ✅ No coding required
- ✅ Simple on/off toggle
- ✅ Menu bar integration
- ✅ Trusted and maintained

**Disadvantages:**
- ❌ Less customization
- ❌ No randomization (may be detectable)

---

### Option 4: Windows VM (For Excel VBA)

If you specifically need the Excel VBA version:

1. **Install virtualization software:**
   - Parallels Desktop (paid, best performance)
   - VMware Fusion (paid)
   - VirtualBox (free)

2. **Install Windows** in the VM

3. **Install Excel for Windows**

4. **Use the original VBA script** as documented above

**Note:** This is overkill unless you specifically need Excel VBA functionality.

---

## ⚙️ Configuration

### Set Activation Time

The script checks for inactivity and activates when the timer reaches your set time:

1. In cell **B7**, enter your desired activation time
   - Default: `00:01:00` (1 minute)
   - Examples: `00:05:00` (5 min), `00:10:00` (10 min)
2. Format: `hh:mm:ss`

### Randomization Settings

You can adjust these constants in `MouseJiggler.bas`:

```vba
Private Const MIN_MOVE_DISTANCE As Long = 50         ' Min pixels
Private Const MAX_MOVE_DISTANCE As Long = 150        ' Max pixels
Private Const MIN_ITERATIONS As Long = 3             ' Min movements
Private Const MAX_ITERATIONS As Long = 8             ' Max movements
Private Const MIN_DELAY_MS As Long = 50              ' Min delay
Private Const MAX_DELAY_MS As Long = 300             ' Max delay
Private Const ACTIVATION_JITTER_PERCENT As Double = 0.05  ' Time variance
```

## 🎮 Usage

### Starting the Script

**Option 1: Auto-start (if you added ThisWorkbook code)**
- Just open `MouseJiggler.xlsm`
- Click "Start Monitoring" button (if buttons were created)
- Or run manually...

**Option 2: Manual start**
- Press `Alt + F8` (or Developer → Macros)
- Select `MouseMove`
- Click "Run"

### Stopping the Script

- Press `Esc` key (may need to press several times)
- Or press `Ctrl + Break`
- Or close Excel

### Monitoring

Once running, Sheet1 displays:

| Field | Description |
|-------|-------------|
| **Cursor Position** | Current X, Y coordinates |
| **Time Elapsed** | Time since last activity (hh:mm:ss) |
| **Seconds Elapsed** | Time in seconds |
| **Time Remaining** | Countdown to activation |
| **Times Activated** | How many times script has triggered |
| **Total Run Time** | How long script has been running |
| **Time to Activate** | Your configured threshold (editable) |

### Color Coding

The **Time Remaining** cell changes color as activation approaches:

- 🔵 **Blue** - Normal (< 70% elapsed)
- 🟡 **Yellow** - Warning (70-80% elapsed)
- 🟠 **Orange** - Urgent (80-90% elapsed)
- 🔴 **Red** - Critical (90-95% elapsed)
- ⚡ **Flashing Red/White** - About to activate (> 95% elapsed)

## 🎲 Features

### Randomized Movement Patterns

The script uses 6 different movement patterns, randomly selected:

1. **Circular** - Smooth arcs around current position
2. **Figure-8** - Complex looping patterns
3. **Random Walk** - Unpredictable step-by-step movements
4. **Bezier Curves** - Natural curved movements
5. **Micro-Jitter** - Tiny tremor-like movements
6. **Simple Jiggle** - Enhanced horizontal sweeps

### Anti-Detection Features

- ✅ No predictable patterns
- ✅ Randomized timing (±5% activation variance)
- ✅ Variable movement distances (50-150 pixels)
- ✅ Multiple click patterns (single, double, or no click)
- ✅ Variable keyboard inputs (NumLock, ScrollLock, Shift, Ctrl, or none)
- ✅ Human-like hesitation pauses
- ✅ Natural acceleration/deceleration

## 🔧 Troubleshooting

### "Macros have been disabled"
- Click "Enable Content" in the yellow security bar
- Or: File → Options → Trust Center → add workbook location to Trusted Locations

### Script doesn't start
- Make sure you're running `MouseMove` (not another function)
- Check that API declarations loaded (restart Excel if needed)

### Mouse moves too much/too little
- Adjust `MIN_MOVE_DISTANCE` and `MAX_MOVE_DISTANCE` constants
- Adjust `MIN_ITERATIONS` and `MAX_ITERATIONS` for frequency

### Excel freezes
- The script runs in an infinite loop by design
- Press `Esc` or `Ctrl + Break` to stop
- Don't close Excel forcefully - use `Esc` first

### "Compile error: Invalid outside procedure"
- Make sure all code is properly nested in the functions
- Re-import the `MouseJiggler.bas` module

## 🔒 Security Notes

- This script uses Windows API calls that require macro permissions
- Only run on your own computer
- Some security software may flag mouse automation scripts
- Add Excel to your antivirus exceptions if needed

## ⚠️ Disclaimer

This tool is for legitimate purposes only (preventing screensaver, keeping sessions alive during active work, etc.). Respect your organization's policies and use responsibly.

## 📝 License

Free to use and modify for personal use.

---

**Version:** 2.0  
**Last Updated:** December 2025  
**Compatibility:** 
- **Windows:** Excel 2010 or later (VBA with Win32 API)
- **macOS:** Python 3.x or AppleScript (see macOS Setup section)

