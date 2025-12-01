# Mouse Jiggler Installation Checklist

Use this checklist to ensure proper setup:

## ✅ Pre-Installation

- [ ] You have Microsoft Excel 2010 or later installed
- [ ] You are on Windows (required for Win32 API)
- [ ] You have administrative rights (or can enable macros)

## ✅ Files Check

You should have these files in the folder:

- [ ] `MouseJiggler.bas` - Main module (423 lines)
- [ ] `ThisWorkbook.bas` - Workbook events
- [ ] `Sheet1.bas` - Sheet controls
- [ ] `README.md` - Full documentation
- [ ] `SETUP_INSTRUCTIONS.txt` - Quick guide
- [ ] `INSTALLATION_CHECKLIST.md` - This file

## ✅ Excel Setup Steps

### Step 1: Create Workbook
- [ ] Opened new Excel workbook

### Step 2: Enable Developer Tab (if needed)
- [ ] File → Options → Customize Ribbon
- [ ] Checked "Developer" box
- [ ] Clicked OK

### Step 3: Import VBA Code
- [ ] Pressed `Alt + F11` to open VBA Editor
- [ ] File → Import File → Selected `MouseJiggler.bas`
- [ ] Imported successfully (should see "MouseJiggler" module in Project Explorer)

### Step 4: Add Workbook Events (Optional but Recommended)
- [ ] Double-clicked `ThisWorkbook` in Project Explorer
- [ ] Copied code from `ThisWorkbook.bas` (lines after VERSION header)
- [ ] Pasted into ThisWorkbook module

### Step 5: Save as Macro-Enabled
- [ ] Pressed `Alt + F11` to return to Excel
- [ ] File → Save As
- [ ] Named file: `MouseJiggler.xlsm`
- [ ] Selected type: **Excel Macro-Enabled Workbook (*.xlsm)**
- [ ] Saved successfully

### Step 6: Enable Macros
- [ ] Closed and reopened `MouseJiggler.xlsm`
- [ ] Clicked "Enable Content" in security warning (if prompted)

## ✅ Testing

### First Run Test
- [ ] Pressed `Alt + F8`
- [ ] Selected `MouseMove` macro
- [ ] Clicked "Run"
- [ ] Sheet1 shows monitoring interface with:
  - Row 1: "Cursor Position" label and coordinates
  - Row 2: "Time Elapsed" 
  - Row 3: "Seconds Elapsed"
  - Row 4: "Time Remaining" (with color indicators)
  - Row 5: "Times Activated"
  - Row 6: "Total Run Time"
  - Row 7: "Time to Activate" (editable - default 12:01:00 AM)

### Functionality Test
- [ ] Mouse cursor coordinates updating in B1
- [ ] Timer counting up in B2/B3
- [ ] Time remaining counting down in B4
- [ ] Time remaining cell changes color as it counts down
- [ ] Can stop script with `Esc` key

### Movement Test
- [ ] Left computer idle for configured time
- [ ] Script activated automatically
- [ ] Mouse moved in random patterns
- [ ] Times Activated counter increased
- [ ] Timer reset after activation

## ✅ Configuration

### Basic Settings
- [ ] Set activation time in cell B7
  - Default: `12:01:00 AM` (about 12 hours)
  - Recommended: `00:05:00` (5 minutes for testing)
  - Production: `00:10:00` to `00:15:00` (10-15 minutes)

### Advanced Settings (Optional)
To customize behavior, edit constants in `MouseJiggler.bas`:

- [ ] Adjusted `MIN_MOVE_DISTANCE` / `MAX_MOVE_DISTANCE` (default: 50-150 pixels)
- [ ] Adjusted `MIN_ITERATIONS` / `MAX_ITERATIONS` (default: 3-8 sequences)
- [ ] Adjusted `MIN_DELAY_MS` / `MAX_DELAY_MS` (default: 50-300ms)
- [ ] Adjusted `ACTIVATION_JITTER_PERCENT` (default: 5% time variance)

## ✅ Troubleshooting

If something doesn't work:

### Macros Disabled
- [ ] File → Options → Trust Center → Trust Center Settings
- [ ] Macro Settings → "Disable all macros with notification" or "Enable all macros"
- [ ] Added workbook location to Trusted Locations

### Script Won't Start
- [ ] Verified module name is `MouseJiggler` (check VBA Project Explorer)
- [ ] Verified running `MouseMove` function (not another function)
- [ ] Restarted Excel to reload API declarations

### Compile Errors
- [ ] Re-imported `MouseJiggler.bas` (may have copy/paste issues)
- [ ] Checked all code is inside functions (not floating outside)
- [ ] Verified no missing `End Sub` or `End Function` statements

### Performance Issues
- [ ] Reduced `MAX_ITERATIONS` to 3-5
- [ ] Reduced `MAX_MOVE_DISTANCE` to 75-100
- [ ] Increased `UPDATE_INTERVAL_MS` to 500

## ✅ Final Verification

- [ ] Script runs for at least 5 minutes without errors
- [ ] Mouse movements appear random and natural
- [ ] Display updates correctly
- [ ] Can stop and restart successfully
- [ ] Computer stays awake as expected

## ✅ Optional Enhancements

- [ ] Created desktop shortcut to `MouseJiggler.xlsm`
- [ ] Set workbook to open on Windows startup (if desired)
- [ ] Backed up the `.xlsm` file to safe location
- [ ] Documented your custom settings

---

## 🎉 Installation Complete!

If all items are checked, your Mouse Jiggler is ready to use!

**To Start:** Open `MouseJiggler.xlsm` → Press `Alt+F8` → Run `MouseMove`

**To Stop:** Press `Esc` key multiple times

---

## 📞 Support

If you encounter issues not covered here, see:
- `README.md` - Full documentation with detailed troubleshooting
- `SETUP_INSTRUCTIONS.txt` - Quick reference guide

---

**Note:** Keep this checklist for future reference or when setting up on another computer.

