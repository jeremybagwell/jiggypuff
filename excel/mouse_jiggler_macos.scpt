(*
Mouse Jiggler for macOS - AppleScript Version
Keeps your Mac awake by simulating mouse activity

SETUP:
1. Open this file in Script Editor (Applications → Utilities → Script Editor)
2. Adjust activationSeconds below (default 300 = 5 minutes)
3. File → Export → Save as Application
4. Run the application
5. To stop: Force quit the application (Cmd+Q)

For more advanced features, use the Python version (see README.md)
*)

-- ============================================
-- CONFIGURATION
-- ============================================
set activationSeconds to 300 -- 5 minutes (adjust as needed)
set moveRadius to 80 -- Radius of circular movement in pixels

-- ============================================
-- STARTUP
-- ============================================
display dialog "Mouse Jiggler Started!" & return & return & "Settings:" & return & "• Activation time: " & activationSeconds & " seconds (" & (activationSeconds / 60) & " min)" & return & "• Movement radius: " & moveRadius & " pixels" & return & return & "The script will move your mouse in a circle every " & activationSeconds & " seconds." & return & return & "To stop: Force quit this application (Cmd+Q)" buttons {"Start"} default button 1 with title "Mouse Jiggler for macOS"

set lastMoveTime to (current date)
set activationCount to 0
set startTime to (current date)

-- ============================================
-- MAIN LOOP
-- ============================================
repeat
	set currentTime to (current date)
	set elapsedSeconds to (currentTime - lastMoveTime)
	
	-- Check if it's time to activate
	if elapsedSeconds ≥ activationSeconds then
		try
			-- Get current mouse position
			set mousePos to do shell script "python3 -c 'import Cocoa; print(Cocoa.NSEvent.mouseLocation().x, Cocoa.NSEvent.mouseLocation().y)'"
			set AppleScript's text item delimiters to " "
			set posCoords to text items of mousePos
			set centerX to item 1 of posCoords as number
			set centerY to item 2 of posCoords as number
			
			-- Move mouse in circular pattern
			repeat with i from 0 to 19
				set angle to i * 18 -- 360/20 = 18 degrees per step
				set angleRad to angle * pi / 180
				
				-- Calculate new position
				set newX to centerX + (moveRadius * (cos angleRad))
				set newY to centerY + (moveRadius * (sin angleRad))
				
				-- Move mouse (using cliclick if installed, otherwise Python)
				try
					do shell script "cliclick m:" & newX & "," & newY
				on error
					-- Fallback to Python if cliclick not installed
					do shell script "python3 -c 'import Cocoa; Cocoa.CGWarpMouseCursorPosition((int(" & newX & "), int(" & newY & ")))'"
				end try
				
				delay 0.05 -- 50ms delay between movements
			end repeat
			
			-- Return to original position
			try
				do shell script "cliclick m:" & centerX & "," & centerY
			on error
				do shell script "python3 -c 'import Cocoa; Cocoa.CGWarpMouseCursorPosition((int(" & centerX & "), int(" & centerY & ")))'"
			end try
			
			-- Optional: Simulate key press (Control key - harmless)
			tell application "System Events"
				key code 59 using {control down} -- Right Control key
				delay 0.1
			end tell
			
			-- Update counters
			set activationCount to activationCount + 1
			set lastMoveTime to (current date)
			
			-- Show notification
			set totalRuntime to ((current date) - startTime)
			display notification "Mouse activated! (Count: " & activationCount & ", Runtime: " & (totalRuntime / 60) & " min)" with title "Mouse Jiggler" sound name "Pop"
			
		on error errMsg
			display notification "Error: " & errMsg with title "Mouse Jiggler Error"
		end try
	end if
	
	-- Check every 10 seconds to reduce CPU usage
	delay 10
end repeat

-- ============================================
-- HELPER FUNCTIONS
-- ============================================

-- Note: This script requires either:
-- 1. cliclick (install: brew install cliclick)
-- 2. Python 3 with PyObjC (usually pre-installed on macOS)
-- 
-- If neither work, install cliclick:
--   brew install cliclick

