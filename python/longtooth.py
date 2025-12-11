#!/usr/bin/env python3
"""
Mouse Jiggler for macOS
Randomized mouse movement to prevent sleep/screensaver

SETUP:
1. Install Python 3: brew install python3
2. Install PyAutoGUI: pip3 install pyautogui
3. Run: python3 mouse_jiggler_macos.py
4. Stop: Press Ctrl+C

For detailed instructions, see README.md
"""

import pyautogui
import time
import random
import math
import threading
from datetime import datetime

# ============================================
# CONFIGURATION
# ============================================
ACTIVATION_TIME_SECONDS = 30   # 5 minutes (300 seconds) - adjust as needed
MIN_MOVE_DISTANCE = 50         # Minimum pixels to move
MAX_MOVE_DISTANCE = 150        # Maximum pixels to move
MIN_ITERATIONS = 3             # Minimum number of movement sequences
MAX_ITERATIONS = 8             # Maximum number of movement sequences
CLICK_PROBABILITY = 0.7        # 70% chance to perform click
MANUAL_MOVE_THRESHOLD = 20     # Pixels of movement to consider "manual" (increased sensitivity)

# Auto-stop time (24-hour format "HH:MM" or None to disable)
STOP_TIME = "17:00"            # Examples: "17:00" = 5PM, "09:30" = 9:30AM, None = disabled

# Global state for interruption detection
_activation_in_progress = False
_activation_start_pos = None
_manual_interrupt = False
_last_automated_pos = None
_monitor_thread = None
_monitor_stop = False

# ============================================
# TIME-BASED STOP DETECTION
# ============================================

def check_stop_time():
    """Check if current time >= STOP_TIME. Returns True if should stop."""
    if not STOP_TIME:
        return False
    try:
        h, m = map(int, STOP_TIME.split(':'))
        now = datetime.now()
        return now.hour > h or (now.hour == h and now.minute >= m)
    except:
        return False

# ============================================
# INTERRUPTION DETECTION
# ============================================

def _background_movement_monitor():
    """
    Background thread that continuously monitors for manual mouse movement.
    If mouse moves significantly from expected position, sets interrupt flag.
    """
    global _manual_interrupt, _last_automated_pos, _activation_in_progress
    
    while not _monitor_stop:
        try:
            if _activation_in_progress and _last_automated_pos is not None:
                current_pos = pyautogui.position()
                
                # Ensure current_pos is valid
                if current_pos is None:
                    time.sleep(0.05)
                    continue
                
                # Calculate distance from last known automated position
                dx = abs(current_pos[0] - _last_automated_pos[0])
                dy = abs(current_pos[1] - _last_automated_pos[1])
                distance = dx + dy
                
                # If mouse jumped significantly (more than expected), likely manual
                # We use a threshold of MANUAL_MOVE_THRESHOLD pixels
                if distance > MANUAL_MOVE_THRESHOLD:
                    _manual_interrupt = True
        except (TypeError, AttributeError):
            # Handle case where position might be None or invalid
            pass
        
        time.sleep(0.05)  # Check every 50ms for responsiveness

def start_movement_monitor():
    """Start the background movement monitoring thread"""
    global _monitor_thread, _monitor_stop
    _monitor_stop = False
    _monitor_thread = threading.Thread(target=_background_movement_monitor, daemon=True)
    _monitor_thread.start()

def stop_movement_monitor():
    """Stop the background movement monitoring thread"""
    global _monitor_stop
    _monitor_stop = True

def update_automated_position(x, y):
    """Update the last known automated mouse position"""
    global _last_automated_pos
    _last_automated_pos = (x, y)

def check_manual_movement():
    """
    Check if user manually moved the mouse during automated sequence.
    Returns True if manual movement detected (should abort).
    """
    global _manual_interrupt
    return _manual_interrupt

def reset_interrupt_detection(start_pos):
    """Reset interrupt detection for new activation sequence"""
    global _activation_start_pos, _manual_interrupt, _activation_in_progress, _last_automated_pos
    _activation_start_pos = start_pos
    _activation_in_progress = True
    _manual_interrupt = False
    _last_automated_pos = start_pos

def end_interrupt_detection():
    """End interrupt detection after activation complete"""
    global _activation_in_progress, _last_automated_pos
    _activation_in_progress = False
    _last_automated_pos = None

def set_manual_interrupt():
    """Signal that manual movement was detected"""
    global _manual_interrupt
    _manual_interrupt = True

# ============================================
# MOVEMENT PATTERNS (with interrupt detection)
# ============================================

def move_circular(center_x, center_y, radius, steps=30):
    """Move mouse in circular pattern. Returns False if interrupted."""
    for i in range(steps):
        if check_manual_movement():
            return False
        angle = (i / steps) * 2 * math.pi
        x = center_x + int(math.cos(angle) * radius)
        y = center_y + int(math.sin(angle) * radius)
        pyautogui.moveTo(x, y, duration=random.uniform(0.01, 0.03))
        update_automated_position(x, y)
        time.sleep(random.uniform(0.005, 0.015))
    return True

def move_figure_eight(center_x, center_y, radius, steps=40):
    """Move mouse in figure-8 pattern. Returns False if interrupted."""
    for i in range(steps):
        if check_manual_movement():
            return False
        angle = (i / steps) * 4 * math.pi
        x = center_x + int(math.cos(angle) * radius)
        y = center_y + int(math.sin(2 * angle) * radius * 0.5)
        pyautogui.moveTo(x, y, duration=random.uniform(0.01, 0.03))
        update_automated_position(x, y)
        time.sleep(random.uniform(0.005, 0.015))
    return True

def move_random_walk(start_x, start_y, steps=10, max_step=20):
    """Random walk pattern. Returns False if interrupted."""
    x, y = start_x, start_y
    for _ in range(steps):
        if check_manual_movement():
            return False
        x += random.randint(-max_step, max_step)
        y += random.randint(-max_step, max_step)
        pyautogui.moveTo(x, y, duration=random.uniform(0.02, 0.05))
        update_automated_position(x, y)
        time.sleep(random.uniform(0.01, 0.03))
    return True

def move_bezier_curve(start_x, start_y, end_x, end_y, steps=25):
    """Smooth bezier curve movement. Returns False if interrupted."""
    # Random control point
    control_x = (start_x + end_x) // 2 + random.randint(-50, 50)
    control_y = (start_y + end_y) // 2 + random.randint(-50, 50)
    
    for i in range(steps + 1):
        if check_manual_movement():
            return False
        t = i / steps
        # Quadratic Bezier curve formula
        x = int((1-t)**2 * start_x + 2*(1-t)*t * control_x + t**2 * end_x)
        y = int((1-t)**2 * start_y + 2*(1-t)*t * control_y + t**2 * end_y)
        pyautogui.moveTo(x, y, duration=random.uniform(0.01, 0.02))
        update_automated_position(x, y)
        time.sleep(random.uniform(0.005, 0.015))
    return True

def micro_jitter(center_x, center_y, duration=0.5):
    """Small random movements (tremor-like). Returns False if interrupted."""
    end_time = time.time() + duration
    while time.time() < end_time:
        if check_manual_movement():
            return False
        x = center_x + random.randint(-3, 3)
        y = center_y + random.randint(-3, 3)
        pyautogui.moveTo(x, y, duration=0.02)
        update_automated_position(x, y)
        time.sleep(random.uniform(0.02, 0.05))
    return True

def simple_jiggle(start_x, start_y, distance):
    """Simple horizontal jiggle with vertical variation. Returns False if interrupted."""
    # Move right
    for j in range(distance):
        if check_manual_movement():
            return False
        x = start_x + j
        y = start_y + random.randint(-2, 2)
        pyautogui.moveTo(x, y)
        update_automated_position(x, y)
        if j % 5 == 0:
            time.sleep(random.uniform(0.001, 0.003))
    
    # Move left
    for j in range(distance - 1, -1, -1):
        if check_manual_movement():
            return False
        x = start_x + j
        y = start_y + random.randint(-2, 2)
        pyautogui.moveTo(x, y)
        update_automated_position(x, y)
        if j % 5 == 0:
            time.sleep(random.uniform(0.001, 0.003))
    return True

# ============================================
# MAIN ACTIVATION ROUTINE
# ============================================

def perform_activation():
    """
    Perform randomized mouse activation sequence.
    Returns True if completed, False if interrupted by manual movement.
    """
    x, y = pyautogui.position()
    reset_interrupt_detection((x, y))
    iterations = random.randint(MIN_ITERATIONS, MAX_ITERATIONS)
    
    print(f"  🎯 Activating! ({iterations} movement sequences) - Move mouse to abort")
    
    try:
        for i in range(iterations):
            # Check for interrupt before starting new sequence
            if check_manual_movement():
                print(f"  ⚠️  Interrupted by manual mouse movement - aborting activation")
                return False
            
            # Random pause between movements (human-like hesitation)
            time.sleep(random.uniform(0.05, 0.3))
            
            # Choose random pattern
            pattern = random.randint(1, 6)
            distance = random.randint(MIN_MOVE_DISTANCE, MAX_MOVE_DISTANCE)
            
            success = False
            if pattern == 1:
                success = move_circular(x, y, distance // 2)
            elif pattern == 2:
                success = move_figure_eight(x, y, distance // 3)
            elif pattern == 3:
                success = move_random_walk(x, y, random.randint(5, 15), distance // 5)
            elif pattern == 4:
                target_x = x + random.randint(-distance, distance)
                target_y = y + random.randint(-distance, distance)
                success = move_bezier_curve(x, y, target_x, target_y)
            elif pattern == 5:
                success = simple_jiggle(x, y, distance)
            else:
                success = micro_jitter(x, y, random.uniform(0.1, 0.5))
            
            # If movement was interrupted, abort entire activation
            if not success:
                print(f"  ⚠️  Interrupted by manual mouse movement - aborting activation")
                return False
        
        # Return to original position with smooth curve
        current_x, current_y = pyautogui.position()
        if not move_bezier_curve(current_x, current_y, x, y):
            print(f"  ⚠️  Interrupted during return - aborting activation")
            return False
        
        time.sleep(random.uniform(0.05, 0.3))
        
        # Random click pattern
        click_type = random.random()
        if click_type < CLICK_PROBABILITY * 0.7:  # 70% of clicks are single
            pyautogui.click()
        elif click_type < CLICK_PROBABILITY:  # 30% of clicks are double
            pyautogui.doubleClick()
        # Remaining probability: no click
        
        print(f"  ✅ Completed at {datetime.now().strftime('%H:%M:%S')}")
        return True
    finally:
        # Always clean up interrupt detection when done
        end_interrupt_detection()

# ============================================
# MAIN MONITORING LOOP
# ============================================

def main():
    """Main monitoring loop"""
    print("=" * 60)
    print("  🖱️  Mouse Jiggler for macOS (Responsive Edition)")
    print("=" * 60)
    print(f"  Activation time: {ACTIVATION_TIME_SECONDS} seconds "
          f"({ACTIVATION_TIME_SECONDS // 60} min {ACTIVATION_TIME_SECONDS % 60} sec)")
    print(f"  Movement range: {MIN_MOVE_DISTANCE}-{MAX_MOVE_DISTANCE} pixels")
    print(f"  Sequences per activation: {MIN_ITERATIONS}-{MAX_ITERATIONS}")
    print(f"  Manual movement threshold: {MANUAL_MOVE_THRESHOLD} pixels")
    if STOP_TIME:
        print(f"  Auto-stop time: {STOP_TIME}")
    print(f"  Press Ctrl+C to stop manually")
    print("=" * 60)
    
    # Start background movement monitor
    start_movement_monitor()
    print("  ✓ Background movement monitor started (50ms polling)")
    
    # Add safety delay (abort mechanism)
    print("\n⏳ Starting in 3 seconds... (move mouse to top-left corner to abort)")
    time.sleep(3)
    
    if pyautogui.position()[0] < 10 and pyautogui.position()[1] < 10:
        print("❌ Aborted!")
        stop_movement_monitor()
        return
    
    last_position = pyautogui.position()
    idle_time = 0
    activation_count = 0
    start_time = time.time()
    
    print("\n✅ Monitoring started...")
    print("💡 Tip: Move your mouse during activation to immediately abort!\n")
    
    try:
        while True:
            time.sleep(1)
            
            # Check if we've reached the stop time
            if check_stop_time():
                print(f"\n⏰ Auto-stop time reached: {STOP_TIME}")
                break
            
            current_position = pyautogui.position()
            
            # Check if mouse moved manually
            if current_position != last_position:
                if idle_time > 0:  # Only print if resetting from idle
                    print(f"↻ Mouse moved manually - timer reset")
                idle_time = 0
                last_position = current_position
            else:
                idle_time += 1
            
            # Display status periodically
            if idle_time > 0 and idle_time % 30 == 0:  # Every 30 seconds
                remaining = ACTIVATION_TIME_SECONDS - idle_time
                runtime = int(time.time() - start_time)
                runtime_min = runtime // 60
                runtime_sec = runtime % 60
                
                # Color-coded output based on remaining time
                if remaining <= 10:
                    status_emoji = "🔴"
                elif remaining <= 30:
                    status_emoji = "🟠"
                elif remaining <= 60:
                    status_emoji = "🟡"
                else:
                    status_emoji = "🟢"
                
                print(f"{status_emoji} Idle: {idle_time}s | Remaining: {remaining}s | "
                      f"Activations: {activation_count} | Runtime: {runtime_min}m {runtime_sec}s")
            
            # Activate if idle time exceeded (with slight jitter)
            activation_threshold = ACTIVATION_TIME_SECONDS + random.randint(-2, 2)
            if idle_time >= activation_threshold:
                perform_activation()
                idle_time = 0
                activation_count += 1
                last_position = pyautogui.position()
                print()  # Blank line for readability
    
    except KeyboardInterrupt:
        runtime = int(time.time() - start_time)
        runtime_min = runtime // 60
        runtime_sec = runtime % 60
        print("\n" + "=" * 60)
        print(f"  🛑 Stopped by user")
        print(f"  Runtime: {runtime_min}m {runtime_sec}s")
        print(f"  Total Activations: {activation_count}")
        print("=" * 60)
    except Exception as e:
        print(f"\n❌ Error: {e}")
        print("Make sure PyAutoGUI is installed: pip3 install pyautogui")
    finally:
        # Stop the background monitor thread
        stop_movement_monitor()
        print("  ✓ Background monitor stopped")

# ============================================
# ENTRY POINT
# ============================================

if __name__ == "__main__":
    # Enable PyAutoGUI fail-safe (move to top-left corner to abort)
    pyautogui.FAILSAFE = True
    
    # Verify PyAutoGUI is working
    try:
        pyautogui.position()
    except Exception as e:
        print("❌ Error: PyAutoGUI not working properly")
        print("Make sure you've installed it: pip3 install pyautogui")
        print(f"Error details: {e}")
        exit(1)
    
    main()

