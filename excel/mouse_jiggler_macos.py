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
from datetime import datetime

# ============================================
# CONFIGURATION
# ============================================
ACTIVATION_TIME_SECONDS = 300  # 5 minutes (300 seconds) - adjust as needed
MIN_MOVE_DISTANCE = 50         # Minimum pixels to move
MAX_MOVE_DISTANCE = 150        # Maximum pixels to move
MIN_ITERATIONS = 3             # Minimum number of movement sequences
MAX_ITERATIONS = 8             # Maximum number of movement sequences
CLICK_PROBABILITY = 0.7        # 70% chance to perform click

# ============================================
# MOVEMENT PATTERNS
# ============================================

def move_circular(center_x, center_y, radius, steps=30):
    """Move mouse in circular pattern"""
    for i in range(steps):
        angle = (i / steps) * 2 * math.pi
        x = center_x + int(math.cos(angle) * radius)
        y = center_y + int(math.sin(angle) * radius)
        pyautogui.moveTo(x, y, duration=random.uniform(0.01, 0.03))
        time.sleep(random.uniform(0.005, 0.015))

def move_figure_eight(center_x, center_y, radius, steps=40):
    """Move mouse in figure-8 pattern"""
    for i in range(steps):
        angle = (i / steps) * 4 * math.pi
        x = center_x + int(math.cos(angle) * radius)
        y = center_y + int(math.sin(2 * angle) * radius * 0.5)
        pyautogui.moveTo(x, y, duration=random.uniform(0.01, 0.03))
        time.sleep(random.uniform(0.005, 0.015))

def move_random_walk(start_x, start_y, steps=10, max_step=20):
    """Random walk pattern"""
    x, y = start_x, start_y
    for _ in range(steps):
        x += random.randint(-max_step, max_step)
        y += random.randint(-max_step, max_step)
        pyautogui.moveTo(x, y, duration=random.uniform(0.02, 0.05))
        time.sleep(random.uniform(0.01, 0.03))

def move_bezier_curve(start_x, start_y, end_x, end_y, steps=25):
    """Smooth bezier curve movement"""
    # Random control point
    control_x = (start_x + end_x) // 2 + random.randint(-50, 50)
    control_y = (start_y + end_y) // 2 + random.randint(-50, 50)
    
    for i in range(steps + 1):
        t = i / steps
        # Quadratic Bezier curve formula
        x = int((1-t)**2 * start_x + 2*(1-t)*t * control_x + t**2 * end_x)
        y = int((1-t)**2 * start_y + 2*(1-t)*t * control_y + t**2 * end_y)
        pyautogui.moveTo(x, y, duration=random.uniform(0.01, 0.02))
        time.sleep(random.uniform(0.005, 0.015))

def micro_jitter(center_x, center_y, duration=0.5):
    """Small random movements (tremor-like)"""
    end_time = time.time() + duration
    while time.time() < end_time:
        x = center_x + random.randint(-3, 3)
        y = center_y + random.randint(-3, 3)
        pyautogui.moveTo(x, y, duration=0.02)
        time.sleep(random.uniform(0.02, 0.05))

def simple_jiggle(start_x, start_y, distance):
    """Simple horizontal jiggle with vertical variation"""
    # Move right
    for j in range(distance):
        x = start_x + j
        y = start_y + random.randint(-2, 2)
        pyautogui.moveTo(x, y)
        if j % 5 == 0:
            time.sleep(random.uniform(0.001, 0.003))
    
    # Move left
    for j in range(distance - 1, -1, -1):
        x = start_x + j
        y = start_y + random.randint(-2, 2)
        pyautogui.moveTo(x, y)
        if j % 5 == 0:
            time.sleep(random.uniform(0.001, 0.003))

# ============================================
# MAIN ACTIVATION ROUTINE
# ============================================

def perform_activation():
    """Perform randomized mouse activation sequence"""
    x, y = pyautogui.position()
    iterations = random.randint(MIN_ITERATIONS, MAX_ITERATIONS)
    
    print(f"  🎯 Activating! ({iterations} movement sequences)")
    
    for i in range(iterations):
        # Random pause between movements (human-like hesitation)
        time.sleep(random.uniform(0.05, 0.3))
        
        # Choose random pattern
        pattern = random.randint(1, 6)
        distance = random.randint(MIN_MOVE_DISTANCE, MAX_MOVE_DISTANCE)
        
        if pattern == 1:
            move_circular(x, y, distance // 2)
        elif pattern == 2:
            move_figure_eight(x, y, distance // 3)
        elif pattern == 3:
            move_random_walk(x, y, random.randint(5, 15), distance // 5)
        elif pattern == 4:
            target_x = x + random.randint(-distance, distance)
            target_y = y + random.randint(-distance, distance)
            move_bezier_curve(x, y, target_x, target_y)
        elif pattern == 5:
            simple_jiggle(x, y, distance)
        else:
            micro_jitter(x, y, random.uniform(0.1, 0.5))
    
    # Return to original position with smooth curve
    current_x, current_y = pyautogui.position()
    move_bezier_curve(current_x, current_y, x, y)
    time.sleep(random.uniform(0.05, 0.3))
    
    # Random click pattern
    click_type = random.random()
    if click_type < CLICK_PROBABILITY * 0.7:  # 70% of clicks are single
        pyautogui.click()
    elif click_type < CLICK_PROBABILITY:  # 30% of clicks are double
        pyautogui.doubleClick()
    # Remaining probability: no click
    
    print(f"  ✅ Completed at {datetime.now().strftime('%H:%M:%S')}")

# ============================================
# MAIN MONITORING LOOP
# ============================================

def main():
    """Main monitoring loop"""
    print("=" * 60)
    print("  🖱️  Mouse Jiggler for macOS")
    print("=" * 60)
    print(f"  Activation time: {ACTIVATION_TIME_SECONDS} seconds "
          f"({ACTIVATION_TIME_SECONDS // 60} min {ACTIVATION_TIME_SECONDS % 60} sec)")
    print(f"  Movement range: {MIN_MOVE_DISTANCE}-{MAX_MOVE_DISTANCE} pixels")
    print(f"  Sequences per activation: {MIN_ITERATIONS}-{MAX_ITERATIONS}")
    print(f"  Press Ctrl+C to stop")
    print("=" * 60)
    
    # Add safety delay (abort mechanism)
    print("\n⏳ Starting in 3 seconds... (move mouse to top-left corner to abort)")
    time.sleep(3)
    
    if pyautogui.position()[0] < 10 and pyautogui.position()[1] < 10:
        print("❌ Aborted!")
        return
    
    last_position = pyautogui.position()
    idle_time = 0
    activation_count = 0
    start_time = time.time()
    
    print("\n✅ Monitoring started...\n")
    
    try:
        while True:
            time.sleep(1)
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

