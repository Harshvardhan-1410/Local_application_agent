"""
Google ADK Agent: Windows Native App Computer Use
Supports: MS Word, Excel, Outlook, VS Code, Notepad, and any Win32/UWP app
"""

import asyncio
import subprocess
import time
import os
from google.adk.agents import Agent
from google.adk.tools import FunctionTool

# ─── Optional imports (graceful degradation if not on Windows) ────────────────
try:
    import pywinauto
    from pywinauto import Application, Desktop
    from pywinauto.keyboard import send_keys
    from pywinauto.findwindows import find_windows
    PYWINAUTO_AVAILABLE = True
except ImportError:
    PYWINAUTO_AVAILABLE = False

try:
    import pyautogui
    pyautogui.FAILSAFE = True          # Move mouse to top-left to abort
    pyautogui.PAUSE = 0.3              # Small pause between actions
    PYAUTOGUI_AVAILABLE = True
except ImportError:
    PYAUTOGUI_AVAILABLE = False

try:
    import win32gui
    import win32con
    import win32api
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 1 — Launch Application
# ═══════════════════════════════════════════════════════════════════════════════

def launch_application(app_name: str, file_path: str = "") -> dict:
    """
    Launch a Windows native application.

    Args:
        app_name: One of 'word', 'excel', 'outlook', 'vscode', 'notepad',
                  'powerpoint', or a full executable path.
        file_path: Optional file to open with the application.

    Returns:
        dict with 'success' bool, 'message' str, and 'pid' int.
    """
    app_map = {
        "word":        r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
        "excel":       r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE",
        "outlook":     r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE",
        "powerpoint":  r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE",
        "vscode":      r"C:\Users\HARSHVARDHAN\AppData\Local\Programs\Microsoft VS Code\Code.exe",
        "notepad":     "notepad.exe",
        "paint":       "mspaint.exe",
        "calculator":  "calc.exe",
        "explorer":    "explorer.exe",
    }

    exe = app_map.get(app_name.lower(), app_name)
    exe = os.path.expandvars(exe)          # Expand %USERNAME% etc.

    cmd = [exe]
    if file_path:
        cmd.append(file_path)

    try:
        proc = subprocess.Popen(cmd, shell=False)
        time.sleep(2)                       # Let the window appear
        return {
            "success": True,
            "message": f"Launched '{app_name}' (PID {proc.pid}).",
            "pid": proc.pid,
        }
    except FileNotFoundError:
        # Fallback: try via shell (handles PATH-resolvable commands)
        try:
            proc = subprocess.Popen(cmd, shell=True)
            time.sleep(2)
            return {"success": True, "message": f"Launched '{app_name}' via shell.", "pid": proc.pid}
        except Exception as e:
            return {"success": False, "message": str(e), "pid": -1}
    except Exception as e:
        return {"success": False, "message": str(e), "pid": -1}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 2 — List Open Windows
# ═══════════════════════════════════════════════════════════════════════════════

def list_open_windows() -> dict:
    """
    Return a list of currently visible top-level windows.

    Returns:
        dict with 'windows' list of {'title': str, 'hwnd': int}.
    """
    windows = []

    if WIN32_AVAILABLE:
        def callback(hwnd, _):
            if win32gui.IsWindowVisible(hwnd):
                title = win32gui.GetWindowText(hwnd)
                if title.strip():
                    windows.append({"title": title, "hwnd": hwnd})
        win32gui.EnumWindows(callback, None)
    elif PYWINAUTO_AVAILABLE:
        desktop = Desktop(backend="uia")
        for win in desktop.windows():
            try:
                windows.append({"title": win.window_text(), "hwnd": win.handle})
            except Exception:
                pass
    else:
        return {"windows": [], "message": "win32gui/pywinauto not available."}

    return {"windows": windows}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 3 — Focus Window
# ═══════════════════════════════════════════════════════════════════════════════

def focus_window(title_substring: str) -> dict:
    """
    Bring a window to the foreground by matching a substring of its title.

    Args:
        title_substring: Part of the window title to search for (case-insensitive).

    Returns:
        dict with 'success' bool and 'message' str.
    """
    if WIN32_AVAILABLE:
        found = []
        def callback(hwnd, _):
            t = win32gui.GetWindowText(hwnd)
            if title_substring.lower() in t.lower() and win32gui.IsWindowVisible(hwnd):
                found.append(hwnd)
        win32gui.EnumWindows(callback, None)

        if found:
            hwnd = found[0]
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
            time.sleep(0.5)
            return {"success": True, "message": f"Focused: {win32gui.GetWindowText(hwnd)}"}
        return {"success": False, "message": f"No window matching '{title_substring}'."}

    elif PYWINAUTO_AVAILABLE:
        try:
            wins = find_windows(title_re=f".*{title_substring}.*")
            if wins:
                app = Application().connect(handle=wins[0])
                app.window(handle=wins[0]).set_focus()
                return {"success": True, "message": "Window focused."}
        except Exception as e:
            return {"success": False, "message": str(e)}

    return {"success": False, "message": "No window automation library available."}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 4 — Type Text
# ═══════════════════════════════════════════════════════════════════════════════

def type_text(text: str, interval: float = 0.05) -> dict:
    """
    Type text into the currently focused window.

    Args:
        text: The text string to type.
        interval: Seconds between keystrokes (default 0.05).

    Returns:
        dict with 'success' bool and 'message' str.
    """
    if PYAUTOGUI_AVAILABLE:
        pyautogui.typewrite(text, interval=interval)
        return {"success": True, "message": f"Typed {len(text)} characters."}
    elif PYWINAUTO_AVAILABLE:
        send_keys(text, with_spaces=True, with_tabs=True, with_newlines=True)
        return {"success": True, "message": "Text sent via pywinauto."}
    return {"success": False, "message": "No typing library available."}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 5 — Send Keyboard Shortcut
# ═══════════════════════════════════════════════════════════════════════════════

def send_keyboard_shortcut(shortcut: str) -> dict:
    """
    Send a keyboard shortcut to the focused window.

    Args:
        shortcut: Shortcut string. 
          pyautogui format  : 'ctrl+s', 'ctrl+shift+n', 'alt+F4', 'enter'
          Examples          : 'ctrl+s' (save), 'ctrl+z' (undo), 'ctrl+v' (paste),
                              'win+d' (show desktop), 'f5' (refresh/run in VS Code)

    Returns:
        dict with 'success' bool and 'message' str.
    """
    if PYAUTOGUI_AVAILABLE:
        keys = shortcut.lower().split("+")
        if len(keys) == 1:
            pyautogui.press(keys[0])
        else:
            pyautogui.hotkey(*keys)
        return {"success": True, "message": f"Sent shortcut: {shortcut}"}
    elif PYWINAUTO_AVAILABLE:
        # Convert pyautogui format → pywinauto format
        mapping = {"ctrl": "^", "alt": "%", "shift": "+", "win": "{WIN}"}
        pw_keys = ""
        parts = shortcut.lower().split("+")
        for p in parts:
            pw_keys += mapping.get(p, f"{{{p.upper()}}}")
        send_keys(pw_keys)
        return {"success": True, "message": f"Sent shortcut: {shortcut}"}
    return {"success": False, "message": "No keyboard library available."}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 6 — Click UI Element (by name / automation ID)
# ═══════════════════════════════════════════════════════════════════════════════

def click_ui_element(window_title: str, element_name: str, element_type: str = "Button") -> dict:
    """
    Click a named UI control inside a window using UI Automation (pywinauto).

    Args:
        window_title:  Substring of the window title.
        element_name:  Automation name / label of the control to click.
        element_type:  Control type hint, e.g. 'Button', 'MenuItem', 'Edit', 'TabItem'.

    Returns:
        dict with 'success' bool and 'message' str.
    """
    if not PYWINAUTO_AVAILABLE:
        return {"success": False, "message": "pywinauto not available."}
    try:
        app = Application(backend="uia").connect(title_re=f".*{window_title}.*")
        dlg = app.window(title_re=f".*{window_title}.*")
        ctrl = dlg.child_window(title=element_name, control_type=element_type)
        ctrl.click_input()
        return {"success": True, "message": f"Clicked '{element_name}' ({element_type})."}
    except Exception as e:
        return {"success": False, "message": str(e)}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 7 — Mouse Click at Screen Coordinates
# ═══════════════════════════════════════════════════════════════════════════════

def mouse_click(x: int, y: int, button: str = "left", clicks: int = 1) -> dict:
    """
    Click at absolute screen coordinates.

    Args:
        x: Horizontal pixel position.
        y: Vertical pixel position.
        button: 'left', 'right', or 'middle'.
        clicks: Number of clicks (2 for double-click).

    Returns:
        dict with 'success' bool and 'message' str.
    """
    if PYAUTOGUI_AVAILABLE:
        pyautogui.click(x, y, button=button, clicks=clicks, interval=0.1)
        return {"success": True, "message": f"Clicked ({x},{y}) with {button} button × {clicks}."}
    return {"success": False, "message": "pyautogui not available."}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 8 — Take Screenshot
# ═══════════════════════════════════════════════════════════════════════════════

def take_screenshot(save_path: str = "screenshot.png") -> dict:
    """
    Capture the full screen and save to a file.

    Args:
        save_path: File path to save the PNG screenshot.

    Returns:
        dict with 'success' bool, 'path' str, and 'message' str.
    """
    if PYAUTOGUI_AVAILABLE:
        img = pyautogui.screenshot()
        img.save(save_path)
        return {"success": True, "path": save_path, "message": "Screenshot saved."}
    return {"success": False, "path": "", "message": "pyautogui not available."}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 9 — Read Text from Window (Accessibility Tree)
# ═══════════════════════════════════════════════════════════════════════════════

def read_window_text(window_title: str, max_depth: int = 3) -> dict:
    """
    Extract visible text from a window's UI Automation tree.

    Args:
        window_title: Substring of the window title to target.
        max_depth: How deep to recurse into child controls.

    Returns:
        dict with 'success' bool, 'text' list[str], and 'message' str.
    """
    if not PYWINAUTO_AVAILABLE:
        return {"success": False, "text": [], "message": "pywinauto not available."}
    try:
        app = Application(backend="uia").connect(title_re=f".*{window_title}.*")
        dlg = app.window(title_re=f".*{window_title}.*")

        texts = []
        def harvest(ctrl, depth):
            if depth < 0:
                return
            try:
                t = ctrl.window_text()
                if t.strip():
                    texts.append(t.strip())
            except Exception:
                pass
            try:
                for child in ctrl.children():
                    harvest(child, depth - 1)
            except Exception:
                pass

        harvest(dlg, max_depth)
        return {"success": True, "text": texts, "message": f"Extracted {len(texts)} text elements."}
    except Exception as e:
        return {"success": False, "text": [], "message": str(e)}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 10 — Run VS Code Command
# ═══════════════════════════════════════════════════════════════════════════════

def run_vscode_command(command: str) -> dict:
    """
    Execute a VS Code Command Palette command.
    Assumes VS Code is already open and focused.

    Args:
        command: The command palette text, e.g. 'Python: Run File in Terminal',
                 'Format Document', 'Git: Commit', 'Open Folder'.

    Returns:
        dict with 'success' bool and 'message' str.
    """
    if not PYAUTOGUI_AVAILABLE:
        return {"success": False, "message": "pyautogui not available."}

    # Open Command Palette
    pyautogui.hotkey("ctrl", "shift", "p")
    time.sleep(0.5)

    # Clear existing text and type command
    pyautogui.hotkey("ctrl", "a")
    pyautogui.typewrite(command, interval=0.04)
    time.sleep(0.4)

    # Confirm
    pyautogui.press("enter")
    time.sleep(0.5)
    return {"success": True, "message": f"Executed VS Code command: '{command}'"}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 11 — Office: Open Ribbon Tab
# ═══════════════════════════════════════════════════════════════════════════════

def open_office_ribbon_tab(tab_name: str, window_title: str = "") -> dict:
    """
    Click a ribbon tab in a Microsoft Office application (Word/Excel/PowerPoint).

    Args:
        tab_name: Ribbon tab label e.g. 'Home', 'Insert', 'Review', 'View', 'Data'.
        window_title: Substring to identify the Office window (optional).

    Returns:
        dict with 'success' bool and 'message' str.
    """
    if not PYWINAUTO_AVAILABLE:
        return {"success": False, "message": "pywinauto not available."}
    try:
        title_re = f".*{window_title}.*" if window_title else ".*"
        app = Application(backend="uia").connect(title_re=title_re)
        dlg = app.top_window()
        tab = dlg.child_window(title=tab_name, control_type="TabItem")
        tab.click_input()
        return {"success": True, "message": f"Clicked ribbon tab: {tab_name}"}
    except Exception as e:
        return {"success": False, "message": str(e)}


# ═══════════════════════════════════════════════════════════════════════════════
#  TOOL 12 — Wait / Sleep
# ═══════════════════════════════════════════════════════════════════════════════

def wait_seconds(seconds: float) -> dict:
    """
    Pause execution for a specified number of seconds.
    Useful when waiting for an app to load or a dialog to appear.

    Args:
        seconds: Duration to sleep (e.g. 2.0).

    Returns:
        dict with 'success' bool and 'message' str.
    """
    time.sleep(seconds)
    return {"success": True, "message": f"Waited {seconds}s."}


# ═══════════════════════════════════════════════════════════════════════════════
#  BUILD THE ADK AGENT
# ═══════════════════════════════════════════════════════════════════════════════

tools = [
    FunctionTool(launch_application),
    FunctionTool(list_open_windows),
    FunctionTool(focus_window),
    FunctionTool(type_text),
    FunctionTool(send_keyboard_shortcut),
    FunctionTool(click_ui_element),
    FunctionTool(mouse_click),
    FunctionTool(take_screenshot),
    FunctionTool(read_window_text),
    FunctionTool(run_vscode_command),
    FunctionTool(open_office_ribbon_tab),
    FunctionTool(wait_seconds),
]

SYSTEM_PROMPT = """
You are a Windows Desktop Automation Agent. You can control native Windows applications
including Microsoft Word, Excel, Outlook, PowerPoint, VS Code, Notepad, and any other
installed application using UI Automation and keyboard/mouse control.

## Your Capabilities
- Launch applications by name or executable path
- List and focus open windows
- Type text and send keyboard shortcuts to any focused window
- Click UI controls by name (buttons, menu items, tabs) or by screen coordinates
- Read text from application windows via the Accessibility tree
- Execute VS Code Command Palette commands
- Navigate Office ribbon tabs
- Take screenshots for visual confirmation
- Wait for applications or dialogs to appear

## General Workflow
1. **Launch** the application if not open, or **focus** it if already running
2. **Wait** briefly for windows to fully load
3. Use **UI element clicks** (preferred) over coordinate clicks when possible
4. **Read window text** to verify the current state before acting
5. **Take a screenshot** when you need to verify visual state
6. Always **save** documents with Ctrl+S after edits

## Shortcut Reference
- Save: ctrl+s | Undo: ctrl+z | Copy: ctrl+c | Paste: ctrl+v
- New doc: ctrl+n | Open: ctrl+o | Print: ctrl+p | Find: ctrl+f
- VS Code run: f5 | Format: shift+alt+f | Terminal: ctrl+grave
- Bold (Word): ctrl+b | Italic: ctrl+i | Underline: ctrl+u
- Excel new sheet: shift+f11 | Sum: alt+equal

## Error Handling
If a tool call fails, try an alternative approach:
- If click_ui_element fails → try mouse_click at approximate coordinates
- If pywinauto unavailable → use pyautogui hotkeys
- If app doesn't open → check executable path and retry with shell=True

Always reason step-by-step before acting. Confirm success after each significant action.
"""

root_agent = Agent(
    name="windows_computer_use_agent",
    model="gemini-2.0-flash",          # or gemini-1.5-pro for complex tasks
    description="Controls native Windows applications (Word, Excel, Outlook, VS Code, etc.) using UI Automation and keyboard/mouse.",
    instruction=SYSTEM_PROMPT,
    tools=tools,
)
