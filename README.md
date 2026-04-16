# 🖥️ Google ADK — Windows Native App Computer Use Agent

An ADK agent that controls **native Windows desktop applications** (Word, Excel,
Outlook, VS Code, etc.) using UI Automation, keyboard, and mouse — no browser required.

---

## Architecture

```
┌─────────────────────────────────────────────────────┐
│                  Google ADK Runner                   │
│  ┌─────────────────────────────────────────────────┐ │
│  │        windows_computer_use_agent (Gemini)       │ │
│  │                                                  │ │
│  │  Reasons about task → selects tools → executes  │ │
│  └────────────────────┬────────────────────────────┘ │
└───────────────────────┼─────────────────────────────┘
                        │ Tool calls
          ┌─────────────┼──────────────┐
          ▼             ▼              ▼
   ┌────────────┐ ┌──────────┐ ┌────────────┐
   │ pywinauto  │ │pyautogui │ │  win32api  │
   │ (UIA tree) │ │(mouse/kb)│ │ (HWND ops) │
   └─────┬──────┘ └────┬─────┘ └─────┬──────┘
         └─────────────┼─────────────┘
                       ▼
         ┌─────────────────────────────┐
         │   Windows Desktop (native)  │
         │  Word │ Excel │ VS Code ... │
         └─────────────────────────────┘
```

## Tools Provided

| Tool | Description |
|------|-------------|
| `launch_application` | Start Word, Excel, Outlook, VS Code, Notepad, etc. |
| `list_open_windows` | Enumerate all visible top-level windows |
| `focus_window` | Bring any window to the foreground by title |
| `type_text` | Type text into the focused application |
| `send_keyboard_shortcut` | Send Ctrl+S, Alt+F4, Win+D, F5, etc. |
| `click_ui_element` | Click buttons/menus by accessibility name |
| `mouse_click` | Click at absolute screen coordinates |
| `take_screenshot` | Capture full screen to PNG |
| `read_window_text` | Extract text from the UI Automation tree |
| `run_vscode_command` | Execute VS Code Command Palette commands |
| `open_office_ribbon_tab` | Click Office ribbon tabs (Home/Insert/Review…) |
| `wait_seconds` | Pause for app loading or dialog appearance |

---

## Setup

### Prerequisites
- **Windows 10/11** (required — UI Automation is Windows-only)
- Python 3.10+
- Google ADK access + `GOOGLE_API_KEY` environment variable

### Install
```bash
pip install -r requirements.txt
```

### Configure API Key
```bash
set GOOGLE_API_KEY=your_gemini_api_key_here    # Windows CMD
$env:GOOGLE_API_KEY="your_key"                  # PowerShell
```

---

## Running the Demo Scenarios

```bash
# List currently open windows (safe, no app launched)
python demo.py --scenario list_windows

# Word: Create and format a memo, save to Desktop
python demo.py --scenario word

# Excel: Build a sales table with formulas
python demo.py --scenario excel

# VS Code: Create, edit, and run a Python file
python demo.py --scenario vscode

# Outlook: Compose (but don't send) an email
python demo.py --scenario outlook
```

---

## Extending the Agent

### Add a Custom App Shortcut
In `agent.py`, add to the `app_map` dict in `launch_application`:
```python
"slack": r"C:\Users\%USERNAME%\AppData\Local\slack\slack.exe",
"teams": r"C:\Users\%USERNAME%\AppData\Local\Microsoft\Teams\current\Teams.exe",
```

### Add a New Tool
```python
def fill_excel_cell(cell_ref: str, value: str, window_title: str = "Excel") -> dict:
    """Click the Name Box, navigate to cell, and type a value."""
    focus_window(window_title)
    # Click Name Box (top-left coordinate reference box)
    pyautogui.click(27, 55)
    pyautogui.typewrite(cell_ref, interval=0.05)
    pyautogui.press("enter")
    pyautogui.typewrite(value, interval=0.05)
    pyautogui.press("enter")
    return {"success": True, "message": f"Set {cell_ref} = {value}"}

# Register it:
tools.append(FunctionTool(fill_excel_cell))
```

---

## Notes & Tips

- **FAILSAFE**: Move mouse to top-left corner to abort pyautogui instantly.
- **Screen resolution**: Coordinate-based clicks depend on resolution — prefer `click_ui_element` which uses the Accessibility tree and is resolution-independent.
- **Admin rights**: Some apps (Task Manager, UAC dialogs) require the agent to run as Administrator.
- **Office version**: Executable paths in `launch_application` default to Office 16 (2016/365). Adjust for your installation.
- **UIA Backend**: `pywinauto` uses `uia` backend for modern apps (Office 365, VS Code) and `win32` for legacy apps. The agent defaults to `uia`.
