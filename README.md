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

---
## Notes & Tips

- **FAILSAFE**: Move mouse to top-left corner to abort pyautogui instantly.
- **Screen resolution**: Coordinate-based clicks depend on resolution — prefer `click_ui_element` which uses the Accessibility tree and is resolution-independent.
- **Admin rights**: Some apps (Task Manager, UAC dialogs) require the agent to run as Administrator.
- **Office version**: Executable paths in `launch_application` default to Office 16 (2016/365). Adjust for your installation.
- **UIA Backend**: `pywinauto` uses `uia` backend for modern apps (Office 365, VS Code) and `win32` for legacy apps. The agent defaults to `uia`.
