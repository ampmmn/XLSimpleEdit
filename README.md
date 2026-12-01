# XLSimpleEdit

XLSimpleEdit is a small Windows utility for editing the formula or value of the active Excel cell in a dedicated RichEdit window.

## Features

- Connects to a running Microsoft Excel instance through COM.
- Opens an editor window owned by Excel and keeps it above the Excel window.
- Loads the active cell's formula or value, with the caret positioned at the end of the text.
- Writes the edited text back to the cell when confirmed.
- Checks that the workbook, worksheet, cell address, and original cell content have not changed before writing. If any of them changed, the update is canceled.
- Does not read or edit cell formatting.

## Requirements

- Windows 10 or later
- Microsoft Excel installed and running
- Visual Studio 2022 with the Desktop development with C++ workload and a Windows SDK, to build from source

## Usage

1. Open Excel and select a cell.
2. Launch `XLSimpleEdit.exe` using a hotkey or a launcher tool while Excel is active. The intended workflow is to invoke it this way rather than starting it manually from File Explorer.
3. Edit the formula or value in the editor window.
4. Use one of the following actions:

   | Action | Result |
   | --- | --- |
   | Enter | Insert a newline in the editor |
   | Ctrl+Enter | Confirm and write the text back to the cell |
   | Esc | Cancel without writing changes |
   | Close button (×) | Cancel without writing changes |

Launch `XLSimpleEdit.exe --demote` to restart under the desktop shell's normal user token when the current process is running with administrator privileges.

The editor connects through COM's Running Object Table using `GetActiveObject`. When multiple Excel instances are running, the instance returned by COM is used.

## Build

Build from a Visual Studio Developer Command Prompt:

```powershell
msbuild XLSimpleEdit.sln /p:Configuration=Debug /p:Platform=x64
```

The x64 executable is generated at `x64\Debug\XLSimpleEdit.exe`.

To build the 32-bit configuration instead:

```powershell
msbuild XLSimpleEdit.sln /p:Configuration=Debug /p:Platform=x86
```

The x86 executable is generated at `Debug\XLSimpleEdit.exe`.
