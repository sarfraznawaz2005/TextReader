#Requires AutoHotkey v2.0
#SingleInstance Force
#Warn

;try FileDelete(A_ScriptDir . "\TextReader.ini")

try DllCall("SetProcessDPIAware")

; --- Tray Menu ---
A_TrayMenu.Delete()
A_TrayMenu.Add("Reload", (*) => Reload())
A_TrayMenu.Add("Unlock All Files (emergency)", (*) => UnlockAllFilesPrompt())
A_TrayMenu.Add("Exit", (*) => ExitApp())

; ---------- Logging ----------
global LOG_ERRORS := A_ScriptDir . "\error.log"
global LOG_DEBUG  := A_ScriptDir . "\debug.log"

try FileDelete(LOG_ERRORS)
try FileDelete(LOG_DEBUG)

LogDebug(msg) {
  ;FileAppend(Format("[{1}] DEBUG: {2}`r`n", A_Now, msg), LOG_DEBUG)
}

LogError(msg) {
  FileAppend(Format("[{1}] ERROR: {2}`r`n", A_Now, msg), LOG_ERRORS)
}

OnError(LogUnhandled)

LogUnhandled(e, mode) {
  LogError(Format("Unhandled: {1} at {2}:{3}", e.Message, e.File, e.Line))
  return false
}

; Include other modules
#Include "Utils.ahk"
#Include "Crypto.ahk"
#Include "FloatingButton.ahk"
#Include "RichEdit.ahk"
#Include "RichEditDlgs.ahk"
#Include "AIChat.ahk"
#Include "GUI.ahk"
#Include "FileManager.ahk"
#Include "Settings.ahk"
#Include "SearchManager.ahk"
#Include "AIChat.ahk"

; Global variables
global g_MainGui := ""
global g_CurrentFile := ""
global g_WorkingFolder := ""
global g_SearchResults := []
global g_SearchLinks := []
global g_LastSearchTerm := ""
global g_IsSearchMode := false
global g_FileContent := ""
global g_SearchTimer := ""
global g_isDirty := false

; Main entry point
Main() {
    LoadSettings()

    CreateMainGUI()

    CreateFloatingButton()

    if (g_WorkingFolder != "") {
        RefreshFileList()
    }

    g_MainGui.Show("w1300 h700 Hide")
    g_FloatingGui.Show()
}

; Emergency tool: turns every locked file back into plain, readable bytes.
; Use this before moving to a new PC or reinstalling Windows - locked files only
; open on the Windows account that locked them.
UnlockAllFilesPrompt() {
    global g_WorkingFolder, VECTOR_STORE_PATH
    if (g_WorkingFolder == "" || !DirExist(g_WorkingFolder)) {
        MsgBox("No working folder is set.", "Unlock All Files", "48")
        return
    }
    choice := MsgBox("This will permanently unlock (decrypt) every .rtf file in:`n`n" . g_WorkingFolder .
        "`n`nOther apps will then be able to read them again. Continue?", "Unlock All Files", "36")
    if (choice != "Yes")
        return
    count := Crypto_DecryptAllInFolder(g_WorkingFolder)
    try {
        if FileExist(VECTOR_STORE_PATH) {
            raw := FileRead(VECTOR_STORE_PATH, "RAW")
            if (raw.Size > 0 && Crypto_HasMagic(raw)) {
                plain := Crypto_ReadDecryptedBytes(VECTOR_STORE_PATH)
                f := FileOpen(VECTOR_STORE_PATH, "w")
                f.RawWrite(plain)
                f.Close()
            }
        }
    }
    MsgBox(count . " file(s) unlocked.", "Unlock All Files", "64")
}

Main()
