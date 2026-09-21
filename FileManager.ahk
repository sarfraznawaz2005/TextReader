; File Management Functions

#Include AIAssistant.ahk

RefreshFileList() {
    global lvFiles, g_WorkingFolder, rtfContent, g_CurrentFile, btnSave
    LogDebug("RefreshFileList called. g_WorkingFolder: " . g_WorkingFolder)
    
    if (g_WorkingFolder == "" || !DirExist(g_WorkingFolder)) {
        LogDebug("Working folder is empty or does not exist. Returning.")
        ; Clear content and show welcome message if working folder is invalid
        rtfContent.SetText("")
        g_CurrentFile := ""
        btnSave.Visible := false
        ShowWelcomeMessage(true) ; Pass true for no working folder message
        rtfContent.SetEnabled(false)
        return
    }

    ; Lock any file that isn't locked yet (first run after enabling this, or a file dropped in from elsewhere)
    Crypto_MigrateFolder(g_WorkingFolder)

    ; Clear existing items
    lvFiles.Delete()

    ; Add rtf files
    fileCount := 0
    Loop Files, g_WorkingFolder . "\*.rtf" {
        fileNameWithoutExt := RegExReplace(A_LoopFileName, "\.rtf$", "")
        LogDebug("Adding file to ListView: " . fileNameWithoutExt)
        lvFiles.Add(, "📄 " . fileNameWithoutExt)
        fileCount++
    }
    LogDebug("Found " . fileCount . " .rtf files in " . g_WorkingFolder)

    ; Update header with file count
    lvFiles.ModifyCol(1, "Text", "Files (" . fileCount . ")")
    lvFiles.ModifyCol(1, "AutoHdr") ; Auto-size column to fit header and content

    ; If no files found (but working folder is valid), clear content
    if (fileCount == 0) {
        rtfContent.SetText("")
        g_CurrentFile := ""
        btnSave.Visible := false
        rtfContent.SetEnabled(false)
    }
}

OpenFileInViewer(fileName) {
    global g_IsSearchMode, g_CurrentFile, g_WorkingFolder, rtfContent, btnSave, g_isDirty
    LogDebug("Opening file in viewer: " . fileName)
    
    cleanedFileName := RegExReplace(fileName, "^📄\s", "")
    fullPath := g_WorkingFolder . "\" . cleanedFileName . ".rtf"

    if (!FileExist(fullPath)) {
        LogError("File not found: " . fullPath)
        MsgBox("Error: File not found.`r`n`r`n" . fullPath)
        return
    }

    try {
        rtfContent.SetEventMask(["NONE"]) ; Temporarily disable CHANGE event
        rtfText := Crypto_ReadDecryptedText(fullPath)
        rtfContent.LoadRTFFromString(rtfText, False)
        rtfContent.ClearAllFormatting()
        rtfContent.SetFont({Size: 13, Name: "Calibri"})
        rtfContent.AutoURL(true) ; Re-enable URL auto-detection for normal document viewing (search results turn it off)
        rtfContent.SetEventMask(["SELCHANGE", "LINK", "CHANGE"])
        SetToolbarVisibility(true) ; Show toolbar when a file is opened
        
        rtfContent.SetEnabled(true)
        rtfContent.SetReadOnly(false)
        g_CurrentFile := cleanedFileName
        btnSave.Visible := false
        g_IsSearchMode := false
        g_isDirty := false ; Reset dirty flag
        LogDebug("File opened successfully: " . fileName)
    } catch as e {
        LogError("Failed to read file " . fullPath . ": " . e.Message . ' in ' . e.Line)
        return
    }
}

OpenFileInExternalEditor(fileName) {
    global g_WorkingFolder

    ; Remove the file icon prefix if present
    cleanedFileName := RegExReplace(fileName, "^📄\s", "")

    filePath := g_WorkingFolder . "\" . cleanedFileName . ".rtf"

    if (!FileExist(filePath)) {
        return
    }

    ; Files are locked on disk, so WordPad can't read them directly. Unlock a throwaway
    ; copy in Temp just for this, and delete it again once WordPad closes.
    try {
        text := Crypto_ReadDecryptedText(filePath)
        tempPath := A_Temp . "\TextReader_" . cleanedFileName . "_" . A_TickCount . ".rtf"
        f := FileOpen(tempPath, "w")
        f.Write(text)
        f.Close()
        pid := 0
        Run('wordpad.exe "' . tempPath . '"', , , &pid)
        SetTimer(WatchExternalEditorTemp.Bind(pid, tempPath), -1000)
    } catch as e {
        LogError("OpenFileInExternalEditor failed for " . filePath . ": " . e.Message)
    }
}

WatchExternalEditorTemp(pid, tempPath) {
    if ProcessExist(pid) {
        SetTimer(WatchExternalEditorTemp.Bind(pid, tempPath), -1000)
    } else {
        try FileDelete(tempPath)
    }
}

AddNewFile() {
    global g_WorkingFolder
    
    if (g_WorkingFolder == "") {
        MsgBox("Please set a working folder in Settings first.", "No Working Folder", "48")
        return
    }
    
    fileName := ShowInputDialog("Add New File", "Enter file name (without .rtf extension):")
    
    if (fileName == "") {
        return
    }
    
    ; Remove .rtf if user added it
    fileName := RegExReplace(fileName, "\.rtf$", "", &count)
    fileName .= ".rtf"
    
    filePath := g_WorkingFolder . "\" . fileName
    
    if (FileExist(filePath)) {
        MsgBox("File already exists!", "Error", "16")
        return
    }
    
    try {
        ; Create empty file
        FileAppend("", filePath)
        rtfContent.ClearAllFormatting()
        rtfContent.SetFont({Size: 13, Name: "Calibri"})
        
        ; Refresh list and select new file
        RefreshFileList()
        
        ; Find and select the new file
        Loop lvFiles.GetCount() {
            ; Compare the cleaned ListView text with the new file name
            if (RegExReplace(lvFiles.GetText(A_Index, 1), "^📄\s", "") == RegExReplace(fileName, "\.rtf$", "")) {
                lvFiles.Modify(A_Index, "+Select +Focus")
                OpenFileInViewer(lvFiles.GetText(A_Index, 1))
                break
            }
        }
        
    } catch Error as e {
        MsgBox("Error creating file: " . e.message, "Error", "16")
    }
}

SaveCurrentFile() {
    global g_CurrentFile, g_WorkingFolder, rtfContent, btnSave, g_isDirty
    
    if (g_CurrentFile == "") {
        return
    }
    
    filePath := g_WorkingFolder . "\" . g_CurrentFile . ".rtf"
    
    try {
        Crypto_WriteEncryptedText(filePath, rtfContent.GetRTF())
		
		if (g_isDirty)
			IngestFileIntoVectorStore(filePath)
			
        btnSave.Visible := false
        g_isDirty := false ; Reset dirty flag
    } catch Error as e {
        MsgBox("Error saving file: " . e.message, "Error", "16")
    }
}

IngestFileIntoVectorStore(filePath) {
    try {
        cfg := LoadConfig()
		
		AIChatEnabled := cfg.Get("enabled", "0")

		if (AIChatEnabled = "true" || AIChatEnabled = "1") {
			chunkSize := cfg.Get("chunkSize", "500")
			overlap := cfg.Get("overlap", "100")
			pad := cfg.Get("pad", "25")

			opts := { chunkSize: chunkSize, overlap: overlap, pad: pad }
					IngestFileProviderEmbeddingsAsync(filePath, cfg, opts, (ok) => HandleIngestionResult(ok, filePath))			
		}
    } catch Error as e {
        LogError("Error during AI vector store ingestion: " . e.message)
    }
}

HandleIngestionResult(ok, path) {
    if (ok) {
        LogDebug("File ingestion to vector store successful: " . path)
    } else {
        TrayTip("Ingestion Failed", "File could not be ingested")
    }
}

; Feeds every .rtf file in the working folder to the AI Chat index, one at a time.
; One at a time matters: each file reads-then-writes the shared vector_store.json,
; so running them in parallel would let one file's save overwrite another's.
ReindexAllFiles() {
    global g_WorkingFolder
    if (g_WorkingFolder == "" || !DirExist(g_WorkingFolder)) {
        MsgBox("No working folder is set.", "Re-index All Files", "48")
        return
    }
    cfg := LoadConfig()
    AIChatEnabled := cfg.Get("enabled", "0")
    if !(AIChatEnabled = "true" || AIChatEnabled = "1") {
        MsgBox("AI Chat is turned off in Settings.", "Re-index All Files", "48")
        return
    }
    opts := { chunkSize: cfg.Get("chunkSize", "500"), overlap: cfg.Get("overlap", "100"), pad: cfg.Get("pad", "25") }

    files := []
    Loop Files, g_WorkingFolder . "\*.rtf"
        files.Push(A_LoopFileFullPath)

    if (files.Length == 0) {
        MsgBox("No files found to index.", "Re-index All Files", "48")
        return
    }

    state := { files: files, i: 0, total: files.Length, failed: 0, cfg: cfg, opts: opts }
    __ReindexNext(state)
}

__ReindexNext(state) {
    state.i += 1
    if (state.i > state.total) {
        MsgBox(state.total . " file(s) processed. " . (state.total - state.failed) . " indexed successfully.",
            "Re-index All Files", "64")
        return
    }
    path := state.files[state.i]
    IngestFileProviderEmbeddingsAsync(path, state.cfg, state.opts, __ReindexDone.Bind(state))
}

__ReindexDone(state, ok) {
    if !ok
        state.failed += 1
    __ReindexNext(state)
}

ShowFileContextMenu(fileName, x, y) {
    fileContextMenu := Menu()
    fileContextMenu.Add("Rename", (*) => RenameFile(fileName))
    fileContextMenu.Add("Delete", (*) => DeleteFile(fileName))
    fileContextMenu.Show(x, y)
}

RenameFile(oldName) {
    global g_WorkingFolder, g_CurrentFile
    
    ; Remove the file icon prefix if present
    cleanedOldName := RegExReplace(oldName, "^📄\s", "")

    newName := ShowInputDialog("Rename File", "Enter new name:", RegExReplace(cleanedOldName, "\.rtf$"))
    
    if (newName == "" || newName == RegExReplace(cleanedOldName, "\.rtf$")) {
        return
    }
    
    ; Add .rtf extension if not present
    if (!RegExMatch(newName, "\.rtf$")) {
        newName .= ".rtf"
    }
    
    oldPath := g_WorkingFolder . "\" . cleanedOldName . ".rtf"
    newPath := g_WorkingFolder . "\" . newName

    try {
        FileMove(oldPath, newPath)
        RefreshFileList()
        
        ; Update current file if it was renamed
        if (g_CurrentFile == cleanedOldName) {
            g_CurrentFile := RegExReplace(newName, "\.rtf$", "")
        }
        
    } catch Error as e {
        MsgBox("Error renaming file: " . e.message, "Error", "16")
    }
}

DeleteFile(fileName) {
    global g_WorkingFolder, g_CurrentFile
    
    ; Remove the file icon prefix if present
    cleanedFileName := RegExReplace(fileName, "^📄\s", "")

    result := MsgBox("Are you sure you want to delete '" . cleanedFileName . "'?", "Confirm Delete", "YesNo Icon!")
    
    if (result == "No") {
        return
    }
    
    filePath := g_WorkingFolder . "\" . cleanedFileName . ".rtf"

    
    try {
        FileDelete(filePath)
        RefreshFileList()
        
        ; Clear content if deleted file was currently open
        if (g_CurrentFile == fileName) {
            rtfContent.SetText("")
            g_CurrentFile := ""
            btnSave.Visible := false
        }
        
    } catch Error as e {
        MsgBox("Error deleting file: " . e.message, "Error", "16")
    }
}