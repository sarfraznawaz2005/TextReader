; Crypto.ahk
; Locks and unlocks file bytes using Windows DPAPI (CryptProtectData / CryptUnprotectData).
; Locked bytes can only be unlocked again on this PC, under this Windows user account.
; No password is stored or typed - Windows itself holds the key material.

Crypto_Magic := "TRENC1" ; marks a file as locked by this app

; ---------------- Low-level DPAPI ----------------

Crypto_MakeBlob(ptr, cb) {
    b := Buffer(A_PtrSize * 2, 0)
    NumPut("UInt", cb, b, 0)
    NumPut("Ptr", ptr, b, A_PtrSize)
    return b
}

Crypto_Protect(plainBuf) { ; Buffer -> Buffer (locked bytes)
    static CRYPTPROTECT_UI_FORBIDDEN := 0x1
    inBlob := Crypto_MakeBlob(plainBuf.Ptr, plainBuf.Size)
    outBlob := Buffer(A_PtrSize * 2, 0)
    ok := DllCall("Crypt32\CryptProtectData", "Ptr", inBlob, "Ptr", 0, "Ptr", 0, "Ptr", 0, "Ptr", 0,
        "UInt", CRYPTPROTECT_UI_FORBIDDEN, "Ptr", outBlob, "Int")
    if !ok
        throw Error("Crypto_Protect failed (LastError " . A_LastError . ")")
    outCb := NumGet(outBlob, 0, "UInt")
    outPtr := NumGet(outBlob, A_PtrSize, "Ptr")
    result := Buffer(outCb)
    DllCall("RtlMoveMemory", "Ptr", result, "Ptr", outPtr, "UPtr", outCb)
    DllCall("LocalFree", "Ptr", outPtr)
    return result
}

Crypto_Unprotect(cipherBuf) { ; Buffer -> Buffer (plain bytes)
    static CRYPTPROTECT_UI_FORBIDDEN := 0x1
    inBlob := Crypto_MakeBlob(cipherBuf.Ptr, cipherBuf.Size)
    outBlob := Buffer(A_PtrSize * 2, 0)
    ok := DllCall("Crypt32\CryptUnprotectData", "Ptr", inBlob, "Ptr", 0, "Ptr", 0, "Ptr", 0, "Ptr", 0,
        "UInt", CRYPTPROTECT_UI_FORBIDDEN, "Ptr", outBlob, "Int")
    if !ok
        throw Error("Crypto_Unprotect failed (LastError " . A_LastError . ")")
    outCb := NumGet(outBlob, 0, "UInt")
    outPtr := NumGet(outBlob, A_PtrSize, "Ptr")
    result := Buffer(outCb)
    DllCall("RtlMoveMemory", "Ptr", result, "Ptr", outPtr, "UPtr", outCb)
    DllCall("LocalFree", "Ptr", outPtr)
    return result
}

; ---------------- Buffer / string helpers ----------------

Crypto_HasMagic(buf) {
    global Crypto_Magic
    magicLen := StrLen(Crypto_Magic)
    if (buf.Size < magicLen)
        return false
    Loop Parse Crypto_Magic {
        if (NumGet(buf, A_Index - 1, "UChar") != Ord(A_LoopField))
            return false
    }
    return true
}

Crypto_StrToUtf8Buf(text) {
    cb := StrPut(text, "UTF-8") ; includes trailing null terminator
    full := Buffer(cb)
    StrPut(text, full, "UTF-8")
    ; Return a view without the trailing null byte
    trimmed := Buffer(cb - 1)
    DllCall("RtlMoveMemory", "Ptr", trimmed, "Ptr", full, "UPtr", cb - 1)
    return trimmed
}

Crypto_BufToUtf8Str(buf) {
    if (buf.Size = 0)
        return ""
    return StrGet(buf, buf.Size, "UTF-8")
}

; ---------------- File-level API ----------------
; A file on disk is either:
;   - locked   : starts with Crypto_Magic followed by a DPAPI-protected blob
;   - legacy   : plain bytes with no magic header (pre-encryption files) - read as-is

Crypto_ReadDecryptedBytes(path) { ; -> Buffer of plain bytes
    if !FileExist(path)
        return Buffer(0)
    raw := FileRead(path, "RAW")
    if (raw.Size = 0)
        return raw
    if !Crypto_HasMagic(raw)
        return raw ; legacy plaintext file, not yet migrated
    global Crypto_Magic
    magicLen := StrLen(Crypto_Magic)
    cipher := Buffer(raw.Size - magicLen)
    DllCall("RtlMoveMemory", "Ptr", cipher, "Ptr", raw.Ptr + magicLen, "UPtr", cipher.Size)
    return Crypto_Unprotect(cipher)
}

Crypto_ReadDecryptedText(path) {
    return Crypto_BufToUtf8Str(Crypto_ReadDecryptedBytes(path))
}

Crypto_WriteEncryptedBytes(path, plainBuf) {
    global Crypto_Magic
    cipher := Crypto_Protect(plainBuf)
    magicLen := StrLen(Crypto_Magic)
    out := Buffer(magicLen + cipher.Size)
    Loop Parse Crypto_Magic
        NumPut("UChar", Ord(A_LoopField), out, A_Index - 1)
    DllCall("RtlMoveMemory", "Ptr", out.Ptr + magicLen, "Ptr", cipher, "UPtr", cipher.Size)
    f := FileOpen(path, "w")
    if !IsObject(f)
        throw Error("Could not open '" . path . "' for writing")
    f.RawWrite(out)
    f.Close()
}

Crypto_WriteEncryptedText(path, text) {
    Crypto_WriteEncryptedBytes(path, Crypto_StrToUtf8Buf(text))
}

; ---------------- Migration ----------------

Crypto_EncryptFileInPlace(path) {
    if !FileExist(path)
        return
    raw := FileRead(path, "RAW")
    if (raw.Size = 0)
        return ; nothing to protect
    if Crypto_HasMagic(raw)
        return ; already locked
    Crypto_WriteEncryptedBytes(path, raw)
}

Crypto_MigrateFolder(folder) {
    if (folder = "" || !DirExist(folder))
        return
    Loop Files, folder . "\*.rtf" {
        try Crypto_EncryptFileInPlace(A_LoopFileFullPath)
        catch as e
            LogError("Crypto_MigrateFolder: failed to lock " . A_LoopFileFullPath . ": " . e.Message)
    }
}

; Decrypts every locked .rtf (and the vector store, if present) back to plain bytes.
; Emergency use only: new PC, reinstalling Windows, making an unlocked backup, etc.
Crypto_DecryptAllInFolder(folder) {
    if (folder = "" || !DirExist(folder))
        return 0
    count := 0
    Loop Files, folder . "\*.rtf" {
        try {
            raw := FileRead(A_LoopFileFullPath, "RAW")
            if (raw.Size > 0 && Crypto_HasMagic(raw)) {
                plain := Crypto_ReadDecryptedBytes(A_LoopFileFullPath)
                f := FileOpen(A_LoopFileFullPath, "w")
                f.RawWrite(plain)
                f.Close()
                count++
            }
        } catch as e {
            LogError("Crypto_DecryptAllInFolder: failed on " . A_LoopFileFullPath . ": " . e.Message)
        }
    }
    return count
}
