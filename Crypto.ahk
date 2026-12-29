; Crypto.ahk
; ============================================================================
;  WHERE IS THE KEY?  (read this first - it is the whole point of this file)
; ============================================================================
;  Files are locked with an app-managed AES-256 key that WE generate and store
;  ourselves, as a plaintext file, right next to this script:
;
;        <app folder>\keystore\textreader_master.key
;        i.e.  A_ScriptDir . "\keystore\textreader_master.key"
;
;  Because the app folder lives in OneDrive, that key file is synced off this
;  PC automatically. So if Windows is ever reinstalled (or you move to a new
;  PC), the key comes back down with OneDrive and the locked .rtf files open
;  again. NOTHING depends on the Windows user profile anymore.
;
;  >>> HOW TO RECOVER AFTER A REINSTALL / ON A NEW PC <<<
;    1. Let OneDrive finish syncing this app folder, OR
;    2. Copy  keystore\textreader_master.key  back next to this script.
;    That's it. With that one file present, every TRENC2 file decrypts.
;
;  >>> BACK THIS UP <<<  The key file is the ONE thing you cannot regenerate.
;    If you lose keystore\textreader_master.key AND all its OneDrive copies,
;    the locked files are gone for good. Keep a copy somewhere safe.
;
;  SECURITY NOTE (you chose this trade-off on purpose): the key is stored in
;  PLAINTEXT. Anyone who can read this folder (or your OneDrive account) can
;  decrypt your files. The lock only stops someone who has the .rtf files but
;  NOT this key folder. If you ever want it protected by a passphrase instead,
;  that is a drop-in change to Crypto_GetAppKey / the keystore read+write.
;
; ----------------------------------------------------------------------------
;  HISTORY: this app used to lock files with Windows DPAPI (CryptProtectData).
;  DPAPI keeps the key inside the Windows user profile and NOWHERE else, so a
;  clean Windows reinstall destroyed it and those files became unrecoverable.
;  Those old files start with the magic "TRENC1". We can still TRY to read them
;  (Crypto_Unprotect, below) but only on the exact original Windows profile.
;  New files start with "TRENC2" and use the recoverable app key above.
; ============================================================================

Crypto_Magic   := "TRENC1"  ; legacy: DPAPI-locked (key was in the Windows profile - NOT recoverable)
Crypto_MagicV2 := "TRENC2"  ; current: AES-256-CBC locked with the app key in keystore\textreader_master.key

global Crypto_CachedKey := ""  ; holds the 32-byte key Buffer once loaded this session

; ---------------- Keystore: the recoverable app key ----------------

Crypto_KeyStoreDir() {
    return A_ScriptDir . "\keystore"
}

Crypto_KeyPath() {
    ; THE KEY LIVES HERE. If you are future-me hunting for it: this path.
    return Crypto_KeyStoreDir() . "\textreader_master.key"
}

Crypto_GetAppKey() { ; -> 32-byte Buffer (loads existing key, or creates one on first use)
    global Crypto_CachedKey
    if IsObject(Crypto_CachedKey)
        return Crypto_CachedKey
    keyPath := Crypto_KeyPath()
    if FileExist(keyPath) {
        hex := FileRead(keyPath, "UTF-8")
        hex := RegExReplace(hex, "[^0-9A-Fa-f]", "")  ; tolerate BOM / whitespace / newlines
        if (StrLen(hex) != 64)
            throw Error("Key file is corrupt - expected 64 hex chars but got " . StrLen(hex) . " at " . keyPath)
        Crypto_CachedKey := Crypto_HexToBuf(hex)
        return Crypto_CachedKey
    }
    ; First run (or key missing): make a fresh random 256-bit key and save it.
    key := Buffer(32, 0)
    if (DllCall("bcrypt\BCryptGenRandom", "Ptr", 0, "Ptr", key, "UInt", 32, "UInt", 0x2, "Int") != 0)
        throw Error("Could not generate a random key (BCryptGenRandom failed)")
    Crypto_SaveAppKey(key)
    Crypto_CachedKey := key
    return key
}

Crypto_SaveAppKey(keyBuf) {
    dir := Crypto_KeyStoreDir()
    if !DirExist(dir)
        DirCreate(dir)
    f := FileOpen(Crypto_KeyPath(), "w", "UTF-8")
    if !IsObject(f)
        throw Error("Could not write key file at " . Crypto_KeyPath())
    f.Write(Crypto_BufToHex(keyBuf))
    f.Close()
    Crypto_WriteKeystoreReadme(dir)
}

Crypto_WriteKeystoreReadme(dir) {
    readme := dir . "\READ_ME_FIRST.txt"
    if FileExist(readme)
        return
    txt := "TextReader encryption key`r`n"
        . "==========================`r`n`r`n"
        . "textreader_master.key is the AES-256 key that unlocks your .rtf files.`r`n`r`n"
        . "* KEEP IT. If you lose this file AND every OneDrive copy of it, your`r`n"
        . "  locked files can never be opened again.`r`n"
        . "* After a Windows reinstall or on a new PC: just make sure this file is`r`n"
        . "  back in this 'keystore' folder (OneDrive sync restores it for you).`r`n"
        . "* It is stored in plain text, so anyone with this folder can read your`r`n"
        . "  files. Treat it like a password.`r`n"
    f := FileOpen(readme, "w", "UTF-8")
    if IsObject(f) {
        f.Write(txt)
        f.Close()
    }
}

; ---------------- Hex helpers ----------------

Crypto_BufToHex(buf) {
    s := ""
    Loop buf.Size
        s .= Format("{:02x}", NumGet(buf, A_Index - 1, "UChar"))
    return s
}

Crypto_HexToBuf(hex) {
    n := StrLen(hex) // 2
    buf := Buffer(n, 0)
    Loop n
        NumPut("UChar", Integer("0x" . SubStr(hex, (A_Index - 1) * 2 + 1, 2)), buf, A_Index - 1)
    return buf
}

; ---------------- AES-256-CBC via Windows CNG (bcrypt) ----------------
; Blob layout we produce/consume: [16-byte random IV][AES-CBC ciphertext w/ PKCS7]

Crypto_AesOpen(keyBuf) { ; -> context object holding the live key handle; free with Crypto_AesClose
    ctx := { hAlg: 0, hKey: 0, keyObj: 0 }
    hAlg := 0, objLen := 0, cb := 0, hKey := 0
    if (DllCall("bcrypt\BCryptOpenAlgorithmProvider", "Ptr*", &hAlg, "Str", "AES", "Ptr", 0, "UInt", 0, "Int") != 0)
        throw Error("BCryptOpenAlgorithmProvider failed")
    ctx.hAlg := hAlg
    ; CBC chaining mode
    if (DllCall("bcrypt\BCryptSetProperty", "Ptr", hAlg, "Str", "ChainingMode", "Str", "ChainingModeCBC", "UInt", (StrLen("ChainingModeCBC") + 1) * 2, "UInt", 0, "Int") != 0) {
        Crypto_AesClose(ctx)
        throw Error("BCryptSetProperty(ChainingMode) failed")
    }
    ; key-object scratch buffer
    if (DllCall("bcrypt\BCryptGetProperty", "Ptr", hAlg, "Str", "ObjectLength", "UInt*", &objLen, "UInt", 4, "UInt*", &cb, "UInt", 0, "Int") != 0) {
        Crypto_AesClose(ctx)
        throw Error("BCryptGetProperty(ObjectLength) failed")
    }
    ctx.keyObj := Buffer(objLen, 0)
    if (DllCall("bcrypt\BCryptGenerateSymmetricKey", "Ptr", hAlg, "Ptr*", &hKey, "Ptr", ctx.keyObj, "UInt", objLen, "Ptr", keyBuf, "UInt", keyBuf.Size, "UInt", 0, "Int") != 0) {
        Crypto_AesClose(ctx)
        throw Error("BCryptGenerateSymmetricKey failed")
    }
    ctx.hKey := hKey
    return ctx
}

Crypto_AesClose(ctx) {
    if (ctx.hKey) {
        DllCall("bcrypt\BCryptDestroyKey", "Ptr", ctx.hKey)
        ctx.hKey := 0
    }
    if (ctx.hAlg) {
        DllCall("bcrypt\BCryptCloseAlgorithmProvider", "Ptr", ctx.hAlg, "UInt", 0)
        ctx.hAlg := 0
    }
    ctx.keyObj := 0
}

Crypto_AesEncrypt(plainBuf, keyBuf) { ; -> Buffer [IV][ciphertext]
    BLOCK_PADDING := 0x1
    ctx := Crypto_AesOpen(keyBuf)
    try {
        cbOut := 0, cbResult := 0
        ; Buffer(0) can expose a null pointer, which BCryptEncrypt rejects; make sure
        ; pbInput is always a valid pointer even for empty input (cbInput stays 0).
        scratch := Buffer(1, 0)
        inPtr := plainBuf.Size ? plainBuf.Ptr : scratch.Ptr
        iv := Buffer(16, 0)
        if (DllCall("bcrypt\BCryptGenRandom", "Ptr", 0, "Ptr", iv, "UInt", 16, "UInt", 0x2, "Int") != 0)
            throw Error("BCryptGenRandom(IV) failed")
        ivWork := Buffer(16, 0)
        DllCall("RtlMoveMemory", "Ptr", ivWork, "Ptr", iv, "UPtr", 16)
        ; size query
        if (DllCall("bcrypt\BCryptEncrypt", "Ptr", ctx.hKey, "Ptr", inPtr, "UInt", plainBuf.Size, "Ptr", 0, "Ptr", ivWork, "UInt", 16, "Ptr", 0, "UInt", 0, "UInt*", &cbOut, "UInt", BLOCK_PADDING, "Int") != 0)
            throw Error("BCryptEncrypt(size) failed")
        outBuf := Buffer(cbOut, 0)
        DllCall("RtlMoveMemory", "Ptr", ivWork, "Ptr", iv, "UPtr", 16)  ; restore IV for the real call
        if (DllCall("bcrypt\BCryptEncrypt", "Ptr", ctx.hKey, "Ptr", inPtr, "UInt", plainBuf.Size, "Ptr", 0, "Ptr", ivWork, "UInt", 16, "Ptr", outBuf, "UInt", cbOut, "UInt*", &cbResult, "UInt", BLOCK_PADDING, "Int") != 0)
            throw Error("BCryptEncrypt failed")
        result := Buffer(16 + cbResult, 0)
        DllCall("RtlMoveMemory", "Ptr", result, "Ptr", iv, "UPtr", 16)
        DllCall("RtlMoveMemory", "Ptr", result.Ptr + 16, "Ptr", outBuf, "UPtr", cbResult)
        return result
    } finally {
        Crypto_AesClose(ctx)
    }
}

Crypto_AesDecrypt(blobBuf, keyBuf) { ; blob [IV][ciphertext] -> plain Buffer
    BLOCK_PADDING := 0x1
    if (blobBuf.Size < 16 + 16)
        throw Error("AES blob too small to be valid")
    ctx := Crypto_AesOpen(keyBuf)
    try {
        cbOut := 0, cbResult := 0
        iv := Buffer(16, 0)
        DllCall("RtlMoveMemory", "Ptr", iv, "Ptr", blobBuf, "UPtr", 16)
        cipherPtr := blobBuf.Ptr + 16
        cipherLen := blobBuf.Size - 16
        ; size query
        if (DllCall("bcrypt\BCryptDecrypt", "Ptr", ctx.hKey, "Ptr", cipherPtr, "UInt", cipherLen, "Ptr", 0, "Ptr", iv, "UInt", 16, "Ptr", 0, "UInt", 0, "UInt*", &cbOut, "UInt", BLOCK_PADDING, "Int") != 0)
            throw Error("BCryptDecrypt(size) failed")
        outBuf := Buffer(cbOut, 0)
        DllCall("RtlMoveMemory", "Ptr", iv, "Ptr", blobBuf, "UPtr", 16)  ; restore IV for the real call
        if (DllCall("bcrypt\BCryptDecrypt", "Ptr", ctx.hKey, "Ptr", cipherPtr, "UInt", cipherLen, "Ptr", 0, "Ptr", iv, "UInt", 16, "Ptr", outBuf, "UInt", cbOut, "UInt*", &cbResult, "UInt", BLOCK_PADDING, "Int") != 0)
            throw Error("BCryptDecrypt failed - wrong key or corrupt data")
        if (cbResult = outBuf.Size)
            return outBuf
        res := Buffer(cbResult, 0)
        DllCall("RtlMoveMemory", "Ptr", res, "Ptr", outBuf, "UPtr", cbResult)
        return res
    } finally {
        Crypto_AesClose(ctx)
    }
}

; ---------------- Legacy DPAPI (read-only, for old TRENC1 files) ----------------
; Kept only so old DPAPI-locked files can still be opened on the ORIGINAL Windows
; profile. New files never use this. See the header for why DPAPI lost the data.

Crypto_MakeBlob(ptr, cb) {
    b := Buffer(A_PtrSize * 2, 0)
    NumPut("UInt", cb, b, 0)
    NumPut("Ptr", ptr, b, A_PtrSize)
    return b
}

Crypto_Unprotect(cipherBuf) { ; DPAPI CryptUnprotectData - only works on the profile that locked it
    CRYPTPROTECT_UI_FORBIDDEN := 0x1
    inBlob := Crypto_MakeBlob(cipherBuf.Ptr, cipherBuf.Size)
    outBlob := Buffer(A_PtrSize * 2, 0)
    ok := DllCall("Crypt32\CryptUnprotectData", "Ptr", inBlob, "Ptr", 0, "Ptr", 0, "Ptr", 0, "Ptr", 0,
        "UInt", CRYPTPROTECT_UI_FORBIDDEN, "Ptr", outBlob, "Int")
    if !ok
        throw Error("Crypto_Unprotect failed (LastError " . A_LastError . ") - this is a legacy DPAPI file and its key is not on this PC")
    outCb := NumGet(outBlob, 0, "UInt")
    outPtr := NumGet(outBlob, A_PtrSize, "Ptr")
    result := Buffer(outCb)
    DllCall("RtlMoveMemory", "Ptr", result, "Ptr", outPtr, "UPtr", outCb)
    DllCall("LocalFree", "Ptr", outPtr)
    return result
}

; ---------------- Buffer / string helpers ----------------

Crypto_HasMagicStr(buf, magic) {
    magicLen := StrLen(magic)
    if (buf.Size < magicLen)
        return false
    Loop Parse magic {
        if (NumGet(buf, A_Index - 1, "UChar") != Ord(A_LoopField))
            return false
    }
    return true
}

; True if the file is locked by this app at all (either scheme). Callers use this
; to tell "locked by us" from "plain legacy file", so it must match BOTH magics.
Crypto_HasMagic(buf) {
    global Crypto_Magic, Crypto_MagicV2
    return Crypto_HasMagicStr(buf, Crypto_MagicV2) || Crypto_HasMagicStr(buf, Crypto_Magic)
}

Crypto_StrToUtf8Buf(text) {
    cb := StrPut(text, "UTF-8") ; includes trailing null terminator
    full := Buffer(cb)
    StrPut(text, full, "UTF-8")
    trimmed := Buffer(cb - 1)  ; drop trailing null
    if (cb - 1 > 0)
        DllCall("RtlMoveMemory", "Ptr", trimmed, "Ptr", full, "UPtr", cb - 1)
    return trimmed
}

Crypto_BufToUtf8Str(buf) {
    if (buf.Size = 0)
        return ""
    return StrGet(buf, buf.Size, "UTF-8")
}

Crypto_BuffersEqual(a, b) {
    if (a.Size != b.Size)
        return false
    if (a.Size = 0)
        return true
    matched := DllCall("ntdll\RtlCompareMemory", "Ptr", a, "Ptr", b, "UPtr", a.Size, "UPtr")
    return matched = a.Size
}

; ---------------- File-level API (unchanged names/signatures) ----------------
; A file on disk is one of:
;   - TRENC2 : magic + [IV][AES-CBC ciphertext]   (current, key in keystore)
;   - TRENC1 : magic + DPAPI blob                 (legacy, profile-bound)
;   - legacy : plain bytes, no magic              (never locked)

Crypto_ReadDecryptedBytes(path) { ; -> Buffer of plain bytes
    global Crypto_Magic, Crypto_MagicV2
    if !FileExist(path)
        return Buffer(0)
    raw := FileRead(path, "RAW")
    if (raw.Size = 0)
        return raw
    if Crypto_HasMagicStr(raw, Crypto_MagicV2) {
        magicLen := StrLen(Crypto_MagicV2)
        blob := Buffer(raw.Size - magicLen)
        DllCall("RtlMoveMemory", "Ptr", blob, "Ptr", raw.Ptr + magicLen, "UPtr", blob.Size)
        return Crypto_AesDecrypt(blob, Crypto_GetAppKey())
    }
    if Crypto_HasMagicStr(raw, Crypto_Magic) {
        magicLen := StrLen(Crypto_Magic)
        cipher := Buffer(raw.Size - magicLen)
        DllCall("RtlMoveMemory", "Ptr", cipher, "Ptr", raw.Ptr + magicLen, "UPtr", cipher.Size)
        return Crypto_Unprotect(cipher) ; legacy DPAPI (original profile only)
    }
    return raw ; legacy plaintext file, not yet migrated
}

Crypto_ReadDecryptedText(path) {
    return Crypto_BufToUtf8Str(Crypto_ReadDecryptedBytes(path))
}

Crypto_WriteEncryptedBytes(path, plainBuf) {
    global Crypto_MagicV2
    key := Crypto_GetAppKey()
    blob := Crypto_AesEncrypt(plainBuf, key)
    ; SAFETY NET: prove we can decrypt back to the exact input BEFORE we touch the
    ; file on disk. If the crypto is wrong for any reason, we throw here and the
    ; existing file is left untouched - a loud failure instead of silent data loss.
    check := Crypto_AesDecrypt(blob, key)
    if !Crypto_BuffersEqual(check, plainBuf)
        throw Error("Encryption self-check failed - NOT writing '" . path . "' to avoid corrupting your data")
    magicLen := StrLen(Crypto_MagicV2)
    out := Buffer(magicLen + blob.Size)
    Loop Parse Crypto_MagicV2
        NumPut("UChar", Ord(A_LoopField), out, A_Index - 1)
    DllCall("RtlMoveMemory", "Ptr", out.Ptr + magicLen, "Ptr", blob, "UPtr", blob.Size)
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
        return ; already locked (TRENC1 or TRENC2)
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

; Decrypts every locked .rtf back to plain bytes.
; Emergency use only: making an unlocked backup, exporting, etc. With the app key
; present (keystore\textreader_master.key) this works on ANY PC - that is the fix.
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

; ---------------- Self-test (run manually to verify crypto works) ----------------
; Call Crypto_SelfTest() once (e.g. from a temporary hotkey) to confirm the
; encrypt/decrypt round-trip is working on this machine before trusting it.
Crypto_SelfTest() {
    sample := "TextReader self-test " . A_Now . " - the quick brown fox. ✓ áéí 日本語"
    key := Crypto_GetAppKey()
    blob := Crypto_AesEncrypt(Crypto_StrToUtf8Buf(sample), key)
    back := Crypto_BufToUtf8Str(Crypto_AesDecrypt(blob, key))
    if (back = sample)
        MsgBox("Crypto self-test PASSED.`n`nKey file:`n" . Crypto_KeyPath(), "TextReader", "Iconi")
    else
        MsgBox("Crypto self-test FAILED - do not trust encryption yet.`n`nGot:`n" . back, "TextReader", "Iconx")
    return back = sample
}
