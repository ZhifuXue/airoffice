//go:build windows

package main

import (
	"fmt"
	"strings"
	"syscall"
	"unsafe"
)

const (
	hkeyCurrentUser = uintptr(0x80000001)
	keyWrite        = uint32(0x20006)
	regSZ           = uint32(1)
	shcneAssocChg   = uintptr(0x08000000)
)

var (
	advapi32            = syscall.NewLazyDLL("advapi32.dll")
	procRegCreateKeyExW = advapi32.NewProc("RegCreateKeyExW")
	procRegSetValueExW  = advapi32.NewProc("RegSetValueExW")
	procRegCloseKey     = advapi32.NewProc("RegCloseKey")

	shell32            = syscall.NewLazyDLL("shell32.dll")
	procSHChangeNotify = shell32.NewProc("SHChangeNotify")
)

func winRegSetString(subKey, valueName, valueData string) error {
	subKeyU16, err := syscall.UTF16PtrFromString(subKey)
	if err != nil {
		return err
	}
	var hKey uintptr
	ret, _, _ := procRegCreateKeyExW.Call(
		hkeyCurrentUser,
		uintptr(unsafe.Pointer(subKeyU16)),
		0,
		0,
		0,
		uintptr(keyWrite),
		0,
		uintptr(unsafe.Pointer(&hKey)),
		0,
	)
	if ret != 0 {
		return fmt.Errorf("RegCreateKeyExW(%s) failed: %d", subKey, ret)
	}
	defer procRegCloseKey.Call(hKey)

	var namePtr *uint16
	if valueName != "" {
		namePtr, err = syscall.UTF16PtrFromString(valueName)
		if err != nil {
			return err
		}
	}
	dataU16, err := syscall.UTF16FromString(valueData)
	if err != nil {
		return err
	}
	byteLen := uint32(len(dataU16) * 2)
	setRet, _, _ := procRegSetValueExW.Call(
		hKey,
		uintptr(unsafe.Pointer(namePtr)),
		0,
		uintptr(regSZ),
		uintptr(unsafe.Pointer(&dataU16[0])),
		uintptr(byteLen),
	)
	if setRet != 0 {
		return fmt.Errorf("RegSetValueExW(%s\\%s) failed: %d", subKey, valueName, setRet)
	}
	return nil
}

func registerPlatformDefaultFileAssociations() (int, string, error) {
	exePath := currentNormalizedExecPath()
	if exePath == "" {
		return 0, "", fmt.Errorf("unable to resolve AirOffice executable path")
	}
	openCmd := fmt.Sprintf(`"%s" "%%1"`, exePath)
	iconVal := fmt.Sprintf(`%s,0`, exePath)

	// 1. Register ProgID HKCU\Software\Classes\AirOffice.Document (zero UAC!)
	_ = winRegSetString(`Software\Classes\AirOffice.Document`, "", "AirOffice 轻氧办公文档")
	_ = winRegSetString(`Software\Classes\AirOffice.Document\DefaultIcon`, "", iconVal)
	_ = winRegSetString(`Software\Classes\AirOffice.Document\shell\open\command`, "", openCmd)

	// 2. Register Applications\AirOffice.exe for Windows "Open With" and Default Apps discovery
	_ = winRegSetString(`Software\Classes\Applications\AirOffice.exe`, "FriendlyAppName", "AirOffice (轻氧办公)")
	_ = winRegSetString(`Software\Classes\Applications\AirOffice.exe\DefaultIcon`, "", iconVal)
	_ = winRegSetString(`Software\Classes\Applications\AirOffice.exe\shell\open\command`, "", openCmd)

	// 3. Register Capabilities + RegisteredApplications so Windows 10/11 Default Apps lists AirOffice
	_ = winRegSetString(`Software\AirOffice\Capabilities`, "ApplicationName", "AirOffice (轻氧办公)")
	_ = winRegSetString(`Software\AirOffice\Capabilities`, "ApplicationDescription", "极简高定本地离线全能 Office 套件（Word / Excel / PPT / PDF / Markdown / JSON）")
	_ = winRegSetString(`Software\RegisteredApplications`, "AirOffice", `Software\AirOffice\Capabilities`)

	registered := 0
	for _, rawExt := range defaultAssociatedExtensions {
		ext := strings.ToLower(strings.TrimSpace(rawExt))
		if ext == "" || !strings.HasPrefix(ext, ".") {
			continue
		}
		// Claim HKCU default handler + OpenWithProgids + Capabilities + SupportedTypes
		if err := winRegSetString(`Software\Classes\`+ext, "", "AirOffice.Document"); err == nil {
			registered++
		}
		_ = winRegSetString(`Software\Classes\`+ext+`\OpenWithProgids`, "AirOffice.Document", "")
		_ = winRegSetString(`Software\AirOffice\Capabilities\FileAssociations`, ext, "AirOffice.Document")
		_ = winRegSetString(`Software\Classes\Applications\AirOffice.exe\SupportedTypes`, ext, "")
	}

	// Notify Windows Explorer to refresh file icons & associations immediately
	_, _, _ = procSHChangeNotify.Call(shcneAssocChg, 0, 0, 0)

	msg := fmt.Sprintf("已注册 Windows 默认文档关联（已接管 %d 种办公与文档扩展名，Windows 11 若个别格式被系统锁定可在默认应用中一键确认）", registered)
	return registered, msg, nil
}
