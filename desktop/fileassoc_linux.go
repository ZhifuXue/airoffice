//go:build !windows && !darwin

package main

import (
	"fmt"
	"os/exec"
)

var linuxDefaultMimeTypes = []string{
	"application/vnd.openxmlformats-officedocument.wordprocessingml.document",
	"application/msword",
	"application/vnd.ms-word.document.macroEnabled.12",
	"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
	"application/vnd.ms-excel",
	"application/vnd.ms-excel.sheet.macroEnabled.12",
	"application/vnd.openxmlformats-officedocument.presentationml.presentation",
	"application/vnd.ms-powerpoint",
	"application/vnd.ms-powerpoint.presentation.macroEnabled.12",
	"application/pdf",
	"text/markdown",
	"text/x-markdown",
	"text/csv",
	"text/tab-separated-values",
	"application/json",
	"application/x-yaml",
	"text/yaml",
	"application/xml",
	"text/xml",
	"application/sql",
	"application/rtf",
	"text/rtf",
	"application/vnd.oasis.opendocument.text",
	"application/vnd.oasis.opendocument.spreadsheet",
	"application/vnd.oasis.opendocument.presentation",
}

func registerPlatformDefaultFileAssociations() (int, string, error) {
	xdgMime, err := exec.LookPath("xdg-mime")
	if err != nil {
		return 0, "未检测到 xdg-mime，已保留 .desktop 桌面文件关联", nil
	}
	registered := 0
	for _, mt := range linuxDefaultMimeTypes {
		if exec.Command(xdgMime, "default", "airoffice.desktop", mt).Run() == nil {
			registered++
		}
	}
	if updDB, uerr := exec.LookPath("update-desktop-database"); uerr == nil {
		_ = exec.Command(updDB).Run()
	}
	msg := fmt.Sprintf("已通过 xdg-mime 将 AirOffice 设为 %d 类办公与文档 MIME 的默认打开应用", registered)
	return registered, msg, nil
}
