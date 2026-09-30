"""
Native cross-platform clipboard engine for Windows and macOS.
Directly registers and reads the proprietary 'Microsoft Mashup Format' and standard
CF_UNICODETEXT / NSPasteboardTypeString without requiring external pip dependencies.
"""

from __future__ import annotations

import os
import platform
import subprocess
import sys
from typing import Dict, List, Optional, Tuple

MASHUP_FORMAT_NAME = "Microsoft Mashup Format"
MACOS_MASHUP_ALT = "com.microsoft.mashup-format"


class ClipboardProvider:
    """Abstract interface for OS-level clipboard interaction."""

    def read_mashup(self) -> Optional[str]:
        """Read the 'Microsoft Mashup Format' XML from clipboard if present."""
        raise NotImplementedError

    def read_text(self) -> Optional[str]:
        """Read plain text from clipboard."""
        raise NotImplementedError

    def write(self, mashup_xml: str, plain_text: str) -> bool:
        """Write both 'Microsoft Mashup Format' and plain text to clipboard."""
        raise NotImplementedError

    def available_formats(self) -> List[str]:
        """List all format names currently available on the clipboard."""
        raise NotImplementedError


# ==============================================================================
# Windows Implementation (Win32 API via ctypes)
# ==============================================================================

class WindowsClipboardProvider(ClipboardProvider):
    """Direct Win32 API clipboard implementation using ctypes (zero-dependency)."""

    def __init__(self):
        import ctypes
        self.ctypes = ctypes
        self.user32 = ctypes.windll.user32
        self.kernel32 = ctypes.windll.kernel32

        self.CF_UNICODETEXT = 13
        self.GMEM_MOVEABLE = 0x0002
        self.format_mashup = self.user32.RegisterClipboardFormatW(MASHUP_FORMAT_NAME)

    def _open(self) -> bool:
        return bool(self.user32.OpenClipboard(None))

    def _close(self):
        self.user32.CloseClipboard()

    def available_formats(self) -> List[str]:
        formats: List[str] = []
        if not self._open():
            return formats
        try:
            fmt = self.user32.EnumClipboardFormats(0)
            while fmt:
                name_buf = self.ctypes.create_unicode_buffer(256)
                if self.user32.GetClipboardFormatNameW(fmt, name_buf, 256) > 0:
                    formats.append(name_buf.value)
                elif fmt == self.CF_UNICODETEXT:
                    formats.append("CF_UNICODETEXT")
                elif fmt == 1:
                    formats.append("CF_TEXT")
                else:
                    formats.append(f"Format({fmt})")
                fmt = self.user32.EnumClipboardFormats(fmt)
        finally:
            self._close()
        return formats

    def read_mashup(self) -> Optional[str]:
        if not self._open():
            return None
        try:
            h_data = self.user32.GetClipboardData(self.format_mashup)
            if not h_data:
                return None
            p_data = self.kernel32.GlobalLock(h_data)
            if not p_data:
                return None
            try:
                # Inspect data length
                size = self.kernel32.GlobalSize(h_data)
                raw_bytes = self.ctypes.string_at(p_data, size)
                # Null terminator strip
                null_pos = raw_bytes.find(b"\x00")
                if null_pos != -1:
                    raw_bytes = raw_bytes[:null_pos]

                # Decode UTF-8 or UTF-16
                try:
                    return raw_bytes.decode("utf-8")
                except UnicodeDecodeError:
                    return raw_bytes.decode("utf-16")
            finally:
                self.kernel32.GlobalUnlock(h_data)
        finally:
            self._close()

    def read_text(self) -> Optional[str]:
        if not self._open():
            return None
        try:
            h_data = self.user32.GetClipboardData(self.CF_UNICODETEXT)
            if not h_data:
                return None
            p_data = self.kernel32.GlobalLock(h_data)
            if not p_data:
                return None
            try:
                size = self.kernel32.GlobalSize(h_data)
                raw_bytes = self.ctypes.string_at(p_data, size)
                # UTF-16 null terminator is double null
                return raw_bytes.decode("utf-16le").split("\x00")[0]
            finally:
                self.kernel32.GlobalUnlock(h_data)
        finally:
            self._close()

    def write(self, mashup_xml: str, plain_text: str) -> bool:
        if not self._open():
            return False
        try:
            self.user32.EmptyClipboard()

            # 1. Set Microsoft Mashup Format (UTF-8 with null terminator)
            xml_bytes = mashup_xml.encode("utf-8") + b"\x00"
            h_mashup = self.kernel32.GlobalAlloc(self.GMEM_MOVEABLE, len(xml_bytes))
            if h_mashup:
                p_mashup = self.kernel32.GlobalLock(h_mashup)
                self.ctypes.memmove(p_mashup, xml_bytes, len(xml_bytes))
                self.kernel32.GlobalUnlock(h_mashup)
                self.user32.SetClipboardData(self.format_mashup, h_mashup)

            # 2. Set CF_UNICODETEXT (UTF-16LE with double null)
            txt_bytes = (plain_text + "\x00").encode("utf-16le")
            h_text = self.kernel32.GlobalAlloc(self.GMEM_MOVEABLE, len(txt_bytes))
            if h_text:
                p_text = self.kernel32.GlobalLock(h_text)
                self.ctypes.memmove(p_text, txt_bytes, len(txt_bytes))
                self.kernel32.GlobalUnlock(h_text)
                self.user32.SetClipboardData(self.CF_UNICODETEXT, h_text)

            return True
        finally:
            self._close()


# ==============================================================================
# macOS Implementation (NSPasteboard via ctypes AppKit/ObjC)
# ==============================================================================

class MacOSClipboardProvider(ClipboardProvider):
    """Direct macOS NSPasteboard implementation using ctypes and AppKit."""

    def __init__(self):
        import ctypes
        import ctypes.util

        self.ctypes = ctypes
        self.objc = ctypes.cdll.LoadLibrary(ctypes.util.find_library("objc"))
        self.appkit = ctypes.cdll.LoadLibrary(ctypes.util.find_library("AppKit"))

        self.objc.objc_getClass.restype = ctypes.c_void_p
        self.objc.objc_getClass.argtypes = [ctypes.c_char_p]
        self.objc.sel_registerName.restype = ctypes.c_void_p
        self.objc.sel_registerName.argtypes = [ctypes.c_char_p]

        self.NSPasteboard = self.objc.objc_getClass(b"NSPasteboard")
        self.NSString = self.objc.objc_getClass(b"NSString")

    def _msg_send(self, obj, sel_name: str, restype=None, argtypes=None, *args):
        sel = self.objc.sel_registerName(sel_name.encode("utf-8"))
        func = self.objc.objc_msgSend
        func.restype = restype or self.ctypes.c_void_p
        func.argtypes = [self.ctypes.c_void_p, self.ctypes.c_void_p] + (argtypes or [])
        return func(obj, sel, *args)

    def _nsstring(self, py_str: str):
        b = py_str.encode("utf-8")
        return self._msg_send(
            self.NSString, "stringWithUTF8String:",
            self.ctypes.c_void_p, [self.ctypes.c_char_p], b
        )

    def _py_string(self, ns_str) -> Optional[str]:
        if not ns_str:
            return None
        res = self._msg_send(ns_str, "UTF8String", self.ctypes.c_char_p)
        return res.decode("utf-8") if res else None

    def _get_pb(self):
        return self._msg_send(self.NSPasteboard, "generalPasteboard")

    def available_formats(self) -> List[str]:
        pb = self._get_pb()
        types_arr = self._msg_send(pb, "types")
        if not types_arr:
            return []
        count = self._msg_send(types_arr, "count", self.ctypes.c_ulong)
        formats: List[str] = []
        for i in range(count):
            item = self._msg_send(
                types_arr, "objectAtIndex:",
                self.ctypes.c_void_p, [self.ctypes.c_ulong], i
            )
            val = self._py_string(item)
            if val:
                formats.append(val)
        return formats

    def read_mashup(self) -> Optional[str]:
        pb = self._get_pb()
        for fmt in [MASHUP_FORMAT_NAME, MACOS_MASHUP_ALT]:
            t = self._nsstring(fmt)
            ns_str = self._msg_send(
                pb, "stringForType:",
                self.ctypes.c_void_p, [self.ctypes.c_void_p], t
            )
            val = self._py_string(ns_str)
            if val and "<Mashup" in val:
                return val
        return None

    def read_text(self) -> Optional[str]:
        pb = self._get_pb()
        for fmt in ["public.utf8-plain-text", "NSStringPboardType"]:
            t = self._nsstring(fmt)
            ns_str = self._msg_send(
                pb, "stringForType:",
                self.ctypes.c_void_p, [self.ctypes.c_void_p], t
            )
            val = self._py_string(ns_str)
            if val:
                return val
        return None

    def write(self, mashup_xml: str, plain_text: str) -> bool:
        pb = self._get_pb()
        self._msg_send(pb, "clearContents", self.ctypes.c_long)

        # Write custom formats and plain text
        custom_mashup = self._nsstring(MASHUP_FORMAT_NAME)
        alt_mashup = self._nsstring(MACOS_MASHUP_ALT)
        text_type = self._nsstring("public.utf8-plain-text")

        xml_ns = self._nsstring(mashup_xml)
        txt_ns = self._nsstring(plain_text)

        ok1 = self._msg_send(
            pb, "setString:forType:",
            self.ctypes.c_bool,
            [self.ctypes.c_void_p, self.ctypes.c_void_p],
            xml_ns, custom_mashup
        )
        self._msg_send(
            pb, "setString:forType:",
            self.ctypes.c_bool,
            [self.ctypes.c_void_p, self.ctypes.c_void_p],
            xml_ns, alt_mashup
        )
        ok2 = self._msg_send(
            pb, "setString:forType:",
            self.ctypes.c_bool,
            [self.ctypes.c_void_p, self.ctypes.c_void_p],
            txt_ns, text_type
        )
        return bool(ok1 and ok2)


# ==============================================================================
# Factory
# ==============================================================================

def get_clipboard() -> ClipboardProvider:
    """Returns the appropriate native ClipboardProvider for the current operating system."""
    system = platform.system()
    if system == "Windows":
        return WindowsClipboardProvider()
    elif system == "Darwin":
        return MacOSClipboardProvider()
    else:
        raise OSError(f"Unsupported operating system for native Power Query clipboard: {system}")
