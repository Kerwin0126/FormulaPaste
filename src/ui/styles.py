"""Modern minimalist QSS stylesheets (Light & Dark themes)."""

from __future__ import annotations

LIGHT_THEME = """
QMainWindow, QWidget#RootContainer {
    background-color: #f4f6f9;
    color: #18181b;
    font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
    font-size: 13px;
}

QFrame#TopBar {
    background-color: #ffffff;
    border-bottom: 1px solid #e4e7ec;
}

QLabel#AppTitle {
    font-size: 16px;
    font-weight: 700;
    color: #0f172a;
    letter-spacing: -0.3px;
}

QLabel#AppSubtitle {
    font-size: 11px;
    color: #64748b;
    background-color: #f1f5f9;
    border-radius: 9px;
    padding: 2px 8px;
}

QFrame#SegmentContainer {
    background-color: #f1f5f9;
    border-radius: 10px;
    padding: 3px;
}

QPushButton.segment-btn {
    background-color: transparent;
    color: #475569;
    border: none;
    border-radius: 7px;
    padding: 6px 14px;
    font-weight: 600;
    font-size: 12.5px;
    min-height: 20px;
}

QPushButton.segment-btn:hover {
    color: #0f172a;
    background-color: rgba(255, 255, 255, 0.7);
}

QPushButton.segment-btn:checked {
    background-color: #ffffff;
    color: #2563eb;
    font-weight: 600;
    border: 1px solid #dbeafe;
}

QFrame#Card {
    background-color: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
}

QFrame#CardHeader {
    background-color: #fafbfc;
    border-bottom: 1px solid #eef2f6;
    border-top-left-radius: 12px;
    border-top-right-radius: 12px;
}

QLabel#CardTitle {
    font-size: 13px;
    font-weight: 600;
    color: #334155;
}

QPlainTextEdit#SourceEditor, QPlainTextEdit#CodeView {
    background-color: #ffffff;
    color: #1e293b;
    border: none;
    border-bottom-left-radius: 12px;
    border-bottom-right-radius: 12px;
    padding: 14px 16px;
    font-family: "Cascadia Code", "Consolas", "Microsoft YaHei UI", monospace;
    font-size: 13.5px;
    selection-background-color: #dbeafe;
    selection-color: #1e3a8a;
}

QPushButton.ghost-btn {
    background-color: transparent;
    color: #475569;
    border: 1px solid #e2e8f0;
    border-radius: 7px;
    padding: 5px 11px;
    font-size: 12px;
    font-weight: 500;
}

QPushButton.ghost-btn:hover {
    background-color: #f8fafc;
    border-color: #cbd5e1;
    color: #0f172a;
}

QPushButton.ghost-btn:checked {
    background-color: #eff6ff;
    border-color: #93c5fd;
    color: #2563eb;
}

QPushButton.primary-btn {
    background-color: #2563eb;
    color: #ffffff;
    border: none;
    border-radius: 8px;
    padding: 6px 16px;
    font-size: 12.5px;
    font-weight: 600;
}

QPushButton.primary-btn:hover {
    background-color: #1d4ed8;
}

QPushButton.primary-btn:pressed {
    background-color: #1e40af;
}

QPushButton.primary-btn:disabled {
    background-color: #cbd5e1;
    color: #64748b;
    border: 1px solid #e2e8f0;
}

QPushButton.secondary-btn {
    background-color: #f1f5f9;
    color: #1e293b;
    border: 1px solid #e2e8f0;
    border-radius: 8px;
    padding: 6px 13px;
    font-size: 12.5px;
    font-weight: 500;
}

QPushButton.secondary-btn:hover {
    background-color: #e2e8f0;
}

QFrame#StatusBar {
    background-color: #ffffff;
    border-top: 1px solid #e4e7ec;
}

QLabel#StatusText {
    color: #475569;
    font-size: 12px;
}

QLabel#HintBadge {
    color: #2563eb;
    background-color: #eff6ff;
    border-radius: 6px;
    padding: 3px 9px;
    font-size: 11.5px;
}

QLabel#WarningBadge {
    color: #b45309;
    background-color: #fef3c7;
    border-radius: 6px;
    padding: 3px 9px;
    font-size: 11.5px;
}

QCheckBox {
    color: #475569;
    font-size: 12px;
    spacing: 6px;
}

QSplitter::handle {
    background-color: transparent;
    width: 10px;
}

QLabel#ToastLabel {
    background-color: rgba(15, 23, 42, 0.92);
    color: #ffffff;
    border-radius: 10px;
    padding: 9px 18px;
    font-size: 13px;
    font-weight: 500;
}
"""

DARK_THEME = """
QMainWindow, QWidget#RootContainer {
    background-color: #0d1015;
    color: #e2e8f0;
    font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
    font-size: 13px;
}

QFrame#TopBar {
    background-color: #141820;
    border-bottom: 1px solid #232a36;
}

QLabel#AppTitle {
    font-size: 16px;
    font-weight: 700;
    color: #f8fafc;
    letter-spacing: -0.3px;
}

QLabel#AppSubtitle {
    font-size: 11px;
    color: #94a3b8;
    background-color: #1e2430;
    border-radius: 9px;
    padding: 2px 8px;
}

QFrame#SegmentContainer {
    background-color: #1b202b;
    border-radius: 10px;
    padding: 3px;
}

QPushButton.segment-btn {
    background-color: transparent;
    color: #94a3b8;
    border: none;
    border-radius: 7px;
    padding: 6px 14px;
    font-weight: 600;
    font-size: 12.5px;
    min-height: 20px;
}

QPushButton.segment-btn:hover {
    color: #f8fafc;
    background-color: rgba(255, 255, 255, 0.06);
}

QPushButton.segment-btn:checked {
    background-color: #2563eb;
    color: #ffffff;
    font-weight: 600;
    border: 1px solid #3b82f6;
}

QFrame#Card {
    background-color: #141820;
    border: 1px solid #232a36;
    border-radius: 12px;
}

QFrame#CardHeader {
    background-color: #181d27;
    border-bottom: 1px solid #232a36;
    border-top-left-radius: 12px;
    border-top-right-radius: 12px;
}

QLabel#CardTitle {
    font-size: 13px;
    font-weight: 600;
    color: #cbd5e1;
}

QPlainTextEdit#SourceEditor, QPlainTextEdit#CodeView {
    background-color: #141820;
    color: #e2e8f0;
    border: none;
    border-bottom-left-radius: 12px;
    border-bottom-right-radius: 12px;
    padding: 14px 16px;
    font-family: "Cascadia Code", "Consolas", "Microsoft YaHei UI", monospace;
    font-size: 13.5px;
    selection-background-color: #1d4ed8;
    selection-color: #ffffff;
}

QPushButton.ghost-btn {
    background-color: transparent;
    color: #cbd5e1;
    border: 1px solid #2a3241;
    border-radius: 7px;
    padding: 5px 11px;
    font-size: 12px;
    font-weight: 500;
}

QPushButton.ghost-btn:hover {
    background-color: #1f2633;
    border-color: #3b465b;
    color: #ffffff;
}

QPushButton.ghost-btn:checked {
    background-color: rgba(59, 130, 246, 0.2);
    border-color: #3b82f6;
    color: #93c5fd;
}

QPushButton.primary-btn {
    background-color: #3b82f6;
    color: #ffffff;
    border: none;
    border-radius: 8px;
    padding: 6px 16px;
    font-size: 12.5px;
    font-weight: 600;
}

QPushButton.primary-btn:hover {
    background-color: #2563eb;
}

QPushButton.primary-btn:disabled {
    background-color: #262e3d;
    color: #64748b;
    border: 1px solid #334155;
}

QPushButton.secondary-btn {
    background-color: #1e2430;
    color: #e2e8f0;
    border: 1px solid #2a3241;
    border-radius: 8px;
    padding: 6px 13px;
    font-size: 12.5px;
    font-weight: 500;
}

QPushButton.secondary-btn:hover {
    background-color: #283040;
}

QFrame#StatusBar {
    background-color: #141820;
    border-top: 1px solid #232a36;
}

QLabel#StatusText {
    color: #94a3b8;
    font-size: 12px;
}

QLabel#HintBadge {
    color: #93c5fd;
    background-color: rgba(59, 130, 246, 0.16);
    border-radius: 6px;
    padding: 3px 9px;
    font-size: 11.5px;
}

QLabel#WarningBadge {
    color: #fcd34d;
    background-color: rgba(245, 158, 11, 0.16);
    border-radius: 6px;
    padding: 3px 9px;
    font-size: 11.5px;
}

QCheckBox {
    color: #cbd5e1;
    font-size: 12px;
    spacing: 6px;
}

QSplitter::handle {
    background-color: transparent;
    width: 10px;
}

QLabel#ToastLabel {
    background-color: rgba(37, 99, 235, 0.95);
    color: #ffffff;
    border-radius: 10px;
    padding: 9px 18px;
    font-size: 13px;
    font-weight: 500;
}
"""
