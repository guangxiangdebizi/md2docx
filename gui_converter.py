"""Compatibility launcher for the original desktop entry point."""

from md2docx.gui import DocumentConverter, main

__all__ = ["DocumentConverter", "main"]

if __name__ == "__main__":
    main()
