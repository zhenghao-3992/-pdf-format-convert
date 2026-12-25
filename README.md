# PDF Convert Suite

PDF Convert Suite is a self-hosted tool for converting PDF and Office documents. It includes a web interface, a command-line client, and a Python API server in the [`pdf-convert-suite`](pdf-convert-suite/) directory.

## What it does

- Convert PDF files to PNG or JPG images, Word documents, Excel workbooks, and PowerPoint presentations.
- Convert Word, Excel, and PowerPoint files to PDF.
- Use the browser interface to upload files, monitor conversion progress, and download results.
- Run conversions from the command line for batch jobs and scripts.

The service runs locally by default, so documents can stay on your own computer. Office-to-PDF conversion uses LibreOffice when available; Windows installations can also use Microsoft Office or WPS.

## Quick start

Requirements: Python 3.10 or newer. From the repository root:

```bash
cd pdf-convert-suite
bash scripts/setup.sh
bash scripts/start.sh
```

Open <http://127.0.0.1:8000/> in your browser. On Windows, use `scripts\setup.bat` and `scripts\start.bat` instead.

See the [suite README](pdf-convert-suite/README.md) for installation options, supported formats, configuration, and troubleshooting.

## License

This project is licensed under the [MIT License](LICENSE).
