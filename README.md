# Word Image Compressor

A local desktop tool for compressing JPG and PNG images in Word `.docx` files.
It works without Microsoft Word and offers English and Russian interfaces.

## Requirements

- Python 3.10 or later with Tkinter.
- An internet connection to install dependencies on the first run.

On Ubuntu or Debian, install the `python3-tk` package if Tkinter is missing.
Older `.doc` files must first be saved as `.docx`.

## Start the application

On Windows, run `start_windows.bat`. It creates a virtual environment and
installs the required packages on first launch.

Alternatively, install the dependencies and start the application manually:

```console
python -m pip install -r requirements.txt
python word_image_compressor.py
```

On macOS and Linux, use `python3` if needed.

## Quick start

1. Open a Word `.docx` file.
2. Check the images you want to compress.
3. Choose the compression settings.
4. Click **Compress selected** and compare the results.
5. **Approve** each result you want to keep, or choose **Keep original**.
6. Click **Save copy** and choose a new file name.

The original document is not overwritten. A backup is created in a `backups`
folder next to it. Only approved results smaller than the originals are saved.
Use the **RU / EN** selector in the top-right corner to change the interface
language immediately.

For detailed features, settings, and limitations, see the
[user guide in Russian](docs/guide.ru.md).

## AI disclosure

This tool was written with the help of ChatGPT.
