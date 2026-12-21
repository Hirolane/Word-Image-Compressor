# Word Image Compressor

A local desktop tool for compressing JPG and PNG images in Word `.docx` files.
It works without Microsoft Word and offers English and Russian interfaces.

I was looking for a way to compress huge images in a guide I was working on, but Word’s image compressor was lacking and gave me no feedback of work completion.
I decided to quickly vibe-code a tool to compress images inside a Word document without changing the rest of its content.
You can compare the compression results and pick the ones that work best without accidentally losing quality in important images.

## UI Preview + Case 

<img width="700"  alt="python_T50DaFHc9Z" src="https://github.com/user-attachments/assets/5ca6d548-0f78-4248-8ec6-6f03a7ee49d4" />

I had a Word file with 134 images totaling 307.46 MB. Compressing all of them and keeping only meaningful compressions would reduce the file size to 16.27 MB, largely because the biggest images were PNGs.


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

<details>
  <summary>How-to-start image</summary>
  <img width="700" alt="HowToUse" src="https://github.com/user-attachments/assets/539e82be-ff47-4125-9821-a89e26b08fbe" />
  
</details>

The original document is not overwritten. A backup is created in a `backups`
folder next to it. Only approved results smaller than the originals are saved.
Use the **RU / EN** selector in the top-right corner to change the interface
language immediately.

For detailed features, settings, and limitations, see the
[user guide in Russian](docs/guide.ru.md).

## AI disclosure

This tool was written with the help of ChatGPT.
