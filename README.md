# Merge Multiple PDF Files in Excel Using Python (fast & easy)

Did you know you can use Python code to merge PDF files in Excel? In this video, I am going to show you how to merge multiple PDF files in Excel using Python. It is a real time saver and will allow you to quickly combine the files. For this particular tutorial, we will be using the Python libraries xlwings & PyPDF2 to combine the PDF Files in Microsoft Excel.

> **Updated November 2026:** The video uses `PdfFileMerger` and `PdfFileReader` from PyPDF2. Both were removed in PyPDF2 3.0, and PyPDF2 itself is no longer maintained: its successor is [pypdf](https://pypdf.readthedocs.io/en/stable/). `pdfmerger.py` now uses `PdfWriter` from pypdf (`merger = PdfWriter()`, then `merger.append(...)` for each file). Install it with `pip install pypdf` (or `pip install -r requirements.txt`). The Excel file and the xlwings part work as shown in the video.

## Video Tutorial
[![YouTube Video](https://img.youtube.com/vi/ZQeh7WVaFRQ/0.jpg)](https://youtu.be/ZQeh7WVaFRQ)

# Excel Interface
![Demo](demo.jpg?raw=true "Demo")

## Requirements
```
xlwings==0.23.0
pypdf>=6.0.0
```

## Learn Excel Automation with Python
If this repo helped you, my [Excel Automation Course](https://pythonandvba.com/excel-automation-course/) teaches the full workflow from zero: Python for Excel users, xlwings, pandas and real projects.

Also check out my other [tools and templates](https://pythonandvba.com/solutions).

## Connect with Me
- **YouTube:** [CodingIsFun](https://youtube.com/c/CodingIsFun)
- **Website:** [PythonAndVBA](https://pythonandvba.com)
- **LinkedIn:** [Sven Bosau](https://www.linkedin.com/in/sven-bosau/)
- **Contact:** [Get in Touch](https://pythonandvba.com/contact)
## Support
If you find this project helpful, consider buying me a coffee. 

[![ko-fi](https://ko-fi.com/img/githubbutton_sm.svg)](https://pythonandvba.com/coffee-donation)
