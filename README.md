# ID Card Generator

A simple browser-based tool for creating and printing worker ID cards.

## Why I made this

This project started as a casual request from my cousin: make an ID card in a
Word document so it could be printed. I first put together `create_image.py` and
`create_docx.py` to generate the card artwork and DOCX file.

Then I thought about how tedious that process would be if he needed cards for
lots of workers. So I simplified it into a small website: enter a worker's
details, add a photo, preview the card, and export the cards together as a
print-ready PDF. That's how **ID Card Generator** came about.

## Features

- Edit a worker's name, occupation, section, address, date of birth, and mobile
  number.
- Add or remove a worker photo and see changes in the live front-and-back
  preview.
- Save multiple cards in one session, remove individual cards, or clear the
  saved list.
- Download all saved cards as a PDF, with a front and back page for each card.
- Create cards in a vertical 54 mm × 86 mm format.
- Use the interface in English and Gujarati.

## Use the website

There is no app build step or backend required. Open `index.html` in a modern
browser, or serve the project folder locally:

```bash
python -m http.server 8000
```

Then visit <http://localhost:8000>.

1. Fill in the worker's details and optionally choose a portrait photo.
2. Check the live preview of both sides of the card.
3. Select **Save Pages** for each worker you want to include.
4. Select **Download ID Card PDF** when you're ready to print.

The PDF contains two pages per saved card: the front followed by the back.
Choose an appropriate paper and scaling option in your PDF viewer/printer
settings to preserve the card's 54 mm × 86 mm dimensions.

### Browser requirements

The page loads Tailwind CSS, fonts, `html2canvas`, and `jsPDF` from CDNs, so an
internet connection is needed when opening the website. Saved cards are held in
browser memory only; they are not saved to a server and will be cleared when the
page is reloaded or closed.

## Original Python workflow

The initial DOCX workflow is still included:

- `create_image.py` generates `front_bg.png`, `back_bg.png`, and
  `photo_placeholder.png`.
- `create_docx.py` uses those images to create `ID_Card_Template.docx`.

To run it, install the Python dependencies and run the scripts from the project
folder:

```bash
python -m pip install -r requirements.txt
python create_image.py
python create_docx.py
```

The generated artwork and DOCX are designed around the sample card content in
the script; the web app is the easier option for creating many personalized
cards.