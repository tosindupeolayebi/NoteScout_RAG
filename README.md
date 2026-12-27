# Mini LLM Project

A small desktop study app that answers questions about a document you upload, using RAG (retrieval augmented generation) and a language model running on your own computer.

## Demo

note_scout_demo.mp4
https://github.com/user-attachments/assets/f0243c40-1275-40e3-8635-8e0aa6c67d0d

## Features

- Upload `.txt`, `.pdf`, `.doc`, `.docx`, `.ppt` or `.pptx` files.
- Chat-style window that keeps your earlier questions.
- Keep asking about the same file until you close the app or upload another.
- Runs locally with no API key. Internet is only needed to set it up and download the models.

## How it works

The app uses retrieval augmented generation (RAG). Instead of expecting a language model to already know your notes, it finds the relevant parts and gives them to the model along with your question. It's like an open-book exam.

1. **Read:** the app takes the text out of your file.
2. **Chunk:** the text is split into pieces of up to 120 words. Neighbouring pieces overlap by 20 words, so ideas at the edges are less likely to be cut apart.
3. **Embed:** `all-MiniLM-L6-v2` turns each piece into a list of numbers that represents its meaning.
4. **Retrieve:** your question is turned into numbers the same way and compared with every piece using cosine similarity. Up to two of the closest pieces are kept, and weak matches (below 0.3) are dropped.
5. **Generate:** those pieces and your question go to `llama3.2:1b` through Ollama, with instructions to answer briefly using only that text.

The model is not trained on your file. The file is only looked up while the app is open.

Because matching is based on meaning, your question doesn't have to use the exact words in the document. For example, "holiday" can match a section about "paid time off".

## Good uses

- **Revising lecture notes:** look up a definition or concept without scrolling through pages of slides.
- **Checking a course outline:** find deadlines, grading weights or requirements.
- **Searching long documents:** find a particular detail in a handbook, policy or report.
- **Testing yourself:** answer a question from memory, then ask the app and compare.
- **Learning about RAG:** the code is small enough to read and change, such as the chunk size or number of pieces retrieved.

It works best for specific questions whose answers are written in the document. It isn't suited to whole-document analysis or to decisions where a wrong answer would matter.

## Setup (Windows)

Install [Python](https://www.python.org/downloads/) and [Ollama](https://ollama.com). Then run these in the project folder using Command Prompt:

```
ollama pull llama3.2:1b
py -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

Click **+** to choose a file, type a question and press Enter.

## Limitations

- **Speed:** answers can be slow, especially on laptops without a powerful graphics card.
- **Document only:** it's designed to answer from your file, not from general knowledge.
- **Broad questions:** "What is this document about?" doesn't work well, because only small parts of the file are read. Asking for a summary works best when the document already has one.
- **Abbreviations:** short forms may not be matched, especially if the document doesn't use them.
- **Images and scans:** text inside pictures and scanned pages can't be read.
- **No conversation memory:** each question is answered on its own.
- **Older formats:** `.doc` needs Microsoft Word installed, and `.ppt` needs Microsoft PowerPoint.
- **Accuracy:** the small model can make mistakes, so check important information.

## Future improvements

- Support images, scanned pages and videos.
- Make answers faster.
- Summarise whole documents.
- Handle abbreviations better.
- Remember earlier questions, so follow-ups work.
- Allow several files at once.
