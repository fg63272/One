# YouTube Transcriber

A small web app that runs on your computer. Paste a YouTube link and get the
text, with timestamps you can search and click to jump the video. Save it as
TXT, SRT, VTT or JSON.

## Run it

Needs Python 3.10 or newer.

```sh
cd youtube-transcriber
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python app.py                    # opens http://localhost:5050
```

Use `--port 8000` for another port and `--no-browser` to skip opening a window.

## How it gets the text

1. **YouTube captions**: takes seconds. Human-written captions are preferred over
   automatic ones. Enter a language code to get another caption language, or
   YouTube's translation into it.
2. **Whisper**: speech recognition on your own computer, used when captions
   can't be had or when you choose it. It downloads the audio to a temporary folder
   and deletes it afterwards. The first use of each model downloads it from
   Hugging Face. Whisper writes the language spoken; it doesn't translate.

No API key is needed. Whisper downloads need [Deno](https://deno.com) or a
current [Node.js](https://nodejs.org) installed, because YouTube requires
JavaScript to unlock audio. Captions work without it.

## If something fails

- **"YouTube is refusing…"**: YouTube blocks many VPNs and cloud servers. Run the
  app on a home or office connection.
- **Audio downloads stop working**: YouTube changes often. Run
  `pip install -U "yt-dlp[default]"`.
- **GPU errors from Whisper**: start with `WHISPER_DEVICE=cpu python app.py`.

Private, age-restricted and currently live videos aren't supported. Only
transcribe videos you have the right to use. The server accepts connections from
your own computer only, and transcripts are forgotten when you stop it.

## Tests

```sh
pip install pytest
python -m pytest
```
