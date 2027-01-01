"""Getting a transcript: YouTube's own captions, or Whisper run on the audio."""

import glob
import os
import re
import tempfile
import threading
from urllib.parse import parse_qs, urlparse

import requests
import youtube_transcript_api as yta
from youtube_transcript_api import _errors as yta_errors

MODELS = ("tiny", "base", "small", "medium", "large-v3", "turbo")
ID_RE = re.compile(r"[A-Za-z0-9_-]{11}")


class TranscribeError(Exception):
    """A failure whose message is written for the person using the app."""


class CaptionsUnavailable(TranscribeError):
    """Captions could not be had, but the audio might still be usable."""


class Cancelled(Exception):
    pass


def parse_video_id(text):
    """Return the 11-character video ID from a YouTube link or a bare ID, else None."""
    text = (text or "").strip()
    if ID_RE.fullmatch(text):
        return text
    if "://" not in text:
        text = "https://" + text
    try:
        url = urlparse(text)
        host = (url.hostname or "").lower()
    except ValueError:
        return None
    parts = [p for p in url.path.split("/") if p]
    candidate = None
    if host in ("youtu.be", "www.youtu.be"):
        candidate = parts[0] if parts else None
    elif any(host == d or host.endswith("." + d) for d in ("youtube.com", "youtube-nocookie.com")):
        if parts and parts[0] in ("shorts", "embed", "live", "v") and len(parts) > 1:
            candidate = parts[1]
        else:
            candidate = parse_qs(url.query).get("v", [None])[0]
    return candidate if candidate and ID_RE.fullmatch(candidate) else None


def fetch_title(video_id):
    """Best effort: a missing title never stops a transcript."""
    try:
        response = requests.get(
            "https://www.youtube.com/oembed",
            params={"url": f"https://www.youtube.com/watch?v={video_id}", "format": "json"},
            timeout=8,
        )
        response.raise_for_status()
        return response.json().get("title")
    except (requests.RequestException, ValueError):
        return None


# ---------- captions ----------

def same_language(code, wanted):
    code, wanted = code.lower(), wanted.lower()
    return code == wanted or code.split("-")[0] == wanted


def choose_track(tracks, language=None):
    """Pick a caption track: human-written before automatic, original language by default."""
    tracks = list(tracks)
    if not tracks:
        raise CaptionsUnavailable("This video has no captions.")
    manual = [t for t in tracks if not t.is_generated]
    generated = [t for t in tracks if t.is_generated]

    if language:
        for track in manual + generated:
            if same_language(track.language_code, language):
                return track
        for track in generated + manual:
            for target in track.translation_languages:
                if track.is_translatable and same_language(target.language_code, language):
                    return track.translate(target.language_code)
        have = ", ".join(sorted({t.language_code for t in tracks}))
        raise TranscribeError(f"No captions in “{language}”. This video has: {have}.")

    # Automatic captions are always in the spoken language, so they tell us
    # which of several human-written tracks is the original.
    if generated:
        spoken = generated[0].language_code.split("-")[0]
        return next((t for t in manual if same_language(t.language_code, spoken)), generated[0])
    return next((t for t in manual if same_language(t.language_code, "en")), manual[0])


def fetch_captions(video_id, language=None):
    try:
        track = choose_track(yta.YouTubeTranscriptApi().list(video_id), language)
        fetched = track.fetch()
    except (yta_errors.VideoUnavailable, yta_errors.InvalidVideoId):
        raise TranscribeError("YouTube says this video is unavailable. Check the link.")
    except yta_errors.VideoUnplayable as error:
        raise TranscribeError(f"YouTube won't play this video: {error.reason or 'no reason given'}")
    except yta_errors.AgeRestricted:
        raise TranscribeError("This video is age-restricted, so it can't be read without signing in.")
    except yta_errors.TranscriptsDisabled:
        raise CaptionsUnavailable("This video has no captions.")
    except yta_errors.RequestBlocked:
        raise CaptionsUnavailable(
            "YouTube is refusing caption requests from this network. "
            "Wait a while, or try another connection (VPNs and cloud servers are often blocked)."
        )
    except yta_errors.YouTubeTranscriptApiException as error:
        raise CaptionsUnavailable(f"YouTube didn't return usable captions ({type(error).__name__}).")
    except requests.RequestException:
        raise CaptionsUnavailable("Couldn't reach YouTube. Check your internet connection.")

    segments = [
        {"start": s.start, "end": s.start + s.duration, "text": " ".join(s.text.split())}
        for s in fetched
        if s.text.strip()
    ]
    if not segments:
        raise CaptionsUnavailable("YouTube returned an empty caption track.")
    # Automatic captions overlap on screen; end each one where the next begins.
    for current, following in zip(segments, segments[1:]):
        current["end"] = max(current["start"], min(current["end"], following["start"]))
    return {
        "segments": segments,
        "language": track.language_code,
        "source": "YouTube automatic captions" if track.is_generated else "YouTube captions",
    }


# ---------- Whisper ----------

def download_audio(video_id, folder, on_progress, cancelled):
    import yt_dlp

    def hook(status):
        if cancelled():
            raise Cancelled
        total = status.get("total_bytes") or status.get("total_bytes_estimate")
        if total:
            on_progress(min(1.0, status.get("downloaded_bytes", 0) / total))

    def reject_live(info, *, incomplete=False):
        if info.get("is_live") or info.get("live_status") == "is_upcoming":
            return "live"
        return None

    options = {
        "format": "bestaudio[ext=m4a]/bestaudio/best",
        "outtmpl": os.path.join(folder, "audio.%(ext)s"),
        "noplaylist": True,
        "quiet": True,
        "no_warnings": True,
        "noprogress": True,
        "progress_hooks": [hook],
        "match_filter": reject_live,
        # Recent yt-dlp needs a JavaScript runtime for YouTube; accept either.
        "js_runtimes": {"deno": {}, "node": {}},
    }
    try:
        with yt_dlp.YoutubeDL(options) as ydl:
            ydl.extract_info(f"https://www.youtube.com/watch?v={video_id}")
    except yt_dlp.utils.DownloadError as error:
        reason = re.sub(r"\x1b\[[0-9;]*m|^ERROR:\s*", "", str(error)).strip()
        if "not a bot" in reason:
            raise TranscribeError(
                "YouTube is refusing audio downloads from this network. "
                "Try another connection (VPNs and cloud servers are often blocked).")
        raise TranscribeError(f"Couldn't download the audio. {reason}")
    files = [f for f in glob.glob(os.path.join(glob.escape(folder), "audio.*")) if not f.endswith(".part")]
    if not files:
        raise TranscribeError("No audio to download. Live and upcoming streams can't be transcribed until they end.")
    return files[0]


_model_lock = threading.Lock()  # one Whisper run at a time; it uses the whole machine
_loaded = (None, None)


def _get_model(name):
    global _loaded
    if _loaded[0] != name:
        from faster_whisper import WhisperModel

        _loaded = (None, None)  # free the old model before loading the next
        try:
            _loaded = (name, WhisperModel(
                name, device=os.environ.get("WHISPER_DEVICE", "auto"), compute_type="auto"))
        except Exception as error:
            raise TranscribeError(f"Couldn't load the Whisper “{name}” model. {error}")
    return _loaded[1]


def run_whisper(video_id, model_name, update, add_segment, cancelled):
    with tempfile.TemporaryDirectory(prefix="yt-transcribe-") as folder:
        update("Downloading audio", 0)
        path = download_audio(
            video_id, folder, lambda f: update("Downloading audio", f), cancelled)
        update("Waiting for another transcription to finish", None)
        while not _model_lock.acquire(timeout=0.5):
            if cancelled():
                raise Cancelled
        try:
            update(f"Loading the {model_name} model (the first time downloads it)", None)
            model = _get_model(model_name)
            if cancelled():
                raise Cancelled
            update("Transcribing", 0)
            stream, info = model.transcribe(path, vad_filter=True)
            count = 0
            for segment in stream:
                if cancelled():
                    raise Cancelled
                text = segment.text.strip()
                if text:
                    add_segment({"start": segment.start, "end": segment.end, "text": text})
                    count += 1
                if info.duration:
                    update("Transcribing", min(1.0, segment.end / info.duration))
        finally:
            _model_lock.release()
    if not count:
        raise TranscribeError("Whisper found no speech in this video.")
    return {"language": info.language, "source": f"Whisper ({model_name})"}


# ---------- export ----------

def timestamp(seconds, separator="."):
    ms = max(0, round(seconds * 1000))
    return f"{ms // 3600000:02}:{ms // 60000 % 60:02}:{ms // 1000 % 60:02}{separator}{ms % 1000:03}"


def to_txt(segments, times=False):
    if times:
        return "".join(f"[{timestamp(s['start'])[:8]}] {s['text']}\n" for s in segments)
    return " ".join(s["text"] for s in segments) + "\n"


def to_srt(segments):
    return "\n".join(
        f"{i}\n{timestamp(s['start'], ',')} --> {timestamp(s['end'], ',')}\n{s['text']}\n"
        for i, s in enumerate(segments, 1)
    )


def to_vtt(segments):
    def escape(text):
        return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    return "WEBVTT\n\n" + "\n".join(
        f"{timestamp(s['start'])} --> {timestamp(s['end'])}\n{escape(s['text'])}\n" for s in segments
    )
