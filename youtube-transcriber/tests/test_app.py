import sys
import time
from pathlib import Path
from types import SimpleNamespace as NS

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))
import app as web
import transcriber as tr

VID = "dQw4w9WgXcQ"
SEGMENTS = [
    {"start": 0.0, "end": 1.5, "text": "Hello <there>"},
    {"start": 3661.25, "end": 3662.9996, "text": "Bye & thanks"},
]


@pytest.mark.parametrize("text", [
    VID, f"https://www.youtube.com/watch?v={VID}&t=4s", f"youtube.com/watch?list=x&v={VID}",
    f"https://youtu.be/{VID}?si=abc", f"https://m.youtube.com/shorts/{VID}",
    f"https://www.youtube.com/live/{VID}", f"https://www.youtube-nocookie.com/embed/{VID}",
    f"  https://music.youtube.com/watch?v={VID} ",
])
def test_video_links(text):
    assert tr.parse_video_id(text) == VID


@pytest.mark.parametrize("text", [
    "", None, "hello", "https://youtu.be/", "https://youtube.com/watch", "http://[bad",
    f"https://evil.com/watch?v={VID}", f"https://notyoutube.com/watch?v={VID}", f"https://youtu.be/{VID}xx",
])
def test_rejects_other_text(text):
    assert tr.parse_video_id(text) is None


def track(code, generated=False, targets=()):
    t = NS(language_code=code, is_generated=generated, is_translatable=bool(targets),
           translation_languages=[NS(language_code=c) for c in targets])
    t.translate = lambda c: NS(language_code=c, is_generated=True, via=code)
    return t


def test_track_choice():
    de, en, auto_de = track("de"), track("en"), track("de", True, ["fr"])
    assert tr.choose_track([en, de, auto_de]) is de  # human-written, in the spoken language
    assert tr.choose_track([en, auto_de]) is auto_de  # not the English translation
    assert tr.choose_track([de, en]) is en
    assert tr.choose_track([en, auto_de], "en") is en
    assert tr.choose_track([en, auto_de], "fr").language_code == "fr"
    with pytest.raises(tr.TranscribeError, match="de, en"):
        tr.choose_track([en, auto_de], "ja")
    with pytest.raises(tr.CaptionsUnavailable):
        tr.choose_track([])


def test_formats():
    assert tr.to_srt(SEGMENTS) == (
        "1\n00:00:00,000 --> 00:00:01,500\nHello <there>\n\n"
        "2\n01:01:01,250 --> 01:01:03,000\nBye & thanks\n")
    assert "01:01:01.250 --> 01:01:03.000\nBye &amp; thanks" in tr.to_vtt(SEGMENTS)
    assert tr.to_txt(SEGMENTS) == "Hello <there> Bye & thanks\n"
    assert tr.to_txt(SEGMENTS, True).endswith("[01:01:01] Bye & thanks\n")


@pytest.fixture
def client(monkeypatch):
    monkeypatch.setattr(tr, "fetch_title", lambda v: "Ünï: a/b")
    return web.app.test_client()


def finish(client, **body):
    reply = client.post("/api/jobs", json={"url": VID, **body})
    assert reply.status_code == 202
    for _ in range(100):
        data = client.get(f"/api/jobs/{reply.json['id']}").json
        if data["status"] != "running":
            return data
        time.sleep(0.02)
    raise AssertionError("job never finished")


def no_captions(*_):
    raise tr.CaptionsUnavailable("This video has no captions.")


def fake_whisper(monkeypatch, segments):
    monkeypatch.setattr(tr, "download_audio", lambda *a: "audio.m4a")
    monkeypatch.setattr(tr, "_get_model", lambda name: NS(transcribe=lambda path, **k: (
        iter([NS(**s) for s in segments]), NS(language="en", duration=3663))))


def test_captions_and_export(client, monkeypatch):
    monkeypatch.setattr(tr, "fetch_captions", lambda *a: {
        "segments": SEGMENTS, "language": "en", "source": "YouTube captions"})
    data = finish(client)
    assert data["status"] == "done" and data["segments"] == SEGMENTS
    assert len(client.get(f"/api/jobs/{data['id']}?from=1").json["segments"]) == 1
    reply = client.get(f"/api/jobs/{data['id']}/export/srt")
    assert reply.headers["Content-Disposition"].endswith("filename*=UTF-8''%C3%9Cn%C3%AF%20a%20b.srt")
    assert client.get(f"/api/jobs/{data['id']}/export/exe").status_code == 404


def test_falls_back_to_whisper(client, monkeypatch):
    monkeypatch.setattr(tr, "fetch_captions", no_captions)
    fake_whisper(monkeypatch, SEGMENTS)
    data = finish(client, language="es")
    assert data["status"] == "done" and data["source"] == "Whisper (base)"
    assert "no captions" in data["note"] and "isn't translated" in data["note"]
    assert data["segments"] == SEGMENTS


def test_captions_only_does_not_fall_back(client, monkeypatch):
    monkeypatch.setattr(tr, "fetch_captions", no_captions)
    data = finish(client, mode="captions")
    assert data["status"] == "error" and data["error"] == "This video has no captions."


def test_silent_video_is_an_error(client, monkeypatch):
    fake_whisper(monkeypatch, [])
    assert "no speech" in finish(client, mode="whisper")["error"]


def test_cancel(client, monkeypatch):
    def slow(*_):
        while True:
            time.sleep(0.01)
            yield NS(start=0, end=1, text="x")
    fake_whisper(monkeypatch, [])
    monkeypatch.setattr(tr, "_get_model", lambda n: NS(transcribe=lambda p, **k: (slow(), NS(language="en", duration=9))))
    job = client.post("/api/jobs", json={"url": VID, "mode": "whisper"}).json["id"]
    time.sleep(0.1)
    assert client.delete(f"/api/jobs/{job}").status_code == 204
    time.sleep(0.2)
    assert client.get(f"/api/jobs/{job}").json["status"] == "cancelled"
    assert not tr._model_lock.locked()


@pytest.mark.parametrize("body", [
    {"url": "nope"}, {"url": VID, "model": "../x"}, {"url": VID, "mode": "x"}, {"url": VID, "language": "&x=1"}, [],
])
def test_bad_requests(client, body):
    assert client.post("/api/jobs", json=body).status_code == 400


def test_outside_requests_are_refused(client):
    assert client.get("/", headers={"Host": "evil.com"}).status_code == 403
    assert client.post("/api/jobs", data={"url": VID}).status_code == 415
