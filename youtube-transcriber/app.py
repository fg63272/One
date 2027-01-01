"""Local web app that transcribes YouTube videos. Run: python app.py"""

import argparse
import json
import re
import threading
import uuid
import webbrowser
from collections import OrderedDict
from urllib.parse import quote

from flask import Flask, Response, abort, jsonify, request

import transcriber as tr

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024

MAX_JOBS = 50
jobs = OrderedDict()
jobs_lock = threading.Lock()


class Job:
    def __init__(self, video_id, mode, language, model):
        self.id = uuid.uuid4().hex
        self.video_id, self.mode, self.language, self.model = video_id, mode, language, model
        self.status = "running"  # running | done | error | cancelled
        self.stage, self.progress = "Starting", None
        self.title = self.error = self.note = None
        self.result_language = self.source = None
        self.segments = []
        self.cancel = threading.Event()

    def update(self, stage, progress):
        self.stage, self.progress = stage, progress

    def run(self):
        try:
            self.title = tr.fetch_title(self.video_id)
            result = self._captions() if self.mode != "whisper" else None
            if result is None:
                result = tr.run_whisper(
                    self.video_id, self.model, self.update, self.segments.append, self.cancel.is_set)
                if self.language and not tr.same_language(result["language"], self.language):
                    self.note = " ".join(filter(None, [
                        self.note, "Whisper transcribes in the language spoken, so it isn't translated."]))
            self.result_language, self.source = result["language"], result["source"]
            self.status = "cancelled" if self.cancel.is_set() else "done"
        except tr.Cancelled:
            self.status = "cancelled"
        except tr.TranscribeError as error:
            self.error = " ".join(filter(None, [self.note, str(error)]))
            self.status = "error"
        except Exception as error:
            app.logger.exception("Transcription failed")
            self.error = f"Something went wrong: {error}"
            self.status = "error"

    def _captions(self):
        self.update("Looking for captions", None)
        try:
            result = tr.fetch_captions(self.video_id, self.language)
        except tr.CaptionsUnavailable as error:
            if self.mode == "captions":
                raise
            if self.cancel.is_set():
                raise tr.Cancelled
            self.note = str(error)
            return None
        self.segments.extend(result["segments"])
        return result

    def to_dict(self, start):
        status = self.status  # read before segments, so "done" always comes with all of them
        return {
            "id": self.id, "videoId": self.video_id, "title": self.title, "status": status,
            "stage": self.stage, "progress": self.progress, "error": self.error, "note": self.note,
            "language": self.result_language, "source": self.source, "segments": self.segments[start:],
        }


@app.before_request
def only_local_hosts():
    # Stops other websites from reaching this server through DNS rebinding.
    allowed = app.config.get("ALLOWED_HOSTS", {"localhost", "127.0.0.1"})
    if request.host.rsplit(":", 1)[0] not in allowed:
        abort(403)


def get_job(job_id):
    with jobs_lock:
        return jobs.get(job_id) or abort(404)


@app.get("/")
def index():
    return app.send_static_file("index.html")


@app.post("/api/jobs")
def create_job():
    data = request.get_json()  # a JSON content type is required, which blocks cross-site forms
    if not isinstance(data, dict):
        return jsonify(error="Expected a JSON object."), 400
    video_id = tr.parse_video_id(str(data.get("url") or ""))
    if not video_id:
        return jsonify(error="That isn't a YouTube video link. Paste one like youtube.com/watch?v=…"), 400
    mode, model = data.get("mode", "auto"), data.get("model", "base")
    language = str(data.get("language") or "").strip() or None
    if mode not in ("auto", "captions", "whisper") or model not in tr.MODELS:
        return jsonify(error="Unknown method or model."), 400
    if language and not re.fullmatch(r"[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*", language):
        return jsonify(error="Language should be a code such as en, es or pt-BR."), 400

    job = Job(video_id, mode, language, model)
    with jobs_lock:
        jobs[job.id] = job
        for old in [j for j in jobs.values() if j.status != "running"][: max(0, len(jobs) - MAX_JOBS)]:
            del jobs[old.id]
    threading.Thread(target=job.run, daemon=True).start()
    return jsonify(id=job.id), 202


@app.get("/api/jobs/<job_id>")
def read_job(job_id):
    return jsonify(get_job(job_id).to_dict(max(0, request.args.get("from", 0, type=int))))


@app.delete("/api/jobs/<job_id>")
def cancel_job(job_id):
    get_job(job_id).cancel.set()
    return "", 204


@app.get("/api/jobs/<job_id>/export/<kind>")
def export(job_id, kind):
    job = get_job(job_id)
    segments = list(job.segments)
    if kind == "txt":
        body, mime = tr.to_txt(segments, request.args.get("times") == "1"), "text/plain"
    elif kind == "srt":
        body, mime = tr.to_srt(segments), "application/x-subrip"
    elif kind == "vtt":
        body, mime = tr.to_vtt(segments), "text/vtt"
    elif kind == "json":
        body, mime = json.dumps({
            "videoId": job.video_id, "title": job.title, "language": job.result_language,
            "source": job.source, "segments": segments}, ensure_ascii=False, indent=2), "application/json"
    else:
        abort(404)
    response = Response(body, content_type=f"{mime}; charset=utf-8")
    name = re.sub(r'[\s\\/:*?"<>|\x00-\x1f]+', " ", job.title or "").strip(" .")[:100] or job.video_id
    response.headers.set("Content-Disposition", "attachment", filename=f"{job.video_id}.{kind}")
    if name != job.video_id:
        response.headers["Content-Disposition"] += f"; filename*=UTF-8''{quote(f'{name}.{kind}', safe='')}"
    return response


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--port", type=int, default=5050)
    parser.add_argument("--no-browser", action="store_true", help="don't open a browser window")
    args = parser.parse_args()
    if not args.no_browser:
        threading.Timer(1, webbrowser.open, [f"http://localhost:{args.port}"]).start()
    app.run(host="127.0.0.1", port=args.port, threaded=True)
