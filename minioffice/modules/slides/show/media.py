"""Sound and video during the show and in previews. Needs the multimedia part of Qt; without it the show still runs."""
from __future__ import annotations

import hashlib
import tempfile
from pathlib import Path
from typing import Any, Callable

from PySide6.QtCore import QObject, QUrl
from PySide6.QtGui import QImage

from minioffice.modules.slides import objects
from minioffice.modules.slides.oox import tag
from minioffice.modules.slides.render import media_kind


def media_file(slide: Any, el: Any) -> str:
    """Path or address of what a media object plays, "" when it cannot be found."""
    el = objects.core(el)
    rid = next((m.get(tag("r:embed")) for m in el.iter(tag("p14:media")) if m.get(tag("r:embed"))), None)
    if rid is None:
        rid = next((m.get(tag("r:link")) or m.get(tag("r:embed")) for k in ("videoFile", "audioFile", "wavAudioFile") for m in el.iter(tag("a:" + k))), None)
    rel = slide.part.rels._rels.get(rid or "")
    if rel is None:
        return ""
    if rel.is_external:
        return rel.target_ref if Path(rel.target_ref).is_file() else ""
    return temp_file(rel.target_part.blob, Path(str(rel.target_part.partname)).suffix)


def temp_file(blob: bytes, ext: str) -> str:
    folder = Path(tempfile.gettempdir()) / "minioffice-media"
    folder.mkdir(exist_ok=True)
    path = folder / (hashlib.sha1(blob).hexdigest()[:20] + ext)
    if not path.exists():
        path.write_bytes(blob)
    return str(path)


class Player(QObject):
    """Plays the media objects of one slide and one sound; video frames are handed over as pictures."""

    def __init__(self, changed: Callable[[], None], parent: QObject | None = None) -> None:
        super().__init__(parent)
        self.changed = changed
        self.frames: dict[str, QImage] = {}
        self._players: dict[str, tuple[Any, Any, Any]] = {}

    @staticmethod
    def available() -> bool:
        try:
            from PySide6 import QtMultimedia  # noqa: F401
        except ImportError:
            return False
        return True

    def _start(self, key: str, path: str, video: bool, volume: float = 1.0) -> bool:
        if not path or not self.available():
            return False
        from PySide6.QtMultimedia import QAudioOutput, QMediaPlayer, QVideoSink

        player, out, sink = QMediaPlayer(self), QAudioOutput(self), None
        out.setVolume(volume)
        player.setAudioOutput(out)
        if video:
            sink = QVideoSink(self)
            sink.videoFrameChanged.connect(lambda f, k=key: self._frame(k, f))
            player.setVideoSink(sink)
        player.setSource(QUrl.fromLocalFile(path))
        self._players[key] = (player, out, sink)
        player.play()
        return True

    def _frame(self, key: str, frame: Any) -> None:
        img = frame.toImage()
        if not img.isNull():
            self.frames[key] = img
            self.changed()

    def toggle(self, slide: Any, el: Any, sid: str) -> bool:
        """Start, pause or continue the object."""
        if sid in self._players:
            p = self._players[sid][0]
            p.pause() if p.playbackState() == p.PlaybackState.PlayingState else p.play()
            return True
        return self._start(sid, media_file(slide, el), media_kind(objects.core(el)) == "video")

    def sound(self, blob: bytes) -> None:
        self._drop("sound")
        self._start("sound", temp_file(blob, ".wav"), False)

    def _drop(self, key: str) -> None:
        got = self._players.pop(key, None)
        self.frames.pop(key, None)
        if got is not None:
            got[0].stop()
            for x in got:
                if x is not None:
                    x.deleteLater()

    def stop(self) -> None:
        for k in list(self._players):
            self._drop(k)
