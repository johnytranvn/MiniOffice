"""Base class of the presentation controllers: they carry out commands on the model and know nothing about buttons."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from minioffice.i18n import tr
from minioffice.modules.slides import objects

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.controllers import PresentationController
    from minioffice.modules.slides.pptx_io import SlidesDocument
    from minioffice.modules.slides.widget import SlidesTab


class Controller:
    def __init__(self, hub: "PresentationController") -> None:
        self.hub = hub
        self.tab: "SlidesTab" = hub.tab

    @property
    def doc(self) -> "SlidesDocument":
        return self.tab.doc

    @property
    def slide(self) -> Any:
        return self.tab.current_slide()

    @property
    def own(self) -> Any:
        return self.tab.scene.own

    @property
    def renderer(self) -> Any:
        return self.tab.renderer

    def say(self, text: str) -> None:
        self.tab.statusMessage.emit(text)

    def els(self, need: bool = True, change: bool = True) -> list[Any]:
        """The selected objects; explains what to do when there are none, or when they are locked."""
        if need and change and not self.tab.may_change():
            return []
        got = self.tab.selected()
        if need and not got:
            self.say(tr("Hãy chọn một đối tượng trên slide trước"))
        if need and change:
            got = [e for e in got if not self.hub.protect.blocked(e)]
        return got

    def frame(self, el: Any) -> Any:
        return self.renderer.frame(el, self.own)

    @staticmethod
    def core(el: Any) -> Any:
        return objects.core(el)
