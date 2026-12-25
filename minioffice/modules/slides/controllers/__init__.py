"""Controllers of MiniPresentation: every ribbon button, menu entry and shortcut ends in one of these methods."""
from __future__ import annotations

from typing import Any

from minioffice.modules.slides.controllers.arrange_controller import ArrangeController
from minioffice.modules.slides.controllers.chart_controller import ChartController
from minioffice.modules.slides.controllers.design_controller import DesignController
from minioffice.modules.slides.controllers.draw_controller import DrawController
from minioffice.modules.slides.controllers.edit_controller import EditController
from minioffice.modules.slides.controllers.file_controller import FileController
from minioffice.modules.slides.controllers.format_controller import FormatController
from minioffice.modules.slides.controllers.insert_controller import InsertController
from minioffice.modules.slides.controllers.motion_controllers import AnimationController, TransitionController
from minioffice.modules.slides.controllers.picture_controller import PictureController
from minioffice.modules.slides.controllers.protect_controller import ProtectController
from minioffice.modules.slides.controllers.review_controller import ReviewController
from minioffice.modules.slides.controllers.show_controller import ShowController
from minioffice.modules.slides.controllers.slides_controller import SlidesController
from minioffice.modules.slides.controllers.table_controller import TableController
from minioffice.modules.slides.controllers.text_controller import TextController
from minioffice.modules.slides.controllers.view_controller import ViewController


class PresentationController:
    def __init__(self, tab: Any) -> None:
        self.tab = tab
        self.file = FileController(self)
        self.edit = EditController(self)
        self.slides = SlidesController(self)
        self.arrange = ArrangeController(self)
        self.txt = TextController(self)
        self.fmt = FormatController(self)
        self.picture = PictureController(self)
        self.table = TableController(self)
        self.chart = ChartController(self)
        self.draw = DrawController(self)
        self.insert = InsertController(self)
        self.design = DesignController(self)
        self.trans = TransitionController(self)
        self.anim = AnimationController(self)
        self.show = ShowController(self)
        self.review = ReviewController(self)
        self.protect = ProtectController(self)
        self.view = ViewController(self)
