"""Base of the Qt tests: one QApplication, isolated settings, nothing left behind."""

import gc
import os
import tempfile
import unittest

from PySide6 import QtCore, QtWidgets

from ui.theme import Theme, apply_application_theme
from ui.ui_scale import UiScale, apply_application_font

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")


class QtTestCase(unittest.TestCase):
    """Restores the translators, the theme and the fonts after every test."""

    def setUp(self) -> None:
        # Release cyclic widget references between tests, outside Qt constructors.
        gc.collect()
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        QtCore.QCoreApplication.setOrganizationName("RnSAppTests")
        QtCore.QCoreApplication.setApplicationName(type(self).__name__)
        settings = QtCore.QSettings
        settings.setDefaultFormat(settings.Format.IniFormat)
        scope = settings.Scope.UserScope
        settings.setPath(settings.Format.IniFormat, scope, directory.name)
        self.app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
        apply_application_font(UiScale())
        apply_application_theme(self.app, Theme.DEFAULT)
        self.addCleanup(self._restore)

    def _restore(self) -> None:
        for translator in self.app.findChildren(QtCore.QTranslator):
            self.app.removeTranslator(translator)
            translator.setParent(None)
        apply_application_theme(self.app, Theme.DEFAULT)
        apply_application_font(UiScale())

    def keep(self, widget: QtWidgets.QWidget) -> QtWidgets.QWidget:
        """Destroy *widget* at the end of the test, before the texts are restored."""

        def destroy() -> None:
            widget.close()
            widget.deleteLater()
            deferred = QtCore.QEvent.Type.DeferredDelete.value
            QtWidgets.QApplication.sendPostedEvents(None, deferred)
            self.app.processEvents()

        self.addCleanup(destroy)
        return widget

    def process_events(self) -> None:
        for _ in range(5):
            self.app.processEvents()


def contrast(first: str, second: str) -> float:
    """WCAG contrast ratio of two «#rrggbb» colours."""

    def luminance(color: str) -> float:
        total = 0.0
        for start, weight in ((1, 0.2126), (3, 0.7152), (5, 0.0722)):
            part = int(color[start : start + 2], 16) / 255
            light = ((part + 0.055) / 1.055) ** 2.4
            total += weight * (part / 12.92 if part <= 0.04045 else light)
        return total

    low, high = sorted((luminance(first), luminance(second)))
    return (high + 0.05) / (low + 0.05)
