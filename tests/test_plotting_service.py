import gc
import os
import unittest
import weakref

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pyqtgraph as pg
from PySide6 import QtCore, QtWidgets

from ui.plotting_service import (
    EXPORT_AXIS_LABEL_SIZE,
    EXPORT_LEGEND_TEXT_SIZE,
    EXPORT_TICK_FONT_SIZE,
    SCREEN_AXIS_LABEL_SIZE,
    SCREEN_LEGEND_TEXT_SIZE,
    SCREEN_TICK_FONT_SIZE,
    PlotService,
    StyledExportDialog,
)


class PlotServiceStyleTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])

    def setUp(self):
        self.plot = pg.PlotWidget()
        self.service = PlotService(self.plot, data_table=None, param_table=None)
        self.service.prepare_plot()
        self.plot.plot([1.0, 2.0], [2.0, 3.0], name="Long cell name")
        self.app.processEvents()

    def tearDown(self):
        self.plot.close()
        self.plot.deleteLater()
        QtWidgets.QApplication.sendPostedEvents(None, 0)
        self.app.processEvents()

    def _assert_profile(self, axis_size, tick_size, legend_size):
        plot_item = self.plot.getPlotItem()
        for axis_name in ("left", "bottom"):
            axis = plot_item.getAxis(axis_name)
            assert axis.labelStyle["font-size"] == axis_size
            assert axis.style["tickFont"].pointSize() == tick_size
        assert plot_item.legend.labelTextSize() == legend_size

    def test_prepare_plot_applies_screen_profile_and_custom_export_dialog(self):
        assert int(SCREEN_LEGEND_TEXT_SIZE.removesuffix("pt")) >= 16
        assert int(EXPORT_LEGEND_TEXT_SIZE.removesuffix("pt")) >= 26
        self._assert_profile(SCREEN_AXIS_LABEL_SIZE, SCREEN_TICK_FONT_SIZE, SCREEN_LEGEND_TEXT_SIZE)
        assert isinstance(self.plot.scene().exportDialog, StyledExportDialog)

    def test_export_profile_is_larger_and_always_restores_screen_profile(self):
        with self.service.export_font_profile():
            self._assert_profile(EXPORT_AXIS_LABEL_SIZE, EXPORT_TICK_FONT_SIZE, EXPORT_LEGEND_TEXT_SIZE)
        self._assert_profile(SCREEN_AXIS_LABEL_SIZE, SCREEN_TICK_FONT_SIZE, SCREEN_LEGEND_TEXT_SIZE)

        with self.assertRaisesRegex(RuntimeError, "render failed"):
            with self.service.export_font_profile():
                self._assert_profile(EXPORT_AXIS_LABEL_SIZE, EXPORT_TICK_FONT_SIZE, EXPORT_LEGEND_TEXT_SIZE)
                raise RuntimeError("render failed")
        self._assert_profile(SCREEN_AXIS_LABEL_SIZE, SCREEN_TICK_FONT_SIZE, SCREEN_LEGEND_TEXT_SIZE)

    def test_switching_formats_releases_old_options(self) -> None:
        dialog = self.plot.scene().exportDialog
        dialog.updateItemList(select=self.plot.getPlotItem())
        formats = dialog.ui.formatList
        for row in range(32):
            previous = weakref.ref(dialog.currentExporter)
            formats.setCurrentRow((row + 1) % formats.count())
            self.app.sendPostedEvents(None, QtCore.QEvent.Type.DeferredDelete.value)
            self.app.processEvents()
            gc.collect()
            assert previous() is None
        dialog.close()
        assert dialog.currentExporter is None
        dialog.updateItemList(select=self.plot.getPlotItem())
        assert dialog.currentExporter.parameters() is not None


if __name__ == "__main__":
    unittest.main()
