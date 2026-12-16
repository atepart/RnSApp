from contextlib import contextmanager

import numpy as np
import pyqtgraph as pg
from pyqtgraph.exporters import ImageExporter, SVGExporter
from pyqtgraph.GraphicsScene import exportDialog as pg_export_dialog
from PySide6 import QtCore, QtGui, QtWidgets

from domain.constants import DataTableColumns, ParamTableColumns
from domain.errors import ListsNotSameLength
from domain.utils import drop_nans, linear
from ui.theme import APPEARANCES, PlotColors, Theme
from ui.ui_scale import scale_css_size

SCREEN_AXIS_LABEL_SIZE = "20px"
SCREEN_TICK_FONT_SIZE = 12
SCREEN_LEGEND_TEXT_SIZE = "16pt"
EXPORT_AXIS_LABEL_SIZE = "30px"
EXPORT_TICK_FONT_SIZE = 18
EXPORT_LEGEND_TEXT_SIZE = "26pt"
EXPORT_SOURCE_BOTTOM_PADDING = 14.0
# pyqtgraph's initial tick-text size of an axis; it only grows while ticks are drawn.
AXIS_INITIAL_TEXT_SIZE = (30, 18)
QT_DOCUMENT_MARGIN = 4.0


class StyledExportDialog(pg_export_dialog.ExportDialog):
    """Apply the larger plot profile only while a visual exporter renders."""

    def __init__(self, scene, plot_service) -> None:
        self.plot_service = plot_service
        super().__init__(scene)
        self.setParent(plot_service.plot, QtCore.Qt.WindowType.Window)

    def close(self) -> None:
        # The next show rebuilds the list. Retire the last format, too.
        self.ui.formatList.clear()
        super().close()

    def exportFormatChanged(self, item, prev):  # noqa: N802 - Qt override
        super().exportFormatChanged(item, prev)
        exporter = self.currentExporter
        if exporter is None or not isinstance(exporter, (ImageExporter, SVGExporter)):
            return
        if getattr(exporter, "_rns_export_style_wrapped", False):
            return

        original_export = exporter.export

        def styled_export(*args, **kwargs):
            return self.plot_service.export_visual(exporter, original_export, *args, **kwargs)

        exporter.export = styled_export
        exporter._rns_export_style_wrapped = True


def fit_vertical_axis_label(axis: pg.AxisItem) -> None:
    """Keep a large rotated axis label clear of the tick values.

    pyqtgraph reserves 0.8 of the label's height and draws the label 5 px outside the axis, so from
    about 30 px the text runs into the ticks. A document margin m widens the reserved space by 1.6·m
    and moves the text by m: the overlap 0.2·h − 5 is closed once m ≥ (0.2·h − 5) / 0.6.
    """
    document = axis.label.document()
    document.setDocumentMargin(0)
    text_height = axis.label.boundingRect().height()
    document.setDocumentMargin(max(QT_DOCUMENT_MARGIN, (0.2 * text_height - 5) / 0.6 + 2))
    axis.setStyle()  # recompute the reserved width


class PlotService:
    def __init__(self, plot_widget, data_table, param_table) -> None:
        self.plot = plot_widget
        self.data_table = data_table
        self.param_table = param_table
        self.colors = APPEARANCES[Theme.DEFAULT].plot
        # Interface scale of the plot texts on screen (#19); the export profile stays fixed.
        self.text_scale = 1.0

    @staticmethod
    def _mark_cell_plot_item(plot_item, cell: int):
        setattr(plot_item, "_rns_cell", cell)

    def prepare_plot(self) -> None:
        y_label = "1/√Rₙ"
        x_label = "Диаметр ACAD (μm)"
        self.plot.setLabel("left", y_label)
        self.plot.setLabel("bottom", x_label)
        plot_item = self.plot.getPlotItem()
        if plot_item.legend is None:
            self.plot.addLegend()
        self.apply_theme(self.colors)
        self.apply_font_profile(**self.screen_font_profile())
        self.configure_export_dialog()

    def screen_font_profile(self) -> dict[str, str | int]:
        """The on-screen axis label, tick and legend sizes at the current text scale."""
        return {
            "axis_label_size": scale_css_size(SCREEN_AXIS_LABEL_SIZE, self.text_scale),
            "tick_font_size": round(SCREEN_TICK_FONT_SIZE * self.text_scale),
            "legend_text_size": scale_css_size(SCREEN_LEGEND_TEXT_SIZE, self.text_scale),
        }

    def set_text_scale(self, factor: float) -> None:
        """Axis labels, ticks and legend at *factor* × the screen profile (#19); data and view stay."""
        self.text_scale = factor
        self._release_axis_sizes()
        self.apply_font_profile(**self.screen_font_profile())

    def _release_axis_sizes(self) -> None:
        """Let the axes size themselves for new fonts: an export pins them, and tick text only grows."""
        plot_item = self.plot.getPlotItem()
        left, bottom = plot_item.getAxis("left"), plot_item.getAxis("bottom")
        for axis in (left, bottom):
            axis.textWidth, axis.textHeight = AXIS_INITIAL_TEXT_SIZE
        left.setWidth(None)
        bottom.setHeight(None)

    def configure_export_dialog(self) -> None:
        scene = self.plot.scene()
        if not isinstance(getattr(scene, "exportDialog", None), StyledExportDialog):
            scene.exportDialog = StyledExportDialog(scene, self)

    def apply_font_profile(self, axis_label_size: str, tick_font_size: int, legend_text_size: str) -> None:
        plot_item = self.plot.getPlotItem()
        for name in ("left", "bottom"):
            axis = plot_item.getAxis(name)
            label_style = dict(getattr(axis, "labelStyle", {}))
            label_style["font-size"] = axis_label_size
            axis.setLabel(
                axis.labelText,
                units=axis.labelUnits,
                unitPrefix=axis.labelUnitPrefix,
                **label_style,
            )
            tick_font = QtGui.QFont(axis.style.get("tickFont") or QtGui.QFont())
            tick_font.setPointSize(tick_font_size)
            axis.setTickFont(tick_font)
            if name == "left":
                fit_vertical_axis_label(axis)

        if plot_item.legend is not None:
            plot_item.legend.setLabelTextSize(legend_text_size)
            self._refresh_legend_labels()
        self._refresh_plot_layout()

    def _refresh_legend_labels(self) -> None:
        # pyqtgraph 0.13 sets label attributes without rebuilding their HTML.
        for _, label in self.plot.getPlotItem().legend.items:
            label.setText(label.text)

    def _refresh_plot_layout(self) -> None:
        """Recalculate axis geometry before rendering after a font change."""

        plot_item = self.plot.getPlotItem()
        for name in ("left", "bottom"):
            plot_item.getAxis(name).updateGeometry()
        plot_item.layout.invalidate()
        plot_item.layout.activate()
        plot_item.updateGeometry()
        self.plot.scene().update()
        app = QtWidgets.QApplication.instance()
        if app is not None:
            app.processEvents(QtCore.QEventLoop.ProcessEventsFlag.ExcludeUserInputEvents)

    @contextmanager
    def export_font_profile(self):
        plot_item = self.plot.getPlotItem()
        axes_state = {}
        for name in ("left", "bottom"):
            axis = plot_item.getAxis(name)
            tick_font = axis.style.get("tickFont")
            axes_state[name] = {
                "label_style": dict(getattr(axis, "labelStyle", {})),
                "tick_font": QtGui.QFont(tick_font) if tick_font is not None else None,
                "size": axis.width() if name == "left" else axis.height(),
            }
        legend_size = plot_item.legend.labelTextSize() if plot_item.legend is not None else None

        self.apply_font_profile(
            axis_label_size=EXPORT_AXIS_LABEL_SIZE,
            tick_font_size=EXPORT_TICK_FONT_SIZE,
            legend_text_size=EXPORT_LEGEND_TEXT_SIZE,
        )
        # AxisItem reserves only 80% of the rich-text label bounding box by
        # default. That is acceptable for small labels but clips large export
        # labels, so reserve the missing space explicitly while rendering.
        bottom_axis = plot_item.getAxis("bottom")
        bottom_axis.setHeight(bottom_axis.height() + max(6.0, bottom_axis.label.boundingRect().height() * 0.25))
        self._refresh_plot_layout()
        try:
            yield
        finally:
            for name, state in axes_state.items():
                axis = plot_item.getAxis(name)
                axis.setLabel(
                    axis.labelText,
                    units=axis.labelUnits,
                    unitPrefix=axis.labelUnitPrefix,
                    **state["label_style"],
                )
                axis.setTickFont(state["tick_font"])
                if name == "left":
                    fit_vertical_axis_label(axis)
                    axis.setWidth(state["size"])
                else:
                    axis.setHeight(state["size"])
            if plot_item.legend is not None and legend_size is not None:
                plot_item.legend.setLabelTextSize(legend_size)
                self._refresh_legend_labels()
            self._refresh_plot_layout()

    def export_visual(self, exporter, export_callable, *args, **kwargs):
        """Render a visual exporter with large fonts and a safe bottom margin."""

        original_source_rect = exporter.getSourceRect

        def padded_source_rect():
            source_rect = QtCore.QRectF(original_source_rect())
            source_rect.setBottom(source_rect.bottom() + EXPORT_SOURCE_BOTTOM_PADDING)
            return source_rect

        exporter.getSourceRect = padded_source_rect
        try:
            with self.export_font_profile():
                return export_callable(*args, **kwargs)
        finally:
            exporter.getSourceRect = original_source_rect

    def apply_theme(self, colors: PlotColors) -> None:
        previous = self.colors
        self.colors = colors
        self.plot.setBackground(colors.background)
        plot_item = self.plot.getPlotItem()
        for name in ("left", "bottom", "right", "top"):
            axis = plot_item.getAxis(name)
            axis.setPen(colors.axis)
            axis.setTextPen(colors.axis)
            axis.setLabel(
                axis.labelText,
                units=axis.labelUnits,
                unitPrefix=axis.labelUnitPrefix,
                **(axis.labelStyle | {"color": colors.label}),
            )
        plot_item.showGrid(x=True, y=True, alpha=colors.grid_alpha)
        if plot_item.legend is not None:
            plot_item.legend.setLabelTextColor(colors.axis)
            self._refresh_legend_labels()
        for item in plot_item.listDataItems():
            cell = getattr(item, "_rns_cell", None)
            if cell is None and not getattr(item, "_rns_current", False):
                continue
            color = colors.series if cell is None else colors.cell(cell)
            current_data = cell is None and item.name() == "Data"
            stroke = colors.data_stroke if current_data else color
            if item.opts["pen"] is not None:
                pen = pg.mkPen(item.opts["pen"])
                pen.setColor(QtGui.QColor(stroke))
                item.setPen(pen)
            if item.opts["symbol"] is not None:
                item.setSymbolBrush(color)
                symbol_pen = pg.mkPen(item.opts["symbolPen"])
                symbol_pen.setColor(QtGui.QColor(stroke))
                item.setSymbolPen(symbol_pen)
        dialog = getattr(self.plot.scene(), "exportDialog", None)
        exporter = getattr(dialog, "currentExporter", None)
        if isinstance(exporter, (ImageExporter, SVGExporter)):
            params = exporter.parameters()
            if params["background"] == QtGui.QColor(previous.background):
                params["background"] = QtGui.QColor(colors.background)

    def plot_current_data(self):
        diameter_list = self.data_table.get_column_values(DataTableColumns.DIAMETER)
        rn_sqrt_list = self.data_table.get_column_values(DataTableColumns.RN_SQRT)
        try:
            diameter_list, rn_sqrt_list = drop_nans(diameter_list, rn_sqrt_list)
            if diameter_list.size == 0:
                return False
            diameter_list, rn_sqrt_list = np.array(
                sorted(np.array([diameter_list, rn_sqrt_list]).T, key=lambda x: x[0]), dtype=float
            ).T
            diameter_list = diameter_list.tolist()
            rn_sqrt_list = rn_sqrt_list.tolist()
        except (ListsNotSameLength, ValueError):
            return False
        drift = self.param_table.get_column_value(0, ParamTableColumns.DRIFT)
        slope = self.param_table.get_column_value(0, ParamTableColumns.SLOPE)
        intercept = self.param_table.get_column_value(0, ParamTableColumns.INTERCEPT)

        items = self.plot.getPlotItem().listDataItems()
        current_items = (item for item in items if getattr(item, "_rns_current", False))
        current = {item.name(): item for item in current_items}

        color = self.colors.series
        if "Data" in current:
            current["Data"].setData(diameter_list, rn_sqrt_list)
        else:
            data_item = self.plot.plot(
                diameter_list,
                rn_sqrt_list,
                name="Data",
                pen=pg.mkPen(self.colors.data_stroke),
                symbol="o",
                symbolSize=6,
                symbolBrush=color,
                symbolPen=pg.mkPen(self.colors.data_stroke),
            )
            data_item._rns_current = True

        if drift is None or slope is None or intercept is None:
            return True

        fit_x = list(diameter_list)
        if len(fit_x) == 0:
            return True
        if np.min(fit_x) > drift:
            fit_x.insert(0, drift)
        if np.max(fit_x) < drift:
            fit_x.append(drift)
        y_appr = np.vectorize(lambda x: linear(x, slope, intercept))(fit_x)

        if "Fit" in current:
            current["Fit"].setData(fit_x, y_appr)
        else:
            fit_pen = pg.mkPen(color, width=3)
            fit_item = self.plot.plot(fit_x, y_appr, name="Fit", pen=fit_pen)
            fit_item._rns_current = True
        return None

    def plot_cell(self, cell: int, repo):
        item = repo.get(cell=cell)
        if not item:
            return False
        try:
            diameter, rn_sqrt = drop_nans(item.diameter_list, item.rn_sqrt_list)
        except Exception:
            diameter, rn_sqrt = np.array([], dtype=float), np.array([], dtype=float)
        # Fallback: rebuild series from initial_data selection if stored lists are empty
        if diameter.size == 0:
            try:
                selected = {
                    v.row for v in item.initial_data.filter(col=DataTableColumns.SELECT.index) if v.value == "True"
                }
                diam_by_row = {v.row: v.value for v in item.initial_data.filter(col=DataTableColumns.DIAMETER.index)}
                rn_sqrt_by_row = {v.row: v.value for v in item.initial_data.filter(col=DataTableColumns.RN_SQRT.index)}
                diam_list = [float(diam_by_row[r]) if diam_by_row.get(r) not in ("", None) else None for r in selected]
                rn_list = [
                    float(rn_sqrt_by_row[r]) if rn_sqrt_by_row.get(r) not in ("", None) else None for r in selected
                ]
                diameter, rn_sqrt = drop_nans(diam_list, rn_list)
            except Exception:
                return False
        if diameter.size == 0:
            return False

        # Sort by diameter for better visuals
        try:
            arr = np.array([diameter, rn_sqrt]).T
            arr = arr[arr[:, 0].argsort()]
            diameter_sorted = arr[:, 0].tolist()
            rn_sqrt_sorted = arr[:, 1].tolist()
        except Exception:
            diameter_sorted = diameter.tolist()
            rn_sqrt_sorted = rn_sqrt.tolist()

        # Prepare fit x range to include drift
        fit_x = list(diameter_sorted)
        can_plot_fit = False
        y_appr = []
        try:
            slope = float(item.slope)
            intercept = float(item.intercept)
            drift = float(item.drift)
            can_plot_fit = np.isfinite(slope) and np.isfinite(intercept) and np.isfinite(drift) and len(fit_x) > 0
        except Exception:
            can_plot_fit = False
        if can_plot_fit:
            with np.errstate(all="ignore"):
                if np.min(fit_x) > drift:
                    fit_x.insert(0, drift)
                if np.max(fit_x) < drift:
                    fit_x.append(drift)
                y_appr = np.vectorize(lambda x: linear(x, slope, intercept))(fit_x)

        # Color by cell number
        color = self.colors.cell(cell)
        pen = pg.mkPen(color=color, width=3)

        # Remove previous items for this cell (data and fit) if exist
        self.remove_cell_plot(cell)

        # Plot scatter points for data (same color, no legend clutter)
        data_item = self.plot.plot(
            diameter_sorted,
            rn_sqrt_sorted,
            name=f"{item.name} (data)",
            pen=None,
            symbol="o",
            symbolSize=6,
            symbolBrush=color,
            symbolPen=pen,
        )
        self._mark_cell_plot_item(data_item, cell)

        # Plot fit line for this cell
        if can_plot_fit:
            fit_item = self.plot.plot(
                fit_x,
                y_appr,
                name=f"{item.name}",
                pen=pen,
                symbol=None,
            )
            self._mark_cell_plot_item(fit_item, cell)
        return True

    def remove_cell_plot(self, cell: int) -> None:
        plot_item = self.plot.getPlotItem()
        for item in plot_item.listDataItems():
            if getattr(item, "_rns_cell", None) == cell:
                plot_item.removeItem(item)
