"""Interface scale model and its persistence (#19); no QApplication is created here."""

import tempfile
import unittest
from pathlib import Path

from PySide6 import QtCore

from ui.ui_scale import (
    AREA_SCALE_STEPS,
    DEFAULT_UI_SCALE,
    SETTINGS_AREA_KEY,
    SETTINGS_PRESET_KEY,
    UI_SCALE_AREAS,
    UI_SCALE_PRESETS,
    UiScale,
    load_ui_scale,
    save_ui_scale,
    scale_css_size,
)


class UiScaleModelTests(unittest.TestCase):
    def test_presets_areas_and_steps_match_the_smc_app(self) -> None:
        assert list(UI_SCALE_PRESETS.values()) == [
            ("Мелкий", 0.9),
            ("Обычный", 1.0),
            ("Крупный", 1.25),
            ("Максимальный", 1.5),
        ]
        assert DEFAULT_UI_SCALE == "normal"
        assert list(UI_SCALE_AREAS.items()) == [("tables", "Таблицы"), ("plot", "График")]
        assert AREA_SCALE_STEPS == (1.0, 1.25, 1.5, 1.75, 2.0)

    def test_default_is_normal_with_every_area_at_100_percent(self) -> None:
        scale = UiScale()
        assert scale.preset == "normal"
        assert scale.factor == 1.0
        assert [scale.area(area) for area in UI_SCALE_AREAS] == [1.0, 1.0]

    def test_stepping_walks_the_presets_and_stays_at_the_ends(self) -> None:
        scale = UiScale()
        assert scale.stepped(1).preset == "large"
        assert scale.stepped(1).stepped(1).preset == "max"
        assert scale.stepped(1).stepped(1).stepped(1).preset == "max"
        assert scale.stepped(-1).preset == "small"
        assert scale.stepped(-1).stepped(-1).preset == "small"
        assert scale.stepped(-1).stepped(1) == scale

    def test_stepping_keeps_the_area_factors(self) -> None:
        scale = UiScale().with_area("plot", 1.5).stepped(1)
        assert scale.preset == "large"
        assert scale.area("plot") == 1.5
        assert scale.area("tables") == 1.0

    def test_text_factor_is_preset_times_area(self) -> None:
        scale = UiScale().with_preset("large").with_area("plot", 1.5)
        assert scale.text_factor("plot") == 1.875
        assert scale.text_factor("tables") == 1.25
        assert UiScale().with_preset("small").text_factor("tables") == 0.9

    def test_with_area_changes_only_that_area(self) -> None:
        scale = UiScale().with_area("tables", 2.0)
        assert scale.area("tables") == 2.0
        assert scale.area("plot") == 1.0
        assert scale.preset == "normal"

    def test_unknown_preset_area_or_factor_is_refused(self) -> None:
        with self.assertRaises(ValueError):
            UiScale().with_preset("huge")
        with self.assertRaises(ValueError):
            UiScale().with_area("schematic", 1.25)
        with self.assertRaises(ValueError):
            UiScale().with_area("plot", 1.3)

    def test_scale_is_an_immutable_value(self) -> None:
        original = UiScale()
        changed = original.with_preset("max").with_area("plot", 2.0)
        assert original == UiScale()
        assert changed != original
        assert UiScale().with_preset("large") == UiScale("large")

    def test_css_sizes_scale_to_whole_units(self) -> None:
        assert scale_css_size("20px", 1.0) == "20px"
        assert scale_css_size("20px", 1.25) == "25px"
        assert scale_css_size("16pt", 0.9) == "14pt"
        assert scale_css_size("16pt", 1.5) == "24pt"


class UiScaleSettingsTests(unittest.TestCase):
    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.path = str(Path(directory.name) / "settings.ini")

    def _settings(self) -> QtCore.QSettings:
        return QtCore.QSettings(self.path, QtCore.QSettings.Format.IniFormat)

    def test_round_trip_through_a_new_settings_object(self) -> None:
        scale = UiScale().with_preset("max").with_area("tables", 1.75).with_area("plot", 2.0)
        settings = self._settings()
        save_ui_scale(scale, settings)
        settings.sync()
        assert settings.status() == QtCore.QSettings.Status.NoError
        assert load_ui_scale(self._settings()) == scale
        assert Path(self.path).read_text(encoding="utf-8").count("area_scale") == 2

    def test_saved_keys_are_the_view_group(self) -> None:
        settings = self._settings()
        save_ui_scale(UiScale().with_preset("small").with_area("plot", 1.25), settings)
        settings.sync()
        reread = self._settings()
        assert reread.value(SETTINGS_PRESET_KEY) == "small"
        assert float(reread.value(SETTINGS_AREA_KEY.format("plot"))) == 1.25
        assert float(reread.value(SETTINGS_AREA_KEY.format("tables"))) == 1.0

    def test_nothing_saved_loads_normal(self) -> None:
        assert load_ui_scale(self._settings()) == UiScale()

    def test_unknown_values_fall_back_to_normal_and_100_percent(self) -> None:
        settings = self._settings()
        settings.setValue(SETTINGS_PRESET_KEY, "huge")
        settings.setValue(SETTINGS_AREA_KEY.format("tables"), "abc")
        settings.setValue(SETTINGS_AREA_KEY.format("plot"), 1.3)
        settings.sync()
        assert load_ui_scale(self._settings()) == UiScale()

    def test_one_bad_value_keeps_the_others(self) -> None:
        settings = self._settings()
        settings.setValue(SETTINGS_PRESET_KEY, "large")
        settings.setValue(SETTINGS_AREA_KEY.format("tables"), "abc")
        settings.setValue(SETTINGS_AREA_KEY.format("plot"), 1.75)
        settings.sync()
        assert load_ui_scale(self._settings()) == UiScale("large").with_area("plot", 1.75)


if __name__ == "__main__":
    unittest.main()
