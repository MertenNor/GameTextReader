"""A row of the Read Areas list for a Read Area: its region is kept, and its hotkey reads it."""
from ui.read_areas.area_row_base import AreaRowBase


class ReadAreaRow(AreaRowBase):
    """One Read Area's controls: name, hotkey, voice, and a Settings button.

    Unlike a Quick Read Area, a Read Area's region is persistent and is only
    ever changed through the bulk "Edit Read Areas" editor
    (ReadAreasEditorOverlay), never through this row's own hotkey: pressing
    the hotkey goes straight to reading the stored region, with no reselect
    step, and stops any speech already playing first. The name can be
    renamed with a right-click (Quick Read Areas can't be).
    """

    def _hotkey_accessible_description(self) -> str:
        if self.region is None:
            return 'This area has no region yet - draw one with "Read Area Editor", then set a hotkey here to read it.'
        dimensions = f"Area: {self.region.width()} by {self.region.height()} pixels."
        if self.hotkey is None:
            return f"{dimensions} Click the hotkey button to set a hotkey, then press that hotkey to read this area."
        return f"{dimensions} Press this hotkey to read this area."

    def _perform_hotkey_action(self) -> None:
        self._read_area()
