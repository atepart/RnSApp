from typing import Any, Dict, Iterable, List, Optional, Protocol, Tuple

from .models import Item


class CellRepository(Protocol):
    def update_or_create_item(self, cell: int, **kwargs) -> Item:
        ...

    def delete_item(self, cell: int) -> None:
        ...

    def get(self, **kwargs) -> Optional[Item]:
        ...

    def clear(self) -> None:
        ...

    def __iter__(self) -> Iterable[Item]:
        ...


class CellDataIO(Protocol):
    """Port for importing/exporting cell data to external storage (e.g., XLSX).

    Clean-architecture friendly interface to decouple UI from persistence details.
    """

    def save(
        self,
        file_name: str,
        cell_grid_values: List[Tuple[str, ...]],
        repo: CellRepository,
    ) -> None:
        ...

    def load(self, file_name: str) -> Tuple[List[Dict[str, Any]], List[str]]:
        """Load items and return (items, errors).

        items are dicts accepted by CellRepository.update_or_create_item.
        """
        ...


class FeedbackSender(Protocol):
    """Delivers a report payload; raises domain.feedback.FeedbackError when it is not delivered."""

    def send(self, payload: Dict[str, Any]) -> None:
        ...


class FeedbackOutbox(Protocol):
    """Keeps the reports that could not be sent, until the next try."""

    def save(self, payload: Dict[str, Any]) -> None:
        ...

    def pending(self) -> List[Dict[str, Any]]:
        ...

    def remove(self, report_id: str) -> None:
        ...
