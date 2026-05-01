"""Click-step animation expansion.

This module contains the *pure* logic for grouping animation effects by their
click trigger and producing the list of "step states" that should be rendered
for a slide.

The PowerPoint COM wrapper provides a list of effects (one per Effect in
``Slide.TimeLine.MainSequence``) describing whether each effect is triggered on
page click, with previous, or after previous. We then compute how many distinct
*click steps* the slide has, and what each rendered state looks like.

Each "state" k (0 <= k <= num_clicks) corresponds to "the slide as it appears
after the user has clicked k times". To render state k, we mutate a working
copy of the deck so that the first k click-triggered effects (and their
trailing with/after-previous followers) become ``WithPrevious`` (so they play
immediately on slide entry), while later click-triggered effects keep their
original trigger (so they remain hidden in the export).

The COM wrapper is responsible for actually performing those mutations and the
PNG export; this module only computes *which effects* belong to which step.
"""

from __future__ import annotations

from dataclasses import dataclass
from enum import Enum
from typing import Iterable, Sequence


class TriggerType(str, Enum):
    """Subset of PowerPoint's MsoAnimTriggerType we care about."""

    ON_PAGE_CLICK = "on_page_click"
    WITH_PREVIOUS = "with_previous"
    AFTER_PREVIOUS = "after_previous"
    OTHER = "other"  # e.g., on shape click, on media bookmark — ignored for stepping


@dataclass(frozen=True)
class EffectInfo:
    """Lightweight, COM-free description of one animation effect."""

    index: int  # 1-based index within Slide.TimeLine.MainSequence
    trigger: TriggerType


def count_click_steps(effects: Sequence[EffectInfo]) -> int:
    """Return the number of click-triggered effects in the main sequence.

    Effects with other trigger types do not introduce additional click steps.
    """
    return sum(1 for e in effects if e.trigger is TriggerType.ON_PAGE_CLICK)


def effects_visible_at_step(
    effects: Sequence[EffectInfo], step: int
) -> list[EffectInfo]:
    """Return effects that should be visible (already played) at click-step ``step``.

    Step 0 = nothing animated yet (only the slide's static, non-animated content
    shows). Step k = after the k-th page click; that means:

    - All effects up to and including the k-th ``ON_PAGE_CLICK`` effect, AND
    - All ``WITH_PREVIOUS`` / ``AFTER_PREVIOUS`` effects that follow contiguously
      after the k-th click effect (since they auto-play with/after it).

    Effects with ``OTHER`` triggers (e.g. on-shape-click) are conservatively
    treated as not auto-played, matching how an audience would experience the
    deck on first arrival to the slide.
    """
    if step < 0:
        raise ValueError("step must be >= 0")

    visible: list[EffectInfo] = []
    clicks_seen = 0
    in_active_chain = False

    for e in effects:
        if e.trigger is TriggerType.ON_PAGE_CLICK:
            clicks_seen += 1
            if clicks_seen <= step:
                visible.append(e)
                in_active_chain = True
            else:
                in_active_chain = False
        elif e.trigger in (TriggerType.WITH_PREVIOUS, TriggerType.AFTER_PREVIOUS):
            if in_active_chain:
                visible.append(e)
        else:  # OTHER
            in_active_chain = False

    return visible


def expand_slide_steps(effects: Sequence[EffectInfo]) -> list[list[EffectInfo]]:
    """Return one effect-list per rendered state for the slide.

    The first list is always state 0 (nothing animated). Then one list per
    click step, totalling ``count_click_steps(effects) + 1`` lists.
    """
    n_clicks = count_click_steps(effects)
    return [effects_visible_at_step(effects, step) for step in range(n_clicks + 1)]


def total_rendered_images(effects_per_slide: Iterable[Sequence[EffectInfo]]) -> int:
    """Sum of states across all slides — useful for pre-allocating filenames."""
    return sum(count_click_steps(es) + 1 for es in effects_per_slide)
