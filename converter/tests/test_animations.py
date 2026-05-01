from pptx2web.animations import (
    EffectInfo,
    TriggerType,
    count_click_steps,
    effects_visible_at_step,
    expand_slide_steps,
    total_rendered_images,
)


def E(idx: int, t: TriggerType) -> EffectInfo:
    return EffectInfo(index=idx, trigger=t)


def test_no_animations_one_state():
    assert count_click_steps([]) == 0
    assert expand_slide_steps([]) == [[]]


def test_single_click_two_states():
    effects = [E(1, TriggerType.ON_PAGE_CLICK)]
    assert count_click_steps(effects) == 1
    states = expand_slide_steps(effects)
    assert states == [[], [E(1, TriggerType.ON_PAGE_CLICK)]]


def test_click_then_with_previous_chains_together():
    effects = [
        E(1, TriggerType.ON_PAGE_CLICK),
        E(2, TriggerType.WITH_PREVIOUS),
        E(3, TriggerType.AFTER_PREVIOUS),
    ]
    assert count_click_steps(effects) == 1
    states = expand_slide_steps(effects)
    assert len(states) == 2
    assert states[0] == []
    assert states[1] == effects


def test_multiple_click_steps():
    effects = [
        E(1, TriggerType.ON_PAGE_CLICK),
        E(2, TriggerType.WITH_PREVIOUS),
        E(3, TriggerType.ON_PAGE_CLICK),
        E(4, TriggerType.AFTER_PREVIOUS),
        E(5, TriggerType.ON_PAGE_CLICK),
    ]
    assert count_click_steps(effects) == 3
    states = expand_slide_steps(effects)
    assert len(states) == 4
    assert states[0] == []
    assert states[1] == [effects[0], effects[1]]
    assert states[2] == effects[0:4]
    assert states[3] == effects


def test_other_trigger_breaks_chain_and_is_ignored():
    effects = [
        E(1, TriggerType.ON_PAGE_CLICK),
        E(2, TriggerType.OTHER),
        E(3, TriggerType.WITH_PREVIOUS),
        E(4, TriggerType.ON_PAGE_CLICK),
    ]
    assert count_click_steps(effects) == 2
    states = expand_slide_steps(effects)
    assert states[1] == [effects[0]]
    assert states[2] == [effects[0], effects[3]]


def test_effects_visible_at_step_rejects_negative():
    import pytest

    with pytest.raises(ValueError):
        effects_visible_at_step([], -1)


def test_total_rendered_images_sums_across_slides():
    slide_a = [E(1, TriggerType.ON_PAGE_CLICK)]
    slide_b = []
    slide_c = [
        E(1, TriggerType.ON_PAGE_CLICK),
        E(2, TriggerType.ON_PAGE_CLICK),
    ]
    assert total_rendered_images([slide_a, slide_b, slide_c]) == 6
