"""Regression tests for the digitizer's axis transformations.

Run from the repository root with:
    python -m pip install pytest
    python -m pytest -q
"""
import numpy as np
import pytest

import general_curve_digitizer as gcd


@pytest.mark.parametrize(
    "cfg, values",
    [
        ({"mode": "linear"}, np.array([-3.0, 0.0, 2.5, 10.0])),
        ({"mode": "log10_ticks"}, np.array([1e-6, 0.01, 1.0, 1e4])),
        ({"mode": "ln_ticks"}, np.array([1e-6, 0.01, 1.0, 1e4])),
        ({"mode": "logb_ticks", "base": 2.0}, np.array([1e-6, 0.01, 1.0, 1e4])),
        ({"mode": "exp_ticks"}, np.array([-5.0, -1.0, 0.0, 4.0])),
    ],
)
def test_tick_screen_round_trip(cfg, values):
    screen = gcd.tick_to_screen_coord(values, cfg)
    recovered = gcd.screen_coord_to_tick(screen, cfg)
    np.testing.assert_allclose(recovered, values, rtol=1e-10, atol=1e-12)


@pytest.mark.parametrize(
    "cfg, values",
    [
        ({"mode": "linear"}, np.array([-3.0, 0.0, 2.5])),
        ({"mode": "already_log10"}, np.array([1e-6, 0.01, 1e4])),
        ({"mode": "already_ln"}, np.array([1e-6, 0.01, 1e4])),
        ({"mode": "already_exp"}, np.array([0.1, 1.0, 20.0])),
        ({"mode": "already_logb", "base": 2.0}, np.array([1e-6, 0.01, 1e4])),
        ({"mode": "reciprocal", "k": 1000.0}, np.array([0.1, 1.0, 100.0])),
    ],
)
def test_axis_transform_round_trip(cfg, values):
    plotted = gcd.exact_to_axis(values, cfg)
    recovered = gcd.axis_to_exact(plotted, cfg)
    np.testing.assert_allclose(recovered, values, rtol=1e-10, atol=1e-12)


def test_log_functions_reject_nonpositive_values():
    assert np.isnan(gcd.safe_log10(np.array([-1.0]))[0])
    assert np.isnan(gcd.safe_ln(np.array([0.0]))[0])


def test_reciprocal_rejects_zero():
    assert np.isnan(gcd.safe_recip(np.array([0.0]), k=1000.0)[0])
