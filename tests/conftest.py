"""Shared pytest fixtures for the brightly-skills test suite.

Most test modules here are **dual-mode**: each test function takes a `failures`
list, appends human-readable messages instead of asserting inline, and the
module's own `main()` (used when the file is run directly, e.g.
`python3 tests/test_x.py`) prints them and exits non-zero if the list is
non-empty. That "soft assertions" style lets one test report every problem it
finds in a single run rather than stopping at the first.

Under pytest, those same `def test_...(failures)` functions need `failures`
supplied as a fixture. This file provides it — without it, pytest reports
`fixture 'failures' not found` and every such test errors at setup (which is why
the whole suite previously failed to collect). Keeping the contract identical to
the standalone `main()` runners means both entry points behave the same.
"""
import pytest


@pytest.fixture
def failures(request):
    """A fresh soft-assertion collector per test.

    Tests append failure messages to the returned list. If the list is non-empty
    once the test body finishes, `pytest_runtest_call` below turns it into a
    proper test *failure* (not a teardown error) with every message shown at
    once — mirroring the modules' standalone `main()` behaviour.
    """
    collected = []
    request.node._soft_failures = collected
    return collected


@pytest.hookimpl(wrapper=True)
def pytest_runtest_call(item):
    """Fail a test in the call phase if its `failures` list collected anything.

    Doing this here (rather than in the fixture's teardown) means a soft-assertion
    violation is reported as FAILED, the same as a normal assertion, instead of
    as an ERROR — which would otherwise misleadingly read as a setup/teardown
    problem in CI. If the test body already raised, that exception propagates
    through the `yield` and we never overwrite it.
    """
    result = yield
    collected = getattr(item, "_soft_failures", None)
    if collected:
        pytest.fail(
            "{} soft assertion(s) failed:\n{}".format(
                len(collected), "\n".join("  - {}".format(m) for m in collected)
            ),
            pytrace=False,
        )
    return result
