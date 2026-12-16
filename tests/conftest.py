"""Full-suite isolation, including unittest cases collected by pytest."""

import pytest

from tests.runtime_isolation import isolated_app, safe_test_defaults


@pytest.fixture(autouse=True)
def safe_environment():
    with safe_test_defaults():
        yield


@pytest.fixture
def main():
    with isolated_app() as app_main:
        yield app_main
