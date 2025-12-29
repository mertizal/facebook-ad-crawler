import pytest

def pytest_addoption(parser):
    parser.addoption("--url", action="store", default=None, help="Facebook Ads Library URL")