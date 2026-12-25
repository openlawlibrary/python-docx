# encoding: utf-8

"""
Limits the memory of the tests, so that an endless loop that collects things
fails its test with |MemoryError| instead of using all the memory of the
computer.
"""

from __future__ import absolute_import, division, print_function, unicode_literals

_LIMIT = 2 * 1024 ** 3


def pytest_configure(config):
    try:
        import resource
    except ImportError:  # Windows
        return
    soft, hard = resource.getrlimit(resource.RLIMIT_DATA)
    if soft == resource.RLIM_INFINITY or soft > _LIMIT:
        resource.setrlimit(resource.RLIMIT_DATA, (_LIMIT, hard))
