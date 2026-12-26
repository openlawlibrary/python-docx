# encoding: utf-8

"""
Limits the memory of the tests, so that an endless loop that collects things
fails its test with |MemoryError| instead of using all the memory of the
computer, and marks the cases of a test that show a known bug.
"""

from __future__ import absolute_import, division, print_function, unicode_literals

import pytest

_LIMIT = 2 * 1024 ** 3


def pytest_configure(config):
    config.addinivalue_line(
        'markers',
        'fails_for(cases, but_not, **xfail): expect only these *cases* of a '
        'parametrized test to fail, by id, or all *but_not* some of them. The '
        'other arguments are those of xfail.')
    try:
        import resource
    except ImportError:  # Windows
        return
    soft, hard = resource.getrlimit(resource.RLIMIT_DATA)
    if soft == resource.RLIM_INFINITY or soft > _LIMIT:
        resource.setrlimit(resource.RLIMIT_DATA, (_LIMIT, hard))


def pytest_collection_modifyitems(items):
    for item in items:
        for mark in item.iter_markers('fails_for'):
            kwargs = dict(mark.kwargs)
            case = item.callspec.id
            cases, but_not = kwargs.pop('cases', None), kwargs.pop('but_not', ())
            if case not in but_not and (cases is None or case in cases):
                item.add_marker(pytest.mark.xfail(**kwargs))
