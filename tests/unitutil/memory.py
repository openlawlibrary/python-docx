# encoding: utf-8

"""
Utilities for tests of what the caches of an object keep alive.
"""

from __future__ import absolute_import, division, print_function, unicode_literals

import copy
import gc
from contextlib import contextmanager


def class_state(*classes):
    """
    Return the attributes of each of *classes*, to compare before and after
    a test, so that a cache kept on a class, and shared by all its
    instances, shows. Each value is kept with its identity, and a container
    with a copy of what it holds, so that a new value equal to the old one
    and a change inside a container show too.
    """
    return [
        dict(
            (name, (id(value), value, _contents(value)))
            for name, value in vars(cls).items()
        )
        for cls in classes
    ]


def _contents(value):
    if isinstance(value, (dict, list, set)):
        return copy.copy(value)
    return None


@contextmanager
def no_cycle_collector():
    """
    Turn off the cycle collector of Python, so that an object that is in a
    reference cycle stays alive after the last reference to it goes.
    """
    was_enabled = gc.isenabled()
    gc.disable()
    try:
        yield
    finally:
        if was_enabled:
            gc.enable()
