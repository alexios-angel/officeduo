"""The functions of the stand-in program."""

import os
import time

from officeduo.helper.serve import Problem


def say(it, words, path=None):
    return [it.document, words, path]


def give_back(it, **given):
    return given


def hang(it):
    time.sleep(60)


def crash(it):
    os._exit(3)


def refuse(it):
    raise Problem("not today")


def fail(it):
    return 1 / 0


def _hidden(it):
    pass
