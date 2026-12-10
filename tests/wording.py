"""Checking a message by what it says, not by its wording.

The messages to the user (warnings, errors of the check report, what the commands print) are reworded now and then; a
test that compares the whole sentence then fails for no fault. ``says`` checks that a message names the facts the test
is about (the numbers, the labels, the block, what the user has to do) and leaves the rest of the sentence free.

What is written into the thesis (titles, headers, the declaration, a 续表 heading, renumbered text) is still compared
word for word: there the wording is the result."""
from __future__ import annotations


def says(message: str, *words: str) -> bool:
    """``message`` contains every one of ``words``; fails naming the missing ones."""
    missing = [w for w in words if w not in message]
    assert not missing, f"{message!r} does not say {missing}"
    return True


def same_findings(actual: list[tuple], expected: list[tuple]) -> bool:
    """``actual`` is a list of ``(…, message)`` tuples; ``expected`` the same, with a tuple of words for the message
    (or a plain string, which must then be equal). Everything before the message is compared exactly, and the order
    and the number of findings too."""
    assert len(actual) == len(expected), f"{len(actual)} findings, expected {len(expected)}:\n{actual}"
    for got, wanted in zip(actual, expected):
        assert got[:-1] == wanted[:-1], f"{got} is not {wanted}"
        words = wanted[-1]
        if isinstance(words, str):
            assert got[-1] == words, f"{got[-1]!r} is not {words!r}"
        else:
            says(got[-1], *words)
    return True
