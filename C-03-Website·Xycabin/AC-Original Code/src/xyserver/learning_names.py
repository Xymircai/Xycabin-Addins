"""Alphabetical sort keys for names containing Latin letters and Chinese."""

from unicodedata import normalize

from pypinyin import lazy_pinyin


def learning_name_sort_key(name):
    return ''.join(lazy_pinyin(normalize('NFKC', name))).casefold()
