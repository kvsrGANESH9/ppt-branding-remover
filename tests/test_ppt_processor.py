import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from ppt_processor import PPTProcessor


def test_processor_initializes_without_windows_com():
    processor = PPTProcessor()
    assert hasattr(processor, 'com_available')
    assert processor.com_available is False
