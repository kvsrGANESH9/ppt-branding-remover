import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from matcher import Matcher


def test_confidence_threshold_blocks_single_feature_match():
    shape_meta = {
        'has_text': False,
        'is_image': False,
        'shape_type': 1,
        'auto_shape_type': 1,
        'width': 100,
        'height': 50,
        'position': {
            'rel_left': 0.2,
            'rel_top': 0.3,
            'rel_width': 0.1,
            'rel_height': 0.2,
            'rel_dist_right': 0.7,
            'rel_dist_bottom': 0.5,
        },
    }
    profile = {
        'text_patterns': [],
        'image_signatures': [],
        'shape_patterns': [
            {
                'shape_type': 1,
                'auto_shape_type': 1,
                'position': {
                    'rel_left': 0.2,
                    'rel_top': 0.3,
                    'rel_width': 0.1,
                    'rel_height': 0.2,
                    'rel_dist_right': 0.7,
                    'rel_dist_bottom': 0.5,
                },
            }
        ],
    }

    result = Matcher.matches_profile_item(shape_meta, profile, threshold=0.90)

    assert result is not None
    assert result['matched'] is False
    assert result['confidence'] < 0.90
    assert 'position' in result['reasons']


def test_confidence_threshold_allows_multi_feature_match():
    shape_meta = {
        'has_text': True,
        'text': '  Acme Corp  ',
        'is_image': False,
        'shape_type': 1,
        'auto_shape_type': 1,
        'width': 100,
        'height': 50,
        'position': {
            'rel_left': 0.2,
            'rel_top': 0.3,
            'rel_width': 0.1,
            'rel_height': 0.2,
            'rel_dist_right': 0.7,
            'rel_dist_bottom': 0.5,
        },
    }
    profile = {
        'text_patterns': [
            {
                'text': 'acme corp',
                'shape_type': 1,
                'position': {
                    'rel_left': 0.2,
                    'rel_top': 0.3,
                    'rel_width': 0.1,
                    'rel_height': 0.2,
                    'rel_dist_right': 0.7,
                    'rel_dist_bottom': 0.5,
                },
            }
        ],
        'image_signatures': [],
        'shape_patterns': [],
    }

    result = Matcher.matches_profile_item(shape_meta, profile, threshold=0.90)

    assert result is not None
    assert result['matched'] is True
    assert result['confidence'] >= 0.90
    assert 'text' in result['reasons']
    assert 'position' in result['reasons']
