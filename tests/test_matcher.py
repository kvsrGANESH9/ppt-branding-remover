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


def test_strong_text_anchor_matches_with_only_two_reasons():
    # A near-exact text match plus one supporting signal (position) used to be
    # discarded outright because it lacked a 3rd corroborating reason, even at
    # very high confidence. That caused real logos/text to be missed.
    shape_meta = {
        'has_text': True,
        'text': 'Acme Corp Confidential',
        'is_image': False,
        'shape_type': 17,
        'width': 200,
        'height': 20,
        'position': {
            'rel_left': 0.05,
            'rel_top': 0.92,
            'rel_width': 0.2,
            'rel_height': 0.05,
            'rel_dist_right': 0.75,
            'rel_dist_bottom': 0.03,
        },
    }
    profile = {
        'text_patterns': [
            {
                'text': 'acme corp confidential',
                'position': {
                    'rel_left': 0.05,
                    'rel_top': 0.92,
                    'rel_width': 0.2,
                    'rel_height': 0.05,
                    'rel_dist_right': 0.75,
                    'rel_dist_bottom': 0.03,
                },
            }
        ],
        'image_signatures': [],
        'shape_patterns': [],
    }

    result = Matcher.matches_profile_item(shape_meta, profile, threshold=0.90)

    assert result['reasons'] == ['text', 'position']
    assert result['matched'] is True


def test_exact_text_match_alone_is_sufficient_regardless_of_container():
    # The same footer text can legitimately sit in a different kind of shape on
    # a different slide layout (a placeholder here vs. a plain textbox there,
    # or as part of a logo lockup elsewhere) - matching should not depend on
    # the container also matching, only on the text itself being a clear hit.
    shape_meta = {
        'has_text': True,
        'text': 'GRC Gate Training',
        'is_image': False,
        'shape_type': 99,  # deliberately different container/shape type
    }
    profile = {
        'text_patterns': [
            {
                'text': 'grc gate training',
                # no position, no shape_type on the trained pattern either
            }
        ],
        'image_signatures': [],
        'shape_patterns': [],
    }

    result = Matcher.matches_profile_item(shape_meta, profile, threshold=0.90)

    assert result['reasons'] == ['text']
    assert result['matched'] is True


def test_short_generic_text_is_not_trusted_as_a_standalone_anchor():
    # A very short/generic string (e.g. a page-number-like label) is too
    # unspecific to remove on text similarity alone without corroboration.
    shape_meta = {
        'has_text': True,
        'text': 'OK',
        'is_image': False,
        'shape_type': 99,
    }
    profile = {
        'text_patterns': [{'text': 'ok'}],
        'image_signatures': [],
        'shape_patterns': [],
    }

    result = Matcher.matches_profile_item(shape_meta, profile, threshold=0.90)

    assert result['matched'] is False


def test_large_anchorless_shape_is_never_matched():
    # A big rectangle covering most of the slide with no text/image evidence
    # must never be flagged as branding, even if position/shape/size all agree -
    # it's almost certainly a background element.
    shape_meta = {
        'has_text': False,
        'is_image': False,
        'shape_type': 1,
        'auto_shape_type': 1,
        'width': 900,
        'height': 650,
        'position': {
            'rel_left': 0.0,
            'rel_top': 0.0,
            'rel_width': 0.95,
            'rel_height': 0.95,
            'rel_dist_right': 0.05,
            'rel_dist_bottom': 0.05,
        },
    }
    profile = {
        'text_patterns': [],
        'image_signatures': [],
        'shape_patterns': [
            {
                'shape_type': 1,
                'auto_shape_type': 1,
                'width': 900,
                'height': 650,
                'position': {
                    'rel_left': 0.0,
                    'rel_top': 0.0,
                    'rel_width': 0.95,
                    'rel_height': 0.95,
                    'rel_dist_right': 0.05,
                    'rel_dist_bottom': 0.05,
                },
            }
        ],
    }

    result = Matcher.matches_profile_item(shape_meta, profile, threshold=0.5)

    assert result['matched'] is False
