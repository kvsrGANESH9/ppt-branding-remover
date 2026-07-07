import io
import math
import re
from difflib import SequenceMatcher

import imagehash

try:
    import cv2  # type: ignore
except Exception:  # pragma: no cover - optional dependency
    cv2 = None

try:
    import numpy as np  # type: ignore
except Exception:  # pragma: no cover - optional dependency
    np = None


class Matcher:
    MATCH_THRESHOLD = 0.90
    IMAGE_WEIGHT = 0.40
    TEXT_WEIGHT = 0.30
    POSITION_WEIGHT = 0.15
    SHAPE_WEIGHT = 0.10
    SIZE_WEIGHT = 0.05
    # A match with no text/image anchor (geometry only) covering more than this
    # fraction of the slide is almost certainly background, not branding - never
    # let a bare shape/position/size match delete something this big.
    MAX_ANCHORLESS_MATCH_AREA = 0.5

    @staticmethod
    def normalize_text(text):
        if not text:
            return ""
        return re.sub(r"\s+", " ", str(text)).strip().lower()

    @staticmethod
    def _clamp(value):
        return max(0.0, min(1.0, value))

    @staticmethod
    def _safe_float(value, default=0.0):
        try:
            return float(value)
        except Exception:
            return default

    @classmethod
    def _hash_similarity(cls, target_hash, pattern_hash):
        if not target_hash or not pattern_hash:
            return 0.0
        try:
            if isinstance(target_hash, dict):
                target_hash = target_hash.get('pHash') or target_hash.get('phash') or target_hash.get('hash')
            if isinstance(pattern_hash, dict):
                pattern_hash = pattern_hash.get('pHash') or pattern_hash.get('phash') or pattern_hash.get('hash')

            target_hash = str(target_hash)
            pattern_hash = str(pattern_hash)
            if not target_hash or not pattern_hash:
                return 0.0

            hash1 = imagehash.hex_to_hash(target_hash)
            hash2 = imagehash.hex_to_hash(pattern_hash)
            hash_length = len(hash1.hash.flatten())
            if hash_length == 0:
                return 0.0
            diff = hash1 - hash2
            return cls._clamp(1.0 - (diff / hash_length))
        except Exception:
            return 0.0

    @classmethod
    def match_text(cls, target_text, pattern_text):
        if not target_text or not pattern_text:
            return 0.0
        target_norm = cls.normalize_text(target_text)
        pattern_norm = cls.normalize_text(pattern_text)
        if not target_norm or not pattern_norm:
            return 0.0
        if target_norm == pattern_norm:
            return 1.0
        if pattern_norm in target_norm or target_norm in pattern_norm:
            return 0.9
        return cls._clamp(SequenceMatcher(None, target_norm, pattern_norm).ratio())

    @classmethod
    def match_image(cls, target_image, pattern_image):
        if isinstance(target_image, dict):
            target_features = target_image.get('image_features') or target_image
        else:
            target_features = {'pHash': target_image}

        if isinstance(pattern_image, dict):
            pattern_features = pattern_image.get('image_features') or pattern_image
        else:
            pattern_features = {'pHash': pattern_image}

        image_scores = []
        for field in ('pHash', 'dHash', 'aHash'):
            score = cls._hash_similarity(target_features.get(field), pattern_features.get(field))
            if score > 0.0:
                image_scores.append(score)

        if not image_scores:
            image_scores = [cls._hash_similarity(target_features.get('hash'), pattern_features.get('hash'))]

        if not image_scores:
            return 0.0

        avg_score = sum(image_scores) / len(image_scores)

        if cv2 and np and target_features.get('image_bytes') and pattern_features.get('image_bytes'):
            try:
                from PIL import Image as PilImage

                target_array = np.array(PilImage.open(io.BytesIO(target_features['image_bytes'])).convert('RGB'))
                pattern_array = np.array(PilImage.open(io.BytesIO(pattern_features['image_bytes'])).convert('RGB'))
                target_gray = cv2.cvtColor(target_array, cv2.COLOR_RGB2GRAY)
                pattern_gray = cv2.cvtColor(pattern_array, cv2.COLOR_RGB2GRAY)
                orb = cv2.ORB_create()
                kp1, des1 = orb.detectAndCompute(target_gray, None)
                kp2, des2 = orb.detectAndCompute(pattern_gray, None)
                if des1 is not None and des2 is not None and len(kp1) > 0 and len(kp2) > 0:
                    bf = cv2.BFMatcher(cv2.NORM_HAMMING)
                    matches = bf.knnMatch(des1, des2, k=2)
                    good_matches = []
                    for m, n in matches:
                        if m.distance < 0.75 * n.distance:
                            good_matches.append(m)
                    if good_matches:
                        orb_score = min(1.0, len(good_matches) / max(5, min(len(kp1), len(kp2))))
                        avg_score = cls._clamp((avg_score + orb_score) / 2.0)
            except Exception:
                pass

        return cls._clamp(avg_score)

    @classmethod
    def match_position(cls, target_pos, pattern_pos):
        if not target_pos or not pattern_pos:
            return 0.0

        scores = []
        for key in ('rel_left', 'rel_top', 'rel_width', 'rel_height', 'rel_dist_right', 'rel_dist_bottom'):
            target_val = cls._safe_float(target_pos.get(key), 0.0)
            pattern_val = cls._safe_float(pattern_pos.get(key), 0.0)
            delta = abs(target_val - pattern_val)
            if key in ('rel_width', 'rel_height'):
                tolerance = 0.08
            else:
                tolerance = 0.06
            scores.append(cls._clamp(1.0 - (delta / max(tolerance, 1e-6))))

        return cls._clamp(sum(scores) / len(scores))

    @classmethod
    def match_size(cls, target_shape, pattern_shape):
        target_w = cls._safe_float(target_shape.get('width'), 0.0)
        target_h = cls._safe_float(target_shape.get('height'), 0.0)
        pattern_w = cls._safe_float(pattern_shape.get('width'), 0.0)
        pattern_h = cls._safe_float(pattern_shape.get('height'), 0.0)

        if target_w <= 0 or target_h <= 0 or pattern_w <= 0 or pattern_h <= 0:
            return 0.0

        target_ratio = target_w / target_h if target_h else 0.0
        pattern_ratio = pattern_w / pattern_h if pattern_h else 0.0

        width_score = cls._clamp(1.0 - (abs(target_w - pattern_w) / max(max(target_w, pattern_w), 1.0)))
        height_score = cls._clamp(1.0 - (abs(target_h - pattern_h) / max(max(target_h, pattern_h), 1.0)))
        ratio_score = cls._clamp(1.0 - (abs(target_ratio - pattern_ratio) / max(max(target_ratio, pattern_ratio), 1.0)))
        return cls._clamp((width_score + height_score + ratio_score) / 3.0)

    @classmethod
    def match_shape(cls, target_shape, pattern_shape):
        if not target_shape or not pattern_shape:
            return 0.0

        shape_type_match = 1.0 if target_shape.get('shape_type') == pattern_shape.get('shape_type') else 0.0
        auto_shape_match = 1.0
        if target_shape.get('shape_type') == 1 and pattern_shape.get('shape_type') == 1:
            auto_shape_match = 1.0 if target_shape.get('auto_shape_type') == pattern_shape.get('auto_shape_type') else 0.0

        return cls._clamp((shape_type_match + auto_shape_match) / 2.0)

    @classmethod
    def _iter_examples(cls, profile, category):
        entries = profile.get(category, []) or []
        for entry in entries:
            if isinstance(entry, dict) and 'examples' in entry and isinstance(entry.get('examples'), list):
                for example in entry['examples']:
                    yield entry, example
            else:
                yield entry, entry

    @classmethod
    def _extract_text_descriptor(cls, entry, example):
        if isinstance(example, dict):
            text = example.get('text') or example.get('normalized_text') or example.get('value')
            return text
        if isinstance(entry, dict):
            return entry.get('text') or entry.get('normalized_text') or entry.get('value')
        return example

    @classmethod
    def _extract_image_descriptor(cls, entry, example):
        if isinstance(example, dict):
            return example
        if isinstance(entry, dict):
            return entry
        return {'pHash': example}

    @classmethod
    def _extract_shape_descriptor(cls, entry, example):
        if isinstance(example, dict):
            return example
        if isinstance(entry, dict):
            return entry
        return {}

    @classmethod
    def _score_candidate(cls, shape_meta, category, entry, example, threshold):
        reasons = []
        score_parts = []

        text_descriptor = None
        if isinstance(example, dict):
            text_descriptor = example.get('text') or example.get('normalized_text') or example.get('value')
        if not text_descriptor and isinstance(entry, dict):
            text_descriptor = entry.get('text') or entry.get('normalized_text') or entry.get('value')
        if text_descriptor and shape_meta.get('has_text') and shape_meta.get('text'):
            text_score = cls.match_text(shape_meta.get('text', ''), text_descriptor)
            if text_score > 0.0:
                score_parts.append((text_score, cls.TEXT_WEIGHT, 'text'))
                reasons.append('text')

        image_descriptor = None
        if isinstance(example, dict):
            image_descriptor = example.get('image_features') or example.get('image')
        if not image_descriptor and isinstance(entry, dict):
            image_descriptor = entry.get('image_features') or entry.get('image')
        if image_descriptor and shape_meta.get('is_image'):
            image_score = cls.match_image(shape_meta.get('image_features') or shape_meta, image_descriptor)
            if image_score > 0.0:
                score_parts.append((image_score, cls.IMAGE_WEIGHT, 'image'))
                reasons.append('image')

        pattern_position = None
        if isinstance(example, dict):
            pattern_position = example.get('position') or entry.get('position')
        elif isinstance(entry, dict):
            pattern_position = entry.get('position')

        if pattern_position:
            position_score = cls.match_position(shape_meta.get('position', {}), pattern_position)
            if position_score > 0.0:
                score_parts.append((position_score, cls.POSITION_WEIGHT, 'position'))
                reasons.append('position')

        pattern_shape = None
        if isinstance(example, dict):
            pattern_shape = {
                'shape_type': example.get('shape_type') or entry.get('shape_type'),
                'auto_shape_type': example.get('auto_shape_type') or entry.get('auto_shape_type'),
                'width': example.get('width') or entry.get('width'),
                'height': example.get('height') or entry.get('height'),
            }
        elif isinstance(entry, dict):
            pattern_shape = {
                'shape_type': entry.get('shape_type'),
                'auto_shape_type': entry.get('auto_shape_type'),
                'width': entry.get('width'),
                'height': entry.get('height'),
            }
        if pattern_shape and (
            pattern_shape.get('shape_type') is not None or pattern_shape.get('width') is not None or pattern_shape.get('height') is not None
        ):
            shape_score = cls.match_shape(shape_meta, pattern_shape)
            if shape_score > 0.0:
                score_parts.append((shape_score, cls.SHAPE_WEIGHT, 'shape'))
                reasons.append('shape')

        pattern_size = None
        if isinstance(example, dict):
            pattern_size = {
                'width': example.get('width') or entry.get('width'),
                'height': example.get('height') or entry.get('height'),
            }
        elif isinstance(entry, dict):
            pattern_size = {
                'width': entry.get('width'),
                'height': entry.get('height'),
            }
        if pattern_size and pattern_size.get('width') is not None and pattern_size.get('height') is not None:
            size_score = cls.match_size(shape_meta, pattern_size)
            if size_score > 0.0:
                score_parts.append((size_score, cls.SIZE_WEIGHT, 'size'))
                reasons.append('size')

        if not score_parts:
            return None

        confidence = 0.0
        total_weight = 0.0
        for value, weight, _ in score_parts:
            confidence += value * weight
            total_weight += weight

        if total_weight > 0:
            confidence = confidence / total_weight

        has_anchor = 'text' in reasons or 'image' in reasons

        text_score_value = next((v for v, _w, r in score_parts if r == 'text'), None)
        image_score_value = next((v for v, _w, r in score_parts if r == 'image'), None)
        target_text_len = len(cls.normalize_text(shape_meta.get('text', '')))

        # A near-exact text match or a near-identical image hash is already
        # highly specific on its own - branding text/logos can legitimately show
        # up in a different container (placeholder vs plain textbox, a footer
        # bar on one layout vs a bare textbox on another) than the one they were
        # trained from, so don't require position/shape corroboration to agree
        # too. Guard against very short strings (e.g. "OK", page numbers) which
        # are too generic to trust as a standalone anchor.
        strong_single_signal = (
            (text_score_value is not None and text_score_value >= 0.85 and target_text_len >= 4)
            or (image_score_value is not None and image_score_value >= 0.90)
        )

        if strong_single_signal:
            matched = confidence >= threshold
        elif len(reasons) < 2:
            matched = False
            confidence = 0.0
        elif has_anchor:
            # Text/image are highly specific signals on their own; one supporting
            # signal (position, shape, size) is enough corroboration.
            matched = confidence >= threshold
        elif 'position' in reasons and ('size' in reasons or 'shape' in reasons):
            # No text/image anchor at all - generic geometry match only, so
            # require every available signal to agree before trusting it.
            if len(reasons) < 3:
                confidence *= 0.5
            matched = confidence >= threshold and len(reasons) >= 3
        else:
            matched = False
            confidence = 0.0

        return {
            'matched': matched,
            'confidence': cls._clamp(confidence),
            'reasons': list(dict.fromkeys(reasons)),
            'match_type': category.replace('_patterns', ''),
            'pattern': entry,
        }

    @classmethod
    def matches_profile_item(cls, shape_meta, profile, threshold=None):
        if threshold is None:
            threshold = profile.get('match_threshold', cls.MATCH_THRESHOLD)

        best_result = {
            'matched': False,
            'confidence': 0.0,
            'reasons': [],
            'match_type': None,
            'pattern': None,
        }

        for category in ['text_patterns', 'image_signatures', 'shape_patterns']:
            for entry, example in cls._iter_examples(profile, category):
                result = cls._score_candidate(shape_meta, category, entry, example, threshold)
                if not result:
                    continue
                if result['confidence'] > best_result['confidence']:
                    best_result = result

        if best_result['match_type'] is None:
            return {
                'matched': False,
                'confidence': 0.0,
                'reasons': [],
                'match_type': None,
                'pattern': None,
            }

        if best_result['matched'] and 'text' not in best_result['reasons'] and 'image' not in best_result['reasons']:
            pos = shape_meta.get('position') or {}
            rel_area = cls._safe_float(pos.get('rel_width'), 0.0) * cls._safe_float(pos.get('rel_height'), 0.0)
            if rel_area > cls.MAX_ANCHORLESS_MATCH_AREA:
                best_result = dict(best_result, matched=False)

        return best_result
