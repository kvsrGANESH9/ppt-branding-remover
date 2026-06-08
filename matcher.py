import imagehash

class Matcher:
    @staticmethod
    def match_text(target_text, pattern_text):
        """
        Returns True if pattern_text is a substring of target_text (case-insensitive).
        """
        if not target_text or not pattern_text:
            return False
        return pattern_text.lower().strip() in target_text.lower().strip()

    @staticmethod
    def match_image(target_hash_str, pattern_hash_str, threshold=0.90):
        """
        Compares two perceptual hashes. Returns True if similarity is >= threshold.
        """
        if not target_hash_str or not pattern_hash_str:
            return False
        try:
            hash1 = imagehash.hex_to_hash(target_hash_str)
            hash2 = imagehash.hex_to_hash(pattern_hash_str)
            # Similarity score based on Hamming distance
            # imagehash hex size is typically 8x8 which results in 64 bits.
            hash_length = len(hash1.hash.flatten())
            if hash_length == 0:
                return False
            diff = hash1 - hash2
            similarity = 1.0 - (diff / hash_length)
            return similarity >= threshold
        except Exception:
            return False

    @staticmethod
    def match_position(target_pos, pattern_pos, tolerance=0.05):
        """
        Matches shape positions based on relative coordinates.
        Supports both absolute relative position and corner-aligned relative position.
        
        target_pos and pattern_pos are dicts containing:
        - rel_left, rel_top, rel_width, rel_height, rel_dist_right, rel_dist_bottom
        """
        try:
            # Check absolute relative position alignment
            abs_match = (
                abs(target_pos.get('rel_left', 0) - pattern_pos.get('rel_left', 0)) <= tolerance and
                abs(target_pos.get('rel_top', 0) - pattern_pos.get('rel_top', 0)) <= tolerance and
                abs(target_pos.get('rel_width', 0) - pattern_pos.get('rel_width', 0)) <= tolerance and
                abs(target_pos.get('rel_height', 0) - pattern_pos.get('rel_height', 0)) <= tolerance
            )
            if abs_match:
                return True
                
            # Check bottom-right corner alignment (keeps relative distance from right and bottom edges)
            corner_match = (
                abs(target_pos.get('rel_dist_right', 0) - pattern_pos.get('rel_dist_right', 0)) <= tolerance and
                abs(target_pos.get('rel_dist_bottom', 0) - pattern_pos.get('rel_dist_bottom', 0)) <= tolerance and
                abs(target_pos.get('rel_width', 0) - pattern_pos.get('rel_width', 0)) <= tolerance and
                abs(target_pos.get('rel_height', 0) - pattern_pos.get('rel_height', 0)) <= tolerance
            )
            return corner_match
        except Exception:
            return False

    @staticmethod
    def match_shape(target_shape, pattern_shape, size_tolerance=0.10, rel_tolerance=0.05):
        """
        Matches two shapes based on shape type and relative/absolute size.
        
        target_shape and pattern_shape are dicts containing:
        - shape_type (int)
        - auto_shape_type (int, optional)
        - width, height (float)
        - rel_width, rel_height (float)
        """
        try:
            if target_shape.get('shape_type') != pattern_shape.get('shape_type'):
                return False
                
            # For AutoShapes, check specific shape type
            if target_shape.get('shape_type') == 1: # msoAutoShape
                if target_shape.get('auto_shape_type') != pattern_shape.get('auto_shape_type'):
                    return False
            
            # Check absolute size within tolerance
            w_diff = abs(target_shape.get('width', 0) - pattern_shape.get('width', 0))
            h_diff = abs(target_shape.get('height', 0) - pattern_shape.get('height', 0))
            
            w_pat = pattern_shape.get('width', 1.0)
            h_pat = pattern_shape.get('height', 1.0)
            
            abs_size_match = (w_diff / w_pat <= size_tolerance) and (h_diff / h_pat <= size_tolerance)
            if abs_size_match:
                return True

            # Fallback to relative size (e.g. if the slide resolution changed)
            rel_w_diff = abs(target_shape.get('rel_width', 0) - pattern_shape.get('rel_width', 0))
            rel_h_diff = abs(target_shape.get('rel_height', 0) - pattern_shape.get('rel_height', 0))
            
            rel_size_match = (rel_w_diff <= rel_tolerance) and (rel_h_diff <= rel_tolerance)
            return rel_size_match
        except Exception:
            return False

    @classmethod
    def matches_profile_item(cls, shape_meta, profile):
        """
        Evaluates a shape metadata against the entire profile patterns list.
        Returns True if it matches any pattern under text, image, shape, or position rules.
        """
        # 1. Text Match
        if shape_meta.get('has_text') and shape_meta.get('text'):
            target_text = shape_meta['text']
            for text_pattern in profile.get('text_patterns', []):
                # pattern can be a string or a dict
                pat_text = text_pattern if isinstance(text_pattern, str) else text_pattern.get('text')
                if cls.match_text(target_text, pat_text):
                    return 'text', pat_text

        # 2. Image Match
        if shape_meta.get('is_image') and shape_meta.get('image_hash'):
            target_hash = shape_meta['image_hash']
            for img_sig in profile.get('image_signatures', []):
                pat_hash = img_sig.get('hash') if isinstance(img_sig, dict) else img_sig
                if cls.match_image(target_hash, pat_hash):
                    return 'image', pat_hash

        # 3. Position Match
        # Position match can apply to any selected object (shape, text, or image)
        # Check against position patterns of selected objects in the profile
        # Text patterns, image signatures, and shape patterns might have position metadata
        # We check all rules that contain positions
        for category in ['text_patterns', 'image_signatures', 'shape_patterns']:
            for pattern in profile.get(category, []):
                if isinstance(pattern, dict) and 'position' in pattern:
                    if cls.match_position(shape_meta.get('position', {}), pattern['position']):
                        return 'position', pattern.get('text') or pattern.get('hash') or "shape"

        # 4. Shape Match
        for shape_pattern in profile.get('shape_patterns', []):
            if isinstance(shape_pattern, dict):
                # Map shape_meta keys to match expectations
                t_shape = {
                    'shape_type': shape_meta.get('shape_type'),
                    'auto_shape_type': shape_meta.get('auto_shape_type'),
                    'width': shape_meta.get('width'),
                    'height': shape_meta.get('height'),
                    'rel_width': shape_meta.get('position', {}).get('rel_width'),
                    'rel_height': shape_meta.get('position', {}).get('rel_height'),
                }
                p_shape = {
                    'shape_type': shape_pattern.get('shape_type'),
                    'auto_shape_type': shape_pattern.get('auto_shape_type'),
                    'width': shape_pattern.get('width'),
                    'height': shape_pattern.get('height'),
                    'rel_width': shape_pattern.get('position', {}).get('rel_width'),
                    'rel_height': shape_pattern.get('position', {}).get('rel_height'),
                }
                if cls.match_shape(t_shape, p_shape):
                    return 'shape', f"Type {shape_pattern.get('shape_type')}"

        return None
