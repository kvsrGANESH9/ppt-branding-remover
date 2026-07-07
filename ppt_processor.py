import os
import tempfile
import time
import io
from PIL import Image
import imagehash
from matcher import Matcher

try:
    import pptx  # type: ignore
    PPTX_AVAILABLE = True
except Exception:  # pragma: no cover - optional dependency
    pptx = None
    PPTX_AVAILABLE = False

try:
    import win32com.client  # type: ignore
    import pythoncom  # type: ignore
    COM_AVAILABLE = True
except Exception:  # pragma: no cover - Windows-only dependency
    win32com = None
    pythoncom = None
    COM_AVAILABLE = False

def safe_com_call(func, retries=5, delay=0.1):
    """Executes a COM operation, retrying on 'Call was rejected by callee' errors."""
    for i in range(retries):
        try:
            return func()
        except Exception as e:
            hresult = getattr(e, 'hresult', None)
            err_msg = str(e).lower()
            if hresult == -2147418111 or "rejected by callee" in err_msg or "call was rejected" in err_msg:
                time.sleep(delay)
                delay *= 2
                continue
            raise e
    return func()

class PPTProcessor:
    def __init__(self):
        self.ppt_app = None
        self._temp_dir = tempfile.mkdtemp(prefix="ppt_brand_remover_")
        self.com_available = COM_AVAILABLE

    def _init_com(self):
        """Initializes COM for the current thread and starts PowerPoint in read-only visual mode."""
        if not self.com_available or pythoncom is None or win32com is None:
            raise RuntimeError("PowerPoint COM automation is only available on Windows with pywin32 installed.")
        pythoncom.CoInitialize()
        try:
            self.ppt_app = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            self.ppt_app = win32com.client.Dispatch("PowerPoint.Application")
        
        try:
            self.ppt_app.Visible = 1
            self.ppt_app.WindowState = 2  # Minimized
        except Exception:
            pass

    def _close_com(self):
        """Cleans up COM connection."""
        if self.ppt_app:
            try:
                if self.ppt_app.Presentations.Count == 0:
                    self.ppt_app.Quit()
            except Exception:
                pass
            self.ppt_app = None
        if pythoncom is not None:
            pythoncom.CoUninitialize()

    def _create_temp_copy(self, orig_path):
        """Creates a temporary local copy of a PPTX file to bypass cloud locks or Protected View."""
        import shutil
        import uuid
        temp_name = f"temp_{uuid.uuid4().hex}.pptx"
        temp_path = os.path.join(self._temp_dir, temp_name)
        shutil.copy2(os.path.abspath(orig_path), temp_path)
        return temp_path

    def _open_presentation_com(self, path):
        """Opens a presentation in PowerPoint COM in read-only mode for rendering previews."""
        temp_ppt = self._create_temp_copy(path)
        # Open in ReadOnly mode (ReadOnly=1) to prevent editing lockouts
        presentation = safe_com_call(
            lambda: self.ppt_app.Presentations.Open(temp_ppt, ReadOnly=1, Untitled=0, WithWindow=True)
        )
        try:
            if presentation.Windows.Count > 0:
                safe_com_call(lambda: presentation.Windows.Item(1).Activate())
        except Exception:
            pass
        return temp_ppt, presentation

    def get_slide_previews(self, ppt_path, status_callback=None):
        """
        Loads slide previews using PowerPoint COM (ReadOnly), and extracts shapes metadata/hashes
        using python-pptx (direct XML parsing, no COM dependencies).
        """
        # 1. Open and export slide images using PowerPoint COM
        self._init_com()
        temp_ppt, presentation = self._open_presentation_com(ppt_path)
        slides_data = []
        
        try:
            total_slides = presentation.Slides.Count
            for idx in range(1, total_slides + 1):
                if status_callback:
                    status_callback(f"Exporting slide {idx}/{total_slides}...")
                
                slide = presentation.Slides.Item(idx)
                png_name = f"slide_{idx}_{slide.SlideID}.png"
                png_path = os.path.join(self._temp_dir, png_name)
                
                # Export slide PNG (purely read-only rendering, works under restrictions)
                safe_com_call(lambda: slide.Export(png_path, "PNG"))
        finally:
            if presentation:
                try:
                    presentation.Close()
                except Exception:
                    pass
            try:
                if os.path.exists(temp_ppt):
                    os.remove(temp_ppt)
            except Exception:
                pass
            self._close_com()

        # 2. Extract shape metadata and image hashes using python-pptx (100% offline, lock-free)
        if status_callback:
            status_callback("Parsing shape coordinates and computing image hashes...")

        try:
            prs = pptx.Presentation(ppt_path)
            slide_w = prs.slide_width / 12700 # Convert EMUs to Points
            slide_h = prs.slide_height / 12700
            
            for idx, prs_slide in enumerate(prs.slides):
                slide_index = idx + 1
                # Find matching COM slide exported PNG
                png_name = f"slide_{slide_index}_" # Prefix match as SlideID might differ slightly
                png_path = ""
                for filename in os.listdir(self._temp_dir):
                    if filename.startswith(png_name) and filename.endswith('.png'):
                        png_path = os.path.join(self._temp_dir, filename)
                        break
                
                img_w, img_h = 1024, 768
                if png_path and os.path.exists(png_path):
                    with Image.open(png_path) as img:
                        img_w, img_h = img.size
                
                # Extract layout, master and slide shapes using python-pptx
                shapes_meta = self._extract_shapes_from_slide_pptx(prs_slide, slide_w, slide_h)
                
                slides_data.append({
                    'index': slide_index,
                    'id': prs_slide.slide_id,
                    'image_path': png_path,
                    'slide_w_points': slide_w,
                    'slide_h_points': slide_h,
                    'img_w_pixels': img_w,
                    'img_h_pixels': img_h,
                    'shapes': shapes_meta
                })
        except Exception as e:
            if status_callback:
                status_callback(f"Error parsing shape properties: {str(e)}")
            raise e
            
        return slides_data

    def get_shape_image_hash(self, ppt_path, slide_index, shape_path):
        """
        Extracts the image hash of a shape directly using python-pptx XML parsing (no COM).
        """
        try:
            prs = pptx.Presentation(ppt_path)
            slide = prs.slides[slide_index - 1]
            
            # Resolve shape path
            if not shape_path or len(shape_path) == 0:
                return None
            
            source = shape_path[0]
            indices = shape_path[1:]
            
            obj = slide
            if source == 'master':
                obj = slide.slide_layout.slide_master
            elif source == 'layout':
                obj = slide.slide_layout
                
            # Traverse Z-order indices
            shape_obj = None
            current_container = obj.shapes
            for idx in indices:
                # 1-based to 0-based
                shape_obj = current_container[idx - 1]
                if shape_obj.shape_type == 6: # GROUP
                    current_container = shape_obj.shapes
            
            if shape_obj and shape_obj.shape_type == 13: # Picture
                image_bytes = shape_obj.image.blob
                with Image.open(io.BytesIO(image_bytes)) as img:
                    return str(imagehash.phash(img))
        except Exception as e:
            print(f"Error extracting image hash locally: {e}")
        return None

    def get_deletion_preview(self, ppt_path, slide_index, profile):
        """
        Deletes matching shapes using python-pptx, saves a temporary PPTX file,
        and then exports the slide after PNG using PowerPoint COM (ReadOnly rendering).
        """
        temp_cleaned_ppt = os.path.join(self._temp_dir, "preview_temp_cleaned.pptx")
        before_png = os.path.join(self._temp_dir, f"before_preview_{slide_index}.png")
        after_png = os.path.join(self._temp_dir, f"after_preview_{slide_index}.png")

        # 1. Clean layouts, masters, and slides using python-pptx
        try:
            prs = pptx.Presentation(ppt_path)
            slide_w = prs.slide_width / 12700
            slide_h = prs.slide_height / 12700
            
            # Clean Slide Masters & Layouts
            for master in prs.slide_masters:
                self._clean_pptx_shapes_collection(master.shapes, profile, slide_w, slide_h, 'master')
                for layout in master.slide_layouts:
                    self._clean_pptx_shapes_collection(layout.shapes, profile, slide_w, slide_h, 'layout')
            
            # Clean target slide
            target_slide = prs.slides[slide_index - 1]
            self._clean_pptx_shapes_collection(target_slide.shapes, profile, slide_w, slide_h, 'slide')
            
            # Save cleaned file
            prs.save(temp_cleaned_ppt)
        except Exception as e:
            print(f"Error cleaning XML slide copy: {e}")
            raise e

        # 2. Open and export slide images using PowerPoint COM (ReadOnly)
        self._init_com()
        
        # Before slide PNG
        temp_orig_ppt, presentation_orig = self._open_presentation_com(ppt_path)
        try:
            slide_orig = presentation_orig.Slides.Item(slide_index)
            safe_com_call(lambda: slide_orig.Export(before_png, "PNG"))
        finally:
            if presentation_orig:
                presentation_orig.Close()
            if os.path.exists(temp_orig_ppt):
                os.remove(temp_orig_ppt)

        # After slide PNG
        temp_clean_ppt_com, presentation_clean = self._open_presentation_com(temp_cleaned_ppt)
        try:
            slide_clean = presentation_clean.Slides.Item(slide_index)
            safe_com_call(lambda: slide_clean.Export(after_png, "PNG"))
        finally:
            if presentation_clean:
                presentation_clean.Close()
            if os.path.exists(temp_clean_ppt_com):
                os.remove(temp_clean_ppt_com)
            if os.path.exists(temp_cleaned_ppt):
                os.remove(temp_cleaned_ppt)
            self._close_com()

        return before_png, after_png

    def bulk_process_folder(self, input_folder, output_folder, profile, status_callback=None, progress_callback=None):
        """
        Cleans all presentations in the folder entirely inside python-pptx (100% COM-free,
        lightning-fast, immune to Protected View locks).
        """
        pptx_files = [f for f in os.listdir(input_folder) if f.lower().endswith('.pptx') and not f.startswith('~$')]
        total_files = len(pptx_files)
        
        if total_files == 0:
            if status_callback:
                status_callback("No PowerPoint files (.pptx) found in the selected folder.")
            return [], []

        if not os.path.exists(output_folder):
            os.makedirs(output_folder)

        log_lines = []
        report_data = []

        for idx, filename in enumerate(pptx_files):
            in_file_path = os.path.join(input_folder, filename)
            out_file_path = os.path.join(output_folder, filename.replace('.pptx', '_cleaned.pptx'))
            
            if status_callback:
                status_callback(f"Processing ({idx+1}/{total_files}): {filename}...")

            status = "Success"
            txt_removed = 0
            img_removed = 0
            shp_removed = 0
            slides_processed = 0

            try:
                prs = pptx.Presentation(in_file_path)
                slide_w = prs.slide_width / 12700
                slide_h = prs.slide_height / 12700
                slides_processed = len(prs.slides)
                
                # 1. Clean Slide Masters and Layouts
                for master in prs.slide_masters:
                    t_txt, t_img, t_shp = self._clean_pptx_shapes_collection(master.shapes, profile, slide_w, slide_h, 'master')
                    txt_removed += t_txt
                    img_removed += t_img
                    shp_removed += t_shp
                    
                    for layout in master.slide_layouts:
                        t_txt, t_img, t_shp = self._clean_pptx_shapes_collection(layout.shapes, profile, slide_w, slide_h, 'layout')
                        txt_removed += t_txt
                        img_removed += t_img
                        shp_removed += t_shp
                
                # 2. Clean Individual Slides
                for prs_slide in prs.slides:
                    t_txt, t_img, t_shp = self._clean_pptx_shapes_collection(prs_slide.shapes, profile, slide_w, slide_h, 'slide')
                    txt_removed += t_txt
                    img_removed += t_img
                    shp_removed += t_shp
                
                # Save XML changes directly
                prs.save(out_file_path)
                
            except Exception as e:
                status = f"Failed: {str(e)}"
                print(f"Error processing {filename}: {e}")

            # Record stats
            log_entry = (
                f"File: {filename}\n"
                f"Removed Text: {txt_removed}\n"
                f"Removed Logos: {img_removed}\n"
                f"Removed Shapes: {shp_removed}\n"
                f"Status: {status}\n"
            )
            log_lines.append(log_entry)
            
            report_data.append({
                'Filename': filename,
                'SlidesProcessed': slides_processed,
                'TextRemoved': txt_removed,
                'ImagesRemoved': img_removed,
                'ShapesRemoved': shp_removed,
                'Status': status
            })

            if progress_callback:
                progress_callback(idx + 1, total_files, filename, status)

        # Write log file
        log_path = os.path.join(output_folder, "processing_log.txt")
        with open(log_path, "w", encoding="utf-8") as f:
            f.write("\n".join(log_lines))

        # Write report CSV
        report_path = os.path.join(output_folder, "report.csv")
        import csv
        with open(report_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(['Filename', 'SlidesProcessed', 'TextRemoved', 'ImagesRemoved', 'ShapesRemoved', 'Status'])
            for row in report_data:
                writer.writerow([
                    row['Filename'],
                    row['SlidesProcessed'],
                    row['TextRemoved'],
                    row['ImagesRemoved'],
                    row['ShapesRemoved'],
                    row['Status']
                ])

        if status_callback:
            status_callback(f"Finished processing {total_files} files. Saved to: {output_folder}")

        return log_lines, report_data

    # --- Private python-pptx Helpers ---

    def _extract_shapes_from_slide_pptx(self, prs_slide, slide_w, slide_h):
        """Recursively extracts shapes from slide, layout, and master in python-pptx."""
        shapes_meta = []
        
        # 1. Slide Master shapes
        try:
            master = prs_slide.slide_layout.slide_master
            shapes_meta.extend(self._extract_shapes_recursive_pptx(master.shapes, ['master'], slide_w, slide_h, 'master'))
        except Exception as e:
            print(f"Error extracting master shapes: {e}")
            
        # 2. Custom Layout shapes
        try:
            layout = prs_slide.slide_layout
            shapes_meta.extend(self._extract_shapes_recursive_pptx(layout.shapes, ['layout'], slide_w, slide_h, 'layout'))
        except Exception as e:
            print(f"Error extracting layout shapes: {e}")
            
        # 3. Slide shapes
        try:
            shapes_meta.extend(self._extract_shapes_recursive_pptx(prs_slide.shapes, ['slide'], slide_w, slide_h, 'slide'))
        except Exception as e:
            print(f"Error extracting slide shapes: {e}")
            
        return shapes_meta

    def _extract_shapes_recursive_pptx(self, shapes_container, parent_path, slide_w, slide_h, source='slide'):
        shapes_meta = []
        for i, shape in enumerate(shapes_container):
            try:
                current_path = parent_path + [i + 1] # 1-based index to match slide coordinate UI Z-order
                
                # Group shape check
                if shape.shape_type == 6: # Group shape type is 6
                    try:
                        shapes_meta.extend(self._extract_shapes_recursive_pptx(shape.shapes, current_path, slide_w, slide_h, source))
                    except Exception:
                        pass
                else:
                    meta = self._get_pptx_shape_metadata(shape, current_path, slide_w, slide_h, source)
                    if meta:
                        shapes_meta.append(meta)
            except Exception as e:
                print(f"Error accessing shape {i}: {e}")
        return shapes_meta

    def _get_pptx_shape_metadata(self, shape, path, slide_w, slide_h, source='slide'):
        try:
            # Convert EMUs to points (1 pt = 12700 EMUs)
            left = shape.left / 12700 if shape.left is not None else 0.0
            top = shape.top / 12700 if shape.top is not None else 0.0
            width = shape.width / 12700 if shape.width is not None else 0.0
            height = shape.height / 12700 if shape.height is not None else 0.0
            
            rel_left = left / slide_w if slide_w else 0.0
            rel_top = top / slide_h if slide_h else 0.0
            rel_width = width / slide_w if slide_w else 0.0
            rel_height = height / slide_h if slide_h else 0.0
            rel_dist_right = (slide_w - (left + width)) / slide_w if slide_w else 0.0
            rel_dist_bottom = (slide_h - (top + height)) / slide_h if slide_h else 0.0
            
            position = {
                'rel_left': rel_left,
                'rel_top': rel_top,
                'rel_width': rel_width,
                'rel_height': rel_height,
                'rel_dist_right': rel_dist_right,
                'rel_dist_bottom': rel_dist_bottom
            }

            has_text = False
            text_content = ""
            font_size = 0.0
            try:
                if shape.has_text_frame:
                    text_content = shape.text_frame.text
                    if text_content.strip():
                        has_text = True
                        try:
                            if shape.text_frame.paragraphs:
                                p = shape.text_frame.paragraphs[0]
                                if p.font.size:
                                    font_size = p.font.size.pt
                        except Exception:
                            pass
            except Exception:
                pass

            is_image = False
            image_hash = None
            image_features = None
            image_bytes = None
            try:
                if shape.shape_type == 13: # Picture
                    is_image = True
                    image_bytes = shape.image.blob
                    with Image.open(io.BytesIO(image_bytes)) as img:
                        image_hash = str(imagehash.phash(img))
                        image_features = {
                            'pHash': str(imagehash.phash(img)),
                            'dHash': str(imagehash.dhash(img)),
                            'aHash': str(imagehash.ahash(img)),
                        }
            except Exception:
                pass

            auto_shape_type = None
            try:
                if shape.shape_type == 1: # AutoShape
                    auto_shape_type = shape.auto_shape_type
            except Exception:
                pass

            # Labeled Z-order name showing layout context
            labeled_name = f"[{source.upper()}] {shape.name}"

            return {
                'path': path,
                'id': shape.shape_id,
                'name': labeled_name,
                'shape_type': int(shape.shape_type) if shape.shape_type is not None else 0,
                'auto_shape_type': int(auto_shape_type) if auto_shape_type is not None else None,
                'left': left,
                'top': top,
                'width': width,
                'height': height,
                'position': position,
                'has_text': has_text,
                'text': text_content,
                'font_size': font_size,
                'is_image': is_image,
                'image_hash': image_hash,
                'image_features': image_features,
                'image_bytes': image_bytes,
                'd_hash': image_features.get('dHash') if image_features else None,
                'a_hash': image_features.get('aHash') if image_features else None,
                'source': source
            }
        except Exception as e:
            print(f"Error parsing pptx shape metadata: {e}")
            return None

    def _clean_pptx_shapes_collection(self, shapes_container, profile, slide_w, slide_h, source='slide'):
        """
        Cleans shapes collection in-memory by deleting XML nodes.
        Runs recursively and in reverse order to protect iteration list integrity.
        """
        removed_txt = 0
        removed_img = 0
        removed_shp = 0

        # Convert container to list and iterate backwards
        shapes_list = list(shapes_container)
        for i in range(len(shapes_list) - 1, -1, -1):
            try:
                shape = shapes_list[i]
                
                # Recurse into group shapes
                if shape.shape_type == 6: # Group shape type
                    try:
                        g_txt, g_img, g_shp = self._clean_pptx_shapes_collection(shape.shapes, profile, slide_w, slide_h, source)
                        removed_txt += g_txt
                        removed_img += g_img
                        removed_shp += g_shp
                        
                        # Delete the group itself if it is now empty
                        if len(shape.shapes) == 0:
                            shape.element.getparent().remove(shape.element)
                    except Exception:
                        pass
                    continue

                meta = self._get_pptx_shape_metadata(shape, [i + 1], slide_w, slide_h, source)
                if not meta:
                    continue

                # Check match
                match_result = Matcher.matches_profile_item(meta, profile)
                if match_result and match_result.get('matched'):
                    match_type = match_result.get('match_type')
                    print(
                        f"Deleting matching shape: {shape.name} "
                        f"(Type: {shape.shape_type}, Confidence: {match_result.get('confidence', 0):.2f}, "
                        f"Reasons: {','.join(match_result.get('reasons', []))})"
                    )

                    try:
                        # Deleting shape directly from the XML document
                        shape.element.getparent().remove(shape.element)
                    except Exception as xml_err:
                        print(f"Failed to delete shape element {shape.name}: {xml_err}")

                    if match_type == 'text':
                        removed_txt += 1
                    elif match_type == 'image':
                        removed_img += 1
                    else:
                        removed_shp += 1
            except Exception as e:
                print(f"Error cleaning pptx shape {i}: {e}")

        return removed_txt, removed_img, removed_shp
