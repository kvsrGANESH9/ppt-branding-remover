import os
import tempfile
import time
import io
import base64
import shutil
import uuid
from PIL import Image, ImageDraw, ImageFilter
import imagehash
from matcher import Matcher

try:
    import cv2  # type: ignore
    import numpy as np  # type: ignore
except Exception:  # pragma: no cover - optional dependency
    cv2 = None
    np = None

try:
    from pdf2image import convert_from_path
    PDF2IMAGE_AVAILABLE = True
except Exception:  # pragma: no cover - optional dependency
    convert_from_path = None
    PDF2IMAGE_AVAILABLE = False

try:
    import fitz  # PyMuPDF  # type: ignore
    PYMUPDF_AVAILABLE = True
except Exception:  # pragma: no cover - optional dependency
    fitz = None
    PYMUPDF_AVAILABLE = False

try:
    import pptx  # type: ignore
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE  # type: ignore
    from pptx.enum.dml import MSO_FILL_TYPE  # type: ignore
    PPTX_AVAILABLE = True
except Exception:  # pragma: no cover - optional dependency
    pptx = None
    RGBColor = None
    MSO_SHAPE = None
    MSO_FILL_TYPE = None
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
        self._owns_ppt_app = False
        self._temp_dir = self._create_work_dir()
        self.com_available = COM_AVAILABLE

    def _create_work_dir(self):
        """Creates an app-local working directory for generated PPTX and preview files."""
        base_dir = os.path.join(os.getcwd(), ".ppt_brand_remover_temp")
        try:
            os.makedirs(base_dir, exist_ok=True)
            work_dir = os.path.join(base_dir, uuid.uuid4().hex)
            os.makedirs(work_dir, exist_ok=True)
            return work_dir
        except Exception:
            return tempfile.mkdtemp(prefix="ppt_brand_remover_")

    def _init_com(self):
        """
        Initializes COM for the current thread and starts PowerPoint silently in the
        background. Idempotent within a call chain on the same thread: if an instance
        is already running (from an earlier call in this same batch), it's reused
        instead of relaunching PowerPoint - relaunching from cold is the dominant cost
        when several COM operations happen back to back (e.g. once or twice per file
        in a folder batch).
        """
        if not self.com_available or pythoncom is None or win32com is None:
            raise RuntimeError("PowerPoint COM automation is only available on Windows with pywin32 installed.")
        if self.ppt_app is not None:
            return
        pythoncom.CoInitialize()
        self._owns_ppt_app = False
        try:
            self.ppt_app = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            self.ppt_app = win32com.client.Dispatch("PowerPoint.Application")
            self._owns_ppt_app = True

        if self._owns_ppt_app:
            # Only touch visibility for an instance we launched ourselves - never
            # hide a PowerPoint window the user already had open. Presentations
            # are also always opened with WithWindow=False (see
            # _open_presentation_com), which is what actually prevents any
            # window from flashing on screen during processing.
            try:
                self.ppt_app.Visible = 0
            except Exception:
                try:
                    self.ppt_app.Visible = 1
                    self.ppt_app.WindowState = 2  # Minimized fallback, in case
                    # this PowerPoint version rejects Visible=False outright.
                except Exception:
                    pass

    def _close_com(self):
        """Cleans up COM connection."""
        if self.ppt_app:
            try:
                # Only quit an instance we launched ourselves - never quit a
                # PowerPoint the user already had running.
                if self._owns_ppt_app and self.ppt_app.Presentations.Count == 0:
                    self.ppt_app.Quit()
            except Exception:
                pass
            self.ppt_app = None
        if pythoncom is not None:
            pythoncom.CoUninitialize()

    def _create_temp_copy(self, orig_path):
        """Creates a temporary local copy of a PPTX file to bypass cloud locks or Protected View."""
        temp_name = f"temp_{uuid.uuid4().hex}.pptx"
        temp_path = os.path.join(self._temp_dir, temp_name)
        shutil.copy2(os.path.abspath(orig_path), temp_path)
        return temp_path

    def _prepare_presentation_input(self, input_path, status_callback=None):
        """
        Returns a PPTX path for downstream processing.

        PPTX files are used as-is. PDF files are converted into a temporary PPTX
        so the rest of the processor can follow the same python-pptx/COM path.
        """
        normalized_path = os.path.abspath(input_path)
        ext = os.path.splitext(normalized_path)[1].lower()

        if ext == ".pptx":
            return normalized_path
        if ext == ".pdf":
            return self._convert_pdf_to_pptx(normalized_path, status_callback)

        raise ValueError(f"Unsupported input file type: {ext or 'unknown'}")

    def _convert_pdf_to_pptx(self, pdf_path, status_callback=None):
        """Converts a PDF file to PPTX format by converting each page to an image and creating slides."""
        if not PPTX_AVAILABLE or pptx is None:
            raise RuntimeError("python-pptx is required to create PPTX files from PDFs.")
        
        if status_callback:
            status_callback("Converting PDF to PowerPoint...")
        
        try:
            pages = self._render_pdf_pages(pdf_path, dpi=150)
            
            if not pages:
                raise ValueError("No pages found in PDF")
            
            if status_callback:
                status_callback(f"Creating presentation from {len(pages)} PDF pages...")
            
            # Create a new PPTX presentation
            prs = pptx.Presentation()

            # Match the PDF page aspect ratio so pages are not stretched.
            first_w, first_h = pages[0].size
            slide_w_inches = 10
            slide_h_inches = slide_w_inches * (first_h / first_w) if first_w else 7.5
            prs.slide_width = int(slide_w_inches * 914400)
            prs.slide_height = int(slide_h_inches * 914400)
            
            # Add each PDF page as a slide
            for idx, page_image in enumerate(pages):
                if status_callback:
                    status_callback(f"Processing page {idx + 1}/{len(pages)}...")
                
                # Add blank slide
                blank_slide_layout = prs.slide_layouts[6]  # Blank layout
                slide = prs.slides.add_slide(blank_slide_layout)
                
                image_stream = io.BytesIO()
                page_image.save(image_stream, format='PNG')
                image_stream.seek(0)

                # Add image to slide (fill entire slide)
                left = top = 0
                slide.shapes.add_picture(image_stream, left, top, width=prs.slide_width, height=prs.slide_height)
            
            # Save PPTX to temporary file
            pptx_path = os.path.join(self._temp_dir, f"converted_{uuid.uuid4().hex}.pptx")
            prs.save(pptx_path)
            
            if status_callback:
                status_callback("PDF conversion complete.")
            
            return pptx_path
            
        except Exception as e:
            raise RuntimeError(f"Failed to convert PDF to PPTX: {str(e)}")

    def _render_pdf_pages(self, pdf_path, dpi=150):
        """Renders PDF pages to PIL images without requiring Poppler when PyMuPDF is available."""
        errors = []

        if PYMUPDF_AVAILABLE and fitz is not None:
            try:
                images = []
                scale = dpi / 72
                matrix = fitz.Matrix(scale, scale)
                with fitz.open(pdf_path) as doc:
                    for page in doc:
                        pix = page.get_pixmap(matrix=matrix, alpha=False)
                        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                        images.append(img)
                return images
            except Exception as e:
                errors.append(f"PyMuPDF: {e}")

        if PDF2IMAGE_AVAILABLE and convert_from_path is not None:
            try:
                return convert_from_path(pdf_path, dpi=dpi)
            except Exception as e:
                errors.append(f"pdf2image/Poppler: {e}")

        detail = "; ".join(errors)
        if detail:
            raise RuntimeError(f"Unable to render PDF pages. {detail}")
        raise RuntimeError("Unable to render PDF pages. Install PyMuPDF, or install Poppler and pdf2image.")

    def _open_presentation_com(self, path):
        """Opens a presentation in PowerPoint COM in read-only mode, without a visible window."""
        temp_ppt = self._create_temp_copy(path)
        # ReadOnly=1 to prevent editing lockouts, WithWindow=False so nothing
        # flashes on screen - Export/SaveAs work fine on a windowless presentation.
        presentation = safe_com_call(
            lambda: self.ppt_app.Presentations.Open(temp_ppt, ReadOnly=1, Untitled=0, WithWindow=False)
        )
        return temp_ppt, presentation

    def get_slide_previews(self, ppt_path, status_callback=None):
        """
        Loads slide previews using PowerPoint COM (ReadOnly), and extracts shapes metadata/hashes
        using python-pptx (direct XML parsing, no COM dependencies).
        Automatically converts PDF to PPTX if needed.
        """
        working_ppt_path = self._prepare_presentation_input(ppt_path, status_callback)
        
        # 1. Open and export slide images using PowerPoint COM
        self._init_com()
        temp_ppt, presentation = self._open_presentation_com(working_ppt_path)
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
            prs = pptx.Presentation(working_ppt_path)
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
        working_ppt_path = self._prepare_presentation_input(ppt_path)
        temp_cleaned_ppt = os.path.join(self._temp_dir, "preview_temp_cleaned.pptx")
        before_png = os.path.join(self._temp_dir, f"before_preview_{slide_index}.png")
        after_png = os.path.join(self._temp_dir, f"after_preview_{slide_index}.png")

        # 1. Render the original slide first via COM. This doubles as the "before"
        # preview image AND as a pixel-accurate background reference for patching
        # region overlays - gradients, textures and pictures all flatten correctly
        # here, unlike trying to reconstruct the background from XML fill properties.
        self._init_com()
        temp_orig_ppt, presentation_orig = self._open_presentation_com(working_ppt_path)
        try:
            slide_orig = presentation_orig.Slides.Item(slide_index)
            safe_com_call(lambda: slide_orig.Export(before_png, "PNG"))
        finally:
            if presentation_orig:
                presentation_orig.Close()
            if os.path.exists(temp_orig_ppt):
                os.remove(temp_orig_ppt)
            self._close_com()

        reference_image = None
        try:
            with Image.open(before_png) as img:
                reference_image = img.convert("RGB").copy()
        except Exception:
            reference_image = None

        # 2. Clean layouts, masters, and slides using python-pptx
        try:
            prs = pptx.Presentation(working_ppt_path)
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
            self._apply_region_overlays(target_slide, profile, slide_w, slide_h, reference_image=reference_image)

            # Save cleaned file
            prs.save(temp_cleaned_ppt)
        except Exception as e:
            print(f"Error cleaning XML slide copy: {e}")
            raise e

        # 3. Export the cleaned slide PNG using PowerPoint COM (ReadOnly)
        self._init_com()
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

    def _render_all_slides_com(self, ppt_path):
        """
        Renders every slide of a presentation to a flattened in-memory RGB image via
        PowerPoint COM in a single open/close pass. Used as a pixel-accurate background
        reference for region-overlay patching (handles gradients/textures/pictures
        uniformly, since COM export flattens the whole visual design to a bitmap).
        Returns {slide_index (1-based): PIL.Image}.

        Does not tear down the PowerPoint COM session itself (see _init_com) - when
        called repeatedly (e.g. once per file in a folder batch), the caller is
        expected to keep the session open across calls and close it once at the end,
        rather than relaunching PowerPoint for every file.
        """
        images = {}
        self._init_com()
        temp_ppt, presentation = self._open_presentation_com(ppt_path)
        try:
            total = presentation.Slides.Count
            for idx in range(1, total + 1):
                slide = presentation.Slides.Item(idx)
                png_path = os.path.join(self._temp_dir, f"bgref_{uuid.uuid4().hex}.png")
                try:
                    safe_com_call(lambda: slide.Export(png_path, "PNG"))
                    with Image.open(png_path) as img:
                        images[idx] = img.convert("RGB").copy()
                except Exception as e:
                    print(f"Error rendering background reference for slide {idx}: {e}")
                finally:
                    try:
                        if os.path.exists(png_path):
                            os.remove(png_path)
                    except Exception:
                        pass
        finally:
            if presentation:
                try:
                    presentation.Close()
                except Exception:
                    pass
            if os.path.exists(temp_ppt):
                os.remove(temp_ppt)
        return images

    def _atomic_finalize(self, temp_path, final_path):
        """
        Moves a fully-written temp file into place as `final_path` in one step, so a
        folder watched/consumed by another tool (e.g. a downstream automation reading
        files as they land) never sees a partially-written or in-progress file.
        """
        if os.path.exists(final_path):
            try:
                os.remove(final_path)
            except Exception:
                pass
        shutil.move(temp_path, final_path)

    def _convert_pptx_to_pdf_com(self, pptx_path, pdf_path):
        """
        Exports a PPTX to PDF using PowerPoint COM, silently and with no visible window.
        Does not tear down the COM session itself - see _render_all_slides_com.
        """
        self._init_com()
        temp_ppt, presentation = self._open_presentation_com(pptx_path)
        try:
            safe_com_call(lambda: presentation.SaveAs(pdf_path, 32))  # 32 = ppSaveAsPDF
        finally:
            if presentation:
                try:
                    presentation.Close()
                except Exception:
                    pass
            if os.path.exists(temp_ppt):
                os.remove(temp_ppt)

    def bulk_process_folder(self, input_folder, output_folder, profile, status_callback=None, progress_callback=None):
        """
        Cleans all presentations in the folder entirely inside python-pptx (100% COM-free,
        lightning-fast, immune to Protected View locks).

        Each file is fully handled - PDF-to-PPTX conversion (if needed), then white-label
        cleaning, then save - before moving on to the next file, rather than converting
        every PDF in the folder up front and only then starting to clean any of them.
        """
        all_files = [
            f for f in os.listdir(input_folder)
            if not f.startswith('~$') and f.lower().endswith(('.pptx', '.pdf'))
        ]
        total_files = len(all_files)

        if total_files == 0:
            if status_callback:
                status_callback("No PowerPoint files (.pptx) or PDF files found in the selected folder.")
            return [], []

        if not os.path.exists(output_folder):
            os.makedirs(output_folder)

        log_lines = []
        report_data = []

        # Open PowerPoint once (if this batch will need it at all) and keep it
        # running for every file, instead of relaunching it per file/per
        # operation - relaunching PowerPoint from cold is the dominant cost when
        # processing a folder, far more than the actual cleaning work.
        needs_com = self.com_available and (
            bool(profile.get("region_overlays"))
            or any(f.lower().endswith(".pdf") for f in all_files)
        )
        com_session_open = False
        if needs_com:
            try:
                self._init_com()
                com_session_open = True
            except Exception as e:
                print(f"Could not start a shared PowerPoint session for this batch: {e}")

        try:
            self._bulk_process_files(
                all_files, input_folder, output_folder, profile,
                log_lines, report_data, status_callback, progress_callback
            )
        finally:
            if com_session_open:
                self._close_com()

        # Write log file and report CSV. All per-file outputs are already saved at
        # this point, so a failure here (e.g. output_folder became inaccessible
        # because another tool watching it moved/removed it) must not discard the
        # results of a batch that otherwise completed successfully.
        try:
            log_path = os.path.join(output_folder, "processing_log.txt")
            with open(log_path, "w", encoding="utf-8") as f:
                f.write("\n".join(log_lines))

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
        except Exception as e:
            print(f"Could not write processing_log.txt/report.csv to {output_folder}: {e}")
            if status_callback:
                status_callback(f"Warning: could not write log/report to {output_folder}: {e}")

        if status_callback:
            status_callback(f"Finished processing {len(all_files)} files. Saved to: {output_folder}")

        return log_lines, report_data

    def _bulk_process_files(self, all_files, input_folder, output_folder, profile,
                             log_lines, report_data, status_callback, progress_callback):
        total_files = len(all_files)
        for idx, filename in enumerate(all_files):
            source_path = os.path.join(input_folder, filename)
            is_pdf_origin = filename.lower().endswith(".pdf")
            # Files that started as PDF are converted back to PDF after cleaning,
            # so the saved output matches the format they came in as. Only the
            # final PDF (not the intermediate cleaned PPTX) is kept.
            will_output_pdf = is_pdf_origin and self.com_available
            output_name = f"{os.path.splitext(filename)[0]}_cleaned.{'pdf' if will_output_pdf else 'pptx'}"
            out_file_path = os.path.join(output_folder, output_name)

            if status_callback:
                status_callback(f"Processing ({idx+1}/{total_files}): {filename}...")

            status = "Success"
            txt_removed = 0
            img_removed = 0
            shp_removed = 0
            slides_processed = 0

            try:
                if is_pdf_origin and status_callback:
                    status_callback(f"Converting PDF to PPTX: {filename}...")
                in_file_path = self._prepare_presentation_input(source_path, status_callback)

                # If the profile uses raw region overlays (freehand-selected areas,
                # not real shapes), render every slide once via COM up front to use
                # as a pixel-accurate background reference when patching those
                # regions - without it, gradients/textures fall back to a flat
                # guessed color and leave a visible mismatched patch.
                reference_images = {}
                if profile.get("region_overlays") and self.com_available:
                    try:
                        if status_callback:
                            status_callback(f"Rendering background reference for {filename}...")
                        reference_images = self._render_all_slides_com(in_file_path)
                    except Exception as e:
                        print(f"Could not render background reference for {filename}: {e}")
                        reference_images = {}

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
                for slide_num, prs_slide in enumerate(prs.slides, start=1):
                    t_txt, t_img, t_shp = self._clean_pptx_shapes_collection(prs_slide.shapes, profile, slide_w, slide_h, 'slide')
                    txt_removed += t_txt
                    img_removed += t_img
                    shp_removed += t_shp
                    img_removed += self._apply_region_overlays(
                        prs_slide, profile, slide_w, slide_h,
                        reference_image=reference_images.get(slide_num)
                    )

                if will_output_pdf:
                    temp_cleaned_pptx = os.path.join(self._temp_dir, f"cleaned_{uuid.uuid4().hex}.pptx")
                    prs.save(temp_cleaned_pptx)
                    try:
                        if status_callback:
                            status_callback(f"Converting cleaned presentation back to PDF: {filename}...")
                        temp_pdf = os.path.join(self._temp_dir, f"cleaned_{uuid.uuid4().hex}.pdf")
                        self._convert_pptx_to_pdf_com(temp_cleaned_pptx, temp_pdf)
                        self._atomic_finalize(temp_pdf, out_file_path)
                    except Exception as e:
                        print(f"Could not convert cleaned presentation back to PDF for {filename}, saving as PPTX instead: {e}")
                        out_file_path = os.path.join(output_folder, f"{os.path.splitext(filename)[0]}_cleaned.pptx")
                        self._atomic_finalize(temp_cleaned_pptx, out_file_path)
                        status = "Success (PDF export failed, saved as PPTX)"
                    finally:
                        try:
                            if os.path.exists(temp_cleaned_pptx):
                                os.remove(temp_cleaned_pptx)
                        except Exception:
                            pass
                else:
                    # Save to a temp path first, then move it into the destination
                    # folder in one atomic step - if another tool is watching that
                    # folder (e.g. a downstream automation picking files up as they
                    # appear), it will never see a partially-written file.
                    temp_pptx = os.path.join(self._temp_dir, f"cleaned_{uuid.uuid4().hex}.pptx")
                    prs.save(temp_pptx)
                    self._atomic_finalize(temp_pptx, out_file_path)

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

    # --- Private python-pptx Helpers ---

    def _decode_region_template(self, region):
        """Decodes the reference patch image saved with a region, if present."""
        b64 = region.get("template_image_b64")
        if not b64:
            return None
        try:
            return Image.open(io.BytesIO(base64.b64decode(b64))).convert("RGB")
        except Exception:
            return None

    @staticmethod
    def _boxes_overlap(box_a, box_b, min_overlap_fraction=0.3):
        ax1, ay1, ax2, ay2 = box_a
        bx1, by1, bx2, by2 = box_b
        ix1, iy1 = max(ax1, bx1), max(ay1, by1)
        ix2, iy2 = min(ax2, bx2), min(ay2, by2)
        if ix2 <= ix1 or iy2 <= iy1:
            return False
        inter = (ix2 - ix1) * (iy2 - iy1)
        area_a = max(1, (ax2 - ax1) * (ay2 - ay1))
        area_b = max(1, (bx2 - bx1) * (by2 - by1))
        return inter / min(area_a, area_b) > min_overlap_fraction

    # How much smaller/larger than the originally trained size to also try when
    # searching a slide - the same logo can legitimately render a bit differently
    # sized across different slide layouts (denser vs. sparser content, different
    # placeholder sizing), and a single fixed-scale template match misses those.
    _REGION_SEARCH_SCALES = (0.85, 1.0, 1.15)

    def _find_region_occurrences(self, reference_image, template_image, region, threshold=0.68):
        """
        Scans the *entire* reference_image for spots visually similar to template_image,
        so a trained logo/watermark is found and removed wherever it actually appears on
        a slide, not only at the exact position it was originally trained at, and not only
        at the exact size it happened to be trained at (a few nearby scales are tried too).

        Matching is done on full color (not grayscale): two decorative graphics can
        share the same silhouette/luminance pattern (e.g. an angular corner accent
        reused across slide themes in different colors) while being visually distinct
        elements - grayscale-only matching treats those as the same thing and produces
        false positives. A mean-color sanity check on top of the shape correlation
        guards against that.

        Returns a list of (left, top, right, bottom) pixel boxes, highest-confidence
        matches first, with overlapping duplicates suppressed (including across the
        different scales tried). Returns None (distinct from an empty list) when the
        template is too close to a flat solid color for normalized cross-correlation
        to be meaningful - callers should treat that as "couldn't search" rather than
        "confirmed absent" and fall back accordingly.
        """
        if cv2 is None or np is None or reference_image is None or template_image is None:
            return None
        try:
            img_w, img_h = reference_image.size
            base_w = max(4, int(float(region.get("rel_width", 0)) * img_w))
            base_h = max(4, int(float(region.get("rel_height", 0)) * img_h))
            if base_w >= img_w or base_h >= img_h:
                return None

            base_arr = np.array(template_image.resize((base_w, base_h), Image.Resampling.LANCZOS))
            if float(np.std(cv2.cvtColor(base_arr, cv2.COLOR_RGB2GRAY))) < 8.0:
                # Near-uniform color template - normalized cross-correlation is
                # degenerate here (matches almost everywhere or nowhere at random).
                return None

            ref_arr = np.array(reference_image)
            all_candidates = []  # (score, x, y, w, h)
            for scale in self._REGION_SEARCH_SCALES:
                w = max(4, int(base_w * scale))
                h = max(4, int(base_h * scale))
                if w >= img_w or h >= img_h:
                    continue
                tmpl_arr = np.array(template_image.resize((w, h), Image.Resampling.LANCZOS))
                result = cv2.matchTemplate(ref_arr, tmpl_arr, cv2.TM_CCOEFF_NORMED)
                ys, xs = np.where(result >= threshold)
                for y, x in zip(ys, xs):
                    all_candidates.append((float(result[y, x]), int(x), int(y), w, h))

            tmpl_mean_color = base_arr.reshape(-1, 3).mean(axis=0)
            all_candidates.sort(reverse=True)

            kept = []
            for _score, x, y, w, h in all_candidates:
                box = (x, y, x + w, y + h)
                if any(self._boxes_overlap(box, k) for k in kept):
                    continue
                # Reject matches whose actual average color is far from the
                # template's - catches same-shape-different-color false positives
                # that color-aware TM_CCOEFF_NORMED alone can still let through.
                candidate_patch = ref_arr[y:y + h, x:x + w]
                if candidate_patch.size == 0:
                    continue
                candidate_mean_color = candidate_patch.reshape(-1, 3).mean(axis=0)
                color_dist = float(np.linalg.norm(candidate_mean_color - tmpl_mean_color))
                if color_dist > 60.0:
                    continue
                kept.append(box)
            return kept
        except Exception as e:
            print(f"Error searching slide for region occurrences: {e}")
            return None

    def _apply_region_overlays(self, prs_slide, profile, slide_w, slide_h, reference_image=None):
        """
        Covers trained raster regions (logos/watermarks baked into the background
        image rather than being real shapes) with background-matched patches.

        When a template image was saved with the region and a `reference_image` (a
        flattened COM-rendered snapshot of this slide) is available, the whole slide
        is searched for visually similar spots and every match is patched - so a
        watermark repeated or shifted elsewhere on the slide still gets removed, not
        just the one instance at the exact trained position. Older profiles (no saved
        template) or environments without PowerPoint COM fall back to re-applying the
        single trained rectangle, same as before.

        `reference_image` also doubles as the background source for patching - it
        works regardless of whether the design uses a gradient, texture, picture, or
        vector fill, unlike guessing from XML fill properties.
        """
        regions = profile.get("region_overlays", []) or []
        if not regions:
            return 0

        added = 0
        for region in regions:
            try:
                template_image = self._decode_region_template(region)
                boxes_pt = []  # (left_pt, top_pt, width_pt, height_pt)

                if reference_image is not None and template_image is not None:
                    img_w, img_h = reference_image.size
                    threshold = float(region.get("match_similarity", 0.68))
                    occurrences = self._find_region_occurrences(
                        reference_image, template_image, region, threshold
                    )
                    if occurrences is not None:
                        if not occurrences:
                            # Search ran successfully and confirmed this logo/text
                            # isn't present on this slide - nothing to remove.
                            continue
                        for (x1, y1, x2, y2) in occurrences:
                            boxes_pt.append((
                                (x1 / img_w) * slide_w,
                                (y1 / img_h) * slide_h,
                                ((x2 - x1) / img_w) * slide_w,
                                ((y2 - y1) / img_h) * slide_h,
                            ))
                    # occurrences is None: search was unreliable (e.g. near-solid-color
                    # template) - fall through to the fixed trained position below.

                if not boxes_pt:
                    # No template/reference available - fall back to the fixed
                    # trained position so older profiles keep working.
                    left = float(region.get("rel_left", 0)) * slide_w
                    top = float(region.get("rel_top", 0)) * slide_h
                    width = float(region.get("rel_width", 0)) * slide_w
                    height = float(region.get("rel_height", 0)) * slide_h
                    if width > 0 and height > 0:
                        boxes_pt.append((left, top, width, height))

                for (left, top, width, height) in boxes_pt:
                    if width <= 0 or height <= 0:
                        continue
                    instance_region = dict(region)
                    instance_region["rel_left"] = left / slide_w if slide_w else 0
                    instance_region["rel_top"] = top / slide_h if slide_h else 0
                    instance_region["rel_width"] = width / slide_w if slide_w else 0
                    instance_region["rel_height"] = height / slide_h if slide_h else 0

                    patch_stream = self._create_region_background_patch(
                        prs_slide, instance_region, slide_w, slide_h, reference_image=reference_image
                    )
                    if patch_stream:
                        prs_slide.shapes.add_picture(
                            patch_stream,
                            int(left * 12700),
                            int(top * 12700),
                            int(width * 12700),
                            int(height * 12700),
                        )
                        added += 1
                        continue

                    sampled_rgb = self._sample_region_background_color(
                        prs_slide, instance_region, slide_w, slide_h, reference_image=reference_image
                    )
                    if sampled_rgb is None:
                        sampled_rgb = self._get_effective_background_solid_color(prs_slide)
                    if sampled_rgb is None:
                        print(
                            "Warning: could not determine a background color/image for region "
                            f"'{region.get('name', '')}'; falling back to white, which may not blend in."
                        )
                        sampled_rgb = (255, 255, 255)
                    if MSO_SHAPE is None or RGBColor is None:
                        continue
                    rgb = RGBColor(*sampled_rgb)
                    cover = prs_slide.shapes.add_shape(
                        MSO_SHAPE.RECTANGLE,
                        int(left * 12700),
                        int(top * 12700),
                        int(width * 12700),
                        int(height * 12700),
                    )
                    cover.fill.solid()
                    cover.fill.fore_color.rgb = rgb
                    cover.line.color.rgb = rgb
                    added += 1
            except Exception as e:
                print(f"Error applying region removal patch: {e}")

        return added

    def _find_background_picture(self, prs_slide):
        """
        Finds the largest picture behind a slide, usually the rendered PDF page image
        or a full-bleed template background. Many templates place this picture on the
        slide LAYOUT or MASTER rather than the slide itself, so all three are checked.
        """
        candidates = list(prs_slide.shapes)
        try:
            candidates += list(prs_slide.slide_layout.shapes)
        except Exception:
            pass
        try:
            candidates += list(prs_slide.slide_layout.slide_master.shapes)
        except Exception:
            pass

        best_shape = None
        best_area = 0
        for shape in candidates:
            try:
                if shape.shape_type != 13:
                    continue
                area = int(shape.width or 0) * int(shape.height or 0)
                if area > best_area:
                    best_shape = shape
                    best_area = area
            except Exception:
                continue
        return best_shape

    def _get_effective_background_solid_color(self, prs_slide):
        """Reads the slide/layout/master's solid background fill color, if any."""
        if MSO_FILL_TYPE is None:
            return None
        holders = [prs_slide]
        try:
            holders.append(prs_slide.slide_layout)
            holders.append(prs_slide.slide_layout.slide_master)
        except Exception:
            pass

        for holder in holders:
            try:
                fill = holder.background.fill
                if fill.type == MSO_FILL_TYPE.SOLID:
                    rgb = fill.fore_color.rgb
                    return (rgb[0], rgb[1], rgb[2])
            except Exception:
                continue
        return None

    def _region_pixel_box(self, image, region, bg_shape=None, slide_w=None, slide_h=None):
        """
        Maps a region's slide-relative fraction onto the background picture's own pixel
        space, accounting for the picture not necessarily starting at (0,0) or covering
        the full slide.
        """
        bg_left_pt, bg_top_pt, bg_width_pt, bg_height_pt = 0.0, 0.0, slide_w or 1.0, slide_h or 1.0
        if bg_shape is not None:
            try:
                w = (bg_shape.width or 0) / 12700
                h = (bg_shape.height or 0) / 12700
                if w > 0 and h > 0:
                    bg_left_pt = (bg_shape.left or 0) / 12700
                    bg_top_pt = (bg_shape.top or 0) / 12700
                    bg_width_pt = w
                    bg_height_pt = h
            except Exception:
                pass

        region_left_pt = float(region.get("rel_left", 0)) * (slide_w or bg_width_pt)
        region_top_pt = float(region.get("rel_top", 0)) * (slide_h or bg_height_pt)
        region_width_pt = float(region.get("rel_width", 0)) * (slide_w or bg_width_pt)
        region_height_pt = float(region.get("rel_height", 0)) * (slide_h or bg_height_pt)

        rel_left_in_bg = (region_left_pt - bg_left_pt) / bg_width_pt if bg_width_pt else 0.0
        rel_top_in_bg = (region_top_pt - bg_top_pt) / bg_height_pt if bg_height_pt else 0.0
        rel_right_in_bg = (region_left_pt + region_width_pt - bg_left_pt) / bg_width_pt if bg_width_pt else 0.0
        rel_bottom_in_bg = (region_top_pt + region_height_pt - bg_top_pt) / bg_height_pt if bg_height_pt else 0.0

        left = max(0, min(image.width, int(rel_left_in_bg * image.width)))
        top = max(0, min(image.height, int(rel_top_in_bg * image.height)))
        right = max(left + 1, min(image.width, int(rel_right_in_bg * image.width)))
        bottom = max(top + 1, min(image.height, int(rel_bottom_in_bg * image.height)))
        return left, top, right, bottom

    def _create_region_background_patch(self, prs_slide, region, slide_w=None, slide_h=None, reference_image=None):
        try:
            if reference_image is not None:
                box = self._region_pixel_box(reference_image, region, None, slide_w, slide_h)
                patch = self._inpaint_region(reference_image, box)
            else:
                bg_shape = self._find_background_picture(prs_slide)
                if bg_shape is None:
                    return None
                with Image.open(io.BytesIO(bg_shape.image.blob)) as img:
                    image = img.convert("RGB")
                    box = self._region_pixel_box(image, region, bg_shape, slide_w, slide_h)
                    patch = self._inpaint_region(image, box)

            stream = io.BytesIO()
            patch.save(stream, format="PNG")
            stream.seek(0)
            return stream
        except Exception as e:
            print(f"Error creating region background patch: {e}")
            return None

    def _build_foreground_mask(self, src_rgb, inner):
        """
        Builds a mask covering only the foreground logo/text pixels inside `inner`,
        not the whole rectangle - so background gradients, ribbons, and decorative
        graphics that happen to fall within the trained box (a user's drag rarely
        traces the glyph exactly) are left completely untouched. Foreground pixels
        are identified as anything whose color is far from the colors sampled in a
        ring immediately surrounding the box (a robust background estimate even
        across gradients, since multiple sample points are compared, not just one
        average). Returns None if nothing foreground-like is detected.
        """
        h, w = src_rgb.shape[:2]
        x1, y1, x2, y2 = inner
        x1, y1 = max(0, x1), max(0, y1)
        x2, y2 = min(w, x2), min(h, y2)
        if x2 <= x1 or y2 <= y1:
            return None

        ring = 6
        bx1, by1 = max(0, x1 - ring), max(0, y1 - ring)
        bx2, by2 = min(w, x2 + ring), min(h, y2 + ring)

        border_pixels = []
        y_step = max(1, (by2 - by1) // 24)
        x_step = max(1, (bx2 - bx1) // 24)
        for yy in range(by1, by2, y_step):
            border_pixels.append(src_rgb[yy, bx1])
            border_pixels.append(src_rgb[yy, bx2 - 1])
        for xx in range(bx1, bx2, x_step):
            border_pixels.append(src_rgb[by1, xx])
            border_pixels.append(src_rgb[by2 - 1, xx])
        if not border_pixels:
            return None
        border_arr = np.array(border_pixels, dtype=np.float32)

        region = src_rgb[y1:y2, x1:x2].astype(np.float32)
        flat = region.reshape(-1, 3)

        dists = np.full(flat.shape[0], np.inf, dtype=np.float32)
        chunk = 2000
        for i in range(0, border_arr.shape[0], chunk):
            sub = border_arr[i:i + chunk]
            d = np.linalg.norm(flat[:, None, :] - sub[None, :, :], axis=2).min(axis=1)
            dists = np.minimum(dists, d)

        threshold = 38.0
        fg = (dists > threshold).reshape(y2 - y1, x2 - x1).astype(np.uint8) * 255
        if not fg.any():
            return None

        kernel = np.ones((3, 3), np.uint8)
        fg = cv2.morphologyEx(fg, cv2.MORPH_CLOSE, kernel, iterations=2)
        fg = cv2.morphologyEx(fg, cv2.MORPH_OPEN, kernel, iterations=1)
        fg = cv2.dilate(fg, kernel, iterations=1)
        if not fg.any():
            return None

        mask = np.zeros((h, w), dtype=np.uint8)
        mask[y1:y2, x1:x2] = fg
        return mask

    def _inpaint_region(self, image, box):
        left, top, right, bottom = box
        width = max(1, right - left)
        height = max(1, bottom - top)
        pad = max(12, min(80, int(max(width, height) * 0.75)))

        exp_left = max(0, left - pad)
        exp_top = max(0, top - pad)
        exp_right = min(image.width, right + pad)
        exp_bottom = min(image.height, bottom + pad)
        expanded = image.crop((exp_left, exp_top, exp_right, exp_bottom))
        inner = (left - exp_left, top - exp_top, right - exp_left, bottom - exp_top)

        if cv2 is not None and np is not None:
            try:
                src = np.array(expanded)
                mask = self._build_foreground_mask(src, inner)
                if mask is None:
                    # Nothing foreground-like detected inside the trained box -
                    # leave the original background pixels completely untouched
                    # rather than blanking a region that may just be decoration.
                    return expanded.crop(inner)
                result = cv2.inpaint(src, mask, 5, cv2.INPAINT_TELEA)
                return Image.fromarray(result).crop(inner)
            except Exception:
                pass

        border_color = self._median_border_color(expanded, inner)
        filled = expanded.copy()
        draw = ImageDraw.Draw(filled)
        draw.rectangle(inner, fill=border_color)
        blur_radius = max(6, int(min(width, height) * 0.2))
        smoothed = filled.filter(ImageFilter.GaussianBlur(radius=blur_radius))
        patch = smoothed.crop(inner)
        return patch.resize((width, height), Image.Resampling.LANCZOS)

    def _median_border_color(self, image, inner):
        pixels = []
        x1, y1, x2, y2 = inner
        sample_gap = max(1, min(image.width, image.height) // 80)

        for x in range(max(0, x1 - 4), min(image.width, x2 + 4), sample_gap):
            for y in (max(0, y1 - 4), min(image.height - 1, y2 + 4)):
                pixels.append(image.getpixel((x, y)))
        for y in range(max(0, y1 - 4), min(image.height, y2 + 4), sample_gap):
            for x in (max(0, x1 - 4), min(image.width - 1, x2 + 4)):
                pixels.append(image.getpixel((x, y)))

        if not pixels:
            return (255, 255, 255)

        channels = list(zip(*pixels))
        return tuple(int(sorted(channel)[len(channel) // 2]) for channel in channels)

    def _sample_region_background_color(self, prs_slide, region, slide_w=None, slide_h=None, reference_image=None):
        try:
            if reference_image is not None:
                box = self._region_pixel_box(reference_image, region, None, slide_w, slide_h)
                return self._median_border_color(reference_image, box)
            bg_shape = self._find_background_picture(prs_slide)
            if bg_shape is None:
                return None
            with Image.open(io.BytesIO(bg_shape.image.blob)) as img:
                image = img.convert("RGB")
                box = self._region_pixel_box(image, region, bg_shape, slide_w, slide_h)
                return self._median_border_color(image, box)
        except Exception:
            return None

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

    def _shape_has_visible_fill(self, shape):
        """True if the shape has its own solid/gradient/picture/pattern fill worth preserving."""
        if MSO_FILL_TYPE is None:
            return False
        try:
            fill_type = shape.fill.type
        except Exception:
            return False
        if fill_type is None or fill_type == MSO_FILL_TYPE.BACKGROUND:
            return False
        return True

    def _clear_shape_text(self, shape):
        """Removes visible text from a shape while leaving the shape and its fill intact."""
        if not shape.has_text_frame:
            return
        shape.text_frame.text = ""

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

                    if match_type == 'text' and self._shape_has_visible_fill(shape):
                        # This text lives inside a shape that also carries a real
                        # background fill (e.g. a colored footer bar). Deleting the
                        # whole shape would remove that fill too, so only strip the
                        # text and leave the shape (and its color) in place.
                        print(
                            f"Clearing text on matching shape (keeping fill): {shape.name} "
                            f"(Confidence: {match_result.get('confidence', 0):.2f}, "
                            f"Reasons: {','.join(match_result.get('reasons', []))})"
                        )
                        try:
                            self._clear_shape_text(shape)
                        except Exception as xml_err:
                            print(f"Failed to clear text on shape {shape.name}: {xml_err}")
                        removed_txt += 1
                        continue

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
