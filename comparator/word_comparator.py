"""
Microsoft Word COM comparator - Primary comparison engine using Word's Compare method
"""
from pathlib import Path
from typing import Tuple, Dict, Optional
import re
import zipfile
import config
from utils.logger import get_logger

logger = get_logger()


class WordComparator:
    """Use Microsoft Word's built-in comparison via COM"""
    
    def __init__(self, timeout: int = config.WORD_TIMEOUT_SECONDS, visible: bool = config.WORD_VISIBLE):
        """
        Initialize Word COM interface.
        
        Args:
            timeout: Timeout in seconds for Word operations
            visible: Whether to show Word window
        """
        self.timeout = timeout
        self.visible = visible
        self.word_app = None
    
    def compare(
        self,
        old_path: Path,
        new_path: Path,
        output_path: Path
    ) -> Tuple[bool, Dict[str, any], Optional[str]]:
        """
        Compare two documents using Microsoft Word COM.
        
        Args:
            old_path: Path to original document
            new_path: Path to revised document
            output_path: Path to save comparison document
        
        Returns:
            Tuple of (success, metadata, error_message)
            metadata includes: comparison_docx, comparison_pdf, comparison_html
        """
        try:
            logger.info("Attempting Word COM comparison...")
            
            # Check if files exist
            if not old_path.exists():
                error = f"Old document not found: {old_path}"
                logger.error(error)
                return False, {}, error
            
            if not new_path.exists():
                error = f"New document not found: {new_path}"
                logger.error(error)
                return False, {}, error
            
            # Try to import and initialize Word
            try:
                import win32com.client
            except ImportError:
                error = "win32com.client not available - Word COM not available"
                logger.warning(error)
                return False, {}, error
            
            # Create Word application instance
            logger.debug("Initializing Word COM application...")
            self.word_app = win32com.client.Dispatch("Word.Application")
            self.word_app.Visible = self.visible
            
            # Convert paths to strings and make absolute
            old_file = str(old_path.absolute())
            new_file = str(new_path.absolute())
            output_file = str(output_path.absolute())
            
            logger.debug(f"Opening original document: {old_file}")
            
            # Open original document
            original_doc = self.word_app.Documents.Open(old_file)
            comparison_doc = None
            revised_doc = None
            
            try:
                logger.debug(f"Opening revised document: {new_file}")
                revised_doc = self.word_app.Documents.Open(new_file)

                logger.debug("Executing Compare method...")
                
                # Prefer Application.CompareDocuments for broader COM compatibility.
                try:
                    comparison_doc = self.word_app.CompareDocuments(original_doc, revised_doc)
                except Exception:
                    # Fallback to document-level compare on older/different Office builds.
                    original_doc.Compare(new_file)
                    comparison_doc = self.word_app.ActiveDocument

                logger.info("Comparison completed successfully")
                
                # Save comparison document using the most compatible Word save path available.
                logger.debug(f"Saving comparison document: {output_file}")
                output_path.parent.mkdir(parents=True, exist_ok=True)
                save_attempts = [
                    ("SaveAs2", lambda: comparison_doc.SaveAs2(output_file, FileFormat=16)),
                    ("SaveAs", lambda: comparison_doc.SaveAs(output_file)),
                    ("SaveCopyAs", lambda: comparison_doc.SaveCopyAs(output_file)),
                ]
                save_error = None
                for save_name, save_action in save_attempts:
                    try:
                        save_action()
                        logger.debug(f"Saved comparison document with {save_name}")
                        save_error = None
                        break
                    except Exception as e:
                        save_error = e
                        logger.warning(f"{save_name} failed: {e}")
                if save_error:
                    raise save_error

                # Read the saved DOCX XML to count tracked changes without COM iteration.
                deletions, insertions = self._count_revision_tags(output_path)
                logger.info(
                    f"Word revisions detected - Insertions: {insertions}, Deletions: {deletions}"
                )
                
                # Generate PDF if possible
                pdf_path = output_path.with_suffix('.pdf')
                
                try:
                    logger.debug(f"Exporting to PDF: {pdf_path}")
                    comparison_doc.ExportAsFixedFormat(str(pdf_path), 17)
                    logger.info(f"PDF saved: {pdf_path.name}")
                except Exception as e:
                    logger.warning(f"Could not export to PDF: {e}")
                
                metadata = {
                    'comparison_docx': output_path.name,
                    'comparison_pdf': pdf_path.name if pdf_path.exists() else None,
                    'comparison_html': None,
                    'method': 'Word COM',
                    'tracked_changes': True,
                    'insertions': insertions,
                    'deletions': deletions,
                    'unchanged': 0,
                    'other_revisions': 0
                }
                
                return True, metadata, None
            finally:
                # Close comparison document
                try:
                    if comparison_doc:
                        comparison_doc.Close(SaveChanges=False)
                except Exception as e:
                    logger.debug(f"Error closing comparison document: {e}")

                # Close revised document
                try:
                    if revised_doc:
                        revised_doc.Close(SaveChanges=False)
                except Exception as e:
                    logger.debug(f"Error closing revised document: {e}")

                # Close original document
                try:
                    original_doc.Close(SaveChanges=False)
                except Exception as e:
                    logger.debug(f"Error closing original document: {e}")
        
        except Exception as e:
            logger.error(f"Word COM comparison failed: {e}")
            import traceback
            logger.debug(traceback.format_exc())
            return False, {}, str(e)
        
        finally:
            # Quit Word application
            try:
                if self.word_app:
                    self.word_app.Quit()
                    logger.debug("Word application closed")
            except Exception as e:
                logger.debug(f"Error closing Word: {e}")

    def _count_revision_tags(self, docx_path: Path) -> Tuple[int, int]:
        """Count insertion and deletion tags in a saved DOCX file."""
        insertions = 0
        deletions = 0

        try:
            with zipfile.ZipFile(docx_path, 'r') as archive:
                document_xml = archive.read('word/document.xml').decode('utf-8', errors='ignore')
                insertions = len(re.findall(r'<w:ins\b', document_xml))
                deletions = len(re.findall(r'<w:del\b', document_xml))
        except Exception as e:
            logger.debug(f"Could not count revision tags from DOCX XML: {e}")

        return deletions, insertions
    
    def is_available(self) -> bool:
        """Check if Word COM is available on this system"""
        try:
            import win32com.client
            # Try to dispatch Word
            app = win32com.client.Dispatch("Word.Application")
            app.Quit()
            logger.info("Word COM is available")
            return True
        except Exception as e:
            logger.warning(f"Word COM not available: {e}")
            return False
