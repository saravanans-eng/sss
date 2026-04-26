"""
Microsoft Word COM comparator - Primary comparison engine using Word's Compare method
"""
from pathlib import Path
from typing import Tuple, Dict, Optional
import time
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
            
            try:
                logger.debug(f"Opening revised document: {new_file}")
                
                # Open revised document
                revised_doc = self.word_app.Documents.Open(new_file)
                
                try:
                    logger.debug("Executing Compare method...")
                    
                    # Execute comparison
                    # Word.Compare(OriginalDocument, RevisedDocument, Destination, Granularity, CompareTarget, ...)
                    # Constants: wdGranularityCharLevel=2, wdGranularityWordLevel=1
                    # CompareTarget: wdCompareTargetCurrent=0, wdCompareTargetNew=1, wdCompareTargetRevising=2
                    
                    original_doc.Compare(
                        revised_doc,
                        DestinationDocument=original_doc,
                        Granularity=2  # wdGranularityCharLevel = 2
                    )
                    
                    logger.info("Comparison completed successfully")
                    
                    # Save comparison document
                    logger.debug(f"Saving comparison document: {output_file}")
                    output_path.parent.mkdir(parents=True, exist_ok=True)
                    original_doc.SaveAs(output_file)
                    
                    # Generate PDF if possible
                    pdf_path = output_path.with_suffix('.pdf')
                    html_path = output_path.with_suffix('.html')
                    
                    try:
                        logger.debug(f"Exporting to PDF: {pdf_path}")
                        # SaveAs with format 17 = PDF
                        original_doc.SaveAs(str(pdf_path), FileFormat=17)
                        logger.info(f"PDF saved: {pdf_path.name}")
                    except Exception as e:
                        logger.warning(f"Could not export to PDF: {e}")
                    
                    try:
                        logger.debug(f"Exporting to HTML: {html_path}")
                        # SaveAs with format 8 = HTML
                        original_doc.SaveAs(str(html_path), FileFormat=8)
                        logger.info(f"HTML saved: {html_path.name}")
                    except Exception as e:
                        logger.warning(f"Could not export to HTML: {e}")
                    
                    metadata = {
                        'comparison_docx': output_path.name,
                        'comparison_pdf': pdf_path.name if pdf_path.exists() else None,
                        'comparison_html': html_path.name if html_path.exists() else None,
                        'method': 'Word COM',
                        'tracked_changes': True
                    }
                    
                    return True, metadata, None
                
                finally:
                    # Close revised document
                    try:
                        revised_doc.Close(SaveChanges=False)
                    except Exception as e:
                        logger.debug(f"Error closing revised document: {e}")
            
            finally:
                # Close original document
                try:
                    original_doc.Close(SaveChanges=True)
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
