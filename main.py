"""
Main orchestrator for the Document Comparison Pipeline
Manages the entire comparison workflow with multi-engine support
"""
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from datetime import datetime
import webbrowser
import config
from utils.logger import get_logger
from utils.file_utils import get_file_size_kb, wait_for_file_stability, cleanup_temp_files
from parser.filename_parser import FilenameParser, validate_filename
from cleaner.document_cleaner import DocumentCleaner
from comparator.word_comparator import WordComparator
from comparator.fallback_comparator import FallbackComparator
from reporting.html_report import HtmlReportGenerator
from reporting.dashboard import DashboardGenerator

logger = get_logger()


class ComparisonPipeline:
    """Main orchestrator for document comparison"""
    
    def __init__(self):
        """Initialize pipeline"""
        self.filename_parser = FilenameParser()
        self.document_cleaner = DocumentCleaner()
        self.word_comparator = WordComparator() if config.USE_WORD_COM else None
        self.fallback_comparator = FallbackComparator() if config.USE_FALLBACK else None
        self.html_generator = HtmlReportGenerator()
        self.dashboard_generator = DashboardGenerator()
        
        # Check Word availability
        if self.word_comparator and not self.word_comparator.is_available():
            logger.warning("Word COM not available, will use fallback")
            if not self.fallback_comparator:
                logger.error("No fallback comparator available!")
        
        self.results: List[Dict] = []

    def _find_original_in_old_folder(self, jid: str, aid: str) -> Optional[Path]:
        """Find original file in OLD folder using strict and normalized AID variants."""
        aid_variants = [aid]
        trimmed_aid = aid.rstrip('0')

        if trimmed_aid and trimmed_aid != aid:
            aid_variants.append(trimmed_aid)

        old_files = [
            path for path in config.OLD_FOLDER.glob("*.docx")
            if not path.name.startswith("~$")
        ]

        # Prefer exact prefix match (e.g., JCHF_10310700* or JCHF_103107*)
        for candidate_aid in aid_variants:
            expected_prefix = f"{jid}_{candidate_aid}".upper()
            for old_file in old_files:
                if old_file.stem.upper().startswith(expected_prefix):
                    return old_file

        # Fallback to loose containment in case naming contains extra tokens.
        jid_upper = jid.upper()
        for candidate_aid in aid_variants:
            for old_file in old_files:
                stem_upper = old_file.stem.upper()
                if jid_upper in stem_upper and candidate_aid in stem_upper:
                    return old_file

        return None
    
    def compare_file(self, new_file_path: Path) -> Tuple[bool, Dict]:
        """
        Compare a NEW file with its original from UNC path.
        
        Args:
            new_file_path: Path to file in NEW folder
        
        Returns:
            Tuple of (success, result_dict)
        """
        result = {
            'status': 'error',
            'original_file': new_file_path.name,
            'date': datetime.now().strftime(config.REPORT_TIMESTAMP_FORMAT),
            'size_kb': 0,
            'quality_score': 0,
            'method': None,
            'jid': None,
            'aid': None,
            'error': None
        }
        
        try:
            logger.info(f"Processing: {new_file_path.name}")
            
            # 1. Wait for file to be stable
            if not wait_for_file_stability(new_file_path):
                error = f"File did not stabilize: {new_file_path.name}"
                logger.error(error)
                result['error'] = error
                self.results.append(result)
                return False, result
            
            # 2. Parse filename to extract JID/AID
            parsed = self.filename_parser.parse(new_file_path.name)
            result['jid'] = parsed.jid
            result['aid'] = parsed.aid
            
            if not parsed.is_valid:
                result['status'] = 'missing'
                result['error'] = parsed.error_message
                logger.warning(f"Invalid filename format: {parsed.error_message}")
                self.results.append(result)
                return False, result
            
            logger.info(f"Parsed: JID={parsed.jid}, AID={parsed.aid}")
            
            # 3. Map original file from UNC path or fallback to OLD folder
            original_path = None
            
            # Try UNC path first if configured
            if config.UNC_BASE_PATH:
                unc_path = Path(self.filename_parser.build_unc_path(parsed.jid, parsed.aid))
                logger.debug(f"Looking for original in UNC: {unc_path}")
                
                if unc_path.exists():
                    original_path = unc_path
                    logger.info(f"Found original file from UNC: {unc_path.name}")
                else:
                    logger.warning(f"Original file not found in UNC: {unc_path}")
            else:
                logger.debug("UNC_BASE_PATH not configured, will check local OLD folder")
            
            # Fallback to local OLD folder if UNC not found
            if not original_path:
                # Try to find original in OLD folder (supports trimmed trailing-zero AID)
                original_path = self._find_original_in_old_folder(parsed.jid, parsed.aid)
                if original_path:
                    logger.info(f"Found original file in local OLD folder: {original_path.name}")
            
            if not original_path:
                result['status'] = 'missing'
                error_msg = "Original file not found (UNC not configured and not in OLD folder)"
                result['error'] = error_msg
                logger.warning(error_msg)
                self.results.append(result)
                return False, result
            
            # 4. Create output directory structure: reports/<JID>/<AID>/
            output_dir = config.REPORTS_BASE / parsed.jid / parsed.aid
            output_dir.mkdir(parents=True, exist_ok=True)
            
            timestamp = datetime.now().strftime(config.TIMESTAMP_FORMAT)
            comparison_docx = output_dir / f"comparison_{timestamp}.docx"
            
            logger.debug(f"Output directory: {output_dir}")
            
            # 5. Try Word COM comparison first
            success = False
            metadata = {}
            error = None
            
            if config.USE_WORD_COM and self.word_comparator:
                logger.info("Attempting Word COM comparison (primary engine)...")
                success, metadata, error = self.word_comparator.compare(
                    original_path, new_file_path, comparison_docx
                )
                
                if success:
                    result['method'] = metadata.get('method', 'Word COM')
                    logger.info("✓ Word COM comparison successful")
                else:
                    logger.warning(f"Word COM failed: {error}")
            
            # 6. Fallback to Python difflib if needed
            if not success and config.USE_FALLBACK and self.fallback_comparator:
                logger.info("Falling back to Python difflib comparison...")
                success, metadata, error = self.fallback_comparator.compare(
                    original_path, new_file_path, comparison_docx
                )
                
                if success:
                    result['method'] = metadata.get('method', 'Python Fallback')
                    logger.info("✓ Fallback comparison successful")
                else:
                    logger.error(f"Fallback comparison failed: {error}")
            
            if not success:
                result['error'] = error
                self.results.append(result)
                return False, result
            
            # 7. Calculate quality score
            # (In real implementation, parse comparison document to count changes)
            quality_score = 85  # Placeholder
            result['quality_score'] = quality_score
            result['status'] = 'success'
            result['report_name'] = f"report_{parsed.jid}_{parsed.aid}_{timestamp}.html"
            result['report_path'] = str(Path(parsed.jid) / parsed.aid / result['report_name']).replace('\\', '/')
            result['size_kb'] = get_file_size_kb(comparison_docx)

            # Generate a readable DOCX copy for download with explicit insert/delete styling.
            readable_docx = output_dir / f"readable_comparison_{timestamp}.docx"
            readable_success, readable_metadata, readable_error = self.fallback_comparator.generate_readable_copy(
                original_path,
                new_file_path,
                readable_docx
            )

            comparison_download_file = readable_docx.name if readable_success else comparison_docx.name
            if readable_success:
                logger.info(f"Readable download DOCX saved: {readable_docx.name}")
                result['download_docx'] = readable_docx.name
            else:
                logger.warning(f"Readable download DOCX could not be generated: {readable_error}")
                result['download_docx'] = comparison_docx.name
            
            # 8. Generate HTML report
            html_report_path = output_dir / result['report_name']
            comparison_stats = {
                'deletions': int(metadata.get('deletions', 0) or 0),
                'insertions': int(metadata.get('insertions', 0) or 0),
                'unchanged': int(metadata.get('unchanged', 0) or 0)
            }

            html_content = self.html_generator.generate_report(
                filename=new_file_path.name,
                comparison_stats=comparison_stats,
                quality_score=quality_score,
                comparison_file=comparison_download_file,
                metadata=metadata,
                dashboard_link="../../index.html"
            )
            
            html_report_path.write_text(html_content, encoding='utf-8')
            logger.info(f"HTML report saved: {html_report_path.name}")
            
            self.results.append(result)
            return True, result
        
        except Exception as e:
            logger.error(f"Error processing file: {e}")
            import traceback
            logger.debug(traceback.format_exc())
            result['error'] = str(e)
            result['status'] = 'error'
            self.results.append(result)
            return False, result
    
    def process_folder(self, new_folder: Path = None) -> Tuple[int, int]:
        """
        Process all files in NEW folder.
        
        Args:
            new_folder: Folder to process (defaults to config.NEW_FOLDER)
        
        Returns:
            Tuple of (successful, failed)
        """
        new_folder = new_folder or config.NEW_FOLDER
        
        logger.info("=" * 80)
        logger.info("Starting Document Comparison Pipeline")
        logger.info("=" * 80)
        logger.info(f"Processing folder: {new_folder}")
        
        # Get all DOCX files
        docx_files = list(new_folder.glob("*.docx"))
        docx_files = [f for f in docx_files if not f.name.startswith("~$")]
        
        logger.info(f"Found {len(docx_files)} DOCX file(s)")
        
        successful = 0
        failed = 0
        
        for idx, file_path in enumerate(docx_files, 1):
            logger.info(f"\n[{idx}/{len(docx_files)}] Processing file...")
            
            success, result = self.compare_file(file_path)
            
            if success:
                successful += 1
                logger.info(f"✓ Completed: {result.get('method', 'Unknown')} method")
            else:
                failed += 1
                logger.warning(f"✗ Failed: {result.get('error', 'Unknown error')}")
        
        return successful, failed
    
    def generate_dashboard(self) -> Path:
        """
        Generate main dashboard HTML.
        
        Returns:
            Path to dashboard HTML file
        """
        logger.info("Generating dashboard...")
        
        dashboard_html = self.dashboard_generator.generate_dashboard(self.results)
        
        dashboard_path = config.REPORTS_BASE / "index.html"
        dashboard_path.write_text(dashboard_html, encoding='utf-8')
        
        logger.info(f"Dashboard saved: {dashboard_path}")
        
        return dashboard_path
    
    def open_dashboard(self, dashboard_path: Path):
        """
        Open dashboard in default browser.
        
        Args:
            dashboard_path: Path to dashboard HTML file
        """
        try:
            url = f"file:///{dashboard_path.absolute()}".replace("\\", "/")
            webbrowser.open(url)
            logger.info("Dashboard opened in browser")
        except Exception as e:
            logger.warning(f"Could not open browser: {e}")
            logger.info(f"Manual open: {dashboard_path}")
    
    def cleanup(self):
        """Clean up temporary files"""
        if config.AUTO_CLEANUP_TEMP:
            logger.info("Cleaning up temporary files...")
            deleted = cleanup_temp_files(config.TEMP_FOLDER, config.KEEP_TEMP_FILES_DAYS)
            logger.info(f"Deleted {deleted} temporary file(s)")
    
    def print_summary(self, successful: int, failed: int):
        """Print execution summary"""
        logger.info("\n" + "=" * 80)
        logger.info("EXECUTION SUMMARY")
        logger.info("=" * 80)
        logger.info(f"Successfully compared: {successful}")
        logger.info(f"Failed/Missing: {failed}")
        logger.info(f"Total: {len(self.results)}")
        
        # Quality statistics
        success_results = [r for r in self.results if r['status'] == 'success']
        if success_results:
            avg_quality = sum(r['quality_score'] for r in success_results) / len(success_results)
            logger.info(f"Average Quality Score: {avg_quality:.1f}%")
        
        # Method statistics
        methods = {}
        for r in success_results:
            method = r.get('method', 'Unknown')
            methods[method] = methods.get(method, 0) + 1
        
        if methods:
            logger.info("Comparison Methods Used:")
            for method, count in methods.items():
                logger.info(f"  - {method}: {count}")
        
        logger.info("=" * 80)


def main():
    """Main entry point"""
    try:
        pipeline = ComparisonPipeline()
        
        # Process all files
        successful, failed = pipeline.process_folder()
        
        # Generate dashboard
        dashboard_path = pipeline.generate_dashboard()
        
        # Print summary
        pipeline.print_summary(successful, failed)
        
        # Open dashboard
        logger.info("\nOpening dashboard...")
        pipeline.open_dashboard(dashboard_path)
        
        # Cleanup
        pipeline.cleanup()
        
        logger.info("Pipeline completed!")
        return 0
    
    except Exception as e:
        logger.critical(f"Fatal error: {e}")
        import traceback
        logger.debug(traceback.format_exc())
        return 1


if __name__ == "__main__":
    exit(main())
