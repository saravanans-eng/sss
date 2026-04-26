"""
File Watcher - Automated Document Comparison
Monitors NEW folder and automatically triggers comparisons
"""
import time
import signal
import sys
from pathlib import Path
import config
from utils.logger import get_logger
from watcher import create_watcher, FileWatcher
from main import ComparisonPipeline

logger = get_logger()

# Global pipeline and watcher instances
pipeline = None
file_watcher = None


def setup_signal_handlers():
    """Setup handlers for graceful shutdown"""
    def signal_handler(signum, frame):
        logger.info("\nShutting down file watcher...")
        if file_watcher:
            file_watcher.stop()
        logger.info("Watcher stopped. Goodbye!")
        sys.exit(0)
    
    signal.signal(signal.SIGINT, signal_handler)
    signal.signal(signal.SIGTERM, signal_handler)


def on_file_ready(filepath: Path):
    """Callback when file is ready for processing"""
    logger.info(f"✓ File ready: {filepath.name}")
    
    try:
        # Process the file
        success, result = pipeline.compare_file(filepath)
        
        if success:
            logger.info(f"✅ Comparison completed: {result.get('method', 'Unknown')}")
            logger.info(f"   Quality Score: {result.get('quality_score', 0):.0f}%")
            logger.info(f"   Status: {result['status']}")
        else:
            logger.error(f"❌ Comparison failed: {result.get('error', 'Unknown')}")
    
    except Exception as e:
        logger.error(f"Error processing file: {e}")
    
    # Regenerate dashboard with updated results
    try:
        dashboard_path = pipeline.generate_dashboard()
        logger.debug(f"Dashboard updated: {dashboard_path}")
    except Exception as e:
        logger.warning(f"Could not update dashboard: {e}")


def main():
    """Main watcher entry point"""
    global pipeline, file_watcher
    
    logger.info("=" * 80)
    logger.info("📁 Document Comparison File Watcher")
    logger.info("=" * 80)
    logger.info(f"Version: {config.APP_VERSION}")
    logger.info(f"Watch Folder: {config.WATCH_FOLDER}")
    logger.info(f"File Delay: {config.WATCH_DELAY_SECONDS}s")
    logger.info(f"Patterns: {', '.join(config.WATCH_PATTERNS)}")
    logger.info("")
    
    # Setup signal handlers for graceful shutdown
    setup_signal_handlers()
    
    # Create pipeline
    logger.info("Initializing comparison pipeline...")
    pipeline = ComparisonPipeline()
    
    # Check Word availability
    if config.USE_WORD_COM:
        if pipeline.word_comparator and pipeline.word_comparator.is_available():
            logger.info("✓ Word COM available (primary engine)")
        else:
            logger.warning("⚠ Word COM not available, will use fallback")
    
    if config.USE_FALLBACK:
        logger.info(f"✓ Python fallback available ({config.DIFF_GRANULARITY}-level diff)")
    
    # Create and start file watcher
    logger.info("\nStarting file watcher...")
    file_watcher = create_watcher(config.WATCH_FOLDER)
    
    if not file_watcher:
        logger.error("Could not create file watcher (watchdog not installed?)")
        logger.info("Install: pip install watchdog")
        return 1
    
    # Set callback
    file_watcher.set_callback(on_file_ready)
    
    # Start watching
    if not file_watcher.start():
        logger.error("Could not start file watcher")
        return 1
    
    logger.info("✓ File watcher started successfully")
    logger.info("")
    logger.info("=" * 80)
    logger.info("Watching for new documents...")
    logger.info("Press Ctrl+C to stop")
    logger.info("=" * 80)
    logger.info("")
    
    # Keep running
    try:
        while True:
            time.sleep(1)
    
    except KeyboardInterrupt:
        logger.info("\nShutting down...")
        file_watcher.stop()
        logger.info("✓ Watcher stopped")
        
        # Generate final dashboard
        try:
            dashboard_path = pipeline.generate_dashboard()
            logger.info(f"Final dashboard: {dashboard_path}")
        except Exception as e:
            logger.warning(f"Could not generate final dashboard: {e}")
        
        return 0
    
    except Exception as e:
        logger.critical(f"Fatal error: {e}")
        import traceback
        logger.debug(traceback.format_exc())
        return 1


if __name__ == "__main__":
    exit(main())
