"""
File watcher for automated document comparison
Monitors NEW folder and triggers comparisons when files are added/modified
"""
import time
import threading
from pathlib import Path
from typing import Callable, Optional, Set
from datetime import datetime
try:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler, FileModifiedEvent, FileCreatedEvent
    WATCHDOG_AVAILABLE = True
except ImportError:
    WATCHDOG_AVAILABLE = False

import config
from utils.logger import get_logger
from utils.file_utils import wait_for_file_stability

logger = get_logger()


class DocumentEventHandler(FileSystemEventHandler):
    """Handle file system events in the monitored folder"""
    
    def __init__(self, on_file_ready: Callable, patterns: list = None):
        """
        Initialize event handler.
        
        Args:
            on_file_ready: Callback function when file is ready for processing
            patterns: List of file patterns to match (e.g., ['*.docx'])
        """
        super().__init__()
        self.on_file_ready = on_file_ready
        self.patterns = patterns or config.WATCH_PATTERNS
        self.processing_files: Set[str] = set()
    
    def on_created(self, event):
        """Handle file creation event"""
        if event.is_directory:
            return
        
        filepath = Path(event.src_path)
        if self._matches_pattern(filepath):
            logger.info(f"File created: {filepath.name}")
            self._handle_file(filepath)
    
    def on_modified(self, event):
        """Handle file modification event"""
        if event.is_directory:
            return
        
        filepath = Path(event.src_path)
        if self._matches_pattern(filepath):
            logger.debug(f"File modified: {filepath.name}")
            self._handle_file(filepath)
    
    def _matches_pattern(self, filepath: Path) -> bool:
        """Check if file matches any pattern"""
        for pattern in self.patterns:
            if filepath.match(pattern):
                return True
        return False
    
    def _handle_file(self, filepath: Path):
        """Handle file processing"""
        if str(filepath) in self.processing_files:
            logger.debug(f"Already processing: {filepath.name}")
            return
        
        # Mark as processing
        self.processing_files.add(str(filepath))
        
        try:
            logger.info(f"Waiting for file to stabilize: {filepath.name}")
            
            # Wait for file to stabilize
            if wait_for_file_stability(filepath):
                # Wait additional delay to ensure file write is complete
                logger.debug(f"Additional wait before processing: {config.WATCH_DELAY_SECONDS}s")
                time.sleep(config.WATCH_DELAY_SECONDS)
                
                logger.info(f"File ready for processing: {filepath.name}")
                self.on_file_ready(filepath)
            else:
                logger.warning(f"File did not stabilize: {filepath.name}")
        
        except Exception as e:
            logger.error(f"Error handling file: {e}")
        
        finally:
            # Remove from processing set
            self.processing_files.discard(str(filepath))


class FileWatcher:
    """Monitor folder for document changes"""
    
    def __init__(self, watch_folder: Path = config.WATCH_FOLDER):
        """
        Initialize file watcher.
        
        Args:
            watch_folder: Folder to monitor
        """
        if not WATCHDOG_AVAILABLE:
            logger.warning("watchdog not installed - file watcher unavailable")
            logger.info("Install with: pip install watchdog")
        
        self.watch_folder = watch_folder
        self.observer = None
        self.running = False
        self.on_file_ready_callback = None
    
    def set_callback(self, callback: Callable):
        """
        Set callback function when file is ready.
        
        Args:
            callback: Function to call with filepath parameter
        """
        self.on_file_ready_callback = callback
        logger.debug(f"Callback set: {callback.__name__}")
    
    def start(self):
        """Start watching folder"""
        if not WATCHDOG_AVAILABLE:
            logger.error("Cannot start watcher: watchdog not installed")
            return False
        
        if self.running:
            logger.warning("Watcher already running")
            return True
        
        try:
            logger.info(f"Starting file watcher on: {self.watch_folder}")
            
            # Create event handler
            event_handler = DocumentEventHandler(
                on_file_ready=self._on_file_ready,
                patterns=config.WATCH_PATTERNS
            )
            
            # Create observer
            self.observer = Observer()
            self.observer.schedule(event_handler, str(self.watch_folder), recursive=True)
            self.observer.start()
            
            self.running = True
            logger.info("File watcher started successfully")
            return True
        
        except Exception as e:
            logger.error(f"Failed to start watcher: {e}")
            return False
    
    def stop(self):
        """Stop watching folder"""
        if not self.running:
            logger.debug("Watcher not running")
            return
        
        try:
            logger.info("Stopping file watcher...")
            if self.observer:
                self.observer.stop()
                self.observer.join(timeout=5)
            
            self.running = False
            logger.info("File watcher stopped")
        
        except Exception as e:
            logger.error(f"Error stopping watcher: {e}")
    
    def _on_file_ready(self, filepath: Path):
        """Internal callback when file is ready"""
        if self.on_file_ready_callback:
            try:
                self.on_file_ready_callback(filepath)
            except Exception as e:
                logger.error(f"Error in file ready callback: {e}")
        else:
            logger.warning("No callback set for file ready event")
    
    def is_running(self) -> bool:
        """Check if watcher is running"""
        return self.running


def create_watcher(watch_folder: Path = None) -> Optional[FileWatcher]:
    """
    Create and configure file watcher.
    
    Args:
        watch_folder: Folder to watch (defaults to config.WATCH_FOLDER)
    
    Returns:
        FileWatcher instance or None if watchdog not available
    """
    if not WATCHDOG_AVAILABLE:
        logger.error("watchdog package not installed")
        logger.info("Install with: pip install watchdog")
        return None
    
    watch_folder = watch_folder or config.WATCH_FOLDER
    return FileWatcher(watch_folder)
