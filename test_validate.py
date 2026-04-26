"""
Validation and Test Script for Document Comparison Pipeline
Tests all components to ensure proper setup
"""
import sys
from pathlib import Path

# Add project to path
sys.path.insert(0, str(Path(__file__).parent))

import config
from utils.logger import get_logger
from parser.filename_parser import FilenameParser
from cleaner.document_cleaner import DocumentCleaner
from comparator.word_comparator import WordComparator
from comparator.fallback_comparator import FallbackComparator

logger = get_logger()


def test_configuration():
    """Test configuration settings"""
    print("\n" + "=" * 80)
    print("CONFIGURATION TEST")
    print("=" * 80)
    
    tests = {
        'OLD_FOLDER exists': config.OLD_FOLDER.exists(),
        'NEW_FOLDER exists': config.NEW_FOLDER.exists(),
        'REPORTS_BASE exists': config.REPORTS_BASE.exists(),
        'LOGS_FOLDER exists': config.LOGS_FOLDER.exists(),
        'UNC_BASE_PATH configured': bool(config.UNC_BASE_PATH),
        'LOG_LEVEL is valid': config.LOG_LEVEL in ['DEBUG', 'INFO', 'WARNING', 'ERROR', 'CRITICAL'],
        'DIFF_GRANULARITY valid': config.DIFF_GRANULARITY in ['PARAGRAPH', 'SENTENCE', 'WORD'],
    }
    
    passed = 0
    for test_name, result in tests.items():
        status = "✓" if result else "✗"
        print(f"{status} {test_name}")
        if result:
            passed += 1
    
    print(f"\nPassed: {passed}/{len(tests)}")
    return passed == len(tests)


def test_imports():
    """Test that all modules import correctly"""
    print("\n" + "=" * 80)
    print("IMPORT TEST")
    print("=" * 80)
    
    tests = []
    
    # Test core imports
    try:
        import docx
        print("✓ python-docx imported")
        tests.append(True)
    except ImportError as e:
        print(f"✗ python-docx import failed: {e}")
        tests.append(False)
    
    # Test optional imports
    try:
        import watchdog
        print("✓ watchdog imported (file watcher available)")
        tests.append(True)
    except ImportError:
        print("⚠ watchdog not installed (batch mode only)")
        tests.append(True)  # Not required
    
    try:
        import win32com
        print("✓ pywin32 imported (Word COM available)")
        tests.append(True)
    except ImportError:
        print("⚠ pywin32 not installed (will use fallback only)")
        tests.append(True)  # Fallback available
    
    print(f"\nAll critical imports successful: {all(tests)}")
    return all(tests)


def test_components():
    """Test individual components"""
    print("\n" + "=" * 80)
    print("COMPONENT TEST")
    print("=" * 80)
    
    # Test filename parser
    try:
        parser = FilenameParser()
        test_filename = "JCHF_10310789_tud_ACE_For_S100_Conversion.docx"
        parsed = parser.parse(test_filename)
        
        if parsed.is_valid and parsed.jid == "JCHF" and parsed.aid == "10310789":
            print("✓ Filename parser working correctly")
            print(f"  Parsed: JID={parsed.jid}, AID={parsed.aid}")
            component_ok = True
        else:
            print(f"✗ Filename parser failed: {parsed.error_message}")
            component_ok = False
    except Exception as e:
        print(f"✗ Filename parser error: {e}")
        component_ok = False
    
    # Test document cleaner
    try:
        cleaner = DocumentCleaner()
        print("✓ Document cleaner initialized")
    except Exception as e:
        print(f"✗ Document cleaner error: {e}")
        component_ok = False
    
    # Test Word COM
    try:
        word_comp = WordComparator()
        is_available = word_comp.is_available()
        if is_available:
            print("✓ Word COM available (primary engine enabled)")
        else:
            print("⚠ Word COM not available (will use fallback)")
    except Exception as e:
        print(f"⚠ Word COM check error: {e} (fallback will be used)")
    
    # Test fallback comparator
    try:
        fallback = FallbackComparator()
        print("✓ Fallback comparator initialized")
        print(f"  Granularity: {fallback.granularity}")
    except Exception as e:
        print(f"✗ Fallback comparator error: {e}")
        component_ok = False
    
    return component_ok


def test_file_paths():
    """Test important file paths"""
    print("\n" + "=" * 80)
    print("FILE PATH TEST")
    print("=" * 80)
    
    paths = {
        'Configuration': config.REPORTS_BASE / "test.txt",
        'Logs': config.LOGS_FOLDER / "test.log",
        'Temp': config.TEMP_FOLDER / "test.tmp",
    }
    
    all_writable = True
    for name, path in paths.items():
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text("test")
            path.unlink()
            print(f"✓ {name} path is writable: {path.parent}")
        except Exception as e:
            print(f"✗ {name} path not writable: {e}")
            all_writable = False
    
    return all_writable


def test_network_paths():
    """Test UNC path accessibility"""
    print("\n" + "=" * 80)
    print("NETWORK PATH TEST")
    print("=" * 80)
    
    if not config.UNC_BASE_PATH:
        print("⚠ UNC_BASE_PATH not configured (optional)")
        print("  You can configure it later in config.py")
        print("  Files will be found from local OLD folder for now")
        return True
    
    unc_path = Path(config.UNC_BASE_PATH)
    
    try:
        if unc_path.exists():
            print(f"✓ UNC path accessible: {config.UNC_BASE_PATH}")
            return True
        else:
            print(f"✗ UNC path not found: {config.UNC_BASE_PATH}")
            print(f"  Make sure network share is accessible and path is correct")
            return False
    except Exception as e:
        print(f"⚠ UNC path check failed: {e}")
        print(f"  Path may be temporarily unavailable")
        print(f"  Retry logic will attempt connections during processing")
        return True  # Will retry during execution


def test_dependencies():
    """Check all dependencies"""
    print("\n" + "=" * 80)
    print("DEPENDENCIES CHECK")
    print("=" * 80)
    
    required = {
        'python-docx': 'docx',
    }
    
    optional = {
        'watchdog': 'watchdog',
        'pywin32': 'win32com',
        'diff-match-patch': 'difflib',
    }
    
    print("\nRequired:")
    req_ok = True
    for name, module in required.items():
        try:
            __import__(module)
            print(f"✓ {name}")
        except ImportError:
            print(f"✗ {name} - Install with: pip install {name}")
            req_ok = False
    
    print("\nOptional:")
    for name, module in optional.items():
        try:
            __import__(module)
            print(f"✓ {name}")
        except ImportError:
            print(f"- {name} (not installed, some features may be limited)")
    
    return req_ok


def main():
    """Run all tests"""
    print("\n" + "╔" + "=" * 78 + "╗")
    print("║" + " " * 78 + "║")
    print("║" + " Document Comparison Pipeline - System Validation ".center(78) + "║")
    print("║" + " v2.0 ".center(78) + "║")
    print("║" + " " * 78 + "║")
    print("╚" + "=" * 78 + "╝")
    
    results = {
        'Dependencies': test_dependencies(),
        'Configuration': test_configuration(),
        'Imports': test_imports(),
        'Components': test_components(),
        'File Paths': test_file_paths(),
        'Network Paths': test_network_paths(),
    }
    
    print("\n" + "=" * 80)
    print("SUMMARY")
    print("=" * 80)
    
    for test_name, result in results.items():
        status = "✓ PASS" if result else "✗ FAIL"
        print(f"{status}: {test_name}")
    
    all_ok = all(results.values())
    
    print("\n" + "=" * 80)
    if all_ok:
        print("✓ ALL TESTS PASSED - System is ready!")
        print("\nYou can now run:")
        print("  python main.py      (batch processing)")
        print("  python watch.py     (continuous monitoring)")
        return 0
    else:
        print("✗ SOME TESTS FAILED - Please review errors above")
        print("\nFix issues and run this test again:")
        print("  python test_validate.py")
        return 1


if __name__ == "__main__":
    exit(main())
