"""
HTML report generation for individual comparisons
"""
from typing import Dict, Any
from datetime import datetime
import config
from utils.logger import get_logger

logger = get_logger()


class HtmlReportGenerator:
    """Generate HTML reports for comparisons"""
    
    def __init__(self):
        """Initialize report generator"""
        pass
    
    def generate_report(
        self,
        filename: str,
        comparison_stats: Dict[str, Any],
        quality_score: float,
        comparison_file: str,
        metadata: Dict[str, Any],
        dashboard_link: str = "../../index.html"
    ) -> str:
        """
        Generate HTML report for a comparison.
        
        Args:
            filename: Original filename
            comparison_stats: Statistics dict with deletions, insertions, etc
            quality_score: Quality score (0-100)
            comparison_file: Path to comparison DOCX file
            metadata: Metadata about the comparison (method, etc)
            dashboard_link: Relative link back to main dashboard
        
        Returns:
            HTML content as string
        """
        deleted = comparison_stats.get('deletions', 0)
        inserted = comparison_stats.get('insertions', 0)
        unchanged = comparison_stats.get('unchanged', 0)
        total_changes = deleted + inserted
        total_paragraphs = deleted + inserted + unchanged
        
        quality_level = "High" if quality_score >= 80 else "Medium" if quality_score >= 50 else "Low"
        quality_class = f"quality-{quality_level.lower()}"
        
        method = metadata.get('method', 'Unknown')
        tracked_changes = metadata.get('tracked_changes', False)
        view_hint = ""
        if tracked_changes:
            view_hint = (
                "If insert/delete marks are not visible in DOCX, open in Microsoft Word and set "
                "Review -> Tracking -> Display for Review = All Markup."
            )
        
        html_content = f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>Document Comparison Report - {filename}</title>
    <style>
        body {{
            font-family: 'Segoe UI', Arial, sans-serif;
            margin: 20px;
            background: #f5f5f5;
        }}
        .container {{
            max-width: 1000px;
            margin: auto;
            background: white;
            padding: 20px;
            border-radius: 10px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }}
        .header {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 20px;
            margin-bottom: 20px;
            border-radius: 8px;
        }}
        .header h2 {{
            margin: 0 0 10px 0;
        }}
        .method-badge {{
            display: inline-block;
            background: rgba(255,255,255,0.3);
            padding: 5px 10px;
            border-radius: 3px;
            font-size: 12px;
            margin-top: 10px;
        }}
        .tracked-changes {{
            color: #4CAF50;
            font-weight: bold;
        }}
        .summary-cards {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 15px;
            margin: 20px 0;
        }}
        .card {{
            background: white;
            padding: 15px;
            border-radius: 8px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.1);
            text-align: center;
            border-top: 3px solid;
        }}
        .card-deletions {{ border-top-color: #dc3545; }}
        .card-insertions {{ border-top-color: #0066cc; }}
        .card-unchanged {{ border-top-color: #28a745; }}
        .card-quality {{ border-top-color: #ffc107; }}
        .card-number {{
            font-size: 32px;
            font-weight: bold;
            margin: 10px 0;
        }}
        .card-deletions .card-number {{ color: #dc3545; }}
        .card-insertions .card-number {{ color: #0066cc; }}
        .card-unchanged .card-number {{ color: #28a745; }}
        .quality-badge {{
            display: inline-block;
            padding: 5px 12px;
            border-radius: 20px;
            font-size: 14px;
            font-weight: bold;
            margin-top: 10px;
        }}
        .quality-high {{
            background: #28a745;
            color: white;
        }}
        .quality-medium {{
            background: #ffc107;
            color: #333;
        }}
        .quality-low {{
            background: #dc3545;
            color: white;
        }}
        .info-box {{
            background: #e7f3ff;
            padding: 15px;
            margin: 15px 0;
            border-radius: 4px;
            border-left: 4px solid #2196F3;
        }}
        .button {{
            background-color: #28a745;
            color: white;
            padding: 10px 20px;
            text-decoration: none;
            border-radius: 5px;
            display: inline-block;
            margin: 5px;
            border: none;
            cursor: pointer;
        }}
        .button:hover {{
            background-color: #218838;
        }}
        .button-back {{
            background-color: #2196F3;
        }}
        .button-back:hover {{
            background-color: #0b7dda;
        }}
        hr {{
            margin: 20px 0;
            border: 0;
            border-top: 1px solid #dee2e6;
        }}
        .file-info {{
            background: #f8f9fa;
            padding: 10px;
            margin: 10px 0;
            border-radius: 4px;
            font-family: monospace;
            font-size: 12px;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h2>📄 Document Comparison Report</h2>
            <p><strong>File:</strong> {filename}</p>
            <p><strong>Comparison Date:</strong> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
            <div class="method-badge">
                Method: {method}
                {"- Tracked Changes ✓" if tracked_changes else ""}
            </div>
        </div>
        
        <div class="summary-cards">
            <div class="card card-deletions">
                <h3>📉 Deletions</h3>
                <div class="card-number">{deleted}</div>
                <div>items removed</div>
                <small>({(deleted / total_paragraphs * 100) if total_paragraphs > 0 else 0:.1f}%)</small>
            </div>
            <div class="card card-insertions">
                <h3>📈 Insertions</h3>
                <div class="card-number">{inserted}</div>
                <div>items added</div>
                <small>({(inserted / total_paragraphs * 100) if total_paragraphs > 0 else 0:.1f}%)</small>
            </div>
            <div class="card card-unchanged">
                <h3>✅ Unchanged</h3>
                <div class="card-number">{unchanged}</div>
                <div>items unchanged</div>
                <small>({(unchanged / total_paragraphs * 100) if total_paragraphs > 0 else 0:.1f}%)</small>
            </div>
            <div class="card card-quality">
                <h3>⭐ Quality Score</h3>
                <div class="card-number">{quality_score:.0f}%</div>
                <div class="quality-badge quality-{quality_level.lower()}">{quality_level} Quality</div>
            </div>
        </div>
        
        <div class="info-box">
            <strong>📊 Detailed Statistics:</strong><br>
            • Total Changes: {total_changes}<br>
            • Total Items Analyzed: {total_paragraphs}<br>
            • Change Rate: {((total_changes / total_paragraphs) * 100) if total_paragraphs > 0 else 0:.1f}%<br>
            • Deletion Rate: {(deleted / total_changes * 100) if total_changes > 0 else 0:.1f}% of changes<br>
            • Insertion Rate: {(inserted / total_changes * 100) if total_changes > 0 else 0:.1f}% of changes
        </div>

        {f'<div class="info-box"><strong>👁️ Tracked Changes View:</strong><br>• {view_hint}</div>' if view_hint else ''}
        
        <div class="file-info">
            <strong>📁 Comparison Files:</strong><br>
            • DOCX: <strong>{comparison_file}</strong><br>
            • Method: {method}
        </div>
        
        <hr>
        
        <div style="text-align: center; margin-top: 30px;">
            <a href="{comparison_file}" class="button" download>📥 Download Comparison DOCX</a>
            <a href="{dashboard_link}" class="button button-back">📊 Back to Dashboard</a>
            <button onclick="window.print()" class="button button-back">🖨️ Print Report</button>
        </div>
    </div>
</body>
</html>"""
        
        return html_content
