"""
HTML dashboard generation for all comparisons
"""
from typing import List, Dict, Any
from datetime import datetime
import config
from utils.logger import get_logger

logger = get_logger()


class DashboardGenerator:
    """Generate interactive HTML dashboard for all comparisons"""
    
    def __init__(self):
        """Initialize dashboard generator"""
        pass
    
    def generate_dashboard(self, results: List[Dict[str, Any]]) -> str:
        """
        Generate main dashboard HTML.
        
        Args:
            results: List of comparison result dicts
        
        Returns:
            HTML content as string
        """
        report_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        total = len(results)
        success = sum(1 for r in results if r['status'] == 'success')
        missing = sum(1 for r in results if r['status'] == 'missing')
        errors = sum(1 for r in results if r['status'] == 'error')
        
        # Calculate overall quality score
        quality_scores = [r['quality_score'] for r in results if r['status'] == 'success' and 'quality_score' in r]
        avg_quality = sum(quality_scores) / len(quality_scores) if quality_scores else 0
        overall_quality = "High" if avg_quality >= 80 else "Medium" if avg_quality >= 50 else "Low"
        
        # Build table rows
        table_rows = ""
        for result in results:
            if result['status'] == 'success':
                quality_score = result.get('quality_score', 0)
                quality_level = "High" if quality_score >= 80 else "Medium" if quality_score >= 50 else "Low"
                quality_display = f'<span class="quality-badge quality-{quality_level.lower()}">{quality_score:.0f}%</span>'
                report_link = result.get('report_path') or result.get('report_name', '')
                actions = f'<a href="{report_link}" class="view-link" target="_blank">🔍 View Report</a>'
                status_text = '<span style="color: #28a745;">✓ Completed</span>'
                method = result.get('method', 'Unknown')
            elif result['status'] == 'missing':
                quality_display = '<span style="color: #999;">N/A</span>'
                actions = '<span class="missing">⚠️ Missing in OLD Folder</span>'
                status_text = '<span class="missing">Missing</span>'
                method = 'N/A'
            else:
                quality_display = '<span style="color: #999;">N/A</span>'
                actions = '<span class="missing">❌ Error</span>'
                status_text = '<span class="missing">Error</span>'
                method = 'N/A'
            
            table_rows += f"""
            <tr>
                <td>{result.get('original_file', 'N/A')[:60]}</td>
                <td>{result.get('jid', '-')}</td>
                <td>{result.get('aid', '-')}</td>
                <td>{result.get('date', 'N/A')}</td>
                <td>{result.get('size_kb', 0)}</td>
                <td>{method}</td>
                <td>{quality_display}</td>
                <td>{status_text}</td>
                <td>{actions}</td>
            </tr>"""
        
        html_content = f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>Document Comparison Dashboard</title>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{ 
            font-family: 'Segoe UI', Arial, sans-serif; 
            margin: 20px; 
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); 
            min-height: 100vh; 
        }}
        .dashboard {{ max-width: 1600px; margin: 0 auto; }}
        .header {{ 
            background: white; 
            padding: 30px; 
            border-radius: 10px; 
            margin-bottom: 20px; 
            box-shadow: 0 4px 6px rgba(0,0,0,0.1); 
        }}
        h1 {{ color: #333; margin-bottom: 10px; }}
        .report-date {{ color: #666; margin-bottom: 20px; }}
        .controls {{
            display: flex;
            gap: 15px;
            margin-bottom: 20px;
            flex-wrap: wrap;
            align-items: center;
        }}
        .filter-group {{
            display: flex;
            gap: 10px;
            align-items: center;
        }}
        select, input {{
            padding: 8px 12px;
            border: 1px solid #ddd;
            border-radius: 4px;
            font-size: 14px;
        }}
        select:focus, input:focus {{
            outline: none;
            border-color: #667eea;
            box-shadow: 0 0 5px rgba(102, 126, 234, 0.3);
        }}
        .summary-cards {{ 
            display: grid; 
            grid-template-columns: repeat(auto-fit, minmax(250px, 1fr)); 
            gap: 20px; 
            margin-bottom: 30px; 
        }}
        .card {{ 
            background: white; 
            padding: 20px; 
            border-radius: 10px; 
            box-shadow: 0 2px 4px rgba(0,0,0,0.1); 
            text-align: center; 
        }}
        .card h3 {{ color: #666; font-size: 14px; margin-bottom: 10px; }}
        .card .number {{ font-size: 36px; font-weight: bold; }}
        .card.success .number {{ color: #28a745; }}
        .card.missing .number {{ color: #dc3545; }}
        .card.quality .number {{ color: #17a2b8; }}
        .card.method .number {{ color: #667eea; }}
        
        .table-container {{
            background: white;
            border-radius: 10px;
            overflow: hidden;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
        }}
        
        table {{ 
            width: 100%; 
            border-collapse: collapse;
        }}
        th {{ 
            background-color: #4CAF50; 
            color: white; 
            padding: 15px; 
            text-align: left;
            font-size: 13px;
            font-weight: 600;
        }}
        td {{ 
            padding: 12px 15px; 
            border-bottom: 1px solid #ddd; 
            font-size: 13px;
        }}
        tr:hover {{ background-color: #f5f5f5; }}
        tr:last-child td {{ border-bottom: none; }}
        
        .view-link {{ 
            background-color: #2196F3; 
            color: white; 
            padding: 6px 12px; 
            text-decoration: none; 
            border-radius: 3px; 
            font-size: 12px; 
            display: inline-block;
            cursor: pointer;
            transition: background-color 0.3s;
        }}
        .view-link:hover {{ background-color: #0b7dda; }}
        
        .missing {{ color: #dc3545; font-weight: bold; }}
        
        .quality-badge {{ 
            display: inline-block; 
            padding: 4px 8px; 
            border-radius: 3px; 
            font-size: 11px; 
            font-weight: bold; 
        }}
        .quality-high {{ background: #28a745; color: white; }}
        .quality-medium {{ background: #ffc107; color: #333; }}
        .quality-low {{ background: #dc3545; color: white; }}
        
        .refresh-btn {{ 
            background-color: #2196F3; 
            color: white; 
            padding: 10px 20px; 
            border: none; 
            border-radius: 5px; 
            cursor: pointer;
            font-size: 14px;
            transition: background-color 0.3s;
        }}
        .refresh-btn:hover {{ background-color: #0b7dda; }}
        
        .footer {{ 
            text-align: center; 
            margin-top: 30px; 
            color: white; 
            padding: 20px;
            background: rgba(0,0,0,0.1);
            border-radius: 10px;
        }}
        
        .note-info {{ 
            background: #e3f2fd; 
            padding: 12px; 
            border-radius: 5px; 
            margin-bottom: 20px; 
            color: #1976d2;
            border-left: 4px solid #1976d2;
        }}
        
        .pagination {{
            display: flex;
            justify-content: center;
            gap: 5px;
            margin: 20px 0;
            padding: 20px;
            background: white;
            border-radius: 8px;
        }}
        
        .pagination a, .pagination span {{
            padding: 8px 12px;
            border: 1px solid #ddd;
            border-radius: 4px;
            cursor: pointer;
            text-decoration: none;
            color: #667eea;
        }}
        
        .pagination a:hover {{
            background: #f5f5f5;
        }}
        
        .pagination .active {{
            background: #667eea;
            color: white;
            border-color: #667eea;
        }}
    </style>
    <script>
        function refreshDashboard() {{ location.reload(); }}
        
        function filterTable() {{
            const filterStatus = document.getElementById('filterStatus').value;
            const filterQuality = document.getElementById('filterQuality').value;
            const searchText = document.getElementById('searchText').value.toLowerCase();
            
            const rows = document.querySelectorAll('tbody tr');
            let visibleCount = 0;
            
            rows.forEach(row => {{
                let show = true;
                
                // Status filter
                if (filterStatus !== 'all') {{
                    const status = row.cells[7].innerText.toLowerCase();
                    if (!status.includes(filterStatus)) show = false;
                }}
                
                // Quality filter
                if (filterQuality !== 'all' && show) {{
                    const quality = row.cells[6].innerText.toLowerCase();
                    if (!quality.includes(filterQuality)) show = false;
                }}
                
                // Search filter
                if (searchText && show) {{
                    const text = row.innerText.toLowerCase();
                    if (!text.includes(searchText)) show = false;
                }}
                
                row.style.display = show ? '' : 'none';
                if (show) visibleCount++;
            }});
            
            document.getElementById('resultCount').innerText = `Showing {{visibleCount}} of {{rows.length}} results`;
        }}
        
        // Filter on input
        document.addEventListener('DOMContentLoaded', function() {{
            document.getElementById('filterStatus').addEventListener('change', filterTable);
            document.getElementById('filterQuality').addEventListener('change', filterTable);
            document.getElementById('searchText').addEventListener('keyup', filterTable);
        }});
    </script>
</head>
<body>
    <div class="dashboard">
        <div class="header">
            <h1>📊 Document Comparison Dashboard</h1>
            <div class="report-date">Generated: {report_time}</div>
            <button class="refresh-btn" onclick="refreshDashboard()">🔄 Refresh Dashboard</button>
        </div>
        
        <div class="note-info">
            <strong>🧹 Document Processing Applied:</strong><br>
            • Coversheet content removed • Hyperlinks unlinked • Character styles stripped • Formatting markers cleaned
        </div>
        
        <div class="summary-cards">
            <div class="card success"><h3>Total Processed</h3><div class="number">{total}</div></div>
            <div class="card success"><h3>Successfully Compared</h3><div class="number">{success}</div></div>
            <div class="card missing"><h3>Issues</h3><div class="number">{missing + errors}</div></div>
            <div class="card quality"><h3>Overall Quality</h3><div class="number">{avg_quality:.1f}%</div></div>
            <div class="card method"><h3>Methods Used</h3><div class="number">Multi-Engine</div></div>
        </div>
        
        <div class="table-container">
            <div style="padding: 15px; background: #f8f9fa; border-bottom: 1px solid #ddd;">
                <div class="controls">
                    <div class="filter-group">
                        <label for="filterStatus" style="font-weight: 500;">Status:</label>
                        <select id="filterStatus" style="min-width: 120px;">
                            <option value="all">All</option>
                            <option value="completed">Completed</option>
                            <option value="missing">Missing</option>
                            <option value="error">Error</option>
                        </select>
                    </div>
                    
                    <div class="filter-group">
                        <label for="filterQuality" style="font-weight: 500;">Quality:</label>
                        <select id="filterQuality" style="min-width: 120px;">
                            <option value="all">All</option>
                            <option value="high">High</option>
                            <option value="medium">Medium</option>
                            <option value="low">Low</option>
                        </select>
                    </div>
                    
                    <div class="filter-group" style="flex-grow: 1;">
                        <label for="searchText" style="font-weight: 500;">Search:</label>
                        <input type="text" id="searchText" placeholder="Search by filename, JID, or AID..." style="flex-grow: 1;">
                    </div>
                </div>
                <div id="resultCount" style="font-size: 12px; color: #666; margin-top: 10px;">
                    Showing all results
                </div>
            </div>
            
            <table>
                <thead>
                    <tr>
                        <th>File Name</th>
                        <th>JID</th>
                        <th>AID</th>
                        <th>Date</th>
                        <th>Size (KB)</th>
                        <th>Method</th>
                        <th>Quality</th>
                        <th>Status</th>
                        <th>Action</th>
                    </tr>
                </thead>
                <tbody>
                    {table_rows}
                </tbody>
            </table>
        </div>
        
        <div class="footer">
            <p>✅ Click "View Report" to see detailed statistics and download the comparison document</p>
            <p>📊 Quality Score: Higher scores indicate fewer changes (fewer edits = higher quality)</p>
            <p>🔄 Multi-engine comparison: Word COM (primary) with Python difflib (fallback)</p>
            <p style="margin-top: 15px; font-size: 12px; opacity: 0.8;">
                Dashboard Auto-Update: Last refreshed {datetime.now().strftime('%H:%M:%S')}
            </p>
        </div>
    </div>
</body>
</html>"""
        
        return html_content
