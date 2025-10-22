"""
Static site generator for SharePoint downloads.
Converts ASPX pages to standalone HTML with working image references.
"""

import re
import os
from pathlib import Path
from typing import Dict, List, Set
from urllib.parse import urlparse, unquote


class SharePointStaticGenerator:
    def __init__(self, download_dir: Path, output_dir: Path):
        self.download_dir = download_dir
        self.output_dir = output_dir
        self.image_map: Dict[str, str] = {}  # original path -> local path
        self._scan_images()

    def _scan_images(self):
        """Scan all downloaded images and build a mapping."""
        for root, dirs, files in os.walk(self.download_dir):
            for file in files:
                if file.lower().endswith(('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.svg', '.webp')):
                    full_path = Path(root) / file
                    rel_path = full_path.relative_to(self.download_dir)
                    
                    # Store multiple possible references
                    self.image_map[str(rel_path)] = str(rel_path)
                    self.image_map[f"/{rel_path}"] = str(rel_path)
                    self.image_map[f"SiteAssets/{rel_path}"] = str(rel_path)
                    
                    # Handle SharePoint-specific paths
                    if "SiteAssets" in str(rel_path):
                        simple_name = file
                        self.image_map[simple_name] = str(rel_path)

    def convert_aspx_to_html(self, aspx_content: str, page_name: str) -> str:
        """Convert ASPX content to standalone HTML."""
        
        # Extract content between <body> tags or create basic structure
        body_match = re.search(r'<body[^>]*>(.*?)</body>', aspx_content, re.DOTALL | re.IGNORECASE)
        if body_match:
            body_content = body_match.group(1)
        else:
            # If no body tags, extract content after server controls
            body_content = aspx_content
            
        # Remove SharePoint server controls and directives
        body_content = re.sub(r'<%@[^%]*%>', '', body_content)
        body_content = re.sub(r'<SharePoint:[^>]*>', '', body_content)
        body_content = re.sub(r'<asp:[^>]*>', '', body_content)
        body_content = re.sub(r'<mso:[^>]*>', '', body_content)
        body_content = re.sub(r'<msdt:[^>]*>', '', body_content)
        
        # Clean up HTML
        body_content = re.sub(r'\s+', ' ', body_content)  # Normalize whitespace
        body_content = body_content.strip()
        
        # Fix image references
        body_content = self._fix_image_references(body_content)
        
        # Create standalone HTML
        html = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{page_name}</title>
    <style>
        body {{ 
            font-family: Arial, sans-serif; 
            max-width: 1200px; 
            margin: 0 auto; 
            padding: 20px; 
            line-height: 1.6;
        }}
        img {{ max-width: 100%; height: auto; }}
        .content {{ margin: 20px 0; }}
    </style>
</head>
<body>
    <div class="content">
        {body_content}
    </div>
</body>
</html>"""
        
        return html

    def _fix_image_references(self, content: str) -> str:
        """Fix image src attributes to point to local files."""
        
        def replace_img_src(match):
            src = match.group(1)
            
            # Handle different SharePoint image reference formats
            if src.startswith('getpreview.ashx'):
                # Extract path from getpreview.ashx?path=...
                path_match = re.search(r'path=([^&]+)', src)
                if path_match:
                    encoded_path = path_match.group(1)
                    decoded_path = unquote(encoded_path)
                    # Convert /sites/SiteName/SiteAssets/... to SiteAssets/...
                    if '/SiteAssets/' in decoded_path:
                        local_path = decoded_path.split('/SiteAssets/')[-1]
                        return f'src="{local_path}"'
            
            # Direct file references
            if src in self.image_map:
                return f'src="{self.image_map[src]}"'
            
            # Try to find by filename
            filename = Path(src).name
            for original, local in self.image_map.items():
                if Path(original).name == filename:
                    return f'src="{local}"'
            
            return match.group(0)  # Keep original if no match
        
        # Fix img src attributes
        content = re.sub(r'<img([^>]+)src=["\']([^"\']+)["\']', 
                        lambda m: f'<img{m.group(1)}src="{self._fix_image_references(m.group(2))}"', 
                        content)
        
        return content

    def generate_static_site(self):
        """Generate a complete static site from downloaded SharePoint content."""
        
        # Create output directory
        self.output_dir.mkdir(parents=True, exist_ok=True)
        
        # Process Site Pages
        site_pages_dir = self.download_dir / "Site Pages"
        if site_pages_dir.exists():
            pages_output = self.output_dir / "pages"
            pages_output.mkdir(exist_ok=True)
            
            for aspx_file in site_pages_dir.rglob("*.aspx"):
                print(f"Converting {aspx_file.name}...")
                
                with open(aspx_file, 'r', encoding='utf-8', errors='ignore') as f:
                    aspx_content = f.read()
                
                html_content = self.convert_aspx_to_html(aspx_content, aspx_file.stem)
                
                # Save as HTML
                html_file = pages_output / f"{aspx_file.stem}.html"
                with open(html_file, 'w', encoding='utf-8') as f:
                    f.write(html_content)
        
        # Copy all assets (images, documents, etc.) - avoid recursive copying
        assets_output = self.output_dir / "assets"
        assets_output.mkdir(exist_ok=True)
        
        for item in self.download_dir.iterdir():
            if item.is_dir() and item.name != "Site Pages" and item.name != "static_site":
                # Copy entire directory structure
                import shutil
                dest = assets_output / item.name
                if dest.exists():
                    shutil.rmtree(dest)
                shutil.copytree(item, dest)
        
        # Create index.html
        self._create_index_page()
        
        print(f"Static site generated in: {self.output_dir}")
        print(f"Open: {self.output_dir / 'index.html'}")

    def _create_index_page(self):
        """Create an index page listing all converted pages."""
        pages_dir = self.output_dir / "pages"
        
        if not pages_dir.exists():
            return
            
        pages = list(pages_dir.glob("*.html"))
        if not pages:
            return
            
        # Create index.html
        index_content = """<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>SharePoint Site Archive</title>
    <style>
        body { 
            font-family: Arial, sans-serif; 
            max-width: 1200px; 
            margin: 0 auto; 
            padding: 20px; 
            line-height: 1.6;
        }
        .page-list { list-style: none; padding: 0; }
        .page-list li { margin: 10px 0; }
        .page-list a { 
            text-decoration: none; 
            color: #0066cc; 
            font-size: 18px;
        }
        .page-list a:hover { text-decoration: underline; }
    </style>
</head>
<body>
    <h1>SharePoint Site Archive</h1>
    <p>Converted pages from the original SharePoint site:</p>
    <ul class="page-list">
"""
        
        for page in sorted(pages):
            page_name = page.stem.replace('_', ' ').title()
            index_content += f'        <li><a href="pages/{page.name}">{page_name}</a></li>\n'
        
        index_content += """    </ul>
    <p><em>Generated from SharePoint site download</em></p>
</body>
</html>"""
        
        with open(self.output_dir / "index.html", 'w', encoding='utf-8') as f:
            f.write(index_content)
