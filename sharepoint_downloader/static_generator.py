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
        
        # Extract the main content from SharePoint page structure
        content = self._extract_sharepoint_content(aspx_content)
        
        # Fix image references
        content = self._fix_image_references(content)
        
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
        h1, h2, h3 {{ color: #333; margin-top: 30px; }}
        p {{ margin: 15px 0; }}
    </style>
</head>
<body>
    <div class="content">
        {content}
    </div>
</body>
</html>"""
        
        return html

    def _extract_sharepoint_content(self, aspx_content: str) -> str:
        """Extract readable content from SharePoint ASPX page."""
        import html
        
        # First, decode HTML entities
        content = html.unescape(aspx_content)
        
        # Extract title from SharePoint metadata
        title_match = re.search(r'<title>([^<]+)</title>', content, re.IGNORECASE)
        page_title = title_match.group(1) if title_match else "Page"
        
        # Look for SharePoint canvas content
        canvas_match = re.search(r'<mso:CanvasContent1[^>]*>(.*?)</mso:CanvasContent1>', content, re.DOTALL | re.IGNORECASE)
        if canvas_match:
            canvas_content = canvas_match.group(1)
        else:
            # Fallback: look for any content in the body
            body_match = re.search(r'<body[^>]*>(.*?)</body>', content, re.DOTALL | re.IGNORECASE)
            canvas_content = body_match.group(1) if body_match else content
        
        # Extract text content from SharePoint web parts
        extracted_content = []
        
        # Add page title
        if page_title and page_title != "Page":
            extracted_content.append(f"<h1>{page_title}</h1>")
        
        # Extract text from data-sp-rte (rich text editor content)
        rte_matches = re.findall(r'<div data-sp-rte[^>]*>(.*?)</div>', canvas_content, re.DOTALL | re.IGNORECASE)
        for rte_content in rte_matches:
            # Clean up the content
            clean_content = re.sub(r'&lt;([^&]+)&gt;', r'<\1>', rte_content)  # Decode HTML tags
            clean_content = re.sub(r'&quot;', '"', clean_content)  # Decode quotes
            clean_content = re.sub(r'&amp;', '&', clean_content)  # Decode ampersands
            if clean_content.strip():
                extracted_content.append(clean_content)
        
        # Extract images from SharePoint web parts
        img_matches = re.findall(r'<img[^>]+src=["\']([^"\']+)["\'][^>]*>', canvas_content, re.IGNORECASE)
        for img_src in img_matches:
            # Fix image path
            fixed_src = self._fix_image_path(img_src)
            # Only add images that have valid local paths
            if fixed_src and not fixed_src.startswith('http') and not fixed_src.startswith('/_layouts/'):
                extracted_content.append(f'<img src="{fixed_src}" alt="Image" style="max-width: 100%; height: auto; margin: 10px 0;">')
        
        # If no content found, try to extract any readable text
        if not extracted_content:
            # Look for any paragraph-like content
            text_matches = re.findall(r'<p[^>]*>(.*?)</p>', canvas_content, re.DOTALL | re.IGNORECASE)
            for text in text_matches:
                clean_text = re.sub(r'<[^>]+>', '', text)  # Remove HTML tags
                clean_text = clean_text.strip()
                if clean_text and len(clean_text) > 10:  # Only meaningful content
                    extracted_content.append(f"<p>{clean_text}</p>")
        
        # If still no content, show a message
        if not extracted_content:
            extracted_content.append("<p><em>Content could not be extracted from this SharePoint page.</em></p>")
        
        return "\n".join(extracted_content)

    def _fix_image_path(self, img_src: str) -> str:
        """Fix SharePoint image paths to point to local files."""
        import html
        
        # Skip empty or invalid sources
        if not img_src or img_src.strip() == "":
            return ""
        
        # Handle getpreview.ashx URLs
        if 'getpreview.ashx' in img_src:
            path_match = re.search(r'path=([^&]+)', img_src)
            if path_match:
                encoded_path = path_match.group(1)
                decoded_path = html.unquote(encoded_path)
                # Convert /sites/SiteName/SiteAssets/... to assets/Site Assets/root/...
                if '/SiteAssets/' in decoded_path:
                    local_path = decoded_path.split('/SiteAssets/')[-1]
                    return f"../assets/Site Assets/root/{local_path}"
        
        # Handle direct SharePoint paths
        if '/sites/' in img_src and '/SiteAssets/' in img_src:
            local_path = img_src.split('/SiteAssets/')[-1]
            return f"../assets/Site Assets/root/{local_path}"
        
        # Handle other SharePoint paths
        if img_src.startswith('/_layouts/'):
            # This is a SharePoint system image, skip it
            return ""
        
        # Handle external URLs - try to download them or provide placeholder
        if img_src.startswith('http'):
            # For now, skip external URLs but we could download them in the future
            return ""
        
        # Return original if no pattern matches
        return img_src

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
