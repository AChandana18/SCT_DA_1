import os
import re

search_dir = r"c:\Users\appam"
exclude_dirs = {
    "venv", ".git", "node_modules", "appdata", "local", "roaming", 
    "site-packages", "lib", "include", "bin", "packages"
}

matches = []

for root, dirs, files in os.walk(search_dir):
    # Modify dirs in-place to avoid traversing excluded directories
    dirs[:] = [d for d in dirs if d.lower() not in exclude_dirs and not d.startswith('.')]
    
    for file in files:
        file_lower = file.lower()
        if ("superstore" in file_lower or "sales" in file_lower) and (file_lower.endswith(".xlsx") or file_lower.endswith(".xls") or file_lower.endswith(".csv")):
            full_path = os.path.join(root, file)
            try:
                size = os.path.getsize(full_path)
                matches.append((full_path, size))
            except Exception:
                pass

print(f"Found {len(matches)} files:")
for path, size in matches:
    print(f"{path} ({size} bytes)")
