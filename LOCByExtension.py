import os
from collections import defaultdict

# Your provided code extensions dictionary
code_extensions = {
        "backend_api": [".java", ".jsp", ".py", ".js", ".ts", ".go", ".cs", ".php", ".rb", ".kt", ".scala", ".c", ".cpp", ".h", ".hpp",],
        "ui_frontend": [".html", ".htm", ".css", ".js", ".jsx", ".ts", ".tsx", ".scss", ".sass", ".less", ".vue",],
        "mobile": [".java", ".kt", ".xml", ".gradle", ".swift", ".plist", ".xib", ".storyboard", ".dart", ".yaml"],
        "embedded": [".c", ".cpp", ".h", ".hpp", ".asm", ".s", ".S", ".vhd", ".vhdl", ".v", ".sv", "Makefile", ".mk", ".hex", ".bin"],
        "scripting_config": [".yml", ".yaml", ".json", ".xml", ".ini", ".cfg", ".sh", ".bash", ".zsh", ".bat", ".cmd", ".ps1"],
        "dotnet": [".cs", ".csproj", ".vb", ".vbproj", ".sln", ".config", ".resx", ".aspx", ".ascx", ".ashx", ".asmx", ".axd", ".rdlc", ".xaml", ".xamlx", ".xamlx.cs", ".xamlx.vb"]
    }

# Flatten and deduplicate all extensions (keep both dot-prefixed and special cases like Makefile)
all_extensions = set()
for ext_list in code_extensions.values():
    all_extensions.update(ext_list)

ignore_dirs = {'.git', '__pycache__', 'node_modules'}

def get_file_extension(filename):
    """Return extension or special name like 'Makefile'"""
    base = os.path.basename(filename)
    _, ext = os.path.splitext(base)
    if base in all_extensions:
        return base
    return ext


MAX_FILE_SIZE_MB = 5
ignore_dirs = {'.git', '__pycache__', 'node_modules', 'bin', 'obj', 'packages'}

def count_lines_by_extension(root_dir):
    extension_counts = defaultdict(int)

    for root, dirs, files in os.walk(root_dir):
        dirs[:] = [d for d in dirs if d not in ignore_dirs]

        for file in files:
            ext = get_file_extension(file)
            if ext in all_extensions:
                file_path = os.path.join(root, file)

                # Skip large files
                if os.path.getsize(file_path) > MAX_FILE_SIZE_MB * 1024 * 1024:
                    continue

                try:
                    with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                        count = sum(1 for line in f if line.strip())  # Count non-empty lines
                        extension_counts[ext] += count
                except Exception as e:
                    print(f"Error reading {file_path}: {e}")

    return extension_counts

if __name__ == "__main__":
    directory = r"C:\QA\Repo's\CRM-master"
    result = count_lines_by_extension(directory)

    print("\nLines of Code by Extension:")
    total_lines = 0
    for ext, count in sorted(result.items(), key=lambda x: x[1], reverse=True):
        print(f"{ext}: {count} lines")
        total_lines += count

    print(f"\n🔢 Total Lines of Code: {total_lines}")
