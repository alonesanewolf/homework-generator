#!/usr/bin/env python
"""Remove incorrectly added ) parens, keeping only those that close add_code_box calls"""
with open('../build_all.py', 'r', encoding='utf-8') as f:
    lines = f.readlines()

new_lines = []
i = 0
removed = 0
while i < len(lines):
    stripped = lines[i].rstrip()
    # Check if this is a standalone `)` line
    if stripped.strip() == ')':
        # Check if previous non-blank line ends with a string (like '...')
        prev = i - 1
        while prev >= 0 and lines[prev].strip() == '':
            prev -= 1
        if prev >= 0:
            prev_stripped = lines[prev].rstrip()
            # Only keep ) if previous line is a string (part of add_code_box text)
            # AND next non-blank line is not another string or comment
            next_line = i + 1
            while next_line < len(lines) and lines[next_line].strip() == '':
                next_line += 1
            if next_line < len(lines):
                next_stripped = lines[next_line].rstrip()
                # If next line is add_header/add_para/save_doc and prev is a string, keep )
                if (prev_stripped.endswith("'") and 
                    not next_stripped.startswith("'") and 
                    not next_stripped.startswith("#") and
                    not next_stripped.startswith("def ") and
                    not next_stripped.startswith("table")) and \
                   (next_stripped.startswith("add_header") or
                    next_stripped.startswith("add_para") or
                    next_stripped.startswith("save_doc") or
                    next_stripped.startswith("add_code_box")):
                    new_lines.append(lines[i])
                else:
                    # False positive - skip this )
                    removed += 1
            else:
                new_lines.append(lines[i])
        else:
            new_lines.append(lines[i])
    else:
        new_lines.append(lines[i])
    i += 1

if removed > 0:
    with open('../build_all.py', 'w', encoding='utf-8') as f:
        f.writelines(new_lines)
    print(f"Removed {removed} incorrectly placed )")
else:
    print("No changes needed")
