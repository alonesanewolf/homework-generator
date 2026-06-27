#!/usr/bin/env python
"""Find and fix add_code_box calls missing closing )"""
with open('../build_all.py', 'r', encoding='utf-8') as f:
    lines = f.readlines()

# Find add_code_box calls and check if they have closing )
i = 0
fixes = []
while i < len(lines):
    if 'add_code_box(doc,' in lines[i] and not lines[i].strip().startswith('def '):
        j = i + 1
        last_str_line = i
        found_close = False
        while j < len(lines):
            stripped = lines[j].rstrip()
            if stripped.strip() == ')':
                found_close = True
                break
            if stripped.strip().startswith("add_header") or stripped.strip().startswith("add_para") or stripped.strip().startswith("save_doc") or stripped.strip().startswith("add_code_box"):
                # Missing close paren!
                fixes.append(j)
                break
            if stripped.strip().endswith("'") and not stripped.strip().startswith('#'):
                last_str_line = j
            j += 1
        if not found_close and j < len(lines) and not fixes or fixes[-1] != j:
            pass  # already handled
    i += 1

print(f"Found {len(fixes)} missing )")
for line_no in fixes:
    print(f"  Line {line_no}: needs ) before this line")

if fixes:
    # Insert ) before each problematic line
    new_lines = []
    fix_set = set(fixes)
    for i, line in enumerate(lines, 1):
        if i in fix_set:
            new_lines.append(')\n')
        new_lines.append(line)
    
    with open('../build_all.py', 'w', encoding='utf-8') as f:
        f.writelines(new_lines)
    print(f"\nInserted {len(fixes)} missing )")
