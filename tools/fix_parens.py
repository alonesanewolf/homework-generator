#!/usr/bin/env python
"""Find add_code_box calls missing closing )"""
with open('../build_all.py', 'r', encoding='utf-8') as f:
    lines = f.readlines()

in_box = False
start = 0
issues = []
for i, line in enumerate(lines, 1):
    s = line.rstrip()
    if 'add_code_box(doc,' in s:
        in_box = True
        start = i
        continue
    if in_box:
        if s.strip() == ')':
            in_box = False
        elif s.strip().startswith("'") or s.strip().startswith('#'):
            continue  # still collecting strings
        elif s.strip() == '':
            continue  # blank line within
        else:
            # This line doesn't start with ' or ) -> likely missing close paren
            issues.append((start, i, s[:80]))
            in_box = False

print(f"Found {len(issues)} potential missing )")
for start, end, text in issues:
    print(f"  add_code_box at line {start} -> missing ) before line {end}: {text}")

# Now fix them
if issues:
    fixed = []
    skip_until = 0
    for i, line in enumerate(lines, 1):
        if i == skip_until:
            fixed.append(line.replace(line.rstrip().rstrip(), line.rstrip().rstrip() + '\n)\n') if not skip_until else None)
            continue
        fixed.append(line)
    
    # Actually let me do it properly
    with open('../build_all.py', 'r', encoding='utf-8') as f:
        content = f.read()
    
    # Simple approach: find pattern where add_code_box last string is followed by a blank line then add_header/add_para/save_doc
    import re
    
    lines = content.split('\n')
    new_lines = []
    i = 0
    fixed_count = 0
    while i < len(lines):
        new_lines.append(lines[i])
        # Check if this is a code string line followed by a non-string line
        stripped = lines[i].rstrip()
        if stripped.endswith("'") and i > 0:
            # Check if previous lines look like part of add_code_box
            # Look back to find add_code_box
            j = i
            found_add_code = False
            depth = 0
            while j >= 0 and not found_add_code:
                if 'add_code_box(doc,' in lines[j]:
                    found_add_code = True
                    # Now forward from i+1 to check if next non-blank non-comment is add_header/add_para/etc
                    k = i + 1
                    while k < len(lines) and lines[k].strip() == '':
                        k += 1
                    if k < len(lines) and lines[k].strip() and not lines[k].strip().startswith("'") and not lines[k].strip().startswith('#') and lines[k].strip() != ')':
                        # We have a missing close paren - add it
                        new_lines.append(')')
                        fixed_count += 1
                        print(f"Fixed: add_code_box ending at line {i+1}, missing ) before add_header/add_para at line {k+1}")
                    break
                j -= 1
        i += 1
    
    if fixed_count > 0:
        with open('../build_all.py', 'w', encoding='utf-8') as f:
            f.write('\n'.join(new_lines))
        print(f"\nFixed {fixed_count} missing )")
    else:
        print("No fixes applied (manual check needed)")
