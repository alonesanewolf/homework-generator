#!/usr/bin/env python
"""Precisely fix only add_code_box missing ) without affecting other code"""
with open('../build_all.py', 'r', encoding='utf-8') as f:
    lines = f.readlines()

# Remove ALL standalone ) lines that were added by fix scripts
# Then re-add only the correct ones
cleaned = []
i = 0
while i < len(lines):
    stripped = lines[i].rstrip()
    # Keep non-standalone-) lines
    if stripped.strip() == ')' and i > 0:
        # Check if this appears to close an add_code_box call
        # Look backwards for add_code_box
        j = i - 1
        found_box = False
        while j >= 0 and j > i - 5:
            if 'add_code_box(doc,' in lines[j]:
                found_box = True
                break
            j -= 1
        if not found_box:
            # This ) doesn't close an add_code_box - remove it
            i += 1
            continue
    cleaned.append(lines[i])
    i += 1

with open('../build_all.py', 'w', encoding='utf-8') as f:
    f.writelines(cleaned)

print(f"Cleaned up standalone ) lines. Lines: {len(lines)} -> {len(cleaned)}")
