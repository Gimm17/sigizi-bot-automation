"""Patch Python 3.10.0 dis.py bug (IndexError in _get_const_info)."""
import shutil
target = r"C:\Program Files\Python310\lib\dis.py"
backup = target + ".bak"
shutil.copy2(target, backup)
print(f"Backup: {backup}")
with open(target, "r") as f:
    content = f.read()
old = "        argval = const_list[const_index]"
new = "        argval = const_list[const_index] if const_index < len(const_list) else const_index"
if old in content:
    content = content.replace(old, new)
    with open(target, "w") as f:
        f.write(content)
    print("PATCHED OK!")
else:
    print("Already patched or line not found.")
