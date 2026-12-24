import shutil

shutil.copy("vision.py", "vision_backup_before_more.py")
src = open("vision.py", encoding="utf-8").read()

changes = [
    ("BIG_WAVE = 0.11", "BIG_WAVE = 0.20"),
    ("MID_WAVE = 0.07", "MID_WAVE = 0.12"),
    ("SMALL_WAVE = 0.035", "SMALL_WAVE = 0.06"),
    ("0.035 * calm", "0.06 * calm"),
    ("ang = t * 0.30", "ang = t * 0.45"),
]

for old, new in changes:
    if src.count(old) == 1:
        src = src.replace(old, new)
        print("Changed:", old, "->", new)
    else:
        print("NOT FOUND (skipped):", old)

open("vision.py", "w", encoding="utf-8").write(src)
