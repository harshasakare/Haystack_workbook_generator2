import sys
sys.path.insert(0, r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Git\Haystack_workbook_generator2")
from processors.base_processor import BaseProcessor

class FakeWB:
    sheetnames = ["equipList", "pointList", "spaceList", "unmappedPointsList"]

wb = FakeWB()
cases = [
    ("PointList",         "pointList"),
    ("EquipList",         "equipList"),
    ("unmappedPointList", "unmappedPointsList"),
]
all_ok = True
for target, expected in cases:
    result = BaseProcessor._find_sheet(wb, target)
    ok = result == expected
    status = "OK" if ok else f"FAIL (expected {expected!r}, got {result!r})"
    print(f"  {target:<30} -> {str(result):<26}  {status}")
    all_ok = all_ok and ok
print()
print("All tests passed" if all_ok else "SOME TESTS FAILED")
