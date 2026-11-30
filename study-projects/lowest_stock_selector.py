parts = [
    {"code": "MECH-001", "stock": 5},
    {"code": "MECH-002", "stock": 2},
    {"code": "MECH-003", "stock": 8}
]

def find_lowest_stock(parts):
    lowest = None
    for part in parts:
        stock = part["stock"]
        if lowest is None:
            lowest = part
        elif stock < lowest["stock"]:
            lowest = part
    return lowest

print(find_lowest_stock(parts))
print(find_lowest_stock([]))
