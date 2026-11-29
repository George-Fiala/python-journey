parts = [
    {"code": "MECH-001", "stock": 2, "price": 120, "critical": True},
    {"code": "MECH-002", "stock": 1, "price": 350, "critical": True},
    {"code": "MECH-003", "stock": 1, "price": 80, "critical": True},
    {"code": "MECH-004", "stock": 0, "price": 50, "critical": False}
]

def find_critical_part(parts):
    critical_part = None
    for part in parts:
        stock = part["stock"]
        price = part["price"]
        critical = part["critical"]
        if critical:
            if critical_part is None:
                critical_part = part
            elif critical_part["stock"] > stock:
                critical_part = part
            elif critical_part["stock"] == stock and critical_part["price"] > price:
                critical_part = part
    return critical_part


result = find_critical_part(parts)

print(result)

print(find_critical_part(parts))
print(find_critical_part([]))
print(find_critical_part([parts[3]]))