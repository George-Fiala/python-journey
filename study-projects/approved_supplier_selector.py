suppliers = [
    {"name": "SKF", "price": 250, "approved": True},
    {"name": "RS", "price": 180, "approved": True},
    {"name": "FastParts", "price": 90, "approved": False},
    {"name": "BearingCo", "price": 210, "approved": True}
]

def find_cheapest_approved(suppliers):
    cheapest = None
    for supplier in suppliers:
        price = supplier["price"]
        approved = supplier["approved"]
        if approved:
            if cheapest is None:
                cheapest = supplier
            elif price < cheapest["price"]:
                cheapest = supplier
    return cheapest


print(find_cheapest_approved(suppliers))
print(find_cheapest_approved([]))
print(find_cheapest_approved([suppliers[2]]))
