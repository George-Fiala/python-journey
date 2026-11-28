quotes = [
    {"supplier": "SKF", "price": 520, "lead_time": 3, "approved": True},
    {"supplier": "BearingCo", "price": 460, "lead_time": 3, "approved": True},
    {"supplier": "RS", "price": 390, "lead_time": 5, "approved": True},
    {"supplier": "FastParts", "price": 300, "lead_time": 1, "approved": False}
]


def find_best_quote(quotes):
    best_quote = None
    for quote in quotes:
        supplier = quote["supplier"]
        price = quote["price"]
        lead_time = quote["lead_time"]
        approved = quote["approved"]
        if approved:
            if best_quote is None:
                best_quote = quote
            elif best_quote["lead_time"] > lead_time:
                best_quote = quote
            elif best_quote["lead_time"] == lead_time and best_quote["price"] > price:
                best_quote = quote
    return best_quote

print(find_best_quote(quotes))
print(find_best_quote([]))
print(find_best_quote([quotes[3]]))