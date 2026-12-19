from catalog import rows

def available(budget):
    return rows("""SELECT name,price,stock FROM products
        WHERE stock>0 AND price<=? ORDER BY price,name""", (budget,))

if __name__ == "__main__":
    for budget in (100, 299, 300, 600):
        print(budget, available(budget))
