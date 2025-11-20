from openpyxl import Workbook

def compute_n3(N1, N2, N3, n1, n2):
    denom = N3*(N1 - N2)
    if denom == 0:
        return None
    num = -N1*N2*(n1-n2) + N3*(n1*N1 - n2*N2)
    return num/denom

def find_integer_solutions(N2=24, N3=96, n1=70, max_N1=20, max_n2=300):
    solutions = []
    for N1 in range(1, max_N1 + 1):
        for n2 in range(1, max_n2 + 1):
            n3 = compute_n3(N1, N2, N3, n1, n2)
            if n3 is not None and n3 > 0 and float(n3).is_integer():
                solutions.append((N1, n2, int(n3)))
    return solutions

def save_to_excel(solutions, filename="Newton_Auto.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Solutions"
    ws.append(["N1", "n2", "n3 (натуральне)"])

    for N1, n2, n3 in solutions[:10]:
        ws.append([N1, n2, n3])

    ws2 = wb.create_sheet("Formulations")
    ws2.append(["Формулювання задачі"])

    for N1, n2, n3 in solutions[:10]:
        text = (
            f"При N₂ = 24, N₃ = 96 та n₁ = 70; "
            f"знайти n₃, якщо N₁ = {N1} та n₂ = {n2}. Відповідь: {n3}."
        )
        ws2.append([text])

    wb.save(filename)
    print("[OK] Excel файл збережено:", filename)

if __name__ == "__main__":
    sols = find_integer_solutions()
    print("Знайдено рішень:", len(sols))
    for s in sols[:10]:
        print(s)
    save_to_excel(sols)
