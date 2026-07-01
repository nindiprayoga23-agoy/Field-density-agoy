from openpyxl import load_workbook

def verify_v3():
    wb = load_workbook("test_fill_down_output.xlsx")
    ws = wb["📊 DASHBOARD"]
    
    print("Row | Col B | Col C")
    for r in range(150, 220):
        b = ws[f'B{r}'].value
        c = ws[f'C{r}'].value
        if b or c:
            print(f"{r:3} | {str(b):10} | {str(c):20}")

if __name__ == "__main__":
    verify_v3()
