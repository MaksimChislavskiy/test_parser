import re
import pandas as pd

# ============================================================
# ШАГ 1: Чтение Markdown-файла
# ============================================================
with open(
    "92e27331-e7eb-4794-947a-7fe3d2df18cd (1) (1).md", "r", encoding="utf-8"
) as f:
    text = f.read()
# ============================================================
# ШАГ 2: Разбиваем текст на отдельные задачи
# ============================================================
task_pattern = re.compile(
    r"(?:^|\n)([ВBC]\d)\s+(.*?)(?=\n[ВBC]\d|\n\\section|\Z)",
    re.DOTALL
)
tasks_raw = task_pattern.findall(text)
print(f"Найдено задач: {len(tasks_raw)}")
for t in tasks_raw:
    print(f"  {t[0]}")
# ============================================================
# ШАГ 3: Функция извлечения переменных
# ============================================================
def extract_variables(condition_text):
    variables = {}
    pattern = re.compile(
        r"([a-zA-Z_Δφ][a-zA-Z_0-9]*)\s*=\s*"
        r"(\d+[.,]?\d*(?:\s*[·\*]\s*10\^(?:\{?\-?\d+\}?))?)"
        r"\s*"
        r"([^\s,;.()]*(?:\s*/\s*[^\s,;.()]*)?)",
        re.IGNORECASE
    )
    for match in pattern.finditer(condition_text):
        name = match.group(1)
        number = match.group(2).replace(",", ".").replace(" ", "")
        unit_raw = match.group(3).strip()
        unit_clean = re.sub(r"\\mathrm\{~?([^}]*)\}", r"\1", unit_raw)
        unit_clean = re.sub(r"\\mathbf\{([^}]*)\}", r"\1", unit_clean)
        unit_clean = unit_clean.strip().rstrip("$")  # убираем $ в конце
        variables[name] = f"{number} {unit_clean}".strip()
    return variables
# ============================================================
# ШАГ 4: Обрабатываем все задачи
# ============================================================
parsed_tasks = {}
for task_id, condition in tasks_raw:
    task_id_clean = task_id.replace("В", "B")
    clean = re.sub(r"!\[\]\(.*?\)", "", condition)
    clean = re.sub(r"Рис\.\s*\d+", "", clean)
    clean = re.sub(r"\s+", " ", clean).strip()
    variables = extract_variables(clean)
    parsed_tasks[task_id_clean] = {
        "condition": clean,
        "variables": variables
    }
# ============================================================
# ШАГ 5: Вывод распарсенных данных
# ============================================================
print("\n" + "=" * 70)
print("РАСПАРСЕННЫЕ ДАННЫЕ ИЗ MARKDOWN")
print("=" * 70)
for task_id in sorted(parsed_tasks.keys()):
    data = parsed_tasks[task_id]
    print(f"\n--- {task_id} ---")
    print(f"Условие: {data['condition'][:100]}...")
    if data['variables']:
        for var, val in data['variables'].items():
            print(f"  {var} = {val}")
    else:
        print("  (переменные не найдены)")
# ============================================================
# ШАГ 6: Сравнение с эталонной таблицей Excel
# ============================================================
print("\n" + "=" * 70)
print("СРАВНЕНИЕ С ЭТАЛОННОЙ ТАБЛИЦЕЙ (Excel)")
print("=" * 70)
try:
    etalon = pd.read_excel("questions_without_format_output.xlsx")
    print(f"Колонки в Excel: {list(etalon.columns)}")
    xl_tasks = set(etalon["Номер вопроса"].dropna().str.replace("В", "B"))
    md_tasks = set(parsed_tasks.keys())
    print(f"\nЗадач в Markdown: {len(md_tasks)} — {sorted(md_tasks)}")
    print(f"Задач в Excel:    {len(xl_tasks)} — {sorted(xl_tasks)}")
    only_md = md_tasks - xl_tasks
    only_xl = xl_tasks - md_tasks
    if not only_md and not only_xl:
        print("✓ Состав задач полностью совпадает.")
    else:
        if only_md:
            print(f"✗ Только в Markdown: {only_md}")
        if only_xl:
            print(f"✗ Только в Excel: {only_xl}")
    print("\n--- Построчное сравнение условий ---")
    for _, row in etalon.iterrows():
        task_id = row["Номер вопроса"].replace("В", "B")
        xl_text = str(row["Вопрос"])
        xl_clean = re.sub(r"<br>", " ", xl_text)
        xl_clean = re.sub(r"!\[\]\(.*?\)", "", xl_clean)
        xl_clean = re.sub(r"Рис\.\s*\d+", "", xl_clean)
        xl_clean = re.sub(r"\s+", " ", xl_clean).strip()
        if task_id in parsed_tasks:
            md_text = parsed_tasks[task_id]["condition"]
            if xl_clean == md_text:
                print(f"  {task_id}: ✓ совпадает")
            else:
                print(f"  {task_id}: ✗ РАСХОЖДЕНИЕ")
                for i, (c1, c2) in enumerate(zip(xl_clean, md_text)):
                    if c1 != c2:
                        print(f" Позиция {i}: Excel='{c1}' vs Markdown='{c2}'")
                        print(f" Excel:    ...{xl_clean[max(0,i-20):i+30]}...")
                        print(f" Markdown: ...{md_text[max(0,i-20):i+30]}...")
                        break
                else:
                    if len(xl_clean) != len(md_text):
                        print(f" Разная длина: Excel={len(xl_clean)},"
                              f" Markdown={len(md_text)}")
        else:
            print(f"  {task_id}: ✗ отсутствует в Markdown")
except FileNotFoundError:
    print("(!) Файл questions_without_format_output.xlsx не найден.")