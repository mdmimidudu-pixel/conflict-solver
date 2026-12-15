import os
import subprocess
import sys
import tkinter as tk
from tkinter import messagebox, ttk
import webbrowser
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor


# --- Живі коментарі справа (як у твоєму першому коді) ---
def update_comment(label, text, color="#2E7D32"):
    label.config(text=text, fg=color)


def on_topic_change(*args):
    topic = topicVar.get().strip()
    if not topic:
        update_comment(topic_comment, "")
    elif len(topic) < 4:
        update_comment(topic_comment, "Напиши нормальну причину, а не 2 букви", "#E65100")
    else:
        update_comment(topic_comment, "Зрозуміло, розберемось", "#2E7D32")


def on_tension_change(*args):
    try:
        lvl = tensionVar.get()
    except tk.TclError:
        update_comment(tension_comment, "Введи цифру від 1 до 10!", "#E65100")
        return

    if lvl <= 3:
        update_comment(tension_comment, "Та це так, дрібниця, швидко помиритесь", "#2E7D32")
    elif lvl <= 7:
        update_comment(tension_comment, "Вже серйозно, треба сідати і говорити", "#F57C00")
    elif lvl < 10:
        update_comment(tension_comment, "Зараз вибухне! Спершу охолоньте", "#C62828")
    else:
        update_comment(tension_comment, "10/10 — це вже Третя світова, рятуйся!", "#B71C1C")


def on_type_change(event=None):
    c_type = type_combobox.get()
    hints = {
        "Між двома людьми": "Класика: посварилися — треба поговорити",
        "У компанії друзів / у класі": "Тут без нейтрального друга не розібратись",
        "Між різними групами / командами": "Потрібні капітани від кожної команди",
        "Сам із собою (внутрішній конфлікт)": "Випиши плюси і мінуси на листочок"
    }
    update_comment(type_comment, hints.get(c_type, ""), "#1565C0")


# --- Рядки з радіокнопками ---
def create_labeled_row(parent, title, options, row, default_value=None, pady=6):
    tk.Label(parent, text=title, font=("Arial", 10, "bold"), bg="#F4F6F9").grid(
        row=row, column=0, sticky="w", pady=pady
    )
    frame = tk.Frame(parent, bg="#F4F6F9")
    frame.grid(row=row, column=1, columnspan=2, sticky="w", pady=pady, padx=5)

    var = tk.StringVar()
    if default_value:
        var.set(default_value)

    for text in options:
        rb = tk.Radiobutton(
            frame, text=text, variable=var, value=text,
            bg="#F4F6F9", activebackground="#F4F6F9", font=("Arial", 9)
        )
        rb.pack(side="left", padx=6)

    return var


# --- Підбір стратегії простими словами ---
def determine_strategy(rel_importance, goal_importance):
    if rel_importance == "Дуже важливі" and goal_importance == "Дуже важливо":
        return (
            "Співпраця (Виграш — Виграш)",
            "І людина тобі дорога, і свого досягти треба. Значить, не сваримось, а разом шукаємо "
            "варіант, щоб усі залишилися в плюсі."
        )
    elif rel_importance == "Дуже важливі" and goal_importance == "Не принципово":
        return (
            "Поступка (Пристосування)",
            "Дружба чи нормальні стосунки зараз важливіші за цю суперечку. Простіше поступитися, "
            "ніж зіпсувати відносини через дрібницю."
        )
    elif rel_importance == "Байдуже" and goal_importance == "Дуже важливо":
        return (
            "Суперництво (Тиск)",
            "Стосунки з цією людиною тобі не важливі, а от результат потрібен залізно. Тут доведеться "
            "твердо стояти на своєму і відстоювати свої інтереси."
        )
    elif rel_importance == "Байдуже" and goal_importance == "Не принципово":
        return (
            "Уникнення (Забити і піти)",
            "Ні тема не важлива, ні людина не близька. Не витрачай нерви — просто відійди вбік "
            "або переведи тему."
        )
    else:
        return (
            "Компроміс (50 на 50)",
            "Ні вашим, ні нашим: кожен трохи поступається, щоб швидко закрити питання і розійтися миром."
        )


def open_bonus():
    """Відкриває Chrome (і на Windows, і на macOS) з рікролом."""
    url = "https://www.youtube.com/watch?v=dQw4w9WgXcQ"
    try:
        if sys.platform == "darwin":  # macOS
            subprocess.Popen(["open", "-a", "Google Chrome", url])
        elif sys.platform.startswith("win"):  # Windows
            chrome_path = "C:/Program Files/Google/Chrome/Application/chrome.exe"
            if os.path.exists(chrome_path):
                subprocess.Popen([chrome_path, url])
            else:
                webbrowser.open(url)
        else:
            webbrowser.open(url)
    except Exception:
        webbrowser.open(url)


def generate_word_plan():
    p1 = party1Var.get().strip() or "Я"
    p2 = party2Var.get().strip() or "Опонент"
    topic = topicVar.get().strip()
    c_type = type_combobox.get()

    try:
        tension = tensionVar.get()
    except tk.TclError:
        tension = 5

    rel_imp = rel_var.get()
    goal_imp = goal_var.get()
    emotions = emotions_var.get()
    mediator = mediator_var.get()
    desired_outcome = outcome_text.get("1.0", tk.END).strip() or "Нормально домовитись і закрити тему."

    if not topic:
        messagebox.showwarning("Ей!", "Ти забув написати, через що взагалі конфлікт!")
        return

    strategy_name, strategy_desc = determine_strategy(rel_imp, goal_imp)

    doc = Document()

    # Заголовок
    title = doc.add_heading("План вирішення конфлікту та переговорів", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitle = doc.add_paragraph("Коротка інструкція, як не посваритися остаточно і домовитись")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.runs[0].font.color.rgb = RGBColor(110, 110, 110)

    # Розділ 1: Таблиця з даними
    doc.add_heading("1. Що маємо (Коротко про ситуацію)", level=1)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Пункт"
    hdr_cells[1].text = "Що вказано"

    rows_data = [
        ("Хто сперечається", f"{p1}  vs  {p2}"),
        ("Через що сир-бор", topic),
        ("Де відбувається", c_type),
        ("Градус напруги", f"{tension} з 10"),
        ("Які зараз емоції", emotions),
        ("Наскільки важливі стосунки", rel_imp),
        ("Наскільки важливо перемогти", goal_imp),
        ("Чи потрібен третій (посередник)", mediator),
        ("Чого хочеться в кінці", desired_outcome),
    ]

    for param, val in rows_data:
        row_cells = table.add_row().cells
        row_cells[0].text = param
        row_cells[1].text = val

    # Розділ 2: Стратегія
    doc.add_heading("2. Яку тактику обрати (за методом Томаса–Кілманна)", level=1)
    p_strat = doc.add_paragraph()
    run_bold = p_strat.add_run(f"Твій варіант: {strategy_name}\n")
    run_bold.bold = True
    run_bold.font.size = Pt(12)
    run_bold.font.color.rgb = RGBColor(21, 101, 192)
    p_strat.add_run(strategy_desc)

    # Розділ 3: Покроковий план
    doc.add_heading("3. Що робити по кроках", level=1)

    steps = [
        ("Крок 1. Збити емоції",
         f"Напруга зараз на {tension}/10. " +
         ("На таких нервах говорити без толку — візьми паузу хоча б на пів години, випий води і заспокойся."
          if tension >= 7 else "Голова більш-менш холодна, можна спокійно йти на розмову.")),
        ("Крок 2. Обрати нормальний момент",
         f"Не влаштовуй розбірки при всіх або на бігу. Поклич «{p2}» поговорити тет-а-тет. "
         + ("І краще покличте когось нейтрального, щоб не перейшли на крик."
            if mediator == "Так, хай хтось розсудить" else "Домовтеся не перебивати одне одного.")),
        ("Крок 3. Говорити без наїздів («Я-повідомлення»)",
         f"Замість «Ти постійно тупиш...» скажи нормально: «Мене напружує ситуація з [{topic}], бо для мене це важливо»."),
        ("Крок 4. Вислухати іншу сторону",
         f"Дай «{p2}» виговоритися. Запитай прямо: «А чого хочеш саме ти?» — часто виявляється, що ви просто не так одне одного зрозуміли."),
        ("Крок 5. Домовитись по-людськи",
         f"Запропонуйте 2–3 варіанти, як вирулити ситуацію, щоб вийти на результат: «{desired_outcome}». І потисніть руки.")
    ]

    for step_title, step_body in steps:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(step_title + ": ")
        r.bold = True
        p.add_run(step_body)

    # Розділ 4: Шпаргалка
    doc.add_heading("4. Шпаргалка: що казати, а що ні", level=1)
    doc.add_paragraph(
        "✗ Краще не казати (тільки гірше буде): «Ти не правий», «Сам винен», «Ти ніколи не слухаєш», «Мені пофіг».")
    doc.add_paragraph(
        "✓ Краще сказати: «Давай спокійно розберемось», «Я тебе почув, але...», «Як нам зробити так, щоб влаштувало обох?».")

    filename = "Plan_konfliktu.docx"
    try:
        doc.save(filename)
        messagebox.showinfo(
            "Готово!",
            f"Файл готовий і збережений сюди:\n{os.path.abspath(filename)}"
        )
        if sys.platform.startswith("win"):
            os.startfile(filename)
        elif sys.platform == "darwin":
            subprocess.call(["open", filename])
        else:
            subprocess.call(["xdg-open", filename])
    except PermissionError:
        messagebox.showerror("Помилка", f"Закрий файл '{filename}' у Word, бо він зараз відкритий!")


# --- Вікно програми ---
root = tk.Tk()
root.title("Вирішувач конфліктів")
root.geometry("920x760+150+40")
root.resizable(False, False)
root.configure(bg="#F4F6F9")

header_frame = tk.Frame(root, bg="#1565C0", pady=14)
header_frame.pack(fill="x")

tk.Label(
    header_frame, text="Анкета розбору конфлікту",
    font=("Arial", 16, "bold"), bg="#1565C0", fg="white"
).pack()
tk.Label(
    header_frame, text="Заповни поля нижче, і програма зробить Word-файл із планом переговорів",
    font=("Arial", 10), bg="#1565C0", fg="#E3F2FD"
).pack()

form_frame = tk.Frame(root, bg="#F4F6F9", padx=25, pady=15)
form_frame.pack(fill="both", expand=True)

# 1. Сторона 1
party1Var = tk.StringVar()
tk.Label(form_frame, text="1. Хто ти (твоя сторона):", font=("Arial", 10, "bold"), bg="#F4F6F9").grid(row=0, column=0,
                                                                                                      sticky="w",
                                                                                                      pady=6)
tk.Entry(form_frame, textvariable=party1Var, width=32, font=("Arial", 10)).grid(row=0, column=1, sticky="w", pady=6,
                                                                                padx=10)
tk.Label(form_frame, text="Наприклад: Я / Учень / Капітан команди", font=("Arial", 9, "italic"), fg="#666",
         bg="#F4F6F9").grid(row=0, column=2, sticky="w")

# 2. Сторона 2
party2Var = tk.StringVar()
tk.Label(form_frame, text="2. З ким конфлікт (опонент):", font=("Arial", 10, "bold"), bg="#F4F6F9").grid(row=1,
                                                                                                         column=0,
                                                                                                         sticky="w",
                                                                                                         pady=6)
tk.Entry(form_frame, textvariable=party2Var, width=32, font=("Arial", 10)).grid(row=1, column=1, sticky="w", pady=6,
                                                                                padx=10)
tk.Label(form_frame, text="Наприклад: Однокласник / Друг / Батьки", font=("Arial", 9, "italic"), fg="#666",
         bg="#F4F6F9").grid(row=1, column=2, sticky="w")

# 3. Предмет конфлікту
topicVar = tk.StringVar()
tk.Label(form_frame, text="3. Через що посварилися:", font=("Arial", 10, "bold"), bg="#F4F6F9").grid(row=2, column=0,
                                                                                                     sticky="w", pady=6)
tk.Entry(form_frame, textvariable=topicVar, width=32, font=("Arial", 10)).grid(row=2, column=1, sticky="w", pady=6,
                                                                               padx=10)
topic_comment = tk.Label(form_frame, font=("Arial", 9, "bold"), bg="#F4F6F9")
topic_comment.grid(row=2, column=2, sticky="w")
topicVar.trace_add("write", on_topic_change)

# 4. Тип конфлікту
tk.Label(form_frame, text="4. Тип конфлікту:", font=("Arial", 10, "bold"), bg="#F4F6F9").grid(row=3, column=0,
                                                                                              sticky="w", pady=6)
type_combobox = ttk.Combobox(
    form_frame,
    values=[
        "Між двома людьми",
        "У компанії друзів / у класі",
        "Між різними групами / командами",
        "Сам із собою (внутрішній конфлікт)"
    ],
    state="readonly", width=30, font=("Arial", 10)
)
type_combobox.current(0)
type_combobox.bind("<<ComboboxSelected>>", on_type_change)
type_combobox.grid(row=3, column=1, sticky="w", pady=6, padx=10)
type_comment = tk.Label(form_frame, font=("Arial", 9, "bold"), bg="#F4F6F9")
type_comment.grid(row=3, column=2, sticky="w")
on_type_change()

# 5. Рівень напруги (створюємо label ДО trace_add!)
tensionVar = tk.IntVar(value=5)
tk.Label(form_frame, text="5. Наскільки все серйозно (1–10):", font=("Arial", 10, "bold"), bg="#F4F6F9").grid(row=4,
                                                                                                              column=0,
                                                                                                              sticky="w",
                                                                                                              pady=6)
tk.Spinbox(form_frame, from_=1, to=10, textvariable=tensionVar, width=10, font=("Arial", 10)).grid(row=4, column=1,
                                                                                                   sticky="w", pady=6,
                                                                                                   padx=10)
tension_comment = tk.Label(form_frame, font=("Arial", 9, "bold"), bg="#F4F6F9")
tension_comment.grid(row=4, column=2, sticky="w")
tensionVar.trace_add("write", on_tension_change)
on_tension_change()

# 6–9. Радіокнопки параметрів
rel_var = create_labeled_row(
    form_frame, "6. Наскільки тобі важливі стосунки:",
    ["Дуже важливі", "Середньо", "Байдуже"], row=5, default_value="Дуже важливі"
)

goal_var = create_labeled_row(
    form_frame, "7. Наскільки важливо відстояти своє:",
    ["Дуже важливо", "Середньо", "Не принципово"], row=6, default_value="Дуже важливо"
)

emotions_var = create_labeled_row(
    form_frame, "8. Який зараз настрій у сторін:",
    ["Спокійний", "Напружений", "Всі на взводі"], row=7, default_value="Напружений"
)

mediator_var = create_labeled_row(
    form_frame, "9. Чи потрібен посередник (третя особа):",
    ["Ні, самі розберемось", "Так, хай хтось розсудить"], row=8, default_value="Ні, самі розберемось"
)

# 10. Бажаний результат
tk.Label(form_frame, text="10. Чим усе має закінчитися\n(ідеальний варіант):", font=("Arial", 10, "bold"), bg="#F4F6F9",
         justify="left").grid(row=9, column=0, sticky="nw", pady=10)
outcome_text = tk.Text(form_frame, width=48, height=4, font=("Arial", 10))
outcome_text.grid(row=9, column=1, columnspan=2, sticky="w", pady=10, padx=10)

# Кнопки внизу
btn_frame = tk.Frame(root, bg="#F4F6F9", pady=15)
btn_frame.pack()

submit_btn = tk.Button(
    btn_frame, text="Зробити Word-документ із планом",
    command=generate_word_plan, bg="#2E7D32", fg="white",
    font=("Arial", 11, "bold"), padx=20, pady=10, cursor="hand2"
)
submit_btn.pack(side="left", padx=10)

bonus_btn = tk.Button(
    btn_frame, text="🎁 Бонус",
    command=open_bonus, bg="#FF6F00", fg="white",
    font=("Arial", 11, "bold"), padx=18, pady=10, cursor="hand2"
)
bonus_btn.pack(side="left", padx=10)

root.mainloop()