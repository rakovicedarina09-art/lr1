import os
import re
import pandas as pd
import matplotlib.pyplot as plt

FOLDER = "dolg_stud"


def load_all_files(folder):
    data_list = []
    for filename in os.listdir(folder):
        if filename.endswith(".xls"):
            match = re.search(r"(\d{2}\.\d{2}\.\d{4})", filename)
            if not match:
                continue
            date_str = match.group(1)
            df = pd.read_excel(os.path.join(folder, filename))
            df.columns = df.columns.str.strip()
            df["Дата"] = pd.to_datetime(date_str, format="%d.%m.%Y")
            df["Дата_стр"] = date_str
            data_list.append(df)
    full_df = pd.concat(data_list, ignore_index=True)
    return full_df.sort_values("Дата")

df_all = load_all_files(FOLDER)
dates_order = df_all["Дата_стр"].unique().tolist()


students_table = df_all.pivot_table(
    index=["Група", "П.І.Б."],
    columns="Дата_стр",
    values="Кількість боргів",
    aggfunc="sum",
    fill_value=0
)[dates_order]

students_table.to_excel("students_dynamics.xlsx")
print("Студенти (фрагмент):")
print(students_table.head(5))

top_students = students_table.sort_values(by=dates_order[-1], ascending=False).head(5)
plt.figure(figsize=(11, 5))
for (group, name), row in top_students.iterrows():
    plt.plot(dates_order, row.values, marker="o", label=f"{name} ({group})")
plt.title("Динаміка боргів за студентами (Топ-5)")
plt.xlabel("Дата")
plt.ylabel("Кількість боргів")
plt.grid(True, alpha=0.3)
plt.legend(fontsize=8)
plt.tight_layout()
plt.savefig("students_chart.png", dpi=150)
plt.close()


groups_table = df_all.pivot_table(
    index="Група",
    columns="Дата_стр",
    values="Кількість боргів",
    aggfunc="sum",
    fill_value=0
)[dates_order]

groups_table.to_excel("groups_dynamics.xlsx")
print("\nГрупи (фрагмент):")
print(groups_table.head(5))

top_groups = groups_table.sort_values(by=dates_order[-1], ascending=False).head(5)
plt.figure(figsize=(11, 5))
for group, row in top_groups.iterrows():
    plt.plot(dates_order, row.values, marker="o", label=group)
plt.title("Динаміка боргів за групами (Топ-5)")
plt.xlabel("Дата")
plt.ylabel("Кількість боргів")
plt.grid(True, alpha=0.3)
plt.legend()
plt.tight_layout()
plt.savefig("groups_chart.png", dpi=150)
plt.close()


fin_study_table = df_all.pivot_table(
    index=["Форма фінансування", "Форма навчання"],
    columns="Дата_стр",
    values="Кількість боргів",
    aggfunc="sum",
    fill_value=0
)[dates_order]

fin_study_table.to_excel("finance_study_dynamics.xlsx")
print("\nФорма фінансування та навчання:")
print(fin_study_table)

plt.figure(figsize=(10, 5))
for (fin, study), row in fin_study_table.iterrows():
    plt.plot(dates_order, row.values, marker="o", label=f"{fin} ({study})")
plt.title("Динаміка боргів за формою фінансування та навчання")
plt.xlabel("Дата")
plt.ylabel("Кількість боргів")
plt.grid(True, alpha=0.3)
plt.legend()
plt.tight_layout()
plt.savefig("finance_study_chart.png", dpi=150)
plt.close()


disc_df = df_all[["П.І.Б.", "Дата_стр", "Назва дисциплін"]].copy()
disc_df["Назва дисциплін"] = disc_df["Назва дисциплін"].astype(str).str.split(", ")
disc_df = disc_df.explode("Назва дисциплін")
disc_df["Назва дисциплін"] = disc_df["Назва дисциплін"].str.strip()
disc_df = disc_df[disc_df["Назва дисциплін"].ne("") & disc_df["Назва дисциплін"].ne("nan")]

disciplines_table = disc_df.pivot_table(
    index="Назва дисциплін",
    columns="Дата_стр",
    values="П.І.Б.",
    aggfunc="count",
    fill_value=0
)[dates_order]

disciplines_table.to_excel("disciplines_dynamics.xlsx")
print("\nДисципліни (фрагмент):")
print(disciplines_table.head(5))

top_disciplines = disciplines_table.sort_values(by=dates_order[-1], ascending=False).head(5)
plt.figure(figsize=(12, 5))
for disc, row in top_disciplines.iterrows():
    plt.plot(dates_order, row.values, marker="o", label=disc)
plt.title("Динаміка боргів за дисциплінами (Топ-5)")
plt.xlabel("Дата")
plt.ylabel("Кількість боргів")
plt.grid(True, alpha=0.3)
plt.legend(fontsize=8)
plt.tight_layout()
plt.savefig("disciplines_chart.png", dpi=150)
plt.close()

print("\nГотово! Всі таблиці (.xlsx) та графіки (.png) збережено.")
