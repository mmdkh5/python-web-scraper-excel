import csv
from collections import Counter

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

rows = list(csv.DictReader(open("books.csv", encoding="utf-8")))
cats = Counter(r["Category"] for r in rows if r["Category"] not in ("Default", "Add a comment")).most_common(8)[::-1]

INK, SEA, MAG, PAPER = "#13242e", "#bfe3ee", "#d6127e", "#fbfbf2"
fig = plt.figure(figsize=(16, 12), dpi=100, facecolor=PAPER)

fig.text(0.05, 0.93, "Web scraper: 1,000 records to Excel", fontsize=40, weight="bold", color=INK)
fig.text(0.05, 0.885, "Python · requests · BeautifulSoup · openpyxl   |   pagination + record-count validation",
         fontsize=19, color="#4a5d68")

# Key figures
for i, (num, lab) in enumerate([("1,000", "records scraped"), ("50", "categories"), ("100%", "count match")]):
    x = 0.05 + i * 0.31
    fig.patches.append(plt.Rectangle((x, 0.70), 0.28, 0.14, transform=fig.transFigure,
                                     color=SEA if i < 2 else MAG, zorder=0))
    fig.text(x + 0.02, 0.765, num, fontsize=46, weight="bold", color=INK if i < 2 else "white")
    fig.text(x + 0.02, 0.72, lab, fontsize=18, color=INK if i < 2 else "white")

# Bar chart
ax = fig.add_axes([0.2, 0.36, 0.75, 0.29], facecolor=PAPER)
ax.barh([c for c, _ in cats], [n for _, n in cats], color=INK)
ax.barh(cats[-1][0], cats[-1][1], color=MAG)
for s in ("top", "right"):
    ax.spines[s].set_visible(False)
ax.tick_params(labelsize=15, colors=INK)
ax.set_title("Books per category (top 8)", fontsize=20, color=INK, loc="left", pad=12)

# Table preview
tab = fig.add_axes([0.05, 0.04, 0.9, 0.27])
tab.axis("off")
sample = [[r["Title"][:42], r["Category"], f'£{float(r["Price (GBP)"]):.2f}', "★" * int(r["Rating"]), "Yes" if r["In stock"] == "True" else "No"]
          for r in rows[5::170][:6]]
t = tab.table(cellText=sample, colLabels=["Title", "Category", "Price", "Rating", "In stock"],
              colWidths=[0.46, 0.18, 0.1, 0.14, 0.12], loc="upper left", cellLoc="left")
t.auto_set_font_size(False)
t.set_fontsize(14)
t.scale(1, 2.1)
for (r, c), cell in t.get_celld().items():
    cell.set_edgecolor("#d9d6c4")
    if r == 0:
        cell.set_facecolor(INK)
        cell.get_text().set_color("white")
        cell.get_text().set_weight("bold")
    else:
        cell.set_facecolor("white")

fig.savefig("cover.png", facecolor=PAPER)
print("cover.png written")
