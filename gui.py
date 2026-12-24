"""Оконный интерфейс для выбора хакатонов."""
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tkinter import filedialog, messagebox
from zipfile import BadZipFile

from main import MONTHS, solve, total


def points(value):
    return f"{value:,f}".replace(",", " ").replace(".", ",")


class Schedule:
    def __init__(self, root):
        self.root = root
        self.worker = ThreadPoolExecutor(max_workers=1)
        root.title("Хакатоны · План на год")
        root.configure(bg="white")
        root.minsize(620, 510)
        root.geometry("690x562")
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.bind("<Control-o>", self.choose)
        header = tk.Frame(root, bg="#152b42", padx=22, pady=16)
        header.pack(fill="x")
        self.button = tk.Button(
            header, text="Выбрать XLSX…", command=self.choose,
            font=("Segoe UI", 10, "bold"), cursor="hand2", relief="flat",
            bg="#75ead2", activebackground="#a0f4e3", fg="#102f39", padx=16, pady=6,
        )
        self.button.pack(side="right")
        self.caption = tk.Label(header, text="Максимум за год", anchor="w",
                                font=("Segoe UI", 10), bg=header["bg"], fg="#c1d5e6")
        self.caption.pack(fill="x")
        self.amount = tk.Label(header, text="—", anchor="w", font=("Segoe UI", 21, "bold"),
                               fg="white", bg=header["bg"])
        self.amount.pack(fill="x")
        self.status = tk.Label(root, text="Выберите файл с хакатонами", anchor="w",
                               font=("Segoe UI", 10), bg="#eef3f8", fg="#415873", padx=22, pady=7)
        self.status.pack(fill="x")
        self.table = tk.Canvas(root, bg="white", highlightthickness=0)
        self.table.pack(fill="both", expand=True)
        self.table.bind("<Configure>", self.draw)
        self.table.bind("<Button-1>", self.show_row)
        self.best = {}
        self.path = Path(__file__).with_name("Khakatony.xlsx")
        if self.path.is_file():
            self.load(self.path)

    def choose(self, event=None):
        if self.button["state"] == "disabled":
            return
        path = filedialog.askopenfilename(parent=self.root, title="Выберите таблицу хакатонов",
                                          initialdir=self.path.parent,
                                          filetypes=[("Книга Excel", "*.xlsx")])
        if path:
            self.load(Path(path))

    def load(self, path):
        self.button.configure(state="disabled")
        self.status.configure(text=f"Чтение файла {path.name}…")
        future = self.worker.submit(solve, path)
        self.root.after(40, self.finish, path, future)

    def finish(self, path, future):
        if not future.done():
            self.root.after(40, self.finish, path, future)
            return
        self.button.configure(state="normal")
        try:
            best = future.result()
            result = points(total(best))
        except Exception as exc:
            self.status.configure(text=self.path.name if self.best else "Выберите другую книгу XLSX")
            reason = "Файл повреждён или имеет другой формат." if isinstance(exc, BadZipFile) else str(exc)
            messagebox.showerror("Не удалось прочитать таблицу", f"{path.name}\n\n{reason}", parent=self.root)
            return
        self.best, self.path = best, path
        self.status.configure(text=f"{path.name}   ·   12 мероприятий")
        self.amount.configure(text=result)
        self.caption.configure(text="Максимум очков за год")
        self.draw()

    def draw(self, event=None):
        c = self.table
        c.delete("all")
        width, height = c.winfo_width(), c.winfo_height()
        if not self.best:
            c.create_text(width / 2, height / 2, text="Выберите XLSX, чтобы увидеть план на год",
                          font=("Segoe UI", 12), fill="#526982")
            return
        step = (height - 44) / len(MONTHS)
        start, end = width * .59, width - 122
        for x, label in [(22, "Месяц"), (136, "Хакатон"), (width - 22, "Очки")]:
            c.create_text(x, 19, text=label, anchor="e" if label == "Очки" else "w",
                          fill="#556983", font=("Segoe UI", 10, "bold"))
        scores = [v for _, v in self.best.values()]
        low, high = min(0, *scores), max(0, *scores)

        def position(value):
            return start + (end - start) * float((value - low) / (high - low or 1))

        for i, month in enumerate(MONTHS):
            name, score = self.best[month]
            y = 38 + (i + .5) * step
            if i % 2 == 0:
                c.create_rectangle(0, y-step/2, width, y+step/2, fill="#f3f7fa", outline="")
            c.create_text(22, y, text=month, anchor="w", fill="#435b73", font=("Segoe UI", 10))
            item = c.create_text(136, y, text=name, anchor="w", fill="#142d44", font=("Segoe UI", 10))
            if c.bbox(item)[2] > start - 10:
                index = c.index(item, f"@{int(start - 28)},{int(y)}")
                c.itemconfigure(item, text=name[:index] + "…")
            color = "#c34542" if score < 0 else "#008777"
            c.create_rectangle(start, y-4, end, y+4, fill="#dfe9ef", outline="")
            c.create_rectangle(position(0), y-4, position(score), y+4, fill=color, outline="")
            c.create_text(width-22, y, text=points(score), anchor="e", fill="#142d44",
                          font=("Segoe UI", 10, "bold"))

    def show_row(self, event):
        index = int((event.y - 38) // ((self.table.winfo_height() - 44) / len(MONTHS)))
        if self.best and 0 <= index < len(MONTHS):
            month = MONTHS[index]
            name, score = self.best[month]
            messagebox.showinfo(month, f"{name}\n{points(score)} очк.", parent=self.root)

    def close(self):
        self.worker.shutdown(wait=False, cancel_futures=True)
        self.root.destroy()


if __name__ == "__main__":
    window = tk.Tk()
    Schedule(window)
    window.mainloop()
