"""
git 테스트
기안지 PDF -> 엑셀 (간단 UI)

1) [PDF 추가]로 파일 선택  2) [추출]로 미리보기 확인  3) [엑셀에 저장]
"""
import os
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from pdf_to_excel import COLUMNS, extract, save_rows

HERE = Path(__file__).resolve().parent


def show(value, col):
    """미리보기 표에 보여줄 글자 (엑셀에는 원래 값이 저장됨)."""
    if value is None:
        return "(없음)"
    if col == "명목금액":
        return f"{value:,}"
    if col == "스왑 스프레드":
        return f"{value:.2%}"
    if col == "settle date":
        return value.strftime("%Y-%m-%d")
    return str(value)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("기안지 PDF → 엑셀")
        self.geometry("1000x620")
        self.minsize(800, 500)
        self.pdfs = []   # 선택된 PDF 경로
        self.rows = []   # 추출 결과 (저장 대기)

        pad = {"padx": 8, "pady": 4}

        # 1. PDF 목록
        f1 = ttk.LabelFrame(self, text="1. PDF 파일")
        f1.pack(fill="x", **pad)
        btns = ttk.Frame(f1)
        btns.pack(side="right", fill="y", padx=4, pady=4)
        ttk.Button(btns, text="PDF 추가...", command=self.add_pdfs).pack(fill="x", pady=2)
        ttk.Button(btns, text="선택 삭제", command=self.remove_selected).pack(fill="x", pady=2)
        ttk.Button(btns, text="모두 비우기", command=self.clear_pdfs).pack(fill="x", pady=2)
        self.listbox = tk.Listbox(f1, height=6, selectmode="extended")
        self.listbox.pack(side="left", fill="both", expand=True, padx=4, pady=4)

        # 2. 저장할 엑셀
        f2 = ttk.LabelFrame(self, text="2. 저장할 엑셀 파일 (있으면 아래에 이어서 추가)")
        f2.pack(fill="x", **pad)
        self.out_var = tk.StringVar(value=str(HERE / "결과.xlsx"))
        ttk.Entry(f2, textvariable=self.out_var).pack(side="left", fill="x", expand=True, padx=4, pady=4)
        ttk.Button(f2, text="찾아보기...", command=self.choose_out).pack(side="left", padx=4)

        # 3. 실행 버튼
        f3 = ttk.Frame(self)
        f3.pack(fill="x", **pad)
        ttk.Button(f3, text="▶ 추출 (미리보기)", command=self.run_extract).pack(side="left", padx=4)
        self.save_btn = ttk.Button(f3, text="💾 엑셀에 저장", command=self.save, state="disabled")
        self.save_btn.pack(side="left", padx=4)
        ttk.Button(f3, text="엑셀 파일 열기", command=self.open_excel).pack(side="left", padx=4)

        # 4. 결과 미리보기
        f4 = ttk.LabelFrame(self, text="3. 추출 결과 미리보기")
        f4.pack(fill="both", expand=True, **pad)
        self.tree = ttk.Treeview(f4, columns=COLUMNS, show="headings")
        for col, w in zip(COLUMNS, [260, 70, 150, 120, 100, 90, 90]):
            self.tree.heading(col, text=col)
            self.tree.column(col, width=w, anchor="w" if col in ("파일명", "문서번호") else "center")
        self.tree.tag_configure("warn", background="#fff3cd")
        sb = ttk.Scrollbar(f4, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(4, 0), pady=4)
        sb.pack(side="left", fill="y", pady=4)

        # 상태 표시줄
        self.status = tk.StringVar(value="PDF를 추가하세요.")
        ttk.Label(self, textvariable=self.status, anchor="w", relief="sunken").pack(fill="x", side="bottom")

    # --- PDF 목록 ---
    def add_pdfs(self):
        files = filedialog.askopenfilenames(title="기안지 PDF 선택", filetypes=[("PDF", "*.pdf")])
        for f in files:
            if f not in self.pdfs:
                self.pdfs.append(f)
                self.listbox.insert("end", f)
        self.status.set(f"PDF {len(self.pdfs)}개 선택됨")

    def remove_selected(self):
        for i in reversed(self.listbox.curselection()):
            self.listbox.delete(i)
            del self.pdfs[i]
        self.status.set(f"PDF {len(self.pdfs)}개 선택됨")

    def clear_pdfs(self):
        self.listbox.delete(0, "end")
        self.pdfs.clear()
        self.status.set("PDF를 추가하세요.")

    def choose_out(self):
        f = filedialog.asksaveasfilename(title="저장할 엑셀", defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")], confirmoverwrite=False)
        if f:
            self.out_var.set(f)

    # --- 실행 ---
    def run_extract(self):
        if not self.pdfs:
            messagebox.showinfo("알림", "먼저 PDF를 추가하세요.")
            return
        self.tree.delete(*self.tree.get_children())
        self.rows, errors, warns = [], [], 0
        for pdf in self.pdfs:
            try:
                rows = extract(pdf)
            except Exception as e:
                errors.append(f"{Path(pdf).name}: {e}")
                continue
            for row in rows:
                missing = None in row
                warns += missing
                self.tree.insert("", "end", values=[show(v, c) for v, c in zip(row, COLUMNS)],
                                 tags=("warn",) if missing else ())
            self.rows += rows

        self.save_btn.config(state="normal" if self.rows else "disabled")
        msg = f"추출 {len(self.rows)}행"
        if warns:
            msg += f" · 빈 값 있는 행 {warns}개 (노란색)"
        if errors:
            msg += f" · 오류 {len(errors)}건"
            messagebox.showwarning("읽지 못한 PDF", "\n".join(errors))
        self.status.set(msg + " — 확인 후 [엑셀에 저장]을 누르세요.")

    def save(self):
        out = self.out_var.get().strip()
        if not out:
            messagebox.showinfo("알림", "저장할 엑셀 파일을 지정하세요.")
            return
        try:
            save_rows(self.rows, out)
        except PermissionError:
            messagebox.showerror("저장 실패", "엑셀 파일이 열려 있습니다. 엑셀을 닫고 다시 저장하세요.")
            return
        except Exception as e:
            messagebox.showerror("저장 실패", str(e))
            return
        self.status.set(f"{len(self.rows)}행 저장 완료: {out}")
        self.rows = []
        self.save_btn.config(state="disabled")  # 같은 내용 두 번 저장 방지
        if messagebox.askyesno("저장 완료", "저장했습니다. 엑셀 파일을 열까요?"):
            self.open_excel()

    def open_excel(self):
        out = self.out_var.get().strip()
        if Path(out).exists():
            os.startfile(out)
        else:
            messagebox.showinfo("알림", "아직 엑셀 파일이 없습니다.")


if __name__ == "__main__":
    App().mainloop()
