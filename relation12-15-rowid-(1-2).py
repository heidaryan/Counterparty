import pandas as pd
import os
import itertools
from tqdm import tqdm
from multiprocessing import Pool, cpu_count
import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox

class VoucherMatcher:
    TOLERANCE = 1e-3

    def __init__(self):
        self.updated_df = None
        self.output_dir = None
        self.last_step = 0

    def process_single_voucher(self, args):
        group, max_comb_size = args
        group = group.copy()
        debtors = group[group['DebtorAmount'] > 0]
        creditors = group[group['CreditorAmount'] > 0]

        n_d = len(debtors)
        n_c = len(creditors)

        if n_d == 1 and n_c == 1:
            relation = "1-1"
        elif n_d == 1:
            relation = "1-چ"
        elif n_c == 1:
            relation = "چ-1"
        else:
            relation = "چ-چ"

        group['RelationType'] = relation
        group['MatchID'] = None

        if relation == "1-1":
            d = debtors.iloc[0]
            c = creditors.iloc[0]
            if abs(d.DebtorAmount - c.CreditorAmount) < self.TOLERANCE:
                group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID

        elif relation == "1-چ":
            d = debtors.iloc[0]
            for r in range(1, min(max_comb_size, n_c) + 1):
                for combo in itertools.combinations(creditors.itertuples(), r):
                    total = sum(c.CreditorAmount for c in combo)
                    if abs(total - d.DebtorAmount) < self.TOLERANCE:
                        group.loc[group['RowID'] == d.RowID, 'MatchID'] = ",".join(str(c.RowID) for c in combo)
                        for c in combo:
                            group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                        return group

        elif relation == "چ-1":
            c = creditors.iloc[0]
            for r in range(1, min(max_comb_size, n_d) + 1):
                for combo in itertools.combinations(debtors.itertuples(), r):
                    total = sum(d.DebtorAmount for d in combo)
                    if abs(total - c.CreditorAmount) < self.TOLERANCE:
                        group.loc[group['RowID'] == c.RowID, 'MatchID'] = ",".join(str(d.RowID) for d in combo)
                        for d in combo:
                            group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                        return group

        else:  # چ-چ
            debtors_unused_idx = set(debtors.index)
            creditors_unused_idx = set(creditors.index)
            for i_d, d in debtors.iterrows():
                for i_c, c in creditors.iterrows():
                    if i_d in debtors_unused_idx and i_c in creditors_unused_idx:
                        if abs(d.DebtorAmount - c.CreditorAmount) < self.TOLERANCE:
                            group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                            group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                            debtors_unused_idx.remove(i_d)
                            creditors_unused_idx.remove(i_c)
            return group

        return group

    def save_progress(self, step):
        matched_df = self.updated_df[self.updated_df['MatchID'].notnull()].copy()
        unmatched_df = self.updated_df[self.updated_df['MatchID'].isnull()].copy()

        matched_path = os.path.join(self.output_dir, f"matched_rows_step_{step}.xlsx")
        unmatched_path = os.path.join(self.output_dir, f"unmatched_rows_step_{step}.xlsx")

        matched_df.to_excel(matched_path, index=False)
        unmatched_df.to_excel(unmatched_path, index=False)

        print(f"💾 ذخیره پیشرفت مرحله {step} انجام شد.")

    def find_last_step(self):
        files = os.listdir(self.output_dir)
        steps = []
        for f in files:
            if f.startswith("unmatched_rows_step_") and f.endswith(".xlsx"):
                try:
                    num = int(f.replace("unmatched_rows_step_", "").replace(".xlsx", ""))
                    steps.append(num)
                except:
                    pass
        if steps:
            return max(steps)
        return 0

    def run(self):
        root = tk.Tk()
        root.withdraw()

        print("لطفاً پوشه‌ای برای ذخیره خروجی انتخاب کنید...")
        self.output_dir = filedialog.askdirectory()
        if not self.output_dir:
            messagebox.showerror("خطا", "پوشه‌ای انتخاب نشد.")
            return

        self.last_step = self.find_last_step()

        if self.last_step > 0:
            unmatched_path = os.path.join(self.output_dir, f"unmatched_rows_step_{self.last_step}.xlsx")
            print(f"⏳ فایل مرحله قبل ({self.last_step}) پیدا شد، بارگذاری می‌شود...")
            self.updated_df = pd.read_excel(unmatched_path)
        else:
            print("لطفاً فایل اکسل ورودی را انتخاب کنید...")
            input_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
            if not input_path:
                messagebox.showerror("خطا", "هیچ فایلی انتخاب نشد.")
                return

            df = pd.read_excel(input_path)
            needed_cols = ['VoucherNumber', 'CreditorAmount', 'DebtorAmount', 'DescriptionRow', 'Name', 'RowID']
            for col in needed_cols:
                if col not in df.columns:
                    messagebox.showerror("خطا", f"ستون {col} در فایل ورودی موجود نیست.")
                    return

            df['MatchID'] = None
            df['RelationType'] = None
            self.updated_df = df.copy()

        # گرفتن ورودی شروع و پایان ترکیب
        while True:
            try:
                start_comb = simpledialog.askinteger("شروع ترکیب", f"از چند شروع کنیم؟", minvalue=1)
                if start_comb is None:
                    messagebox.showinfo("لغو", "ورود مقدار شروع ترکیب لغو شد.")
                    return
                end_comb = simpledialog.askinteger("پایان ترکیب", "تا چند پیش برویم؟", minvalue=start_comb)
                if end_comb is None:
                    messagebox.showinfo("لغو", "ورود مقدار پایان ترکیب لغو شد.")
                    return
                break
            except Exception:
                messagebox.showerror("خطا", "لطفاً عدد صحیح وارد کنید.")

        step_counter = self.last_step + 1

        # اگر start_comb < 2 باشد، روابط ساده را هم انجام بده
        if start_comb < 2:
            current_df = self.updated_df[self.updated_df['MatchID'].isnull()].copy()
            voucher_groups = list(current_df.groupby('VoucherNumber'))

            one_to_one = [(g, 1) for _, g in voucher_groups if len(g[g['DebtorAmount'] > 0]) == 1 and len(g[g['CreditorAmount'] > 0]) == 1]
            many_to_many = [(g, 1) for _, g in voucher_groups if len(g[g['DebtorAmount'] > 0]) > 1 and len(g[g['CreditorAmount'] > 0]) > 1]
            one_to_many = [(g, 1) for _, g in voucher_groups if len(g[g['DebtorAmount'] > 0]) == 1 and len(g[g['CreditorAmount'] > 0]) > 1]
            many_to_one = [(g, 1) for _, g in voucher_groups if len(g[g['CreditorAmount'] > 0]) == 1 and len(g[g['DebtorAmount'] > 0]) > 1]

            def process_and_update(groups, desc, step_num):
                if not groups:
                    return step_num
                with Pool(cpu_count()) as pool:
                    results = list(tqdm(pool.imap(self.process_single_voucher, groups), total=len(groups), desc=desc))
                updated_result = pd.concat(results, ignore_index=True)
                updates = updated_result[updated_result['MatchID'].notnull()][['RowID', 'MatchID', 'RelationType']]
                new_matches_count = 0
                for idx, row in updates.iterrows():
                    row_id = row['RowID']
                    if pd.isnull(self.updated_df.loc[self.updated_df['RowID'] == row_id, 'MatchID'].values[0]):
                        self.updated_df.loc[self.updated_df['RowID'] == row_id, ['MatchID', 'RelationType']] = row[['MatchID', 'RelationType']].values
                        new_matches_count += 1
                if new_matches_count > 0:
                    self.save_progress(step_num)
                    step_num += 1
                return step_num

            step_counter = process_and_update(one_to_one + many_to_many, "روابط 1-1 و چ-چ", step_counter)
            step_counter = process_and_update(one_to_many, "روابط 1-چ", step_counter)
            step_counter = process_and_update(many_to_one, "روابط چ-1", step_counter)

        print(f"\n🚀 شروع ترکیب از {start_comb} تا {end_comb}...")

        for max_comb in range(start_comb, end_comb + 1):
            current_df = self.updated_df[self.updated_df['MatchID'].isnull()].copy()
            if current_df.empty:
                print("✅ همه ردیف‌ها مچ شده‌اند.")
                break

            counts = current_df['VoucherNumber'].value_counts()
            valid_vouchers = counts[counts < max_comb + 2].index
            filtered_df = current_df[current_df['VoucherNumber'].isin(valid_vouchers)].copy()

            if filtered_df.empty:
                continue

            groups = [(group, max_comb) for _, group in filtered_df.groupby('VoucherNumber')]

            with Pool(cpu_count()) as pool:
                results = list(tqdm(pool.imap(self.process_single_voucher, groups), total=len(groups), desc=f"مرحله {max_comb}"))

            updated_result = pd.concat(results, ignore_index=True)
            updates = updated_result[updated_result['MatchID'].notnull()][['RowID', 'MatchID', 'RelationType']]
            new_matches_count = 0
            for idx, row in updates.iterrows():
                row_id = row['RowID']
                if pd.isnull(self.updated_df.loc[self.updated_df['RowID'] == row_id, 'MatchID'].values[0]):
                    self.updated_df.loc[self.updated_df['RowID'] == row_id, ['MatchID', 'RelationType']] = row[['MatchID', 'RelationType']].values
                    new_matches_count += 1

            if new_matches_count > 0:
                self.save_progress(step_counter)
                step_counter += 1

        print("\n✅ عملیات به پایان رسید.")
        print(f"📁 خروجی در: {self.output_dir}")

if __name__ == "__main__":
    matcher = VoucherMatcher()
    matcher.run()
