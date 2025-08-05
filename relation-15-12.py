import pandas as pd
import os
import itertools
from tqdm import tqdm
from multiprocessing import Pool, cpu_count
import tkinter as tk
from tkinter import filedialog

class VoucherMatcher:
    TOLERANCE = 1e-3
    MAX_COMB_LIMIT = 30 # حداکثر ترکیب در مراحل پیشرفته

    def __init__(self):
        self.df = None

    def load_data(self):
        root = tk.Tk()
        root.withdraw()

        print("لطفاً فایل اکسل ورودی را انتخاب کنید...")
        input_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if not input_path:
            print("❌ هیچ فایلی انتخاب نشد.")
            return False

        df = pd.read_excel(input_path)
        needed_cols = ['VoucherNumber', 'CreditorAmount', 'DebtorAmount', 'DescriptionRow', 'Name']
        for col in needed_cols:
            if col not in df.columns:
                raise ValueError(f"ستون {col} در فایل ورودی موجود نیست.")

        df = df[needed_cols].copy()
        df.reset_index(drop=True, inplace=True)
        df['RowID'] = df.index + 1
        df['MatchID'] = None
        df['RelationType'] = None

        self.df = df
        return True

    def process_group(self, args):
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

        if relation == "1-1":
            d = debtors.iloc[0]
            c = creditors.iloc[0]
            if abs(d.DebtorAmount - c.CreditorAmount) < self.TOLERANCE:
                group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID

        elif relation == "1-چ":
            d = debtors.iloc[0]
            matched = False
            for r in range(1, min(max_comb_size, n_c) + 1):
                for combo in itertools.combinations(creditors.itertuples(), r):
                    total = sum(c.CreditorAmount for c in combo)
                    if abs(total - d.DebtorAmount) < self.TOLERANCE:
                        group.loc[group['RowID'] == d.RowID, 'MatchID'] = ",".join(str(c.RowID) for c in combo)
                        for c in combo:
                            group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                        matched = True
                        break
                if matched:
                    break

        elif relation == "چ-1":
            c = creditors.iloc[0]
            matched = False
            for r in range(1, min(max_comb_size, n_d) + 1):
                for combo in itertools.combinations(debtors.itertuples(), r):
                    total = sum(d.DebtorAmount for d in combo)
                    if abs(total - c.CreditorAmount) < self.TOLERANCE:
                        group.loc[group['RowID'] == c.RowID, 'MatchID'] = ",".join(str(d.RowID) for d in combo)
                        for d in combo:
                            group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                        matched = True
                        break
                if matched:
                    break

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
                            break

        return group

    def safe_save_path(self, base_path, filename):
        path = os.path.join(base_path, filename)
        if os.path.exists(path):
            name, ext = os.path.splitext(filename)
            i = 1
            while os.path.exists(path):
                path = os.path.join(base_path, f"{name}_{i}{ext}")
                i += 1
        return path

    def run(self):
        if not self.load_data():
            return

        # مرحله اول: تطبیق سریع و ساده
        print("🚀 اجرای مرحله اول: تطبیق سریع و ساده...")
        voucher_groups = list(self.df.groupby('VoucherNumber'))
        final_rows = []
        for voucher_number, group in tqdm(voucher_groups, desc="پردازش اسناد مرحله اول"):
            processed_group = self.process_group((group, 1))
            final_rows.append(processed_group)
        self.df = pd.concat(final_rows, ignore_index=True)

        # مرحله دوم به بعد: افزایش تدریجی MAX_COMB_SIZE برای مابقی داده‌ها
        for max_comb in range(2, self.MAX_COMB_LIMIT + 1):
            unmatched_df = self.df[self.df['MatchID'].isnull()]
            if unmatched_df.empty:
                print("✅ همه ردیف‌ها تطبیق داده شده‌اند.")
                break

            counts = unmatched_df['VoucherNumber'].value_counts()
            valid_vouchers = counts[counts < max_comb + 2].index
            filtered_df = unmatched_df[unmatched_df['VoucherNumber'].isin(valid_vouchers)]

            if filtered_df.empty:
                print(f"⏭️ هیچ گروهی برای MAX_COMB_SIZE = {max_comb} وجود ندارد.")
                continue

            groups = [(group, max_comb) for _, group in filtered_df.groupby('VoucherNumber')]
            print(f"🚀 اجرای مرحله ترکیب پیشرفته با MAX_COMB_SIZE = {max_comb} ...")

            with Pool(cpu_count()) as pool:
                results = list(tqdm(pool.imap(self.process_group, groups), total=len(groups), desc=f"پردازش مرحله {max_comb}"))

            updated_result = pd.concat(results, ignore_index=True)

            # به‌روزرسانی ستون MatchID و RelationType در دیتافریم اصلی
            for _, row in updated_result.iterrows():
                if pd.notnull(row['MatchID']):
                    self.df.loc[self.df['RowID'] == row['RowID'], 'MatchID'] = row['MatchID']
                    self.df.loc[self.df['RowID'] == row['RowID'], 'RelationType'] = row['RelationType']

        # ذخیره خروجی‌ها
        print("📦 ذخیره‌سازی خروجی‌ها...")
        matched_df = self.df[self.df['MatchID'].notnull()].copy()
        unmatched_df = self.df[self.df['MatchID'].isnull()].copy()

        root = tk.Tk()
        root.withdraw()
        output_dir = filedialog.askdirectory(title="لطفاً پوشه‌ای برای ذخیره خروجی انتخاب کنید...")
        if not output_dir:
            print("❌ پوشه‌ای انتخاب نشد.")
            return

        matched_path = self.safe_save_path(output_dir, "matched_rows.xlsx")
        unmatched_path = self.safe_save_path(output_dir, "unmatched_rows.xlsx")
        full_path = self.safe_save_path(output_dir, "all_results.xlsx")

        matched_df.to_excel(matched_path, index=False)
        unmatched_df.to_excel(unmatched_path, index=False)
        self.df.to_excel(full_path, index=False)

        print("✅ عملیات با موفقیت انجام شد.")
        print(f"🔹 سطرهای تطبیق داده شده: {matched_path}")
        print(f"🔸 سطرهای بدون تطبیق: {unmatched_path}")
        print(f"📄 فایل کامل: {full_path}")

if __name__ == "__main__":
    matcher = VoucherMatcher()
    matcher.run()
