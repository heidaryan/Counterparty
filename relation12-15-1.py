import pandas as pd
import os
import itertools
from tqdm import tqdm
from multiprocessing import Pool, cpu_count
import tkinter as tk
from tkinter import filedialog

class VoucherMatcher:
    TOLERANCE = 1e-3
    MAX_COMB_LIMIT = 200  # حداکثر ترکیب

    def __init__(self):
        self.original_df = None
        self.updated_df = None
        self.output_dir = None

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

    def safe_save_path(self, base_path, filename):
        path = os.path.join(base_path, filename)
        if os.path.exists(path):
            name, ext = os.path.splitext(filename)
            i = 1
            while os.path.exists(path):
                path = os.path.join(base_path, f"{name}_{i}{ext}")
                i += 1
        return path

    def save_progress(self, step):
        # ذخیره مچ شده‌ها و باقی‌مانده‌ها بعد از هر مرحله
        matched_df = self.updated_df[self.updated_df['MatchID'].notnull()].copy()
        unmatched_df = self.updated_df[self.updated_df['MatchID'].isnull()].copy()

        matched_path = os.path.join(self.output_dir, f"matched_rows_step_{step}.xlsx")
        unmatched_path = os.path.join(self.output_dir, f"unmatched_rows_step_{step}.xlsx")

        matched_df.to_excel(matched_path, index=False)
        unmatched_df.to_excel(unmatched_path, index=False)

        print(f"💾 ذخیره پیشرفت مرحله {step} انجام شد.")

    def run(self):
        root = tk.Tk()
        root.withdraw()

        print("لطفاً پوشه‌ای برای ذخیره خروجی انتخاب کنید...")
        self.output_dir = filedialog.askdirectory()
        if not self.output_dir:
            print("❌ پوشه‌ای انتخاب نشد.")
            return

        # اگر فایل ذخیره شده مرحله قبل وجود داشت، از آن بارگذاری کن
        last_step = 1
        unmatched_path = os.path.join(self.output_dir, f"unmatched_rows_step_{last_step}.xlsx")
        if os.path.exists(unmatched_path):
            print("⏳ فایل مرحله قبل پیدا شد، بارگذاری می‌شود...")
            self.updated_df = pd.read_excel(unmatched_path)
        else:
            print("لطفاً فایل اکسل ورودی را انتخاب کنید...")
            input_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
            if not input_path:
                print("❌ هیچ فایلی انتخاب نشد.")
                return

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
            self.updated_df = df.copy()

        for max_comb in range(2, self.MAX_COMB_LIMIT + 1):
            print(f"\n🚀 مرحله ترکیب با MAX_COMB_SIZE = {max_comb}")

            current_df = self.updated_df[self.updated_df['MatchID'].isnull()].copy()

            if current_df.empty:
                print("✅ تمامی ردیف‌ها مچ شده‌اند.")
                break

            counts = current_df['VoucherNumber'].value_counts()
            valid_vouchers = counts[counts < max_comb + 2].index
            filtered_df = current_df[current_df['VoucherNumber'].isin(valid_vouchers)].copy()

            if filtered_df.empty:
                print(f"⏭️ هیچ گروهی برای مرحله ترکیب {max_comb} وجود ندارد.")
                continue

            groups = [(group, max_comb) for _, group in filtered_df.groupby('VoucherNumber')]

            with Pool(cpu_count()) as pool:
                results = list(tqdm(pool.imap(self.process_single_voucher, groups), total=len(groups), desc="در حال پردازش..."))

            updated_result = pd.concat(results, ignore_index=True)

            # آپدیت ستون MatchID و RelationType در دیتافریم اصلی به صورت دسته‌ای
            updates = updated_result[updated_result['MatchID'].notnull()][['RowID', 'MatchID', 'RelationType']]
            for idx, row in updates.iterrows():
                self.updated_df.loc[self.updated_df['RowID'] == row['RowID'], ['MatchID', 'RelationType']] = row[['MatchID', 'RelationType']].values

            # ذخیره پیشرفت مرحله
            self.save_progress(max_comb)

        print("\n✅ عملیات به پایان رسید.")
        print(f"خروجی‌ها در پوشه: {self.output_dir}")

if __name__ == "__main__":
    matcher = VoucherMatcher()
    matcher.run()
