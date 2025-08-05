import pandas as pd
import os
import itertools
from tqdm import tqdm
from multiprocessing import Pool, cpu_count
import tkinter as tk
from tkinter import filedialog

class VoucherMatcher:
    TOLERANCE = 1e-3
    MAX_COMB_SIZE = 12

    def __init__(self):
        self.original_df = None
        self.updated_df = None

    def process_single_voucher(self, group):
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
        matched_rows = set()

        if relation == "1-1":
            d = debtors.iloc[0]
            c = creditors.iloc[0]
            if abs(d.DebtorAmount - c.CreditorAmount) < self.TOLERANCE:
                group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                matched_rows.update([d.RowID, c.RowID])

        elif relation == "1-چ":
            d = debtors.iloc[0]
            matched = False
            for r in range(1, min(self.MAX_COMB_SIZE, n_c) + 1):
                for combo in itertools.combinations(creditors.itertuples(), r):
                    total = sum(c.CreditorAmount for c in combo)
                    if abs(total - d.DebtorAmount) < self.TOLERANCE:
                        group.loc[group['RowID'] == d.RowID, 'MatchID'] = ",".join(str(c.RowID) for c in combo)
                        for c in combo:
                            group.loc[group['RowID'] == c.RowID, 'MatchID'] = d.RowID
                        matched_rows.update([d.RowID] + [c.RowID for c in combo])
                        matched = True
                        break
                if matched:
                    break

        elif relation == "چ-1":
            c = creditors.iloc[0]
            matched = False
            for r in range(1, min(self.MAX_COMB_SIZE, n_d) + 1):
                for combo in itertools.combinations(debtors.itertuples(), r):
                    total = sum(d.DebtorAmount for d in combo)
                    if abs(total - c.CreditorAmount) < self.TOLERANCE:
                        group.loc[group['RowID'] == c.RowID, 'MatchID'] = ",".join(str(d.RowID) for d in combo)
                        for d in combo:
                            group.loc[group['RowID'] == d.RowID, 'MatchID'] = c.RowID
                        matched_rows.update([c.RowID] + [d.RowID for d in combo])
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
                            matched_rows.update([d.RowID, c.RowID])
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

    def update_and_save(self, result_df):
        updated_df = self.original_df.copy()
        updated_df.set_index('RowID', inplace=True)
        result_df.set_index('RowID', inplace=True)

        for col in ['MatchID', 'RelationType']:
            if col not in result_df.columns:
                result_df[col] = None

        updated_df[['MatchID', 'RelationType']] = result_df[['MatchID', 'RelationType']]
        updated_df.reset_index(inplace=True)

        return updated_df

    def run(self):
        root = tk.Tk()
        root.withdraw()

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
        self.original_df = df.copy()

        counts = df['VoucherNumber'].value_counts()
        valid_vouchers = counts[counts < 15].index
        filtered_df = df[df['VoucherNumber'].isin(valid_vouchers)].copy()

        groups = [group for _, group in filtered_df.groupby('VoucherNumber')]
        print(f"🔎 تعداد گروه‌های انتخاب‌شده برای پردازش: {len(groups)}")

        with Pool(cpu_count()) as pool:
            results = list(tqdm(pool.imap(self.process_single_voucher, groups), total=len(groups), desc="در حال پردازش..."))

        result_df = pd.concat(results, ignore_index=True)
        updated_df = self.update_and_save(result_df)

        matched_df = updated_df[updated_df['MatchID'].notnull()].copy()
        unmatched_df = updated_df[updated_df['MatchID'].isnull()].copy()

        print("لطفاً پوشه‌ای برای ذخیره خروجی انتخاب کنید...")
        output_dir = filedialog.askdirectory()
        if not output_dir:
            print("❌ پوشه‌ای انتخاب نشد.")
            return

        matched_path = self.safe_save_path(output_dir, "matched_rows.xlsx")
        unmatched_path = self.safe_save_path(output_dir, "unmatched_rows.xlsx")
        all_path = self.safe_save_path(output_dir, "all_results.xlsx")

        matched_df.to_excel(matched_path, index=False)
        unmatched_df.to_excel(unmatched_path, index=False)
        updated_df.to_excel(all_path, index=False)

        print("✅ عملیات با موفقیت انجام شد.")
        print(f"🔹 matched: {matched_path}")
        print(f"🔸 unmatched: {unmatched_path}")
        print(f"📄 full: {all_path}")

if __name__ == "__main__":
    matcher = VoucherMatcher()
    matcher.run()
