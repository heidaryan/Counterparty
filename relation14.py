import pandas as pd

# خواندن فایل اکسل
df = pd.read_excel("D:/relation/VoucherRow_TS.xlsx")

# فقط ستون‌های مورد نظر
df = df[['VoucherNumber', 'CreditorAmount', 'DebtorAmount']]

# اضافه کردن RowID سراسری
df = df.reset_index(drop=True)
df['RowID'] = df.index + 1

# برای ذخیره خروجی‌ها
final_rows = []

# گروه‌بندی بر اساس شماره سند
for voucher_number, group in df.groupby('VoucherNumber'):
    group = group.copy()
    debtors = group[group['DebtorAmount'] > 0]
    creditors = group[group['CreditorAmount'] > 0]

    n_d = len(debtors)
    n_c = len(creditors)

    # تعیین نوع رابطه
    if n_d == 1 and n_c == 1:
        relation = "1-1"
    elif n_d == 1:
        relation = "1-چ"
    elif n_c == 1:
        relation = "چ-1"
    else:
        relation = "چ-چ"

    group['RelationType'] = relation
    group['MatchID'] = None  # مقدار اولیه

    # بررسی تمام حالت‌ها برای یافتن بدهکار-بستانکارهای برابر
    debtors_used = set()
    creditors_used = set()

    for i_d, d in debtors.iterrows():
        for i_c, c in creditors.iterrows():
            if i_d not in debtors_used and i_c not in creditors_used:
                if abs(d['DebtorAmount'] - c['CreditorAmount']) < 1e-3:
                    # اتصال متقابل بر اساس RowID
                    group.loc[group['RowID'] == d['RowID'], 'MatchID'] = c['RowID']
                    group.loc[group['RowID'] == c['RowID'], 'MatchID'] = d['RowID']
                    debtors_used.add(i_d)
                    creditors_used.add(i_c)
                    break  # ادامه برای بدهکار بعدی

    final_rows.append(group)

# ترکیب خروجی‌ها
result_df = pd.concat(final_rows)

# ذخیره خروجی
result_df.to_excel("D:/relation/t2.xlsx", index=False)
