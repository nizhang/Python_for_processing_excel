# This is a sample Python script.

# Press ⌃R to execute it or replace it with your code.
# Press Double ⇧ to search everywhere for classes, files, tool windows, actions, and settings.
import pandas as pd
import os

def process_american_express(file):
    df = pd.read_csv(file)
    # 统一列名为小写，方便匹配
    df.columns = [col.lower() for col in df.columns]
    # 只保留并按顺序重新排列需要的列
    required_columns = ['date', 'amount', 'category', 'description']
    df_new = df[required_columns]

    # 移除 amount 为负数的行
    df_new = df_new[df_new['amount'] >= 0]

    # 按 category 排序
    df_new = df_new.sort_values(by='category')

    # 保存为 Excel 文件
    base_name = os.path.splitext(file)[0]
    output_file = f"{base_name}_sorted.xlsx"
    df_new.to_excel(output_file, index=False)


def process_boa(file):
    df = pd.read_csv(file)
    # 统一列名为小写，方便匹配
    df.columns = [col.lower() for col in df.columns]
    # 只保留并按顺序重新排列需要的列
    required_columns = ['posted date', 'amount', 'payee']
    df_new = df[required_columns]

    # remove the negative number
    df_new = df_new[df_new['amount'] <= 0]

    # 按 payee 排序
    df_new = df_new.sort_values(by='payee')
    # 将负数变为正数
    df_new['amount'] = df_new['amount'].abs()

    # 插入空列（在 amount 后面）
    df_new.insert(2, 'note', '')  # 第2是指插入在索引为2的位置，也就是第三列

    # 保存为 Excel 文件
    base_name = os.path.splitext(file)[0]
    output_file = f"{base_name}_sorted.xlsx"
    df_new.to_excel(output_file, index=False)

def process_chase(file):
    df = pd.read_csv(file)
    # 统一列名为小写，方便匹配
    df.columns = [col.lower() for col in df.columns]
    # 只保留并按顺序重新排列需要的列
    required_columns = ['transaction date', 'amount', 'category', 'description']
    df_new = df[required_columns]

    # remove the negative number
    df_new = df_new[df_new['amount'] <= 0]

    # 按 payee 排序
    df_new = df_new.sort_values(by='category')
    # 将负数变为正数
    df_new['amount'] = df_new['amount'].abs()

    # 保存为 Excel 文件
    base_name = os.path.splitext(file)[0]
    output_file = f"{base_name}_sorted.xlsx"
    df_new.to_excel(output_file, index=False)


# Press the green button in the gutter to run the script.
if __name__ == '__main__':
    print('start')

    for file in os.listdir():
        if file.lower().endswith('.csv'):
            print('process: ' + file)
            if 'boa' in file.lower():
                process_boa(file)
            elif 'chase' in file.lower():
                process_chase(file)
            else:
                process_american_express(file)

    print('finish')

# See PyCharm help at https://www.jetbrains.com/help/pycharm/
