import pandas as pd


def calculate_ifrs16(input_file, output, start_date, adj_date):

    if start_date > adj_date:
        raise ValueError("start_date больше adj_date")

    # создание объектов для входных данных и записи результата
    input_file = pd.ExcelFile(input_file)
    output = pd.ExcelWriter(output)

    # считывание листа со ставками
    rates = pd.read_excel(input_file, sheet_name='Rates')

    # перечень всех договоров
    contracts = [x for x in input_file.sheet_names if x != 'Rates']

    # если дата adj_date внутри графика - valid
    invalid_contracts = []
    valid_contracts = -1

    # to_datetime
    start_date = pd.to_datetime(start_date, format="%d.%m.%Y")
    adj_date = pd.to_datetime(adj_date, format="%d.%m.%Y")

    # для каждого листа с договором
    for contract in contracts:

        df = pd.read_excel(input_file, sheet_name=contract)
        df_header = pd.DataFrame(df.loc[0, ['Counterparty', 'Contract']])
        df.drop(columns=['Counterparty', 'Contract'], inplace=True)

        # to_datetime
        df['Date'] = pd.to_datetime(df['Date'], format="%d.%m.%Y")

        # start & end for the contract
        start = df['Date'].min()
        end = df['Date'].max()

        # проверка adj_date на предмет вхождения в диапазон графика
        if not (start <= adj_date <= end):
            invalid_contracts.append(contract)
            continue
        else:
            valid_contracts += 1

        # проверка adj_date на предмет существования в графике
        if adj_date not in df['Date'].values:
            df = pd.concat([df, pd.DataFrame({"Date": [adj_date],
                                              "Payment": 0})], ignore_index=True)
            df = df.sort_values("Date").reset_index(drop=True)

        # создаем дату для долгосрочной части обязательства, если ее нет в графике
        adj_date_plus_1y = adj_date + pd.DateOffset(years=1)

        if adj_date_plus_1y > end:
            no_long_part = True
        else:
            no_long_part = False

        if adj_date_plus_1y not in df['Date'].values:
            df = pd.concat([df, pd.DataFrame({"Date": [adj_date_plus_1y],
                                              "Payment": 0})], ignore_index=True)
            df = df.sort_values("Date").reset_index(drop=True)


        # timedelta между началом договора и каждым платежом
        # timedelta между соседними платежами
        df['td_start'] = (df['Date'] - df['Date'][0]).dt.days
        df['td_prev'] = (df['Date'] - df['Date'].shift(1)).dt.days

        # определяем ставку дисконтирования на основании даты первого платежа
        rate = rates.loc[(rates['Month'] == df['Date'].dt.month[0]) &
                         (rates['Year'] == df['Date'].dt.year[0]),
                         'Rate_3years'].iloc[0]

        # дисконтированная стоимость платежа
        df['Dcf'] = df['Payment'] / (1 + rate) ** (df['td_start'] / 365)

        # создание столбца по финансовому расходу и заполнение первой строки процентной ставкой
        df.loc[0, 'Fin_expense'] = rate

        # создание столбца финансовое обязательство
        # и заполнение первой строки как суммы всех дисконтированных платежей (без учета аванса из первой строки)
        df.loc[df['Date'] == df.iloc[0, 0], 'Obligation'] = df.loc[1:, 'Dcf'].sum()

        # заполнение столбцов фин.расход и фин.обязательство, начиная со второй строки
        for i in range(1, len(df)):
            df.loc[i, 'Fin_expense'] = df.loc[i-1, 'Obligation'] * ((1 + rate) ** (df['td_prev'].loc[i] / 365)-1)
            df.loc[i, 'Obligation'] = df.loc[i-1, 'Obligation'] - df.loc[i, 'Payment'] + df.loc[i, 'Fin_expense']

        # создание df с корректировкой
        df_adj = pd.Series(index=['RoU', 'Obligation_long', 'Obligation_short', 'Fin_expense'],
                           name=str(adj_date))

        # АФПП на обе даты (аванс + обязательство)
        df_adj.iloc[0] = df.loc[0, 'Payment'] + df.loc[0, 'Obligation']

        # Долгосрочное обязательство
        if no_long_part:
            df_adj.iloc[1] = 0
        else:
            df_adj.iloc[1] = df.loc[df['Date'] == adj_date_plus_1y, 'Obligation'].values[0]

        # Краткосрочное обязательство
        df_adj.iloc[2] = df.loc[df['Date'] == adj_date, 'Obligation'].values[0]

        # Финансовый расход
        df_adj.iloc[3] = df.loc[(df['Date'] >= start_date) &
                                (df['Date'] <= adj_date), 'Fin_expense'].sum()

        # запись заголовка

        df_header.to_excel(output,
                           sheet_name='Chart',
                           startrow=0,
                           startcol=valid_contracts * 8,
                           header=False)

        # запись проводки
        df_adj.to_excel(output,
                        sheet_name='Chart',
                        startrow=3,
                        startcol=valid_contracts * 8)

        # запись графика
        df.to_excel(output,
                    index=False,
                    sheet_name='Chart',
                    startrow=9,
                    startcol=valid_contracts * 8)

    #договоры, по которым не произошел расчет
    df_invalid = pd.DataFrame(invalid_contracts, columns=["Invalid_contracts"])
    df_invalid.to_excel(output,
                        sheet_name='Invalid_contracts',
                        index=False)

    # строка сохранения
    output.close()

    print(f"Total contracts: {len(contracts)}\n",
          f"Valid: {valid_contracts+1} contracts\n",
          f"Invalid: {len(invalid_contracts)} contracts"
          )

input_file1 = "C:\\Users\\marin\\OneDrive\\Рабочий стол\\Projects\\IFRS 16\\data\\IFRS_16.xlsx"
output_file2 = "C:\\Users\\marin\\OneDrive\\Рабочий стол\\Projects\\IFRS 16\\data\\Output_example.xlsx"
calculate_ifrs16(input_file1, output_file2, '31.12.2022', '31.12.2023')