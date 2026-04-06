import PySimpleGUI as sg

accounting_items = ['交付金','振興費','会議費','雑収入','指導派遣費','通信事務所',' ','その他']

layout = [
    [sg.Input(key='text_date', size=(20,1)),
        sg.CalendarButton('日付選択', format='%m-%d',key='button_calendar', target='text_date')],

    [sg.Text('項目'), sg.Listbox(values=accounting_items,key='list_item', 
                                enable_events=True, size=(40,5))],

    [sg.Text('その他入力'),sg.Input(key='other', disabled=True)],

    [sg.Text('内容:'), sg.InputText(key='input_content')],

    [sg.Text('収入金額:'), sg.InputText(key='input_income')],

    [sg.Text('支払金額:'), sg.InputText(key='input_expense')],

    [sg.Button('決定'), sg.Exit()]

    ]

window = sg.Window('入力', layout)

while True:
    event, values = window.read()
    
    if event in (sg.WIN_CLOSED, 'Exit'):
        break

    #キーの内容
    entry_content = values['input_content']
    entry_calander = values['text_date']
    income = values['input_income']
    expense = values['input_expense']
    
    #その他が選ばれたら入力欄を有効化
    if event == 'list_item':
        if values['list_item'] and values['list_item'][0] == 'その他':
            window['other'].update(disabled=False)
        else:
            window['other'].update(disabled=True)
            window['other'].update(value='') #リセット

    #決定ボタン
    if event == '決定':

        if not values['text_date']:
            sg.popup('日付を選択してください')
            continue

        if not values['list_item']:
            sg.popup('項目を選択してください')
            continue

        if values['list_item']:
            if values['list_item'][0] == 'その他':
                if not values['other']:
                    sg.popup('その他の項目を入力してください')
                    continue
                choose_item = values['other'] #入力された値
            else:
                choose_item = values['list_item'][0] # 選択された値

        if not income.isdigit():
            sg.popup('収入金額は数字で入力してください')
            continue

        if not expense.isdigit():
            sg.popup('支払金額は数字で入力してください')
            continue

        #キーの内容
        entry_content = values['input_content']
        entry_calander = values['text_date']
        income = values['input_income']
        expense = values['input_expense']

        #出力結果
        print('日付：', entry_calander)
        print('選択結果', choose_item)
        print('内容：', entry_content)
        print('収入金額：', income)
        print('支払金額：', expense)
        

window.close()