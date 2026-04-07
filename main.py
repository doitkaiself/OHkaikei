import PySimpleGUI as sg
from openpyxl import Workbook,load_workbook
import os

template_file = 'Accounting_Template.xlsx'
save_file = 'Accounting01.xlsx'

def is_number(s):
    try:
        int(s)
        return True
    except ValueError:
        return False

#テンプレートから帳簿を作成
wb = load_workbook(template_file)
ws = wb.active
row =  4

accounting_items = ['交付金','振興費','会議費','雑収入','指導派遣費','通信事務所',' ','その他']

layout = [
    [sg.Input(key='text_date', size=(20,1)),
        sg.CalendarButton('日付選択', format='%m-%d',key='button_calendar', target='text_date')],

    [sg.Text('項目'), sg.Listbox(values=accounting_items,key='list_item', 
                                enable_events=True, size=(40,5))],

    [sg.Text('その他入力'),sg.Input(key='other', disabled=True)],

    [sg.Text('内容:'), sg.InputText(key='input_content')],

    [sg.Text('収入金額:'), sg.InputText(key='input_income', enable_events=True)],

    [sg.Text('支払金額:'), sg.InputText(key='input_expense', enable_events=True)],

    [sg.Text('差引金額:'), sg.InputText(key='input_net',disabled=True)],

    [sg.Button('保存して次へ'), sg.Exit()]

    ]

window = sg.Window('帳簿入力', layout)

balance = 0

while True:
    event, values = window.read()
    
    if event in (sg.WIN_CLOSED, 'Exit'):
        break
    
    #その他が選ばれたら入力欄を有効化
    if event == 'list_item':
        if values['list_item'] and values['list_item'][0] == 'その他':
            window['other'].update(disabled=False)
        else:
            window['other'].update(disabled=True)
            window['other'].update(value='') #リセット

    #差引金額を計算して表示       
    if event in ('input_income', 'input_expense'):
            income = values['input_income']
            expense = values['input_expense']
            if income.isdigit() and expense.isdigit():
                net = int(income) - int(expense)
                window['input_net'].update(value=str(net))
            else:
                window['input_net'].update('')

    #保存して次へ
    if event == '保存して次へ':

        #キーの内容
        entry_content = values['input_content']
        entry_calander = values['text_date']
        income = values['input_income']
        expense = values['input_expense']
        net = values['input_net']

        if not entry_calander:
            sg.popup('日付を選択してください')
            continue

        if not values['list_item']:
            sg.popup('項目を選択してください')
            continue

        if not values['input_content']:
            sg.popup('内容を入力してください')
            continue

        if values['list_item']:
            if values['list_item'][0] == 'その他':
                if not values['other']:
                    sg.popup('その他の項目を入力してください')
                    continue
                choose_item = values['other'] #入力された値
            else:
                choose_item = values['list_item'][0] # 選択された値

        if not is_number(income) or not is_number(expense):
            sg.popup('金額は数字で入力してください')
            continue

        balance += int(income) - int(expense)

        #Excelに保存
        ws.cell(row=row, column=1, value=entry_calander)
        ws.cell(row=row, column=2, value=choose_item)
        ws.cell(row=row, column=3, value=entry_content)
        ws.cell(row=row, column=4, value=int(income))
        ws.cell(row=row, column=5, value=int(expense))
        ws.cell(row=row, column=6, value=balance)

        wb.save(save_file)

        sg.popup(f"{row}行目に 保存しました")

        #出力結果
        print('日付：', entry_calander)
        print('選択結果', choose_item)
        print('内容：', entry_content)
        print('収入金額：', income)
        print('支払金額：', expense)
        print('差引金額：', balance)

        
        #次の行に移動
        row += 1

        window['text_date'].update(value='')
        window['list_item'].update(set_to_index=[])
        window['other'].update(value='', disabled=True)
        window['input_content'].update(value='')
        window['input_income'].update(value='')
        window['input_expense'].update(value='')
        window['input_net'].update(value='')


        #出力結果
        print('日付：', entry_calander)
        print('選択結果', choose_item)
        print('内容：', entry_content)
        print('収入金額：', income)
        print('支払金額：', expense)
        print('差引金額：', balance)

window.close()