#テンプレートから帳簿を作成
#ファイルを指定
template_file = 'Accounting_Template.xlsx'
save_file = 'Accounting01.xlsx'

#設定するデータ
fiscal_year = 'Fiscal_Year'
y_m_d = 'Y_M_D'
items = 'Items'
explanation = 'Explanation'
inward_payment = 'Inward_Payment'
outward_payment = 'Outward_Payment'
net_balance = 'Net_Balance'

#テンプレートを開く
import openpyxl as excel
book = excel.load_workbook(template_file)
sheet = book.active

#テンプレートに名前と件名を書き込む


