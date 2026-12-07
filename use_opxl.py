import os
import glob
import csv
import re
import openpyxl as opxl
import pandas as pd
from datetime import datetime
from openpyxl.chart import LineChart, Reference, Series, layout
from openpyxl.drawing.line import LineProperties
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.axis import ChartLines

import output_graph_parameter as og_param

# このCSVファイルをグラフ化させる(テスト)
output_excel = og_param.output_perflog_csv
excel_file = og_param.output_graph_excel

# 読み込み対象のCSVは1つ
def makingExcelGraph(graphing_csv, excel_file):
    # ループカウント用の数値
    loopnum = 0
    # グラフ画像の配置開始位置
    graphPutStartPos = 2

    # pandasでグラフ化させる出力フォルダを読み込ませる
    dataframe = pd.read_csv(graphing_csv)

    datavalues = dataframe.values
    wb = opxl.Workbook()

    # シート構成：1枚目を「Graphs」、2枚目を「Data」にする
    ws_graphs = wb.active
    ws_graphs.title = 'Graphs'
    ws_data = wb.create_sheet(title="Data")

    # 列名をリスト型にして取得する
    headers = dataframe.columns.tolist()

    # Data列にヘッダを追加する
    ws_data.append(headers)

    # Data列にヘッダ以下のデータを追加する
    for dt in datavalues:
        ws_data.append([i for i in dt])

    # シートの最大行と列を取得する
    max_row = ws_data.max_row
    max_col = ws_data.max_column

    # 指定した列の幅を調整する。
    ws_data.column_dimensions["A"].width = 22

    # ※ここからヘッダの数(日時を除く)だけループを実施する
    # 0番目はデータ日時の行であるため、ループは1番目から開始する
    for wtloop in headers[1:]:
        # 折れ線グラフを描く
        linechart = LineChart()
    
        # グラフ幅と高さは設定用ファイルから指定する
        linechart.height = og_param.output_graph_heigth
        linechart.width  = og_param.output_graph_width
        linechart.title = wtloop
    
        linechart.x_axis.title = 'データ日時'
        linechart.y_axis.title = 'データ値'
    
        # x_axis.delete、y_axis.deleteをFalseにすることで、デフォルトでグラフの軸を表示することができる.
        linechart.x_axis.delete = False
        linechart.y_axis.delete = False
    
        # 凡例は無効にする.
        linechart.legend = None

        # グラフのx軸の時刻表記をyyyyMMdd-hh:mm:ss形式にしたい.
        linechart.x_axis.number_format = 'yyyy/MM/dd-hh:mm:ss'
        linechart.x_axis.majorTimeUnit = 'days'

        # データ値の目盛り線の設定値入力.
        linechart.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties
                                                     (ln=LineProperties
                                                      (w=6400
        )))

        # グラフのプロットエリアを調整する.
        # xMode、yModeをedgeにすることで、グラフの軸と軸ラベルが重ならないように調整できる.
        linechart.layout = Layout(
            manualLayout=ManualLayout(
                x=0.05, y=0.05, h=0.9, w=0.9, xMode='edge', yMode='edge'
        ))

        # x軸となる日付のデータを指定する.
        dtvalue = Reference(ws_data, min_col=1, min_row=2, max_row=max_row)

        # y軸となる日付のデータを指定する.
        # ループのカウンタごとに指定の行を加算してグラフ化対象の行を遷移していく.
        item_y_1 = Reference(ws_data, min_col=2+loopnum, min_row=2, max_row=max_row)

        linechart.add_data(item_y_1, titles_from_data=True)
        linechart.set_categories(dtvalue)

        # 描画されたグラフの色を設定.
        linechart.series[0].graphicalProperties.line.solidFill = "1F4E78"

        # データシートにグラフを追加.
        # ここの第二引数で、グラフの追加開始セルが指定できる.
        ws_graphs.add_chart(linechart, f"B{graphPutStartPos}")

        # ループカウンタを加算する.
        loopnum +=1
        graphPutStartPos +=28

    # Excelファイルを保存する
    wb.save(excel_file)

makingExcelGraph(output_excel, excel_file)
