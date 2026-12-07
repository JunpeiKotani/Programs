import os
import glob
import csv
import re
import pprint
import openpyxl as opxl
import pandas as pd

import output_graph_parameter as og_param

# 一部の文の表記などを編集する。

# ここにパフログデータを入れたフォルダを指定する
# フォルダから複数のパフログを取得する
perf_folder = og_param.perf_folder

# 収集対象のカウンターを外部CSVファイルから読み込む
perfCounter = og_param.perfCounter

# 集約したデータ収集対象のパフログCSVのファイル名
# graphing_perflogData = "graphing_perflogData.csv"
output_perflog_csv = og_param.output_perflog_csv

# パフログデータを格納したフォルダからファイル一覧を抜粋する.
perflog_Kinds = []

# 出力先ファイルへのヘッダ書き込みフラグ
writingHeaderFlag = False

# True,Falseをスイッチングして判定するためのフラグを使用するための関数
# pythonでは=で代入した変数がローカル変数として扱われる仕様があるため、フラグは関数の戻り値という形で取得して使う
def settingFlag():
    global writingHeaderFlag
    writingHeaderFlag = False
    return writingHeaderFlag


# globを用いて、グラフ化対象のパフログのフルパスをリスト形式で取得する関数
def getGraphingPerflogPath(dataurl):
    extract_perfs = glob.glob(os.path.join(dataurl+"\\**\\", "DataCollector01.csv"), recursive=True)
    return extract_perfs


# パフログ収集対象の項目をリスト化する関数
def graphingPerfHeadAppList(perf_csv):
    # 収集対象の項目を格納した配列を作成する.
    with open(perf_csv, newline='') as counter:
        reader001 = csv.reader(counter)
        for i in reader001:
            raw_items = re.split(r"[\t\r\n]+", i[0])
            # 収集対象のパフログを配列に追加
            perflog_Kinds.append(raw_items)
    return perflog_Kinds

# 出力先ファイルにヘッダを書き込む処理の関数
def fileWritingHeader(writeDataHeader):
    # 日付は必須であるため、インデックス番号0が0となるようにする.
    new_index = [0]
    # 日付のヘッダをリストの0番目に追加する.
    write_header = [writeDataHeader[0]]
    
    # パフログ取得回数をループする
    for i in graphingCounters:
        loopnum = 0
        # ヘッダーの数だけループする。この中で収集項目のヘッダとインデックス番号を紐づける
        for j in writeDataHeader:
            loop_header = writeDataHeader[loopnum]
            param = i[0]

            # 検索文字列と検索対象を両方小文字にしてから部分一致検索をかける
            if param.lower() in loop_header.lower():
                new_index.append(loopnum)
                phead = re.sub(r"^\\\\[^\\]+\\", "", loop_header)
                # ヘッダを出力対象のフォルダに書き込む
                write_header.append(phead)
            loopnum = loopnum+1
    
    return write_header


# 第一引数はグラフ化対象のパフログのフルパス(リスト形式)
# 第二引数はグラフ化対象のパフログの項目(リスト形式)
def writingGrahingPerflog(perflogs, graphingCounters):

    fileWriteNum = 0
    # グラフ化対象のパフログの数だけループを実行する
    for perfFile in perflogs:
        # パフログを開いて収集対象の項目を検索してヘッダに追加

        # グラフ化対象のパフログのファイルを開く
        with open(perfFile) as pf:
            reader002 = csv.reader(pf)
            # headerの文字列を,で区切り、グラフ化対象のパフログのヘッダをリスト化する.
            header = next(pf).replace('"','').split(',')

            # グラフ化対象のパフログとインデックス番号を紐づけるためのリスト型.
            # 日付は必須であるため、インデックス番号0が0となるようにする.
            new_index = [0]

            # 日付のヘッダをリストの0番目に追加する.
            write_header = [header[0]]
            
            # パフログ取得回数をループする
            for i in graphingCounters:
                loopnum = 0
                # ヘッダーの数だけループする。この中で収集項目のヘッダとインデックス番号を紐づける
                for j in header:
                    loop_header = header[loopnum]
                    param = i[0]

                    # 検索文字列と検索対象を両方小文字にしてから部分一致検索をかける
                    if param.lower() in loop_header.lower():
                        new_index.append(loopnum)
                        phead = re.sub(r"^\\\\[^\\]+\\", "", loop_header)
                        # ヘッダを出力対象のフォルダに書き込む
                        write_header.append(phead)
                    loopnum = loopnum+1
                

            # 書き込み対象のフォルダを開いたまま実行すると、ここでPermissionErrorが出るため注意
            # 初回のデータ書き込み処理は上書き、二回目以降は追記
            if fileWriteNum == 0:
                with open(output_perflog_csv, mode="w", newline="") as wt:
                    writer = csv.writer(wt)
                    # ループ回数が0以下(ヘッダをまだ書き込んでいない)の場合はヘッダを書き込む
                
                    write_header = fileWritingHeader(header)
                    writer.writerow(write_header)
                    # ヘッダ書き込みフラグをTrueにする
                    writingHeaderFlag = True

                    # ここでファイルへの書き込み処理を実行する
                    for pfdata in reader002:
                        # リスト内包処理で、収集対象のデータをリスト化して取得する
                        get_pfdata = [pfdata[www].replace("\n","") if pfdata[www] else "" for www in new_index]
                        writer.writerow(get_pfdata)

            # データ化対象のパフログが二つ以上ある場合はパフログデータを追記で書き込む
            else:
                with open(output_perflog_csv, mode="a", newline="") as wt:
                    writer = csv.writer(wt)
                    # ここでファイルへの書き込み処理を実行する
                    for pfdata in reader002:
                        # リスト内包処理で、収集対象のデータをリスト化して取得する
                        get_pfdata = [pfdata[www].replace("\n","") if pfdata[www] else "" for www in new_index]
                        writer.writerow(get_pfdata)

        # 書き込み対象のパフログの回数だけ加算する
        fileWriteNum = fileWriteNum+1


# Excelにグラフを作成する処理を記述する.
def makingExcelGraph(graphing_csv):
    # pandasでグラフ化させる出力フォルダを読み込ませる
    dataframe = pd.read_csv(graphing_csv)
    wb = opxl.Workbook()
    
    # シート構成：1枚目を「Graphs」、2枚目を「Data」にする
    ws_graphs = wb.active
    ws_graphs.title = "Graphs"
    ws_data = wb.create_sheet(title="Data")
    
    

writingHeaderFlag = settingFlag()
perflogs = getGraphingPerflogPath(perf_folder)
graphingCounters = graphingPerfHeadAppList(perfCounter)
writingGrahingPerflog(perflogs, graphingCounters)


