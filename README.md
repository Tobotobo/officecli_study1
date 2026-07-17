# officecli_study1

## 概要

* OfficeCLI を試す
* OfficeCLI は .NET 10 で開発
* ゼロから実装された忠実な HTML レンダリングエンジン
* ブラウザによるライブプレビューや html、画像に出力できる
* 上記の出力により AI や人間が視覚的に確認できる

OfficeCLI  
https://github.com/iOfficeAI/OfficeCLI  

OfficeCLI は世界初にして最高の、AI エージェント向けに設計された Office スイートです。

あらゆる AI エージェントに Word、Excel、PowerPoint の完全な制御権を — たった一行のコードで。  
オープンソース。単一バイナリ。Office のインストール不要。依存関係ゼロ。全プラットフォーム対応。  
OfficeCLI の内蔵 HTML レンダリングエンジンは、ドキュメントを高忠実度で再現 — これが AI に「目」を与えます。 .docx / .xlsx / .pptx を HTML または PNG にレンダリングし、"レンダリング → 見る → 修正" のループを完結させます。

### 使用例
```ps1
# Word 文書の全 Heading1 テキストを置換
officecli query report.docx "paragraph[style=Heading1]" --json | ...
officecli set report.docx /body/p[1]/r[1] --prop text="New Title"

# 全スライドのコンテンツを JSON でエクスポート
officecli get deck.pptx / --depth 2 --json

# Excel セルを一括更新
officecli batch budget.xlsx --input updates.json --json

# CSV データを Excel シートにインポート
officecli add budget.xlsx / --type sheet --prop name="Q1 Data" --prop csv=sales.csv

# テンプレートマージでレポートを一括生成
officecli merge invoice-template.docx invoice-001.docx '{"client":"Acme","total":"$5,200"}'

# 納品前にドキュメント品質をチェック
officecli validate report.docx && officecli view report.docx issues --json
```

## 詳細

README（日本語）  
https://github.com/iOfficeAI/OfficeCLI/blob/main/README_ja.md  

Wiki ※全コマンド、要素タイプ、プロパティの詳細ガイド  
https://github.com/iOfficeAI/OfficeCLI/wiki  

### ダウンロード

https://github.com/iOfficeAI/OfficeCLI/releases  
officecli-win-x64.exe

```ps1
> ./officecli-win-x64.exe --version       
1.0.136
```

### PowerPoint

空の PowerPoint を作成
```ps1
./officecli-win-x64.exe create deck.pptx
```

実行結果
```ps1
> ./officecli-win-x64.exe create deck.pptx
Created: deck.pptx (kept open in background for faster subsequent commands)
  totalSlides: 0
  slideWidth: 960pt
  slideHeight: 540pt
```

ライブプレビューを開始 — ブラウザで http://localhost:26315 が開きます  
※自動では開かず  
```ps1
./officecli-win-x64.exe watch deck.pptx
```

実行結果
```ps1
> ./officecli-win-x64.exe watch deck.pptx
Watch: http://localhost:26315
Watching: C:\Users\XXXXX\Desktop\projects\officecli_study1\deck.pptx
Press Ctrl+C to stop.
```

http://localhost:26315  
※当然まだ何もない  
![alt text](docs/images/1784246837925.png)

別のターミナルを開いてスライドを追加 — ブラウザが即座に更新されます
```ps1
./officecli-win-x64.exe add deck.pptx / --type slide --prop title="Hello, World!"
```

実行結果
```ps1
> ./officecli-win-x64.exe add deck.pptx / --type slide --prop title="Hello, World!"
Added slide at /slide[1]
```

![alt text](docs/images/1784247090134.png)


### Excel

空の Book を作成
```ps1
./officecli-win-x64.exe create Book1.xlsx
```

実行結果
```ps1
> ./officecli-win-x64.exe create Book1.xlsx
Created: Book1.xlsx (kept open in background for faster subsequent commands)
```

ライブプレビューを開始
```ps1
./officecli-win-x64.exe watch Book1.xlsx
```

実行結果
```ps1
> ./officecli-win-x64.exe watch Book1.xlsx                                         
Watch: http://localhost:26315
Watching: C:\Users\XXXXX\Desktop\projects\officecli_study1\Book1.xlsx
Press Ctrl+C to stop.
```

http://localhost:26315  
※当然まだ何もない  
![alt text](docs/images/1784248545581.png)

別のターミナルを開いてセルに値を設定
```ps1
./officecli-win-x64.exe set Book1.xlsx /Sheet1/A1 --prop value="Hello, World!"
```

実行結果
```ps1
> ./officecli-win-x64.exe set Book1.xlsx /Sheet1/A1 --prop value="Hello, World!"
Updated /Sheet1/A1: value=Hello, World!
```

![alt text](docs/images/1784249096093.png)  

※本物の Excel で開いた場合（フォントや収まらない際の挙動が未設定の場合のデフォルトが違う感じ？...）
![alt text](docs/images/1784249171216.png)  

## Word

空の Doc を作成
```ps1
./officecli-win-x64.exe create Doc1.docx
```

実行結果
```ps1
> ./officecli-win-x64.exe create Doc1.docx 
Created: Doc1.docx (kept open in background for faster subsequent commands)
Note: locale 'ja-JP' inferred from OS user culture. Pass --locale to override.
```

ライブプレビューを開始
```ps1
./officecli-win-x64.exe watch Doc1.docx
```

実行結果
```ps1
> ./officecli-win-x64.exe watch Doc1.docx                                       
Watch: http://localhost:26315
Watching: C:\Users\XXXXX\Desktop\projects\officecli_study1\Doc1.docx
Press Ctrl+C to stop.
```

http://localhost:26315  
※当然まだ何もない  
![alt text](docs/images/1784249624510.png)

別のターミナルを開いてセルに値を設定
```ps1
./officecli-win-x64.exe add Doc1.docx /body --type paragraph --prop text="Hello, World!"
```

実行結果
```ps1
> ./officecli-win-x64.exe add Doc1.docx /body --type paragraph --prop text="Hello, World!"
Added paragraph at /body/p[@paraId=00100000]
```

![alt text](docs/images/1784250156506.png)

### 画像出力

PowerPoint  
```ps1
./officecli-win-x64.exe view deck.pptx screenshot -o ./deck.png
```

![alt text](docs/images/deck.png)

Excel  
```ps1
./officecli-win-x64.exe view Book1.xlsx screenshot -o ./Book1.png
```

![alt text](docs/images/Book1.png)

Word
```ps1
./officecli-win-x64.exe view Doc1.docx screenshot -o ./Doc1.png
```

![alt text](docs/images/Doc1.png)

### Json 出力

PowerPoint  
```ps1
./officecli-win-x64.exe dump deck.pptx -o ./deck.json
```

![alt text](docs/images/1784251597330.png)  
～～～～～～～～～～～～～～～～～～～～～～～～～～～～～～～～～～～～  
![alt text](docs/images/1784251633891.png)
