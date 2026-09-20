# VBAForm2HTML - VBA UserForm to HTML/CSS Converter
🌎[English](https://github.com/GUI-Conversion-Tools/VBAForm2HTML/blob/main/README.md)<br><br>
このプログラムは、MIcrosoft Office VBAにて作成したユーザーフォームをHTML/CSSに変換可能なプログラムです<br>

## 変換例
<img width="681" height="1316" alt="Image" src="https://github.com/user-attachments/assets/687a9e72-d647-436b-855e-5a885525bfcd" /><br>
<img width="704" height="735" alt="Image" src="https://github.com/user-attachments/assets/5ca7c4c0-4cb9-4701-ae75-0cda2419a37b" /><br>

## 動作要件
- 対応OS: Windows XP以上
- 必要ソフトウェア: Microsoft Excel/Word/PowerPoint/Outlook 2000以降
- 推奨環境: Microsoft Excel 2016以降

## 動作確認済環境
- Windows XP(SP3)
- Windows 10/11
- Excel 2000(32bit)
- Excel 2010(32bit)
- Excel 2016(32bit)
- Excel 2019(64bit)
- Word/PowerPoint/Outlook 2000 (32bit)
- Word/PowerPoint/Outlook 2019 (64bit)

## 反映する項目
- 変数名(オブジェクト名)
- コントロールのおおよそのレイアウトとサイズ
- コントロールの色(文字色)
- コントロールの色(背景色) (ただし次のコントロールを除く: `MultiPage`, `ScrollBar`)
- テキスト表示(`UserForm`, `Frame`, `Label`, `CommandButton`, `CheckBox`, `ToggleButton`, `OptionButton`, `MultiPage`)
- フォント(フォント種類、サイズ、太字、斜体)
- 枠線(`UserForm`, `Frame`, `TextBox`, `Label`, `ListBox`, `ComboBox`, `Image`)
- マウスカーソル
- テキスト表示の左寄せ・中央・右寄せ(`Label`, `TextBox`, `ComboBox`, `CheckBox`, `ToggleButton`, `OptionButton`, `ListBox`)
- `TextBox`, `ComboBox`のデフォルト値
- `ComboBox`, `ListBox`, `ListView`, `TreeView`に設定したアイテム
- `OptionButton`, `CheckBox`, `ToggleButton`の選択状態
- `.BackStyle`に設定した透明表示設定(`Label`, `TextBox`, `CommandButton`, `CheckBox`, `ToggleButton`, `OptionButton`, `Image`, `ComboBox`)
- コントロールに埋め込まれた画像 (`Image`)
- `.TabOrientation`プロパティ(`MultiPage`)
- `.Locked`プロパティ(`TextBox`)
- `.PasswordChar`プロパティ(`TextBox` [.MultiLine=False])
- `.ScrollBars`プロパティ(`TextBox` [.MultiLine=True])
- `.WordWrap`プロパティ(`TextBox` [.MultiLine=True])
- `.Style`プロパティ(`ComboBox`, `MultiPage`)
- `.MultiSelect`プロパティ(`ListBox`)
- `.PictureAlignment`プロパティ(`Image`)
- `.Scroll`プロパティ(`TreeView`)
- `.Expanded`プロパティ(`TreeView.Nodes`)

> Notes:
>
>-   `ListBox` において、`.MultiSelect` の値 `fmMultiSelectMulti` および `fmMultiSelectExtended` はどちらもHTMLの複数選択モード（`multiple`）に変換されます。変換後、複数の項目を選択するには標準的なブラウザの挙動に従うため、通常は `Ctrl` キー（またはOSに応じた修飾キー）を押しながら操作する必要があります
>-   `TextBox`において、`.PasswordChar` はコントロールをパスワード入力欄（`type="password"`）に変換しますが、実際に設定されていたマスク文字自体は保持されません
>-   `MultiPage` において、`.TabOrientation` は `fmTabOrientationTop` および `fmTabOrientationBottom` のみをサポートします。その他の値はすべて `fmTabOrientationTop` として処理されます


## 対応しているコントロールの種類
| VBA Formのクラス | CSSの要素|
| ------ | ------ |
| `Label` | `<div>` |
| `CommandButton` | `<button>` |
| `Frame` | `<fieldset>` + `<legend>` |
| `TextBox` (`.MultiLine=False`) | `<input>` |
| `TextBox` (`.MultiLine=True`) | `<textarea>` |
| `SpinButton` | `<input type="number">` |
| `ListBox` | `<select size=[n]>` |
| `CheckBox` | `<label>` + `<input type="checkbox">` |
| `ToggleButton` | `<input type="checkbox">` (`display:none`) + `<label>` |
| `OptionButton` | `<label>` + `<input type="radio">` |
| `Image` | `<div>` |
| `ScrollBar` | `<input type="range">` |
| `ComboBox` (`.Style = fmStyleDropDownCombo`) | `<input list="[datalist name]">` |
| `ComboBox` (`.Style = fmStyleDropDownList`) | `<select>` |
| `MultiPage` | `<div>` (タブ) + `<div>` (ページ) + `<button>` (スクロールボタン)|
| `ListView` | `<div>` + `<table>` |
| `TreeView` | `<div>` + `<details>` + `<summary>`|

> Note:
>
>- `SpinButton`はVBAとCSSで仕様が異なるため、配置方法によっては外観が異なります<br>

上記以外のコントロールがフォーム上にある場合、変換に失敗するので該当のコントロールを削除したうえで再度変換を行ってください<br>

## ブラウザ種類別動作互換性

| コントロール / 機能 | IE6 | IE11 | モダンブラウザ |
| :--- | :---: | :---: | :---: |
| `Label` | ✅ | ✅ | ✅ |
| `CommandButton` | ✅ | ✅ | ✅ |
| `Frame` | ✅ | ✅ | ✅ |
| `TextBox` (`.MultiLine=False`) | ✅ | ✅ | ✅ |
| `TextBox` (`.MultiLine=True`) | ✅ | ✅ | ✅ |
| `SpinButton` | ❌ | ❌ | ✅ |
| `ListBox` | ✅ | ✅ | ✅ |
| `CheckBox` | ✅ | ✅ | ✅ |
| `ToggleButton` | ❌ | ✅ | ✅ |
| `OptionButton` | ✅ | ✅ | ✅ |
| `Image` (`imageMode:="file"`) | ✅ | ✅ | ✅ |
| `Image` (`imageMode:="base64"`) | ❌ | ✅ | ✅ |
| `ScrollBar` | ❌ | ❌ | ✅ |
| `ComboBox` (`.Style = fmStyleDropDownCombo`) | ❌ | ⚠️ | ✅ |
| `ComboBox` (`.Style = fmStyleDropDownList`) | ✅ | ✅ | ✅ |
| `MultiPage` | ⚠️ | ✅ | ✅ |
| `ListView` | ⚠️ | ⚠️ | ✅ |
| `TreeView` | ❌ | ❌ | ✅ |

> **ブラウザ環境に関する補足:**
> - **IE6**: Windows XPに標準搭載のブラウザ
> - **IE11**: Windows 10/11に内部的に搭載されているIEバージョン
> - **HTAでの実行について**: HTML Application (`.hta`) として実行する場合、OSにインストールされているInternet Explorerのバージョンに依存して実行されます
> - **モダンブラウザについて**: Microsoft Edge, Google Chrome, Mozilla Firefoxでの動作を確認済です

## 使い方
使用前に、変換したいユーザーフォームが作成されたExcelブックを用意する必要があります<br>
また、VBE上でイミディエイトウィンドウが表示されていない場合は表示の設定を行ってください<br><br>
<img width="824" height="768" alt="Image" src="https://github.com/user-attachments/assets/1eb032b2-8c6c-493f-864b-ff46d532a073" /><br><br>
1. [ここ](https://github.com/GUI-Conversion-Tools/VBAForm2HTML/archive/refs/heads/main.zip)から最新版のファイルをダウンロードし解凍してください、中の`VBAForm2HTML.bas`を使用します<br>
2. Excelの開発→Visual BasicからVBEを開いてください<br>
3. プロジェクトを右クリックし、「ファイルのインポート」より`VBAForm2HTML.bas`をインポートします<br>
4. イミディエイトウィンドウに`Call ConvertForm2HTML(UserForm1)`と入力しEnterキーを押下します<br>
```vb
Call ConvertForm2HTML(UserForm1)
```
   > Note: `UserForm1`の部分は変換したいユーザーフォームのオブジェクト名に変えてください

5.  正常に変換が完了した場合、メッセージが表示され`output.html`が作成されます<br>
6.  GUIの外観を確認したら、`.html` ファイルを編集してコントロールにJavaScriptやイベントハンドラ（例: `onclick="..."` や `<script>` タグ）を追加し、ユーザー操作を処理できるようにします<br>

> Note: 生成されたファイルをHTMLアプリケーション (HTA) として実行したい場合は、拡張子を `.html` から `.hta` に変更してください (例: `output.hta`)

## 出力先フォルダ

`VBAForm2HTML_output`フォルダがワークブックと同じディレクトリに生成され、すべての生成されたファイルはこのフォルダ内に格納されます

### ExcelまたはWord

ExcelまたはWordの場合出力先フォルダはマクロを含んだファイルと同じディレクトリに作成されます

-   **Excel**: ワークブックが配置されたディレクトリ (`ThisWorkbook.Path`)
-   **Word**: ドキュメントが配置されたディレクトリ (`MacroContainer.Path`)

```
ワークブックが配置されたフォルダ/
├─ MyWorkbook.xlsm
└─ VBAForm2HTML_output/
   ├─ output.html
   └─ エクスポートされた画像ファイル...
```

### 他のOfficeの場合
他のOffice (PowerPoint, Outlookなど)で実行する場合または未保存のExcelブック/Wordドキュメント下で実行する場合、出力先フォルダは**ドキュメントフォルダ**に作成されます

```
C:\Users\%USERNAME%\Documents\
└─ VBAForm2HTML_output/
   ├─ output.html
   └─ エクスポートされた画像ファイル...
```

ドキュメントフォルダの取得に失敗した場合は、Cドライブ直下に出力先フォルダが作成されます

## 引数

`ConvertForm2HTML`には以下の引数を設定できます:

|**引数**|**型**|**説明**|
|----------------|-------------------------------|-----------------------------|
|`frms` |`Variant`|**必須**<br>変換対象の`UserForm`オブジェクトまたは`UserForm`オブジェクトの配列を指定 |
|`usePrefix`  |`Boolean` |**省略可能 (デフォルト: `False`).**<br>`True`にした場合各要素の名前にフォーム名が付加される&nbsp;&nbsp;`frms`が配列の場合は自動的に`True`に設定される|
|`imageMode`  |`String` |**省略可能 (デフォルト: `"file"`)**<br>変換時の画像ファイルの扱いを設定する、以下の値を設定可能:<br>• `"file"` (デフォルト): 画像は出力先フォルダ内に個別の画像ファイルとして保存され、生成されたコードはそれらの画像を参照する<br>• `"disabled"`: 画像の処理そのものを無効化し、生成されたコード内でも画像の参照設定を行わない<br>• `"reference-only"`: `"file"`と同様、画像を参照するコードを生成するが画像の出力自体はスキップする　既に画像ファイルが存在する場合に有用<br>• `"base64"`: 画像をBase64文字列としてコード内に直接埋め込み単一ファイルに収める|
|`langAttribute`  |`String` |**省略可能 (デフォルト: `""`).**<br>生成される `<html>` タグの `"lang"` 属性に設定する言語コードを指定する（例: 英語は `"en"`、中国語は `"zh"`、日本語は `"ja"`）&nbsp;&nbsp;省略した場合、属性は空のままになる|

`ConvertForm2HTML`は単一のユーザーフォームまたは配列内の複数のユーザーフォームを変換することが可能です

```vb
' 実行例: 単一のフォームを変換
Call ConvertForm2HTML(UserForm1)

' 実行例: 複数のフォームを変換
Call ConvertForm2HTML(Array(UserForm1, UserForm2))

' 実行例: 単一のフォームを変換 (画像をBase64文字列としてコード内に直接埋め込む)
Call ConvertForm2HTML(UserForm1, imageMode:="base64")
```

## 子要素を設定できないコントロールの並び順について
HTML/CSSでは例として`<div>`に`<div>`を重ねた場合は設置した順番が後のものが優先して前面に表示されます<br>
ただしVBAのユーザーフォームにおいては前面/背面を変更することができるためこの限りではありません<br>
このプログラムは各コントロールを階層順にソート後、同じ階層のものについては元々の設置順に従いウィジェットを配置します<br>
現状コントロールのZオーダー(前面/背面情報)を取得できる手段がないため反映させることができずVBAでの表示と異なってしまう場合があります<br>
