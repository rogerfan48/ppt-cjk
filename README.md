# ppt-cjk

為 `.pptx` 指定中日韓字型,西文字型完全不動。

## 為什麼需要這個

PowerPoint 的每段文字有三個獨立的字型欄位:

| 欄位 | 管什麼 |
| --- | --- |
| `<a:latin>` | 西文(英數字) |
| `<a:ea>` | 中日韓 |
| `<a:cs>` | 複雜文字(阿拉伯文、希伯來文等) |

**Mac 版 PowerPoint 的介面沒有開放 `<a:ea>`**,所以中文只能靠 macOS 的系統遞補。遞補出來的字型不會寫進檔案,導致:

- 字型無法內嵌 → 傳給 Windows 使用者會被替換,版面跑掉
- Office 的「另存新檔 → PDF」會換掉字型
- 「取代字型」對話框裡看不到中文字型,因為檔案裡根本沒有

手動選取雖然可行,但中英夾雜的段落很容易連西文一起改掉。這個工具只補 `<a:ea>`,一個西文字型都不會碰。

## 安裝

```bash
uv tool install git+https://github.com/rogerfan48/ppt-cjk
```

`uv` 會自己準備 Python 執行環境,本機不需要先裝 Python。

跳出 `command not found` 就跑一次 `uv tool update-shell` 再重開終端機,它會把 `~/.local/bin` 加進 `PATH`。

更新與移除:

```bash
uv tool upgrade ppt-cjk
uv tool uninstall ppt-cjk
```

本地開發用可編輯安裝,改了原始碼立即生效:

```bash
uv tool install --force --editable ~/code/ppt-cjk
```

## 用法

```bash
ppt-cjk deck.pptx                      # → deck_fixed.pptx
ppt-cjk deck.pptx --report             # 只列出目前用到的字型
ppt-cjk deck.pptx --dry-run            # 只顯示會改什麼,不寫檔
ppt-cjk deck.pptx -f "Noto Sans TC"    # 換字型
ppt-cjk deck.pptx -o out.pptx          # 自訂輸出路徑
ppt-cjk deck.pptx --in-place           # 直接覆寫原檔
```

預設字型是 `Heiti TC`(macOS 內建,中文介面顯示為「黑體-繁」)。

先跑 `--report` 看現況:

```text
西文 <a:latin>:
    Montserrat
中日韓 <a:ea>:
    (完全沒有指定 → 全靠系統遞補)
```

## 建議流程

1. 在 PowerPoint 裡照常編輯,中文讓它遞補
2. 全部定稿後關閉檔案
3. `ppt-cjk deck.pptx`
4. 打開 `deck_fixed.pptx`,按 `⌘S` 觸發字型內嵌

重複執行不會累積修改,改了文字再跑一次即可。

## 驗證字型有沒有真的嵌進去

需要先在 PowerPoint 設定 → 儲存 → 勾選「在檔案中內嵌字型」。

```bash
cd /tmp && rm -rf chk && mkdir chk && cd chk
unzip -o ~/Downloads/deck_fixed.pptx > /dev/null
ls -lh ppt/fonts/
```

出現**幾 MB 大的檔案**才算成功;中日韓字型至少 3 MB 起跳,零點幾 MB 的都是拉丁字型。

## 已知限制

**`.ttc` 字型可能嵌不進去。** Heiti TC 是字型集合檔(TC 和 SC 包在同一個檔案裡),Office 對這個格式的處理一向不穩。存檔時若跳出「有些字型無法與簡報一起儲存」就是這個。改用單檔 `.ttf` 的字型(例如 Noto Sans TC)可避開。

**內嵌字型只有桌面版 PowerPoint 認得。** 網頁版、Google Slides、Keynote、LibreOffice 開啟一律會退回替代字型。

**要交付成品,PDF 最穩。** 走 `⌘P → 左下角 PDF → 儲存為 PDF`(不是「另存新檔 → PDF」,那條路徑走 Office 自己的替換表,字型會被換掉)。macOS 的列印管線會把螢幕上實際渲染的字型正確嵌入。

用 `pdffonts`(`brew install poppler`)確認:

```bash
pdffonts deck.pdf
```

`emb` 欄是 `yes` 就代表字型已經打包進 PDF,任何電腦開啟都一樣。

## 換新電腦

在 dotfiles 的安裝腳本裡加一行就會自動裝回來:

```bash
uv tool install git+https://github.com/rogerfan48/ppt-cjk
```

## 實作細節

- 掃描 `ppt/` 底下所有 XML(投影片、版面配置、母片、佈景主題、備忘稿、`presentation.xml`),跳過 `_rels`
- 覆寫既有的 `<a:ea>`,並在每個沒有 `<a:ea>` 的 `<a:latin>` 後面補上
- `<a:ea>` 依 schema 規定插在 `<a:latin>` 之後、`<a:cs>` 之前
- 保留原 zip 的壓縮方式與時間戳記
- 純標準函式庫,沒有任何相依套件

## License

MIT
