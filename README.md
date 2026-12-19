# 猜數字 幾A幾B（四個版本）

李宥儀｜u11517015｜數位科技概論

答案為 0～9 的四個不重複數字（可 0 開頭）。A＝數字與位置都對；B＝數字對、位置不對；4A0B 完成本局。
空白、非數字、不是四位、有重複數字都不算有效猜測。每版都有可開關的「除錯模式」（預設關閉；切換時不換答案、不開新局、不增加猜測次數，換局或開新局時回到關閉）。

## 線上遊玩

- 總頁面：https://u11517015-alt.github.io/guess-number/
- 版本一：https://u11517015-alt.github.io/guess-number/my-v1/
- 版本二：https://u11517015-alt.github.io/guess-number/my-v2/
- 版本三 /exec：https://script.google.com/macros/s/AKfycbxMF8gph55WWWwGP88Mpab5EFstM-sqseAPLlkmPLITtOskhsVYDmp6GyhWXJYIsZtV6w/exec
- 版本四 /exec：https://script.google.com/macros/s/AKfycbynId8SiYB9j_9Ptafa7udpcualD3koI8oy3bKi-e15VXUCcbwgsA8kcz5O2GzPtpFD/exec
- GitHub 儲存庫：https://github.com/u11517015-alt/guess-number

> 開啟 /exec 網址若出現「找不到檔案」，請改用無痕視窗，只登入部署的那個 Google 帳號。

## 四個版本

| 版本 | 內容 | 怎麼開 |
|---|---|---|
| my-v1 | 基本遊戲＋除錯模式 | GitHub Pages：`/my-v1/` |
| my-v2 | 多局歷史（重新整理後清空）＋除錯模式 | GitHub Pages：`/my-v2/` |
| my-v3 | 代號＋GAS＋Google 試算表 | Apps Script `/exec` 網址（程式碼在 `my-v3/`） |
| my-v4 | Google 帳號＋個人試算表 | Apps Script `/exec` 網址（程式碼在 `my-v4/`） |

## 部署說明（v3、v4）

- v3、v4 的 `Code.gs`、`Index.html`、`appsscript.json` 要貼進各自獨立的 Apps Script 專案，單放在 GitHub 不能運作。
- v3 以「我」身分部署並先執行 `setup`；v4 以「存取網頁應用程式的使用者」身分部署，不需要 setup。
- 除錯模式在 v3/v4 是向雲端讀取該局原本存的答案；沒猜對之前，答案不會放在一般的回傳資料裡。
- 代號不是登入：知道同一代號的人可以讀取同一份紀錄。
- 試算表寫入前會設為純文字格式，0 開頭的猜測（例如 0123）不會變成 123。
