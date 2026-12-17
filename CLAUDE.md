# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 專案概要

國中段考「考場座位隨機安排產生器」：Tkinter 桌面程式，把七/八/九年級、每年級 6 班(忠孝仁愛信義)的學生混班隨機排進各班教室的 8×8 座位，並匯出名單與座位表。使用者是學校老師，所有 UI 文字、訊息、註解都是繁體中文。

全部程式碼只有 [main.py](main.py) 一個檔案。這個資料夾不是 git repo，也沒有測試或 lint。

## 指令

```powershell
pip install -r requirements.txt   # pyinstaller, openpyxl, Pillow, python-docx
python main.py                    # 直接執行 GUI
build.bat                         # PyInstaller 打包成 dist\ExamSeatRandom.exe (--onefile --windowed)
```

openpyxl / Pillow / python-docx 都是 optional import，缺套件時對應功能跳出提示，不會讓程式掛掉。

發佈版本慣例：打包好的 exe 放進 `exam-seat-random-vX00\ExamSeatRandomVX00.exe`，再壓成同名 `.7z`(目前到 v700)。

## 架構重點

### 核心資料模型：座位(seats) 和名冊(roster) 分開
每個 `ClassBlock`(一間教室 = 一個班)同時有兩份資料：
- `roster[64]`：**這個班的學生身分**，包括 seatNo、name、gender，以及個人規則 `stay_home`、`separate_room`、`avoid_with`(5 碼代號清單)、`is_international`。
- `seats[64]`：**這間教室的實體座位**，存 `{"enabled": bool, "blocked": bool, "assigned": {"g","c","idx"} | None}`。`assigned` 指向任意班級的 roster，所以混班時教室 A 的座位可以指到 B 班的學生。

要拿到學生就用 `App.student_of(assigned)`。

`blocked` 是保留空位(淺藍)：座位存在、Word 會畫出空格，但不排人。**判斷能不能坐人、容量多少一律用 `seat_usable(seat)`，不要只看 `enabled`**。

名冊的 `removed` 是 `None` 或 `{"room","time"}`(右鍵「移除此人」)。移除時**姓名保留**、只清座位；`rollable_indices()` 會排除他們。單獨載入座位表/規則表後要呼叫 `_clear_removed_from_seats()`，載回整個資料夾時要等全部還原完才呼叫。

### 復原上一動 / 取消復原 (App.commit / App.undo / App.redo)
整份狀態快照，不是每個動作各寫反向操作。**任何會改資料的新功能，最後都要呼叫 `self.commit("動作名稱")`**；新增一種狀態(不在 seats / roster / room_configs 裡的)要同時加進 `_capture_state` 和 `_restore_state`。快照會共用 `assigned`、`avoid_with`、`removed` 物件，所以這三個只能整個換新的，不能就地修改。

### 編號慣例
- 程式內一律用索引：年級 `g`=0..2、班級 `c`=0..5、座位 `pos = r*COLS + col`。
- 對外的年級數字要用 `GRADE_NUMBERS=[7,8,9]`，**不能用分頁標籤文字**，因為使用者可以改分頁名稱。
- 學生 5 碼代號：年級 1 碼 + 班級 2 碼 + 座號 2 碼，例如 `70101`。用 `_parse_exam_code` 解析。
- 試場編號照 `READING_ORDER` 計算，是**直行優先**：最左上是 1，往下數，一直行數完才換下一行。

### 教室配對 (room_configs)
`App.room_configs[(g,c)] = {enabled, source_a, source_b, mode}`。`source_a` 固定是自己班，`source_b` 是配對班。配對一定是**雙向一對一**，要改配對請透過 `set_room_partner` 維持這個不變條件。6 班兩兩配對只有 15 種組合(`PAIRING_CATALOG`，編號固定)，「自動選擇對應」會挑缺額最小的那一種。mode 有兩種：`"column"`(單雙數直行分給兩班，防作弊)和 `"random"`。

### 骰座位演算法 `App._roll_grade`
一次處理一個年級，步驟有順序上的依賴，修改時要注意：
1. 每班學生分成三池並洗牌：`home_only`(留在原班)、`flexible`、`intl`(校內考模式的國際組)。`separate_room` 和廠商考模式的國際組在 `rollable_indices()` 就已經排除。
2. 先算 `reserved_positions`：每間教室依試場編號保留最後幾格給自己班的國際組。一般學生不能坐這些格子。
3. 沒配對的教室直接 `fill_room_single`。有配對的教室用 union-find 分組，`_solve_group_targets` 算出每間教室該收兩個來源班各幾人，再 `fill_room_split`。這個計算是改良版的迭代比例調整：班級人數那邊要求等式，教室容量那邊只要求不超過。這樣做是為了避免整班擠進同一間教室。
4. 收尾 `fill_empty`：把四捨五入沒排到的人補進空位。
5. 排國際組 → 執行 `_resolve_avoid_conflicts`(跟配對教室的人互換座位，換不掉就回傳警告) → 每一直行把空位壓到最後面。

### 存檔格式(全部是 JSON / xlsx，由 UI 存取)
- 座位表：`{"rows","cols","grades":[{"classes":[seats...]}]}`
- 學生個人規則表：`gradeLabels` + `intlMode`(`school`/`vendor`，舊檔沒有) + 每班 roster + `roomConfigs`
- 教室規則表：`{"roomConfigs":[{grade,class,enabled,source_a,source_b,mode}]}`
- 匯出骰完教室名單：建立 `骰完教室名單_<timestamp>\` 資料夾，裡面放 Excel 和上面三份 JSON 的備份。「載回骰完教室名單」靠這些備份把整套狀態還原；沒有座位表備份時(最早期只有 Excel)改由 `_apply_roll_result_excel` 照試場編號排回座位。
- 學生名單 Excel 匯入支援兩種格式：新格式是 `G7/G8/G9` 分頁，用表頭文字動態找欄位；舊格式是單一「學生名單」分頁。

### UI 注意事項
- 每間教室用**單一 Canvas** 畫 8×8 格子，不要改成一格一個 widget。3×6×64 格的 widget 數量會讓 Tkinter 重繪時出現黑塊殘影。
- 截圖和 Word 匯出靠 `winfo_root*` 座標加 `ImageGrab`，所以要在建立視窗前呼叫 `_enable_dpi_awareness()`，不然螢幕縮放時會截錯範圍。匯出時會暫時把 `print_mode` 設成 True，讓空座位畫成全白。
- 在座位上按右鍵會開啟「強制換位置」對話框，輸入 5 碼代號直接交換或移動，忽略所有規則；有人的座位可以移除，空位可以從被移除名單補回，或讓同一直行後面的人往前移一格。
- 主 notebook 最後一頁是「被移除學生」，分頁索引不一定是年級索引，要先檢查 `idx < GRADE_COUNT`。
- 教室人數和下方的「組成」統計都在 `update_count_label()` 一起更新，改了座位就要呼叫它。

## 程式碼風格
註解用繁體中文，而且習慣詳細寫出「為什麼這樣做、之前發生過什麼問題」。修改時請延續這個風格，因為過去的設計決策主要就記錄在這些註解裡。
