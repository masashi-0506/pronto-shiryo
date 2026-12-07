# 資料提出の整理係：【領収書】の写真の棚と、取りこぼしの見張り 実装計画

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.
> この会社では、作るのは Codex、手順ごとに確かめるのは Claude（保管庫の決まり）。

**Goal:** 資料提出のグループに領収書の写真も出るようになるので、整理係が【領収書】の写真を私的な棚へ写し（仕分け待ちにしない）、取りこぼしの見張りを強め、毎時動くようにする。

**Architecture:** `attachments()` が「その発言自身のコメント」も返し、【領収書】は受け継がない。`run()` は classify の前に【領収書】を見分けて `11_前田・住野だけ/領収書の写真/YYYY-MM` へ写す。`possible_gap()` は前の成功（last_ok）と比べ、前の記録が無くても100件なら警告。launchd は 7:45〜22:45 の毎時。エラーの知らせは1日1回まで（種類が変わったら出す）。

**Tech Stack:** Python 3.13（Mac mini の /Library/Frameworks/Python.framework/Versions/3.13/bin/python3）、unittest、openpyxl（今のまま）。

**Spec:** 保管庫 `02_アプリ/PRONTO_資料提出のルール（案）.md` の 3. の 9〜12（2026-12-07 承認・討論で直した版）。

## Global Constraints

- 記録・出力・知らせには件数と種類だけ。ファイル名・コメントの文・人の名前を出さない（今の作り）。
- 04（リンクで開ける）には何も置かない。置くのは `PRIVATE`・`MANAGERS` の中だけ（`safe_path` の決まりのまま）。
- 【領収書】の写真にはタスクを出さない。仕分け待ちの数（`pending_count`）にも入れない。
- 試験は作り物の資料・作り物の棚だけ。本物の Chatwork・ドライブ・report.py・cw.py を呼ばない。
- Codex はコミットしない。各手順の終わりに `/Library/Frameworks/Python.framework/Versions/3.13/bin/python3 -m unittest -q` が `OK`。

## Review Focus

1. 【領収書】の写真の直後（10分以内）に、同じ人がコメントなしで月報を出す → 月報は【領収書】を受け継がず、今までどおり分ける（仕分け待ちか、名前で決まる棚）。→ Task 1 `test_receipt_caption_not_inherited`。
2. ファイル名に「損益」「契約」があっても、自分のコメントが【領収書】なら領収書の棚。逆に、コメントが「【月報】」でファイル名に「領収書」があっても、領収書の棚へは行かない（見分けはコメントの1行目だけ）。→ Task 1 `test_receipt_wins_over_filename_words`。
3. だれが貼ったものでも（SV さん・住野さんでも）、コメントの1行目が【領収書】なら領収書の棚（名簿を使わない）。→ Task 1 `test_receipt_from_anyone`。
4. 何月分：領収書は「貼った日（日本の日付）の月」。12/31 23:59 は 12月、1/1 0:01 は 1月。→ Task 1 `test_receipt_month_is_posted_month`。
5. 同じエラーが毎時続いても、知らせは1日1回。種類が変わったら、その回に出す。うまくいった回のあとにまた起きたら出す。→ Task 3 `test_notice_once_per_day_unless_kinds_change`。

---

### Task 1: 【領収書】の写真を私的な棚へ写す

**Files:**
- Modify: `sorter.py`（定数、`attachments`、`shelf_for` の手前の見分け、`prepare_shelf`、`run` の分け方の所 `:428-433`）
- Test: `tests/test_sorter.py`

**Interfaces:**
- Produces:
  - `RECEIPTS = f'{PRIVATE}/領収書の写真'`、`RECEIPT_MARK = '【領収書】'`
  - `is_receipt(own_caption: str) -> bool` — NFKC にして前後の空白を取った最初の行が `RECEIPT_MARK` で始まる。
  - `attachments()` の各要素に `'own_caption': str`（受け継ぐ前の、その発言自身のコメント）を足す。受け継ぎ（`:73-76`）は、前の文が `is_receipt` なら受け継がない。
  - `run()`：`is_receipt(item['own_caption'])` なら、classify・給与の確かめをせず、`shelf = f"{RECEIPTS}/{item['sent'].astimezone(JST).strftime('%Y-%m')}"`、`counts['領収書'] += 1`、`done[file_id]` の kind は `'領収書'`。
  - `prepare_shelf()`：`RECEIPTS` と `RECEIPTS/YYYY-MM` を作ってよい棚に足す（親は `PRIVATE`。`RECEIPTS` が無ければ作る）。

- [ ] **Step 1: 失敗する試験を書く**（今の `message()`・`upload()` を使う）

```python
def test_receipt_goes_to_receipt_shelf_without_task(self): ...
    # upload(caption='【領収書】尾張一宮駅店') → 棚 RECEIPTS/2026-12 に1件、PENDING は空、ask は呼ばれない
def test_receipt_caption_not_inherited(self): ...
    # 【領収書】の写真 → 5分後に同じ人がコメントなしの '月報.xlsx' → 2件目は RECEIPTS に行かない
def test_receipt_wins_over_filename_words(self): ...
    # コメント【領収書】・名前 '損益.jpg' → RECEIPTS ／ コメント【月報】・名前 '領収書.pdf' → RECEIPTS でない
def test_receipt_from_anyone(self): ...
    # account=999 でも RECEIPTS
def test_receipt_month_is_posted_month(self): ...
    # 2026-12-31 23:59 JST → 2026-12、2027-01-01 00:01 JST → 2027-01
```

- [ ] **Step 2: 試験を動かし、失敗を確かめる**

Run: `/Library/Frameworks/Python.framework/Versions/3.13/bin/python3 -m unittest -q tests.test_sorter`
Expected: FAIL

- [ ] **Step 3: `sorter.py` を直す**

- [ ] **Step 4: 試験を動かし、通るのを確かめる（全部）**

Expected: `OK`

- [ ] **Step 5: 渡す**

---

### Task 2: 取りこぼしの見張りを強める

**Files:**
- Modify: `sorter.py:359-362`（`possible_gap`）、`:406`（呼ぶ所）
- Test: `tests/test_sorter.py`（`test_gap` を新しい決まりに直す）

**Interfaces:**
- Produces: `possible_gap(messages, previous) -> bool` — 100件未満なら False。100件で `previous` が無ければ True。あれば、一番古い `send_time` >= `previous` の時刻なら True。`run()` は `old.get('last_ok')` を渡す（今は `last_run`。エラーの回でも `last_run` は進むため）。

- [ ] **Step 1: `test_gap` を直す**

```python
def test_gap(self):
    rows = [message('', number=i) for i in range(100)]
    self.assertTrue(s.possible_gap(rows, None))
    self.assertTrue(s.possible_gap(rows, s.stamp(NOW - dt.timedelta(days=1))))
    self.assertTrue(s.possible_gap(rows, s.stamp(NOW)))          # 同じ秒も警告
    self.assertFalse(s.possible_gap(rows, s.stamp(NOW + dt.timedelta(seconds=1))))
    self.assertFalse(s.possible_gap(rows[:99], None))

def test_gap_uses_last_ok(self): ...
    # status.json が last_run=今・last_ok=2日前、履歴100件が昨日から → errors に '取りこぼしたかもしれない'
```

- [ ] **Step 2〜4: 失敗 → 直す → 全部 `OK`**

- [ ] **Step 5: 渡す**

---

### Task 3: 毎時動かす・エラーの知らせは1日1回

**Files:**
- Modify: `launchd/com.shinyo.pronto-shiryo.plist`（`StartCalendarInterval` を 7〜22時の45分の並び16個に）、`sorter.py`（`run` の終わりの知らせ `:478-483`）、`README.md`（「毎朝 7:45」→「7:45〜22:45 の毎時」）
- Test: `tests/test_sorter.py`（`test_launchd` を直す）

**Interfaces:**
- Produces: `status.json` に `'notice_date': 'YYYY-MM-DD' | None`・`'notice_kinds': list[str]` を足す。エラーがあるとき、（前の回が ok）または（`notice_date` が今日でない）または（`sorted(errors)` が `notice_kinds` とちがう）ときだけ `commands.notify` を呼び、`notice_date`・`notice_kinds` を書く。知らせを送れなかったときは書かない（次の回にまた送る）。

- [ ] **Step 1: 失敗する試験を書く**

```python
def test_launchd(self):
    ...
    self.assertEqual(data['StartCalendarInterval'], [{'Hour': h, 'Minute': 45} for h in range(7, 23)])

def test_notice_once_per_day_unless_kinds_change(self): ...
    # 同じエラーで2回動かす → notify 1回／3回目に種類がちがう → 2回目の notify／日付が変わる → また1回
```

- [ ] **Step 2〜4: 失敗 → 直す → 全部 `OK`**

- [ ] **Step 5: 渡す**

---

## 入れ方（Claude がする）

1. 試験 OK・Codex の点検（ふつう）のあと、この Mac の Git にコミット。
2. 止める → `sorter.py` を `~/.pronto-shiryo/bin/` にコピーし直す → plist を `~/Library/LaunchAgents/` に入れ直す → 再開（README の「更新する」）。
3. ドライブ `11_前田・住野だけ` に「領収書の写真」ができるのは、最初の【領収書】の写真のとき（前もって作らなくてよい）。
4. 下見（`--dry-run`）で、今ある資料の置き場が変わらないことを件数で確かめる。
