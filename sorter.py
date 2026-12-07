"""PRONTO 資料提出の整理係。Mac mini だけで動く。AI は使わない。

Chatwork の原本は消さず、給与の言葉を確かめてから棚へ写す。
画面と記録には、資料の名前・人の名前・本文・中身を出さない。
"""
from __future__ import annotations

import argparse
from collections import Counter
import datetime as dt
import fcntl
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import warnings
from zoneinfo import ZoneInfo

JST = ZoneInfo('Asia/Tokyo')
HOME = Path.home()
CW = HOME / 'クロードコード/chatwork-send/cw.py'
REPORT = HOME / 'クロードコード/daily-report/report.py'
ROOM = '455042146'
ERROR_ROOM = '450349792'
PRIVATE = '11_前田・住野だけ'
MANAGERS = '12_店長用（前田・住野・店長）'
KYOTEI = f'{PRIVATE}/36協定（4店）'
RULES = f'{PRIVATE}/就業規則・賃金規程'
COMPANY_CONTRACT = f'{PRIVATE}/契約（FC・家賃・リース・保険）'
PROFIT = f'{PRIVATE}/試算表・店ごとの損益'
ARCHIVE = f'{PRIVATE}/資料提出の控え（前田・住野だけ）'
PENDING = f'{PRIVATE}/資料提出_仕分け待ち'
RECEIPTS = f'{PRIVATE}/領収書の写真'
RECEIPT_MARK = '【領収書】'
MEETING = f'{MANAGERS}/05_業績会議'
CONTRACT = f'{MANAGERS}/アルバイトさんの契約書'
MATERIAL = f'{MANAGERS}/材料比率報告書（毎月10日まで・前の月の分）'
STORES = ('尾張一宮駅店', 'アスティ岐阜店', '恵比寿東口店', '霞ヶ関ビル店')
SALARY_WORDS = ('給与', '賞与', '給料', '基本給', '手当', '時給', '人件費', '賃金', '報酬', '残業代')
TASK_KIND = 'pronto-shiryo/shiwake'
DOWNLOAD = re.compile(r'\[download:(\d+)\](.*?)\[/download\]', re.S)
SIZE = re.compile(r'\s+\([\d.,]+\s*(?:[KMGT]?B|bytes?)\)\s*$', re.I)
MONTH = re.compile(r'20\d{2}-(?:0[1-9]|1[0-2])\Z')


class Trouble(Exception):
    """外へ出してよい、決まった種類だけのエラー。"""


def nfkc(text: str) -> str:
    return unicodedata.normalize('NFKC', text)


def stamp(now: dt.datetime) -> str:
    return now.astimezone(JST).isoformat(timespec='seconds')


def is_receipt(own_caption: str) -> bool:
    """その発言自身のコメントの、最初の行だけで見分ける。"""
    lines = nfkc(own_caption).strip().splitlines()
    return bool(lines) and lines[0].startswith(RECEIPT_MARK)


def attachments(messages: list[dict], since: dt.date) -> list[dict]:
    """古い順に、ファイルと資料の名前の文を取り出す。"""
    result = []
    previous = {}
    for message in sorted(messages, key=lambda m: (int(m['send_time']), int(m['message_id']))):
        if str(message['account_id']) == '11687305':
            continue
        files = DOWNLOAD.findall(message['body'])
        if not files:
            continue
        sent = dt.datetime.fromtimestamp(int(message['send_time']), JST)
        account = str(message['account_id'])
        own_caption = message['body'].split('[info]', 1)[0].strip()
        caption = own_caption
        if not caption and account in previous:
            earlier, text = previous[account]
            if 0 <= (sent - earlier).total_seconds() <= 600 and not is_receipt(text):
                caption = text
        previous[account] = (sent, caption)
        if sent.date() < since:
            continue
        for file_id, name in files:
            result.append({'file_id': file_id, 'name': SIZE.sub('', name).strip(),
                           'caption': caption, 'own_caption': own_caption, 'sent': sent})
    return result


def classify(text: str) -> str:
    text = nfkc(text)
    rules = [('36協定', ('36協定', '休日労働に関する協定', 'サブロク')),
             ('就業規則', ('就業規則', '規程')),
             ('契約書', ('雇用', '労働条件', '労働契約')),
             ('会社の契約', ('契約',)), ('資格', ('資格', '衛生責任者', '防火管理者')),
             ('営業許可', ('営業許可', '許可証')), ('消防', ('消防',)),
             ('材料比率', ('材料比率',)), ('損益', ('損益', '見込')),
             ('月報', ('月報',)), ('業績会議', ('業績', '会議', '検討会', '総括', '前年比'))]
    for kind, words in rules:
        if any(word in text for word in words):
            if kind == '会社の契約' and any(word in text.replace('パートナー', '') for word in ('アルバイト', 'パート')):
                return '契約書'
            return kind
        if kind == '損益' and re.search(r'(?<![A-Za-z])PL(?![A-Za-z])', text, re.I):
            return kind
    return '分からない'


def store_for(text: str) -> str | None:
    text = nfkc(text)
    found = [store for words, store in [(('一宮',), STORES[0]), (('岐阜', 'アスティ'), STORES[1]),
                                       (('恵比寿',), STORES[2]), (('霞',), STORES[3])]
             if any(word in text for word in words)]
    return found[0] if len(found) == 1 else None


def month_for(caption: str, name: str, sent: dt.datetime) -> str:
    sent = sent.astimezone(JST)
    for text in (caption, name):
        text = nfkc(text)
        found, spans = [], []
        for match in re.finditer(r'(?<!\d)(20\d{2}|\d{2})年(\d{1,2})月', text):
            year, month = map(int, match.groups())
            spans.append(match.span())
            if 1 <= month <= 12:
                found.append((year if year >= 2000 else 2000 + year, month))
        for match in re.finditer(r'(?<!\d)(2[4-9])(0[1-9]|1[0-2])(?!\d)', text):
            found.append((2000 + int(match[1]), int(match[2])))
        for match in re.finditer(r'(?<!\d)(\d{1,2})月', text):
            if any(start <= match.start() < end for start, end in spans):
                continue
            month = int(match[1])
            if 1 <= month <= 12:
                found.append((sent.year - (month > sent.month), month))
        if found:
            year, month = max(found)
            return f'{year:04d}-{month:02d}'
    first = sent.date().replace(day=1)
    return (first - dt.timedelta(days=1)).strftime('%Y-%m')


def salary_in(path: Path) -> tuple[bool, bool]:
    # 読み取りの道具が出す注意にも、中身や資料名を出させない。
    with warnings.catch_warnings():
        warnings.simplefilter('ignore')
        return _salary_in(path)


def _salary_in(path: Path) -> tuple[bool, bool]:
    """読めたか・給与の言葉があったか。中身は返さない。"""
    def contains(value):
        return isinstance(value, str) and any(word in nfkc(value) for word in SALARY_WORDS)

    try:
        if path.suffix.lower() in ('.xlsx', '.xlsm'):
            import openpyxl
            book = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                salary = False
                for sheet in book:
                    salary |= contains(sheet.title)
                    for row in sheet.iter_rows(values_only=True):
                        salary |= any(contains(value) for value in row)
                return True, salary
            finally:
                book.close()
        if path.suffix.lower() in ('.csv', '.txt'):
            raw = path.read_bytes()
            for encoding in ('utf-8-sig', 'cp932'):
                try:
                    text = raw.decode(encoding)
                except UnicodeDecodeError:
                    continue
                return True, contains(text)
    except Exception:
        # 読み取りの失敗理由には中身が入ることがあるので、外へ出さない。
        pass
    return False, False


def shelf_for(kind: str, month: str, store: str | None, readable: bool, salary: bool) -> str:
    if not MONTH.fullmatch(month) or (store is not None and store not in STORES):
        raise Trouble('置き場が安全でない')
    if kind == '損益':
        return f'{PROFIT}/{month}'
    if kind == '36協定':
        return KYOTEI
    if kind == '就業規則':
        return RULES
    if kind == '会社の契約':
        return COMPANY_CONTRACT
    if salary:
        return f'{ARCHIVE}/{month}'
    if kind == '契約書':
        return f'{CONTRACT}/{store}' if store else PENDING
    if kind in ('資格', '営業許可', '消防'):
        return f'{ARCHIVE}/許認可・資格'
    if not readable and kind in ('月報', '業績会議', '材料比率'):
        return f'{ARCHIVE}/{month}'
    if kind in ('月報', '業績会議'):
        return f'{MEETING}/{month}_業績会議'
    if kind == '材料比率':
        return MATERIAL
    return PENDING


def safe_path(root: Path, relative: str) -> Path:
    """作る前・置く前に、リンクも含めて棚の中か確かめる。"""
    rel = Path(relative)
    if rel.is_absolute() or '..' in rel.parts or not rel.parts or rel.parts[0] not in (PRIVATE, MANAGERS):
        raise Trouble('置き場が安全でない')
    root = root.resolve(strict=True)
    path = root / rel
    current = root
    for part in rel.parts:
        current /= part
        if current.is_symlink():
            raise Trouble('置き場が安全でない')
    resolved = path.resolve()
    if not any(resolved.is_relative_to(root / top) for top in (PRIVATE, MANAGERS)):
        raise Trouble('置き場が安全でない')
    return path


def prepare_shelf(root: Path, shelf: str, create: bool = True) -> Path:
    """決められた子フォルダだけ作る。前から要る棚は作らない。"""
    path = safe_path(root, shelf)
    allowed = shelf in (ARCHIVE, PENDING, RECEIPTS, f'{ARCHIVE}/許認可・資格')
    if shelf.startswith(RECEIPTS + '/'):
        allowed |= bool(MONTH.fullmatch(shelf[len(RECEIPTS) + 1:]))
    if shelf.startswith(ARCHIVE + '/'):
        allowed |= bool(MONTH.fullmatch(shelf[len(ARCHIVE) + 1:]))
    if shelf.startswith(PROFIT + '/'):
        allowed |= bool(MONTH.fullmatch(shelf[len(PROFIT) + 1:]))
    if shelf.startswith(MEETING + '/'):
        allowed |= bool(re.fullmatch(r'20\d{2}-(?:0[1-9]|1[0-2])_業績会議', shelf[len(MEETING) + 1:]))
    existing = {PRIVATE, MANAGERS, KYOTEI, RULES, COMPANY_CONTRACT, PROFIT, MEETING, MATERIAL,
                *(f'{CONTRACT}/{s}' for s in STORES)}
    if not allowed and shelf not in existing:
        raise Trouble('置き場が安全でない')
    required = (PRIVATE if shelf == PENDING or shelf == ARCHIVE or shelf.startswith(ARCHIVE + '/')
                or shelf == RECEIPTS or shelf.startswith(RECEIPTS + '/')
                else PROFIT if shelf.startswith(PROFIT + '/')
                else MEETING if shelf.startswith(MEETING + '/') else shelf)
    if not safe_path(root, required).is_dir():
        raise Trouble('前からあるはずの棚がない')
    if create and allowed:
        # 控え・領収書の棚と、そのすぐ下だけ。ほかの親は自動で作らない。
        if shelf.startswith(ARCHIVE + '/'):
            safe_path(root, ARCHIVE).mkdir(exist_ok=True)
        if shelf.startswith(RECEIPTS + '/'):
            safe_path(root, RECEIPTS).mkdir(exist_ok=True)
        safe_path(root, shelf).mkdir(exist_ok=True)
    return path


def copy_file(source: Path, root: Path, shelf: str, date: str) -> Path:
    folder = prepare_shelf(root, shelf)
    name = f'{date}_{source.name}'
    stem, suffix = os.path.splitext(name)
    number = 1
    while True:
        candidate = name if number == 1 else f'{stem} ({number}){suffix}'
        target = safe_path(root, f'{shelf}/{candidate}')
        try:
            output = target.open('xb')
            break
        except FileExistsError:
            number += 1
    try:
        with output, source.open('rb') as incoming:
            shutil.copyfileobj(incoming, output)
        if source.stat().st_size != target.stat().st_size:
            raise Trouble('写した大きさが合わない')
    except BaseException:
        target.unlink(missing_ok=True)
        raise
    return target


def discover_drive() -> Path:
    paths = list((HOME / 'Library/CloudStorage').glob('GoogleDrive-*/マイドライブ/PRONTO（新陽フードサービス）'))
    if len(paths) != 1 or not paths[0].is_dir():
        raise Trouble('ドライブの場所を決められない')
    return paths[0]


def load_json(path: Path) -> dict:
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding='utf-8'))
        if not isinstance(data, dict):
            raise ValueError
        return data
    except (OSError, ValueError):
        raise Trouble('記録が読めない') from None


def write_json(path: Path, data: dict) -> None:
    fd, name = tempfile.mkstemp(dir=path.parent, prefix='.record-')
    temporary = Path(name)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as output:
            json.dump(data, output, ensure_ascii=False, indent=2)
            output.flush()
            os.fsync(output.fileno())
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


class Commands:
    def call(self, script: Path, args: list[str], error: str, expect_json: bool = True):
        try:
            result = subprocess.run([sys.executable, str(script), *args], capture_output=True,
                                    text=True, timeout=300)
            if result.returncode:
                raise ValueError
            if not expect_json:
                return None
            data = json.loads(result.stdout)
            if not isinstance(data, dict):
                raise ValueError
            return data
        except (OSError, ValueError, subprocess.SubprocessError):
            raise Trouble(error) from None

    def history(self):
        data = self.call(CW, ['history', ROOM], '発言を取り出せない')
        messages = data.get('messages')
        if not isinstance(messages, list):
            raise Trouble('発言を取り出せない')
        return messages

    def download(self, file_id: str, folder: Path) -> Path:
        data = self.call(CW, ['download', ROOM, file_id, str(folder)], 'ファイルを取り出せない')
        try:
            path = Path(data['saved'])
            if path.parent.resolve() != folder.resolve() or path.is_symlink() or not path.is_file():
                raise ValueError
            if path.stat().st_size != int(data['bytes']):
                raise ValueError
            return path
        except (KeyError, TypeError, ValueError, OSError):
            raise Trouble('ファイルを取り出せない') from None

    def with_body(self, state: Path, text: str, script: Path, args: list[str], error: str,
                  expect_json: bool = True):
        fd, name = tempfile.mkstemp(dir=state, prefix='notice-', suffix='.txt')
        try:
            with os.fdopen(fd, 'w', encoding='utf-8') as output:
                output.write(text)
            position = 2 if args[0] == 'send' else 1
            return self.call(script, [*args[:position], name, *args[position:]], error, expect_json)
        finally:
            Path(name).unlink(missing_ok=True)

    def ask(self, state: Path, count: int):
        text = (f'【PRONTO 資料提出】仕分けできなかった資料が {count} 件あります。置き場所を決めて移してください\n'
                'どこで：https://drive.google.com/drive/folders/1RleNpO3SOyfWBC_wdBjfwh5Om-vy3VvC （11_前田・住野だけ › 資料提出_仕分け待ち）\n'
                '元の知らせ：Chatwork「プロント＋SV（資料提出）」https://www.chatwork.com/#!rid455042146\n')
        data = self.with_body(state, text, REPORT, ['ask', '--kind', TASK_KIND], '仕分けのタスクを作れない')
        if data.get('result') == 'busy':
            # ほかの係が作っている途中。前からある番号はそのまま使う。
            return None
        task_id = data.get('task_id')
        if (data.get('result') not in ('made', 'open', 'unknown')
                or isinstance(task_id, bool) or not str(task_id).isdigit()):
            raise Trouble('仕分けのタスクを作れない')
        return task_id

    def close(self, task_id):
        self.call(REPORT, ['ask-close', str(task_id)], '仕分けのタスクを閉じられない', False)

    def notify(self, state: Path, errors: Counter):
        text = '【PRONTO 資料提出の整理係】うまくいかなかったことがあります：' + '、'.join(
            f'{kind} {count}件' for kind, count in sorted(errors.items()))
        self.with_body(state, text, CW, ['send', ERROR_ROOM], 'エラーの知らせを送れない', False)


def possible_gap(messages: list[dict], previous: str | None) -> bool:
    if len(messages) < 100:
        return False
    if not previous:
        return True
    return min(int(m['send_time']) for m in messages) >= dt.datetime.fromisoformat(previous).timestamp()


def pending_count(root: Path) -> int:
    root = root.resolve(strict=True)
    folder = safe_path(root, PENDING)
    if not folder.exists():
        return 0
    if not folder.is_dir():
        raise Trouble('仕分け待ちの棚を読めない')

    def fail(error):
        raise Trouble('仕分け待ちの棚を読めない')

    count = 0
    for current, dirs, files in os.walk(folder, followlinks=False, onerror=fail):
        # Finder が作る隠しファイルや、隠しフォルダの中は数えない。
        dirs[:] = [name for name in dirs if not name.startswith('.')]
        files = [name for name in files if not name.startswith('.') and name != 'Icon\r']
        for name in dirs + files:
            safe_path(root, str((Path(current) / name).relative_to(root)))
        count += sum((Path(current) / name).is_file() for name in files)
    return count


def run(state: Path, root: Path | None = None, *, since: dt.date = dt.date(2026, 12, 4),
        dry: bool = False, now: dt.datetime | None = None) -> dict:
    """ロックを持ってから呼ぶ。試験では一時フォルダと作り物の道具を使う。"""
    now = now or dt.datetime.now(JST)
    commands = Commands()
    errors, counts = Counter(), Counter()
    old, done = {}, {}
    task_id = None
    try:
        old = load_json(state / 'status.json')
        task_id = old.get('task_id')
        if task_id is not None and (isinstance(task_id, bool) or not str(task_id).isdigit()):
            raise Trouble('記録が読めない')
        done = load_json(state / 'done.json')
        root = root if root is not None else discover_drive()
        if not root.is_dir():
            raise Trouble('ドライブの場所を決められない')
        messages = commands.history()
        try:
            gap = possible_gap(messages, old.get('gap_base') or old.get('last_ok'))
            files = attachments(messages, since)
        except (KeyError, TypeError, ValueError, OverflowError):
            raise Trouble('発言の形が読めない') from None
        if gap:
            errors['取りこぼしたかもしれない'] += 1
        seen = set(done)
        for item in files:
            file_id = item['file_id']
            if file_id in seen:
                continue
            seen.add(file_id)
            staging = state / 'staging' / file_id
            target = None
            clean_staging = False
            try:
                if staging.is_symlink() or (state / 'staging').is_symlink():
                    raise Trouble('取り出す場所が安全でない')
                clean_staging = True
                if staging.exists():
                    shutil.rmtree(staging)
                staging.mkdir(parents=True)
                source = commands.download(file_id, staging)
                if is_receipt(item['own_caption']):
                    kind = '領収書'
                    month = item['sent'].astimezone(JST).strftime('%Y-%m')
                    readable, salary = False, False
                    shelf = f'{RECEIPTS}/{month}'
                else:
                    text = item['caption'] + '\n' + item['name']
                    kind = classify(text)
                    month = month_for(item['caption'], item['name'], item['sent'])
                    readable, salary = salary_in(source)
                    shelf = shelf_for(kind, month, store_for(text), readable, salary)
                prepare_shelf(root, shelf, create=False)
                if dry:
                    print(json.dumps({'file_id': file_id, 'kind': kind, 'month': month,
                                      'shelf': shelf, 'readable': readable, 'salary': salary}, ensure_ascii=False))
                else:
                    target = copy_file(source, root, shelf, item['sent'].strftime('%Y-%m-%d'))
                    done[file_id] = {'at': stamp(now), 'kind': kind, 'month': month, 'shelf': shelf}
                    try:
                        write_json(state / 'done.json', done)
                    except OSError:
                        done.pop(file_id)
                        target.unlink(missing_ok=True)
                        raise
                counts[kind] += 1
            except Trouble as exc:
                errors[str(exc)] += 1
            except OSError:
                errors['ファイルや記録を保存できない'] += 1
            finally:
                if clean_staging and staging.exists() and not staging.is_symlink():
                    try:
                        shutil.rmtree(staging)
                    except OSError:
                        errors['取り出した控えを消せない'] += 1
        if not dry:
            count = pending_count(root)
            if count:
                new_task_id = commands.ask(state, count)
                if new_task_id is not None:
                    task_id = new_task_id
            elif task_id is not None:
                commands.close(task_id)
                task_id = None
    except Trouble as exc:
        errors[str(exc)] += 1
    except OSError:
        errors['棚や記録を使えない'] += 1
    status = {'last_run': stamp(now), 'last_ok': old.get('last_ok') if errors else stamp(now),
              'gap_base': old.get('gap_base'),
              'notice_date': old.get('notice_date'), 'notice_kinds': old.get('notice_kinds', []),
              'ok': not errors, 'counts': dict(counts),
              'errors': dict(errors), 'error_count': sum(errors.values()), 'task_id': task_id}
    if not dry:
        # タスクの番号を先に残す。知らせに失敗しても、次の回に閉じられるようにする。
        try:
            write_json(state / 'status.json', status)
        except OSError:
            errors['記録を保存できない'] += 1
        today = now.astimezone(JST).date().isoformat()
        if errors and (old.get('ok') or status['notice_date'] != today
                       or sorted(errors) != status['notice_kinds']):
            try:
                commands.notify(state, errors)
            except Trouble as exc:
                errors[str(exc)] += 1
            except OSError:
                errors['エラーの知らせを送れない'] += 1
            else:
                status['notice_date'] = today
                status['notice_kinds'] = sorted(errors)
        status.update(ok=not errors, errors=dict(errors), error_count=sum(errors.values()))
        status['last_ok'] = status['last_run'] if status['ok'] else old.get('last_ok')
        # 取りこぼしの知らせだけなら、次はこの回から見張る。ほかの失敗があれば進めない。
        if not (errors.keys() - {'取りこぼしたかもしれない'}):
            status['gap_base'] = status['last_run']
        try:
            write_json(state / 'status.json', status)
        except OSError:
            status['ok'] = False
            status['last_ok'] = old.get('last_ok')
            status['gap_base'] = old.get('gap_base')
        print(json.dumps({'件数': dict(counts), 'エラー': dict(errors)}, ensure_ascii=False))
    elif errors:
        print(json.dumps({'エラー': dict(errors)}, ensure_ascii=False), file=sys.stderr)
    return status


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='PRONTO 資料提出を棚へ写す係')
    parser.add_argument('--since', type=dt.date.fromisoformat, default=dt.date(2026, 12, 4), help='この日からの提出（YYYY-MM-DD）')
    parser.add_argument('--dry-run', action='store_true', help='取り出して確かめるだけ')
    parser.add_argument('--drive', type=Path, help='試験用のドライブの棚')
    parser.add_argument('--state-dir', type=Path, default=HOME / '.pronto-shiryo', help='記録と取り出した控えの場所')
    args = parser.parse_args(argv)
    try:
        args.state_dir.mkdir(parents=True, exist_ok=True, mode=0o700)
        with (args.state_dir / 'lock').open('a') as lock:
            try:
                fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except BlockingIOError:
                if not args.dry_run:
                    print('動いている係 1件。今回はしません')
                return 0
            status = run(args.state_dir, args.drive, since=args.since, dry=args.dry_run)
        return 0 if status['ok'] else 1
    except Exception:
        # 予想外の失敗でも、例外の本文や資料名をログへ出さない。
        print('係を動かせない 1件', file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())
