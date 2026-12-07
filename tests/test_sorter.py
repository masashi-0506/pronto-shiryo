"""作り物の資料と棚だけで確かめる。本物の道具は呼ばない。"""
import contextlib
import datetime as dt
import io
import json
from pathlib import Path
import plistlib
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

import openpyxl
import sorter as s

NOW = dt.datetime(2026, 12, 5, 7, 45, tzinfo=s.JST)


def message(body, number=1, account=100, minutes=0, sent=None):
    return {'message_id': str(number), 'account_id': account, 'name': '試験の店長',
            'send_time': int((sent or NOW).timestamp()) + minutes * 60, 'body': body}


def upload(number=111, name='作り物.txt', caption=''):
    return f'{caption}[info][title][dtext:file_uploaded][/title][download:{number}]{name} (38.32 KB)[/download][/info]'


class Fixture(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.base = Path(self.temporary.name)
        self.root = self.base / 'drive'
        self.state = self.base / 'state'
        self.state.mkdir()
        self.root.mkdir()
        for shelf in [s.PRIVATE, s.KYOTEI, s.RULES, s.COMPANY_CONTRACT, s.PROFIT, s.MEETING, s.MATERIAL,
                      *(f'{s.CONTRACT}/{store}' for store in s.STORES)]:
            (self.root / shelf).mkdir(parents=True, exist_ok=True)
        self.messages = []
        self.payloads = {}
        self.calls = []
        self.bodies = []
        self.fail = None
        self.downloads = []
        self.ask_reply = {'result': 'made', 'task_id': 567}
        self.mock = patch('sorter.subprocess.run', side_effect=self.command)
        self.mock.start()
        self.addCleanup(self.mock.stop)

    def command(self, args, **kwargs):
        self.assertIsInstance(args, list)
        self.assertEqual(args[0], sys.executable)
        self.assertNotIn('shell', kwargs)
        self.calls.append(args)
        action = args[2]
        if action == self.fail:
            return subprocess.CompletedProcess(args, 1, '', '作り物の秘密の名前')
        if action == 'history':
            data = {'messages': self.messages}
        elif action == 'download':
            self.assertEqual(args[3], s.ROOM)
            file_id, folder = args[4], Path(args[5])
            self.downloads.append(file_id)
            name, content = self.payloads.get(file_id, ('作り物.txt', b'plain'))
            path = folder / name
            path.write_bytes(content)
            data = {'saved': str(path), 'bytes': len(content)}
        elif action == 'ask':
            self.assertEqual(args[4:], ['--kind', s.TASK_KIND])
            self.bodies.append(Path(args[3]).read_text())
            data = self.ask_reply
        elif action == 'ask-close':
            self.assertEqual(args[3], '567')
            data = {'status': 'done'}
        elif action == 'send':
            self.assertEqual(args[3], s.ERROR_ROOM)
            self.bodies.append(Path(args[4]).read_text())
            data = {'ok': True}
        else:
            self.fail_test_action(action)
        return subprocess.CompletedProcess(args, 0, json.dumps(data), '')

    def fail_test_action(self, action):
        raise AssertionError(action)

    def execute(self, dry=False, **kwargs):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            status = s.run(self.state, self.root, dry=dry, now=NOW, **kwargs)
        self.output, self.error_output = out.getvalue(), err.getvalue()
        return status

    def workbook(self, cell='作り物', title='試験'):
        book = openpyxl.Workbook()
        book.active.title = title
        book.active['A1'] = cell
        book.create_sheet('二枚目')['C3'] = '普通の文'
        stream = io.BytesIO()
        book.save(stream)
        book.close()
        return stream.getvalue()


class ParsingTests(unittest.TestCase):
    def test_receipt_mark_on_first_line(self):
        for caption in ('【領収書】見本スーパー', '　【領収書】見本スーパー\n補足',
                        '\n 【領収書】見本スーパー　'):
            self.assertTrue(s.is_receipt(caption))
        for caption in ('', '【月報】\n【領収書】', '補足【領収書】', '【領収書の写真】'):
            self.assertFalse(s.is_receipt(caption))

    def test_attachments_inheritance_multiple_and_skips(self):
        rows = [message(upload(1, '一つ.xlsx', '  11月の月報です。\n'), 1),
                message(upload(2) + upload(3), 2, minutes=10),
                message(upload(4), 3, account=101, minutes=10),
                message(upload(5), 4, minutes=21),
                message(upload(6, caption='ボット'), 5, account=11687305),
                message('[info][title][dtext:chatroom_created][/title]作成[/info]', 6)]
        items = s.attachments(rows[::-1], dt.date(2026, 12, 4))
        self.assertEqual([x['file_id'] for x in items], ['1', '2', '3', '4', '5'])
        self.assertEqual(items[0]['name'], '一つ.xlsx')
        self.assertEqual([x['caption'] for x in items], ['11月の月報です。'] * 3 + ['', ''])
        self.assertEqual([x['own_caption'] for x in items], ['11月の月報です。', '', '', '', ''])

    def test_since_is_japan_date(self):
        time = dt.datetime(2026, 12, 3, 15, tzinfo=dt.timezone.utc)
        self.assertEqual(len(s.attachments([message(upload(), sent=time)], dt.date(2026, 12, 4))), 1)
        self.assertFalse(s.attachments([message(upload(), sent=time - dt.timedelta(seconds=1))], dt.date(2026, 12, 4)))

    def test_kind_priority_and_pl_boundaries(self):
        cases = {'雇用 月報': '契約書', '資格 営業許可': '資格', '許可証 消防': '営業許可',
                 '消防 月報': '消防', '材料比率 PL': '材料比率', '26年10月・11月見込PL': '損益',
                 '１１月 Ｐｌ': '損益', 'Apple': '分からない', 'pl月報': '損益',
                 '月報 会議': '月報', '前年比': '業績会議', '不明': '分からない'}
        for text, expected in cases.items():
            with self.subTest(text=text):
                self.assertEqual(s.classify(text), expected)

    def test_stores(self):
        for text, expected in [('一宮', s.STORES[0]), ('岐阜 アスティ', s.STORES[1]),
                               ('恵比寿', s.STORES[2]), ('霞', s.STORES[3]),
                               ('一宮 岐阜', None), ('試験', None)]:
            self.assertEqual(s.store_for(text), expected)

    def test_private_document_names_and_shelves(self):
        cases = [('36協定届(電申特別条項)　見本店.pdf', '36協定', s.KYOTEI),
                 ('３６協定届.pdf', '36協定', s.KYOTEI),
                 ('休日労働に関する協定.pdf', '36協定', s.KYOTEI),
                 ('サブロク.pdf', '36協定', s.KYOTEI),
                 ('就業規則20261016.doc', '就業規則', s.RULES),
                 ('賃金規程20261016.doc', '就業規則', s.RULES),
                 ('パートタイマー賃金規程20261016.doc', '就業規則', s.RULES)]
        for name, kind, shelf in cases:
            with self.subTest(name=name):
                self.assertEqual(s.classify(name), kind)
                for salary in (False, True):
                    for readable in (False, True):
                        for month, store in [('2026-11', None), ('2026-10', s.STORES[0])]:
                            self.assertEqual(s.shelf_for(kind, month, store, readable, salary), shelf)
        self.assertEqual(s.KYOTEI, f'{s.PRIVATE}/36協定（4店）')
        self.assertEqual(s.RULES, f'{s.PRIVATE}/就業規則・賃金規程')

    def test_private_document_priority(self):
        cases = {'雇用契約書_見本店.pdf': '契約書', '規定の書式.pdf': '分からない',
                 '契約と就業規則': '就業規則', '就業規則と36協定': '36協定',
                 '契約と36協定届': '36協定', '雇用契約と賃金規程': '就業規則'}
        for text, expected in cases.items():
            with self.subTest(text=text):
                self.assertEqual(s.classify(text), expected)

    def test_company_contract_names_and_shelf(self):
        self.assertEqual(s.COMPANY_CONTRACT, f'{s.PRIVATE}/契約（FC・家賃・リース・保険）')
        for name in ('フランチャイズ契約書_' + s.STORES[2] + '.pdf',
                     '賃貸借契約書.pdf', 'リース契約書.pdf', '保険契約_見本.pdf',
                     '契約書_見本店.pdf'):
            with self.subTest(name=name):
                kind = s.classify(name)
                self.assertEqual(kind, '会社の契約')
                self.assertEqual(s.shelf_for(kind, '2026-11', s.store_for(name), False, False),
                                 s.COMPANY_CONTRACT)
                for salary in (False, True):
                    for readable in (False, True):
                        for month in ('2026-10', '2026-11'):
                            for store in (None, *s.STORES):
                                self.assertEqual(s.shelf_for(kind, month, store, readable, salary),
                                                 s.COMPANY_CONTRACT)

    def test_partner_contract_is_company_contract(self):
        for name in ('パートナー契約書_' + s.STORES[2] + '.pdf', 'パートナーシップ契約_見本.pdf'):
            with self.subTest(name=name):
                self.assertEqual(s.classify(name), '会社の契約')
        self.assertEqual(s.classify('パートナー店のパート契約書.pdf'), '契約書')

    def test_employment_contract_names_and_shelves(self):
        cases = [('雇用契約書_' + s.STORES[0] + '.pdf', s.STORES[0]),
                 ('アルバイト契約書_' + s.STORES[1] + '.pdf', s.STORES[1]),
                 ('労働条件通知書_' + s.STORES[3] + '.pdf', s.STORES[3]),
                 ('労働契約書_見本店.pdf', None), ('パート契約書_見本店.pdf', None)]
        for name, store in cases:
            with self.subTest(name=name):
                kind = s.classify(name)
                self.assertEqual(kind, '契約書')
                self.assertEqual(s.store_for(name), store)
                self.assertEqual(s.shelf_for(kind, '2026-11', store, False, False),
                                 f'{s.CONTRACT}/{store}' if store else s.PENDING)

    def test_employment_words_without_contract_keep_other_kinds(self):
        cases = [('パート人件費の月報_見本店.xlsx', '月報'),
                 ('アルバイト募集の業績会議.pdf', '業績会議'),
                 ('パートさんのシフト表.xlsx', '分からない')]
        for name, kind in cases:
            with self.subTest(name=name):
                self.assertEqual(s.classify(name), kind)

    def test_contracts_keep_priority_over_other_kinds(self):
        for text in ('資格', '営業許可', '消防', '材料比率', '損益', '月報', '業績会議'):
            for contract, kind in (('契約', '会社の契約'), ('雇用契約', '契約書')):
                with self.subTest(text=text, contract=contract):
                    self.assertEqual(s.classify(contract + '\n' + text), kind)

    def test_months(self):
        cases = [('26年10月・11月見込PL', '', '2026-11'), ('', '材料比率報告書_2611', '2026-11'),
                 ('', '', '2026-11'), ('２０２５年１２月 ２０２６年３月', '', '2026-03'),
                 ('10月', '2611', '2026-10'), ('2025年11月', '', '2025-11'),
                 ('13月', '2610', '2026-10'), ('123261199', '', '2026-11')]
        for caption, name, expected in cases:
            with self.subTest(caption=caption, name=name):
                self.assertEqual(s.month_for(caption, name, NOW), expected)
        january = NOW.replace(month=1)
        self.assertEqual(s.month_for('12月', '', january), '2025-12')
        self.assertEqual(s.month_for('', '', january), '2025-12')

    def test_gap(self):
        rows = [message('', number=i) for i in range(100)]
        self.assertTrue(s.possible_gap(rows, None))
        self.assertTrue(s.possible_gap(rows, s.stamp(NOW - dt.timedelta(days=1))))
        self.assertTrue(s.possible_gap(rows, s.stamp(NOW)))
        self.assertFalse(s.possible_gap(rows, s.stamp(NOW + dt.timedelta(seconds=1))))
        self.assertFalse(s.possible_gap(rows[:99], None))
        self.assertFalse(s.possible_gap(rows[:99], s.stamp(NOW - dt.timedelta(days=1))))
        self.assertFalse(s.possible_gap([], None))
        rows[50] = message('', number=50, sent=NOW - dt.timedelta(seconds=1))
        self.assertFalse(s.possible_gap(rows, s.stamp(NOW)))


class ContentTests(Fixture):
    def test_excel_all_sheets_and_titles(self):
        path = self.base / '試験.xlsx'
        book = openpyxl.Workbook()
        book.create_sheet('別のシート')['D5'] = '基本給の作り物'
        book.save(path)
        book.close()
        self.assertEqual(s.salary_in(path), (True, True))
        path.write_bytes(self.workbook(title='給与の作り物'))
        self.assertEqual(s.salary_in(path), (True, True))
        path.write_bytes(self.workbook())
        self.assertEqual(s.salary_in(path), (True, False))
        path.rename(self.base / '試験.xlsm')
        self.assertEqual(s.salary_in(self.base / '試験.xlsm'), (True, False))

    def test_text_encodings_and_unreadable(self):
        for encoding in ('utf-8-sig', 'cp932'):
            path = self.base / '試験.csv'
            path.write_bytes('試験,時給'.encode(encoding))
            self.assertEqual(s.salary_in(path), (True, True))
        for suffix, content in [('.txt', b'plain'), ('.csv', b'\x81'), ('.xlsx', b'broken'),
                                ('.pdf', b'plain'), ('.xls', b'plain')]:
            path = self.base / ('試験' + suffix)
            path.write_bytes(content)
            self.assertEqual(s.salary_in(path), (True, False) if suffix == '.txt' else (False, False))

    def test_all_eight_routes(self):
        cases = [('損益', False, True, None, f'{s.PROFIT}/2026-11'),
                 ('月報', True, True, None, f'{s.ARCHIVE}/2026-11'),
                 ('契約書', False, False, s.STORES[0], f'{s.CONTRACT}/{s.STORES[0]}'),
                 ('契約書', True, False, None, s.PENDING),
                 ('資格', False, False, None, f'{s.ARCHIVE}/許認可・資格'),
                 ('営業許可', True, False, None, f'{s.ARCHIVE}/許認可・資格'),
                 ('消防', False, False, None, f'{s.ARCHIVE}/許認可・資格'),
                 ('月報', False, False, None, f'{s.ARCHIVE}/2026-11'),
                 ('材料比率', False, False, None, f'{s.ARCHIVE}/2026-11'),
                 ('業績会議', False, False, None, f'{s.ARCHIVE}/2026-11'),
                 ('月報', True, False, None, f'{s.MEETING}/2026-11_業績会議'),
                 ('業績会議', True, False, None, f'{s.MEETING}/2026-11_業績会議'),
                 ('材料比率', True, False, None, s.MATERIAL),
                 ('分からない', True, False, None, s.PENDING)]
        for kind, readable, salary, store, expected in cases:
            self.assertEqual(s.shelf_for(kind, '2026-11', store, readable, salary), expected)


class ShelfTests(Fixture):
    def test_private_document_shelves_must_exist(self):
        for shelf in (s.KYOTEI, s.RULES, s.COMPANY_CONTRACT):
            for create in (False, True):
                self.assertEqual(s.prepare_shelf(self.root, shelf, create=create), self.root.resolve() / shelf)
            (self.root / shelf).rmdir()
            for create in (False, True):
                with self.assertRaisesRegex(s.Trouble, '^前からあるはずの棚がない$'):
                    s.prepare_shelf(self.root, shelf, create=create)
                self.assertFalse((self.root / shelf).exists())

    def test_receipt_shelf_safety(self):
        shelf = f'{s.RECEIPTS}/2026-12'
        s.prepare_shelf(self.root, shelf, create=False)
        self.assertFalse((self.root / s.RECEIPTS).exists())
        self.assertTrue(s.prepare_shelf(self.root, shelf).is_dir())
        self.assertTrue(s.prepare_shelf(self.root, s.RECEIPTS).is_dir())
        for invalid in (f'{s.RECEIPTS}/2026-99', f'{s.RECEIPTS}/2026-12/勝手な棚'):
            with self.assertRaises(s.Trouble):
                s.prepare_shelf(self.root, invalid)
        outside = self.base / '作り物の外'
        outside.mkdir()
        (self.root / shelf).rmdir()
        (self.root / s.RECEIPTS).rmdir()
        (self.root / s.RECEIPTS).symlink_to(outside, target_is_directory=True)
        with self.assertRaises(s.Trouble):
            s.prepare_shelf(self.root, shelf)
        self.assertFalse(list(outside.iterdir()))
        (self.root / s.RECEIPTS).unlink()
        import shutil
        shutil.rmtree(self.root / s.PRIVATE)
        with self.assertRaises(s.Trouble):
            s.prepare_shelf(self.root, shelf)
        self.assertFalse((self.root / s.PRIVATE).exists())

    def test_missing_existing_shelves_are_not_created(self):
        for parent, shelf in [(s.PROFIT, f'{s.PROFIT}/2026-11'),
                              (s.MEETING, f'{s.MEETING}/2026-11_業績会議'),
                              (s.MATERIAL, s.MATERIAL),
                              (f'{s.CONTRACT}/{s.STORES[0]}', f'{s.CONTRACT}/{s.STORES[0]}')]:
            (self.root / parent).rmdir()
            with self.assertRaises(s.Trouble):
                s.prepare_shelf(self.root, shelf)
            self.assertFalse((self.root / parent).exists())
        import shutil
        shutil.rmtree(self.root / s.PRIVATE)
        with self.assertRaises(s.Trouble):
            s.prepare_shelf(self.root, s.PENDING)
        self.assertFalse((self.root / s.PRIVATE).exists())

    def test_allowed_folders(self):
        for shelf in (s.PENDING, f'{s.ARCHIVE}/2026-11', f'{s.ARCHIVE}/許認可・資格',
                      f'{s.PROFIT}/2026-11', f'{s.MEETING}/2026-11_業績会議'):
            self.assertTrue(s.prepare_shelf(self.root, shelf).is_dir())
        for shelf in (f'{s.PRIVATE}/勝手な棚', f'{s.PROFIT}/2026-99', '04_ほかの棚'):
            with self.assertRaises(s.Trouble):
                s.prepare_shelf(self.root, shelf)

    def test_traversal_and_links_rejected(self):
        for shelf in (f'{s.PRIVATE}/../04_ほかの棚', '../外', '/tmp', f'{s.PRIVATE}/../../外'):
            with self.assertRaises(s.Trouble):
                s.safe_path(self.root, shelf)
        outside = self.base / 'outside'
        outside.mkdir()
        (self.root / s.ARCHIVE).symlink_to(outside, target_is_directory=True)
        with self.assertRaises(s.Trouble):
            s.prepare_shelf(self.root, f'{s.ARCHIVE}/2026-11')
        self.assertFalse(list(outside.iterdir()))
        (self.root / s.ARCHIVE).unlink()
        (self.root / s.ARCHIVE).symlink_to(self.root / s.PROFIT, target_is_directory=True)
        with self.assertRaises(s.Trouble):
            s.prepare_shelf(self.root, f'{s.ARCHIVE}/2026-11')
        with self.assertRaises(s.Trouble):
            s.shelf_for('契約書', '2026-11', '../外', True, False)

    def test_copy_duplicates_and_size_failure(self):
        source = self.base / '作り物.txt'
        source.write_bytes(b'abc')
        targets = [s.copy_file(source, self.root, s.MATERIAL, '2026-12-05') for _ in range(3)]
        self.assertEqual([x.name for x in targets], ['2026-12-05_作り物.txt', '2026-12-05_作り物 (2).txt', '2026-12-05_作り物 (3).txt'])
        self.assertEqual([x.read_bytes() for x in targets], [b'abc'] * 3)
        with patch('sorter.shutil.copyfileobj', side_effect=lambda src, dst: dst.write(b'x')):
            with self.assertRaises(s.Trouble):
                s.copy_file(source, self.root, s.MATERIAL, '2026-12-05')
        self.assertEqual(len(list((self.root / s.MATERIAL).iterdir())), 3)

    def test_final_file_symlink_rejected(self):
        source = self.base / '作り物.txt'
        source.write_bytes(b'abc')
        (self.root / s.MATERIAL / '2026-12-05_作り物.txt').symlink_to(self.base / 'outside')
        with self.assertRaises(s.Trouble):
            s.copy_file(source, self.root, s.MATERIAL, '2026-12-05')


class RunTests(Fixture):
    def test_company_contract_records_private_shelf(self):
        name = 'フランチャイズ契約書_' + s.STORES[2] + '.pdf'
        self.messages = [message(upload(name=name))]
        self.payloads = {'111': (name, b'fake')}
        self.assertTrue(self.execute()['ok'])
        done = json.loads((self.state / 'done.json').read_text())
        self.assertEqual(done['111'], {'at': s.stamp(NOW), 'kind': '会社の契約',
                                      'month': '2026-11', 'shelf': s.COMPANY_CONTRACT})
        copied = list((self.root / s.COMPANY_CONTRACT).iterdir())
        self.assertEqual(len(copied), 1)
        self.assertEqual(copied[0].read_bytes(), b'fake')
        self.assertFalse([path for path in (self.root / s.MANAGERS).rglob('*') if path.is_file()])

    def test_missing_company_contract_shelf_does_not_copy(self):
        self.messages = [message(upload(name='フランチャイズ契約書_' + s.STORES[2] + '.pdf'))]
        (self.root / s.COMPANY_CONTRACT).rmdir()
        result = self.execute()
        self.assertFalse(result['ok'])
        self.assertEqual(result['errors'], {'前からあるはずの棚がない': 1})
        self.assertFalse((self.root / s.COMPANY_CONTRACT).exists())
        self.assertFalse((self.state / 'done.json').exists())
        self.assertFalse([path for path in self.root.rglob('*') if path.is_file()])

    def test_receipt_goes_to_receipt_shelf_without_task(self):
        self.messages = [message(upload(name='作り物.jpg', caption='【領収書】見本スーパー'))]
        self.payloads = {'111': ('作り物.jpg', b'fake image')}
        with patch('sorter.classify') as classify, patch('sorter.salary_in') as salary:
            result = self.execute()
        self.assertTrue(result['ok'])
        classify.assert_not_called()
        salary.assert_not_called()
        self.assertEqual(result['counts'], {'領収書': 1})
        self.assertEqual(s.pending_count(self.root), 0)
        self.assertIsNone(result['task_id'])
        self.assertEqual([call[2] for call in self.calls], ['history', 'download'])
        done = json.loads((self.state / 'done.json').read_text())
        self.assertEqual(done['111'], {'at': s.stamp(NOW), 'kind': '領収書',
                                      'month': '2026-12', 'shelf': f'{s.RECEIPTS}/2026-12'})
        copied = list((self.root / s.RECEIPTS / '2026-12').iterdir())
        self.assertEqual(len(copied), 1)
        self.assertEqual(copied[0].read_bytes(), b'fake image')
        self.assertNotIn('見本スーパー', self.output + json.dumps(done, ensure_ascii=False))
        self.assertNotIn('作り物', self.output + json.dumps(done, ensure_ascii=False))

    def test_receipt_caption_not_inherited(self):
        self.messages = [message(upload(caption='【領収書】見本スーパー')),
                         message(upload(222, '月報.xlsx'), 2, minutes=5)]
        self.payloads = {'222': ('月報.xlsx', self.workbook())}
        items = s.attachments(self.messages, NOW.date())
        self.assertEqual(items[1]['own_caption'], '')
        self.assertEqual(items[1]['caption'], '')
        self.assertTrue(self.execute()['ok'])
        done = json.loads((self.state / 'done.json').read_text())
        self.assertEqual(done['111']['kind'], '領収書')
        self.assertEqual(done['222']['shelf'], f'{s.MEETING}/2026-11_業績会議')

    def test_receipt_wins_over_filename_words(self):
        self.messages = [message(upload(111, '損益.jpg', '【領収書】見本スーパー')),
                         message(upload(222, '契約.jpg', '【領収書】見本スーパー'), 2),
                         message(upload(333, '領収書.pdf', '【月報】'), 3),
                         message(upload(444, '作り物.jpg', '【月報】\n【領収書】'), 4)]
        self.assertTrue(self.execute()['ok'])
        done = json.loads((self.state / 'done.json').read_text())
        for file_id in ('111', '222'):
            self.assertEqual(done[file_id]['shelf'], f'{s.RECEIPTS}/2026-12')
        for file_id in ('333', '444'):
            self.assertEqual(done[file_id]['kind'], '月報')
            self.assertFalse(done[file_id]['shelf'].startswith(s.RECEIPTS))

    def test_receipt_from_anyone(self):
        self.messages = [message(upload(caption='【領収書】'), account=999)]
        self.assertTrue(self.execute()['ok'])
        done = json.loads((self.state / 'done.json').read_text())
        self.assertEqual(done['111']['shelf'], f'{s.RECEIPTS}/2026-12')

    def test_receipt_month_is_posted_month(self):
        times = [dt.datetime(2026, 12, 31, 14, 59, tzinfo=dt.timezone.utc),
                 dt.datetime(2026, 12, 31, 15, 1, tzinfo=dt.timezone.utc)]
        self.messages = [message(upload(111 + i, '作り物_2025年11月.jpg', '【領収書】見本スーパー 2025年11月'),
                                 number=i + 1, sent=sent) for i, sent in enumerate(times)]
        self.assertTrue(self.execute()['ok'])
        done = json.loads((self.state / 'done.json').read_text())
        for file_id, month in (('111', '2026-12'), ('112', '2027-01')):
            self.assertEqual(done[file_id]['month'], month)
            self.assertEqual(done[file_id]['shelf'], f'{s.RECEIPTS}/{month}')

    def test_receipt_dry_run_does_not_create_shelf(self):
        self.messages = [message(upload(caption='【領収書】見本スーパー'))]
        result = self.execute(dry=True)
        self.assertTrue(result['ok'])
        self.assertEqual(result['counts'], {'領収書': 1})
        self.assertFalse((self.root / s.RECEIPTS).exists())
        self.assertFalse((self.state / 'done.json').exists())
        self.assertEqual([call[2] for call in self.calls], ['history', 'download'])

    def test_success_records_last_ok(self):
        previous = s.stamp(NOW - dt.timedelta(days=1))
        s.write_json(self.state / 'status.json', {'last_ok': previous})
        result = self.execute()
        self.assertTrue(result['ok'])
        self.assertEqual(result['last_ok'], s.stamp(NOW))
        self.assertEqual(result['gap_base'], s.stamp(NOW))
        saved = json.loads((self.state / 'status.json').read_text())
        self.assertEqual(saved['last_ok'], saved['last_run'])
        self.assertEqual(saved, result)

    def test_error_keeps_last_ok_from_success(self):
        first = self.execute()
        self.assertTrue(first['ok'])
        self.fail = 'history'
        later = NOW + dt.timedelta(days=1)
        with patch(__name__ + '.NOW', later):
            result = self.execute()
        self.assertFalse(result['ok'])
        self.assertEqual(result['last_run'], s.stamp(later))
        self.assertEqual(result['last_ok'], first['last_ok'])
        self.assertEqual(json.loads((self.state / 'status.json').read_text()), result)

    def test_first_error_has_null_last_ok(self):
        self.fail = 'history'
        result = self.execute()
        self.assertFalse(result['ok'])
        self.assertIsNone(result['last_ok'])
        self.assertIsNone(json.loads((self.state / 'status.json').read_text())['last_ok'])

    def test_error_without_previous_last_ok_has_null(self):
        s.write_json(self.state / 'status.json', {'last_run': s.stamp(NOW - dt.timedelta(days=1))})
        self.fail = 'history'
        result = self.execute()
        self.assertFalse(result['ok'])
        self.assertIsNone(result['last_ok'])
        self.assertIsNone(json.loads((self.state / 'status.json').read_text())['last_ok'])

    def test_status_save_error_keeps_last_ok(self):
        previous = s.stamp(NOW - dt.timedelta(days=1))
        for failed_save in (1, 2):
            with self.subTest(failed_save=failed_save):
                s.write_json(self.state / 'status.json', {'last_ok': previous, 'gap_base': previous})
                original = s.write_json
                saves = 0

                def fail_status(path, data):
                    nonlocal saves
                    if path.name == 'status.json':
                        saves += 1
                        if saves == failed_save:
                            raise OSError('作り物の保存エラー')
                    original(path, data)

                with patch('sorter.write_json', side_effect=fail_status):
                    result = self.execute()
                self.assertFalse(result['ok'])
                self.assertEqual(result['last_ok'], previous)
                self.assertEqual(result['gap_base'], previous)
                if failed_save == 1:
                    saved = json.loads((self.state / 'status.json').read_text())
                    self.assertFalse(saved['ok'])
                    self.assertEqual(saved['last_ok'], previous)
                    self.assertEqual(saved['gap_base'], previous)

    def test_done_no_names_and_never_repeated(self):
        self.messages = [message(upload(caption='材料比率 2611'))]
        self.assertTrue(self.execute()['ok'])
        done = json.loads((self.state / 'done.json').read_text())
        self.assertEqual(set(done['111']), {'at', 'kind', 'month', 'shelf'})
        self.assertNotIn('作り物', json.dumps(done, ensure_ascii=False))
        self.assertTrue(self.execute()['ok'])
        self.assertEqual(self.downloads, ['111'])
        self.assertFalse(list((self.state / 'staging').iterdir()))
        self.assertNotIn('作り物', self.output)

    def test_private_documents_keep_month_in_done(self):
        cases = [('111', '36協定届_見本店.pdf', '36協定', s.KYOTEI),
                 ('222', '賃金規程_見本店.doc', '就業規則', s.RULES)]
        for number, name, kind, shelf in cases:
            self.messages.append(message(upload(number, name, '2026年10月'), number=int(number)))
            self.payloads[number] = (name, b'fake')
        self.assertTrue(self.execute()['ok'])
        done = json.loads((self.state / 'done.json').read_text())
        for number, name, kind, shelf in cases:
            self.assertEqual(done[number]['kind'], kind)
            self.assertEqual(done[number]['month'], '2026-10')
            self.assertEqual(done[number]['shelf'], shelf)
            self.assertEqual(len(list((self.root / shelf).iterdir())), 1)

    def test_salary_workbook_and_unreadable_monthly(self):
        self.messages = [message(upload(111, '作り物.xlsx', '月報')), message(upload(222, '作り物.pdf', '月報'), 2)]
        self.payloads = {'111': ('作り物.xlsx', self.workbook('給与の作り物')), '222': ('作り物.pdf', b'fake')}
        self.assertTrue(self.execute()['ok'])
        done = json.loads((self.state / 'done.json').read_text())
        self.assertEqual({item['shelf'] for item in done.values()}, {f'{s.ARCHIVE}/2026-11'})

    def test_dry_no_copy_no_state_no_notifications(self):
        self.messages = [message(upload(caption='月報'))]
        s.write_json(self.state / 'done.json', {'999': {'kind': '月報'}})
        s.write_json(self.state / 'status.json', {'task_id': 567})
        before = {p: p.read_bytes() for p in self.state.glob('*.json')}
        self.assertTrue(self.execute(dry=True)['ok'])
        row = json.loads(self.output)
        self.assertEqual(set(row), {'file_id', 'kind', 'month', 'shelf', 'readable', 'salary'})
        self.assertNotIn('作り物', self.output)
        self.assertEqual(before, {p: p.read_bytes() for p in self.state.glob('*.json')})
        self.assertFalse((self.root / s.MEETING / '2026-11_業績会議').exists())
        self.assertEqual([a[2] for a in self.calls], ['history', 'download'])
        self.assertFalse(list((self.state / 'staging').iterdir()))

    def test_pending_task_and_close(self):
        self.messages = [message(upload(caption='不明な作り物'))]
        result = self.execute()
        self.assertEqual(result['task_id'], 567)
        self.assertIn('資料が 1 件', self.bodies[0])
        self.assertIn('https://www.chatwork.com/#!rid455042146', self.bodies[0])
        self.assertNotIn('作り物', self.bodies[0])
        self.assertFalse(list(self.state.glob('notice-*')))
        for path in (self.root / s.PENDING).iterdir():
            path.unlink()
        self.assertIsNone(self.execute()['task_id'])
        self.assertEqual([a[2] for a in self.calls].count('ask-close'), 1)

    def test_failed_download_retried_and_one_safe_notice(self):
        self.messages = [message(upload(111, '秘密の作り物.txt', '秘密の作り物')), message(upload(222), 2)]
        self.fail = 'download'
        result = self.execute()
        self.assertEqual(result['error_count'], 2)
        self.assertEqual([a[2] for a in self.calls].count('send'), 1)
        self.assertIn('ファイルを取り出せない 2件', self.bodies[0])
        self.assertNotIn('秘密', ''.join(self.bodies) + self.output + (self.state / 'status.json').read_text())
        self.assertFalse((self.state / 'done.json').exists())
        self.assertFalse(list((self.state / 'staging').iterdir()))
        self.fail = None
        self.assertTrue(self.execute()['ok'])
        self.assertEqual(self.downloads, ['111', '222'])

    def test_missing_shelf_retries(self):
        self.messages = [message(upload(caption='損益'))]
        (self.root / s.PROFIT).rmdir()
        self.assertFalse(self.execute()['ok'])
        self.assertFalse((self.root / s.PROFIT).exists())
        self.assertFalse((self.state / 'done.json').exists())
        (self.root / s.PROFIT).mkdir()
        self.assertTrue(self.execute()['ok'])
        self.assertEqual(self.downloads, ['111', '111'])

    def test_gap_uses_last_ok(self):
        previous = s.stamp(NOW - dt.timedelta(days=2))
        s.write_json(self.state / 'status.json', {'last_run': s.stamp(NOW), 'last_ok': previous})
        self.messages = [message('', number=i, sent=NOW - dt.timedelta(days=1)) for i in range(100)]
        result = self.execute()
        self.assertEqual(result['errors'], {'取りこぼしたかもしれない': 1})
        self.assertEqual(result['last_ok'], previous)
        self.assertEqual(result['gap_base'], s.stamp(NOW))
        self.assertEqual([call[2] for call in self.calls], ['history', 'send'])
        self.assertIn('取りこぼしたかもしれない 1件', self.bodies[0])

    def test_gap_without_base_uses_last_ok_for_old_history(self):
        s.write_json(self.state / 'status.json', {'last_ok': s.stamp(NOW)})
        self.messages = [message('', number=i, minutes=i - 100) for i in range(100)]
        result = self.execute()
        self.assertTrue(result['ok'])
        self.assertEqual(result['gap_base'], s.stamp(NOW))
        self.assertEqual([call[2] for call in self.calls], ['history'])

    def test_gap_warning_clears_on_next_run(self):
        self.messages = [message('', number=i, minutes=i - 100) for i in range(100)]
        first = self.execute()
        self.assertEqual(first['errors'], {'取りこぼしたかもしれない': 1})
        self.assertEqual(first['gap_base'], s.stamp(NOW))
        self.assertIsNone(first['last_ok'])
        self.assertEqual(json.loads((self.state / 'status.json').read_text())['gap_base'], s.stamp(NOW))
        self.messages = self.messages[10:] + [message('', number=100 + i, minutes=i) for i in range(10)]
        later = NOW + dt.timedelta(hours=1)
        with patch(__name__ + '.NOW', later):
            second = self.execute()
        self.assertTrue(second['ok'])
        self.assertEqual(second['gap_base'], s.stamp(later))
        self.assertEqual(second['last_ok'], s.stamp(later))
        self.assertEqual([call[2] for call in self.calls].count('send'), 1)

    def test_gap_after_failed_download_leaves_history(self):
        previous = s.stamp(NOW - dt.timedelta(hours=2))
        s.write_json(self.state / 'status.json', {'last_ok': previous, 'gap_base': previous})
        self.messages = [message(upload(caption='【領収書】見本スーパー'), minutes=-60)]
        self.fail = 'download'
        first = self.execute()
        self.assertEqual(first['errors'], {'ファイルを取り出せない': 1})
        self.assertEqual(first['gap_base'], previous)
        self.assertEqual(json.loads((self.state / 'status.json').read_text())['gap_base'], previous)
        self.fail = None
        self.messages = [message('', number=i, minutes=i) for i in range(100)]
        with patch(__name__ + '.NOW', NOW + dt.timedelta(hours=2)):
            second = self.execute()
        self.assertEqual(second['errors'], {'取りこぼしたかもしれない': 1})
        self.assertEqual(second['gap_base'], second['last_run'])

    def test_gap_warning_with_other_error_keeps_base(self):
        previous = s.stamp(NOW - dt.timedelta(days=1))
        s.write_json(self.state / 'status.json', {'gap_base': previous})
        self.messages = [message('', number=i) for i in range(99)] + [message(upload(), number=100)]
        self.fail = 'download'
        result = self.execute()
        self.assertEqual(result['errors'], {'取りこぼしたかもしれない': 1, 'ファイルを取り出せない': 1})
        self.assertEqual(result['gap_base'], previous)
        self.assertEqual(json.loads((self.state / 'status.json').read_text())['gap_base'], previous)

    def test_gap_notice_failure_keeps_base(self):
        previous = s.stamp(NOW - dt.timedelta(days=1))
        s.write_json(self.state / 'status.json', {'gap_base': previous})
        self.messages = [message('', number=i) for i in range(100)]
        self.fail = 'send'
        result = self.execute()
        self.assertIn('エラーの知らせを送れない', result['errors'])
        self.assertEqual(result['gap_base'], previous)
        self.assertEqual(json.loads((self.state / 'status.json').read_text())['gap_base'], previous)

    def test_gap_without_last_ok_warns_even_with_last_run(self):
        s.write_json(self.state / 'status.json', {'last_run': s.stamp(NOW)})
        self.messages = [message('', number=i, sent=NOW - dt.timedelta(days=1)) for i in range(100)]
        self.assertIn('取りこぼしたかもしれない', self.execute()['errors'])

    def test_history_error_and_gap_notify(self):
        self.fail = 'history'
        self.assertFalse(self.execute()['ok'])
        self.fail = None
        self.messages = [message('', number=i) for i in range(100)]
        s.write_json(self.state / 'status.json', {'last_run': s.stamp(NOW - dt.timedelta(days=1))})
        self.assertIn('取りこぼしたかもしれない', self.execute()['errors'])

    def test_bad_state_stops_without_overwrite(self):
        path = self.state / 'done.json'
        path.write_text('{broken')
        self.assertFalse(self.execute()['ok'])
        self.assertEqual(path.read_text(), '{broken')
        self.assertNotIn('history', [a[2] for a in self.calls])

    def test_failed_task_close_keeps_number(self):
        s.write_json(self.state / 'status.json', {'task_id': 567})
        self.fail = 'ask-close'
        self.assertEqual(self.execute()['task_id'], 567)

    def test_hidden_files_only_close_pending_task(self):
        folder = self.root / s.PENDING
        folder.mkdir()
        for name in ('.DS_Store', '._作り物.txt', 'Icon\r'):
            (folder / name).write_bytes(b'fake')
        hidden = folder / '.作り物の隠しフォルダ'
        hidden.mkdir()
        (hidden / '作り物.txt').write_bytes(b'fake')
        s.write_json(self.state / 'status.json', {'task_id': 567})
        self.assertEqual(s.pending_count(self.root), 0)
        result = self.execute()
        self.assertTrue(result['ok'])
        self.assertIsNone(result['task_id'])
        self.assertEqual([a[2] for a in self.calls], ['history', 'ask-close'])
        self.assertTrue((folder / '.DS_Store').exists())

    def test_visible_nested_files_are_counted(self):
        folder = self.root / s.PENDING / '作り物のフォルダ'
        folder.mkdir(parents=True)
        (folder / '作り物.txt').write_bytes(b'fake')
        (folder / '.DS_Store').write_bytes(b'fake')
        (folder / 'Icon\r').write_bytes(b'fake')
        self.assertEqual(s.pending_count(self.root), 1)

    def test_busy_keeps_previous_task_without_error(self):
        folder = self.root / s.PENDING
        folder.mkdir()
        (folder / '作り物.txt').write_bytes(b'fake')
        self.ask_reply = {'result': 'busy', 'task_id': None}
        s.write_json(self.state / 'status.json', {'task_id': 567})
        result = self.execute()
        self.assertTrue(result['ok'])
        self.assertEqual(result['task_id'], 567)
        self.assertEqual(json.loads((self.state / 'status.json').read_text())['task_id'], 567)
        self.assertEqual([a[2] for a in self.calls], ['history', 'ask'])

    def test_busy_without_previous_task_is_not_error(self):
        folder = self.root / s.PENDING
        folder.mkdir()
        (folder / '作り物.txt').write_bytes(b'fake')
        self.ask_reply = {'result': 'busy', 'task_id': None}
        result = self.execute()
        self.assertTrue(result['ok'])
        self.assertIsNone(result['task_id'])
        self.assertNotIn('send', [a[2] for a in self.calls])

    def test_ask_accepts_made_open_and_unknown_with_number(self):
        for result in ('made', 'open', 'unknown'):
            for task_id in (567, '567'):
                with self.subTest(result=result, task_id=task_id):
                    self.ask_reply = {'result': result, 'task_id': task_id}
                    self.assertEqual(s.Commands().ask(self.state, 1), task_id)

    def test_ask_rejects_failed_and_missing_number(self):
        replies = [{'result': 'failed', 'task_id': 567},
                   {'result': 'failed', 'task_id': None},
                   {'result': 'made'}, {'result': 'open', 'task_id': None},
                   {'result': 'unknown', 'task_id': None},
                   {'result': 'unknown', 'task_id': True},
                   {'result': 'unknown', 'task_id': '作り物'}, {'task_id': 567}]
        for reply in replies:
            with self.subTest(reply=reply):
                self.ask_reply = reply
                with self.assertRaisesRegex(s.Trouble, '^仕分けのタスクを作れない$'):
                    s.Commands().ask(self.state, 1)

    def test_commands_use_current_python(self):
        s.Commands().history()
        self.assertEqual(self.calls[0][0], sys.executable)

    def test_download_outside_rejected(self):
        outside = self.base / 'outside.txt'
        outside.write_bytes(b'plain')
        data = {'saved': str(outside), 'bytes': 5}
        with patch.object(s.Commands, 'call', return_value=data):
            with self.assertRaises(s.Trouble):
                s.Commands().download('111', self.state)

    def test_staging_link_leaves_outside_untouched(self):
        outside = self.base / 'outside'
        (outside / '111').mkdir(parents=True)
        protected = outside / '111' / '作り物.txt'
        protected.write_bytes(b'keep')
        (self.state / 'staging').symlink_to(outside, target_is_directory=True)
        self.messages = [message(upload(caption='月報'))]
        self.assertFalse(self.execute()['ok'])
        self.assertEqual(protected.read_bytes(), b'keep')
        self.assertFalse(self.downloads)

    def test_done_save_failure_removes_copy_for_retry(self):
        self.messages = [message(upload(caption='材料比率'))]
        original = s.write_json

        def fail_done(path, data):
            if path.name == 'done.json':
                raise OSError('作り物の秘密の名前')
            original(path, data)

        with patch('sorter.write_json', side_effect=fail_done):
            self.assertFalse(self.execute()['ok'])
        self.assertFalse(list((self.root / s.MATERIAL).iterdir()))
        self.assertFalse((self.state / 'done.json').exists())
        self.assertNotIn('秘密', self.output + ''.join(self.bodies))
        self.assertTrue(self.execute()['ok'])
        self.assertEqual(len(list((self.root / s.MATERIAL).iterdir())), 1)

    def test_notice_once_per_day_unless_kinds_change(self):
        self.fail = 'history'
        first = self.execute()
        self.assertEqual(first['notice_date'], NOW.date().isoformat())
        self.assertEqual(first['notice_kinds'], ['発言を取り出せない'])
        self.execute()
        self.assertEqual([call[2] for call in self.calls].count('send'), 1)
        self.fail = 'download'
        self.messages = [message(upload())]
        changed = self.execute()
        self.assertEqual(changed['notice_kinds'], ['ファイルを取り出せない'])
        self.assertEqual([call[2] for call in self.calls].count('send'), 2)
        with patch(__name__ + '.NOW', NOW + dt.timedelta(days=1)):
            following = self.execute()
        self.assertEqual(following['notice_date'], (NOW + dt.timedelta(days=1)).date().isoformat())
        self.assertEqual([call[2] for call in self.calls].count('send'), 3)
        self.assertEqual(json.loads((self.state / 'status.json').read_text()), following)

    def test_notice_after_success_sends_again(self):
        self.fail = 'history'
        self.execute()
        self.fail = None
        self.assertTrue(self.execute()['ok'])
        self.fail = 'history'
        self.execute()
        self.assertEqual([call[2] for call in self.calls].count('send'), 2)

    def test_notice_uses_japan_date(self):
        self.fail = 'history'
        before = dt.datetime(2026, 12, 5, 14, 59, tzinfo=dt.timezone.utc)
        with patch(__name__ + '.NOW', before):
            first = self.execute()
        with patch(__name__ + '.NOW', before + dt.timedelta(minutes=2)):
            second = self.execute()
        self.assertEqual(first['notice_date'], '2026-12-05')
        self.assertEqual(second['notice_date'], '2026-12-06')
        self.assertEqual([call[2] for call in self.calls].count('send'), 2)

    def test_notice_count_change_does_not_send_again(self):
        self.fail = 'download'
        self.messages = [message(upload())]
        self.execute()
        self.messages.append(message(upload(222), number=2))
        result = self.execute()
        self.assertEqual(result['errors'], {'ファイルを取り出せない': 2})
        self.assertEqual([call[2] for call in self.calls].count('send'), 1)

    def test_notice_failure_keeps_previous_record(self):
        previous = {'notice_date': (NOW - dt.timedelta(days=1)).date().isoformat(),
                    'notice_kinds': ['発言を取り出せない']}
        s.write_json(self.state / 'status.json', previous)
        self.messages = [message(upload(caption='損益'))]
        (self.root / s.PROFIT).rmdir()
        self.fail = 'send'
        result = self.execute()
        for key, value in previous.items():
            self.assertEqual(result[key], value)
        self.fail = None
        result = self.execute()
        self.assertEqual(result['notice_date'], NOW.date().isoformat())
        self.assertEqual(result['notice_kinds'], ['前からあるはずの棚がない'])
        self.assertEqual([call[2] for call in self.calls].count('send'), 2)

    def test_notification_failure_is_recorded_without_second_send(self):
        self.messages = [message(upload(caption='損益'))]
        (self.root / s.PROFIT).rmdir()
        self.fail = 'send'
        result = self.execute()
        self.assertIn('エラーの知らせを送れない', result['errors'])
        self.assertEqual([a[2] for a in self.calls].count('send'), 1)
        self.assertFalse(json.loads((self.state / 'status.json').read_text())['ok'])
        self.assertIsNone(result['notice_date'])
        self.assertEqual(result['notice_kinds'], [])

    def test_pending_walk_error_does_not_close_task(self):
        (self.root / s.PENDING).mkdir()
        s.write_json(self.state / 'status.json', {'task_id': 567})

        def fail_walk(folder, **kwargs):
            kwargs['onerror'](PermissionError())
            return []

        with patch('sorter.os.walk', side_effect=fail_walk):
            self.assertEqual(self.execute()['task_id'], 567)
        self.assertNotIn('ask-close', [a[2] for a in self.calls])

    def test_main_lock(self):
        import fcntl
        with (self.state / 'lock').open('a') as lock:
            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(s.main(['--state-dir', str(self.state), '--drive', str(self.root)]), 0)
        self.assertFalse(self.calls)

    def test_drive_discovery_exactly_one(self):
        with patch('sorter.HOME', self.base):
            with self.assertRaises(s.Trouble):
                s.discover_drive()
            shelf = self.base / 'Library/CloudStorage/GoogleDrive-test/マイドライブ/PRONTO（新陽フードサービス）'
            shelf.mkdir(parents=True)
            self.assertEqual(s.discover_drive(), shelf)
            other = self.base / 'Library/CloudStorage/GoogleDrive-other/マイドライブ/PRONTO（新陽フードサービス）'
            other.mkdir(parents=True)
            with self.assertRaises(s.Trouble):
                s.discover_drive()

    def test_launchd(self):
        path = Path(__file__).resolve().parents[1] / 'launchd/com.shinyo.pronto-shiryo.plist'
        with path.open('rb') as stream:
            data = plistlib.load(stream)
        self.assertEqual(data['StartCalendarInterval'], [{'Hour': h, 'Minute': 45} for h in range(7, 23)])
        self.assertFalse(data['RunAtLoad'])
        self.assertEqual(data['ProgramArguments'][1], '-u')


if __name__ == '__main__':
    unittest.main()
