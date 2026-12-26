"""用記憶體中的工作表測試，不讀取正式憑證或改寫雲端。"""
import unittest
from unittest.mock import MagicMock, patch

import gspread
import streamlit as st
from streamlit.testing.v1 import AppTest


class CartonTests(unittest.TestCase):
    def setUp(self):
        st.cache_data.clear()
        st.cache_resource.clear()
        self.rows = []
        self.ws = MagicMock()
        self.ws.get_all_values.side_effect = lambda: [
            [str(value) for value in row] for row in self.rows
        ]
        self.ws.row_values.side_effect = lambda n: self.rows[n-1]
        self.ws.col_values.side_effect = lambda n: [r[n-1] for r in self.rows]
        self.ws.append_rows.side_effect = lambda rows, **kw: self.rows.extend(rows)
        settings = MagicMock()
        settings.get_all_values.return_value = [["項目", "數值"], ["匯率", "5"]]
        book = MagicMock()

        def worksheet(name):
            if name == "_設定":
                return settings
            if not self.rows:
                raise gspread.WorksheetNotFound(name)
            return self.ws

        book.worksheet.side_effect = worksheet
        book.add_worksheet.return_value = self.ws
        self.ws.append_row.side_effect = lambda row: self.rows.append(row.copy())
        auth = patch("gspread.authorize").start()
        auth.return_value.open_by_key.return_value = book
        patch("google.oauth2.service_account.Credentials.from_service_account_info").start()
        self.addCleanup(patch.stopall)
        self.at = AppTest.from_file("app.py", default_timeout=12)
        self.at.secrets["gcp_service_account"] = {}
        self.at.secrets["SHEET_ID"] = "test"
        self.at.run()
        self.assertFalse(self.at.exception)

    def field(self, label):
        return next(w for w in self.at.number_input if w.label == label)

    def click(self, label):
        next(b for b in self.at.button if label in b.label).click().run()
        self.assertFalse(self.at.exception)

    def enter(self, count=2):
        next(w for w in self.at.text_input if w.label == "商品名稱 *").set_value("測試")
        for label, value in [("每組箱數", count), ("長 (cm)", 100.0), ("寬 (cm)", 50.0),
                             ("高 (cm)", 20.0), ("單箱毛重 (kg)", 30.0),
                             ("中國境內運費（整筆 RMB）", 10.0),
                             ("每組商品數量", 1), ("單個價格 (RMB)", 100.0)]:
            self.field(label).set_value(value)
        self.at.run()
        self.assertFalse(self.at.exception)

    def test_save_edit_and_copy(self):
        self.assertEqual(self.field("每組箱數").value, 1)
        self.enter()
        self.click("儲存這筆")
        row = self.rows[1]
        self.assertEqual(row[9:15], [30, 7.0631, 180, 510, "海運", 180])
        self.assertEqual(row[17:22], [1, 100, "", 290, 1450])
        self.assertEqual(row[-1], 2)
        self.assertEqual(self.field("每組箱數").value, 1)
        self.click("複製為新評估")
        self.assertEqual(self.field("每組箱數").value, 2)
        self.click("編輯")
        self.assertEqual(self.field("每組箱數").value, 2)
        self.field("每組箱數").set_value(3).run()
        self.at.radio[0].set_value("手動輸入").run()
        self.field("手動運費 (RMB)").set_value(120.0).run()
        self.click("儲存這筆")
        write = self.ws.batch_update.call_args.args[0][0]
        self.assertEqual(write["range"], "A2:AG2")
        row = write["values"][0]
        self.assertEqual((row[-1], row[14], row[21]), (3, 120, 1150))

    def test_mixed_manual_shares_do_not_multiply(self):
        self.enter()
        self.click("新增規格")
        for radio in self.at.radio:
            radio.set_value("手動輸入")
        self.at.run()
        for field in self.at.number_input:
            if field.label == "每組商品數量":
                field.set_value(2)
            if field.label == "手動運費 (RMB)":
                field.set_value(90.0)
        self.at.run()
        self.click("儲存這筆")
        self.assertEqual([r[14] for r in self.rows[1:]], [90, 90])
        self.assertEqual(sum(r[21] * r[17] for r in self.rows[1:]), (200 + 10 + 180) * 5)

    def test_auto_tracks_boxes_method_and_settings(self):
        self.enter()
        self.assertEqual(self.at.radio[0].value, "自動計算")
        self.assertEqual(self.at.metric[0].value, "¥180.00")
        self.field("每組箱數").set_value(1).run()
        self.assertEqual(self.at.metric[0].value, "¥90.00")
        self.at.selectbox[0].select("指定海快").run()
        self.assertEqual(self.at.metric[0].value, "¥255.00")
        next(w for w in self.at.text_input if w.label == "海快 RMB/kg").set_value("7").run()
        self.assertEqual(self.at.metric[0].value, "¥210.00")
        self.click("儲存這筆")
        self.assertEqual(self.rows[1][14], 210)
        self.assertEqual(self.rows[1][19], "")

    def test_existing_override_can_revert_to_auto(self):
        self.enter()
        self.click("儲存這筆")
        self.rows[1][19] = 155
        st.cache_data.clear()
        self.at.run()
        self.click("編輯")
        self.assertEqual(self.at.radio[0].value, "手動輸入")
        self.assertEqual(self.field("手動運費 (RMB)").value, 155)
        self.field("每組箱數").set_value(1).run()
        self.assertEqual(self.field("手動運費 (RMB)").value, 155)
        self.at.radio[0].set_value("自動計算").run()
        self.assertEqual(self.at.metric[0].value, "¥90.00")
        self.assertFalse(any(w.label == "手動運費 (RMB)" for w in self.at.number_input))
        self.click("儲存這筆")
        row = self.ws.batch_update.call_args.args[0][0]["values"][0]
        self.assertEqual((row[14], row[19], row[21]), (90, "", 1000))
        self.rows[1] = row
        st.cache_data.clear()
        self.at.run()
        self.click("編輯")
        self.assertEqual(self.at.radio[0].value, "自動計算")

    def test_independent_modes(self):
        self.enter()
        self.at.radio[0].set_value("手動輸入").run()
        self.field("手動運費 (RMB)").set_value(12.5).run()
        self.click("新增規格")
        self.assertEqual([r.value for r in self.at.radio], ["手動輸入", "自動計算"])
        [w for w in self.at.number_input if w.label == "每組商品數量"][1].set_value(1).run()
        self.click("儲存這筆")
        self.assertEqual([(r[14], r[19]) for r in self.rows[1:]], [(12.5, 12.5), (180, "")])
        self.click("複製為新評估")
        self.assertEqual([r.value for r in self.at.radio], ["手動輸入", "自動計算"])
        self.click("移除")
        self.assertEqual(self.at.radio[0].value, "自動計算")

    def test_missing_manual_amount(self):
        self.enter()
        self.at.radio[0].set_value("手動輸入").run()
        self.assertEqual(self.field("手動運費 (RMB)").value, 180)
        self.field("手動運費 (RMB)").set_value(0.0).run()
        self.assertFalse(any("到台合計" in w.value for w in self.at.markdown))
        self.click("儲存這筆")
        self.assertTrue(self.at.error)
        self.ws.append_rows.assert_not_called()

    def test_legacy_and_express(self):
        self.enter(count=1)
        self.at.selectbox[0].select("指定海快").run()
        self.click("儲存這筆")
        self.assertEqual(self.rows[1][14], 255)
        self.rows[:] = [r[:32] for r in self.rows]
        self.ws.col_count = 32
        self.ws.update.side_effect = lambda range_name, values: self.rows[0].extend(values[0])
        st.cache_data.clear()
        self.at.run()
        self.click("編輯")
        self.assertEqual(self.field("每組箱數").value, 1)
        self.field("每組箱數").set_value(2).run()
        self.click("儲存這筆")
        self.ws.add_cols.assert_called_once_with(1)
        self.ws.update.assert_called_once_with(range_name="AG1:AG1", values=[["每組箱數"]])
        row = self.ws.batch_update.call_args.args[0][0]["values"][0]
        self.assertEqual((row[14], row[21]), (510, 3100))


if __name__ == "__main__":
    unittest.main()
