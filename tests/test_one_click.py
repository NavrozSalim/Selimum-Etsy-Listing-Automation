"""One-click laptop and remembered listings, without a browser or network."""
import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "create_listing"))
import create_listing as cl
import etsy_edit as edit
from etsy_traffic import EtsyAccessRestricted, HumanCheckTimeout


class RememberedListingTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.shop = {"11": "ABC", "12": "OTHER"}
        self.found_in = {"active": ["11"]}
        self.searched, self.opened, self.open = [], [], ""
        for patcher in (
            patch.dict(cl._store, {"name": "AMH"}, clear=True), patch.object(cl, "wait_for_human_or_login"),
            patch.object(edit, "known", edit.ListingIds(Path(folder.name) / "ids.json")),
            patch.object(edit, "_search_state", self.search), patch.object(edit, "_open_editor", self.open_editor),
            patch.object(edit, "_editor_sku", lambda _d: self.shop[self.open]),
        ):
            patcher.start()
            self.addCleanup(patcher.stop)
        self.driver = SimpleNamespace()

    def search(self, _driver, state, _sku):
        self.searched.append(state)
        return self.found_in.get(state, [])

    def open_editor(self, _driver, listing_id):
        self.opened.append(listing_id)
        if listing_id not in self.shop:
            raise RuntimeError("The standard listing editor did not open")
        self.open = listing_id

    def test_second_time_opens_the_listing_directly(self):
        self.assertEqual(edit.open_listing_by_sku(self.driver, "ABC"), "active")
        self.assertEqual(self.searched, ["active"])
        self.assertEqual(edit.open_listing_by_sku(self.driver, "abc"), "active")
        self.assertEqual(self.searched, ["active"])

    def test_another_sku_or_a_deleted_listing_is_searched_again(self):
        for wrong in ("12", "99"):
            edit.known.put("ABC", wrong)
            edit.open_listing_by_sku(self.driver, "ABC")
            self.assertEqual((self.open, edit.known.get("ABC")), ("11", "11"))
        self.assertEqual(self.searched, ["active", "active"])

    def test_a_draft_is_never_remembered(self):
        self.found_in = {"draft": ["11"]}
        self.assertEqual(edit.open_listing_by_sku(self.driver, "ABC"), "draft")
        self.assertEqual(edit.known.get("ABC"), "")

    def test_a_restriction_stops_the_job(self):
        edit.known.put("ABC", "11")
        with patch.object(edit, "_open_editor", side_effect=EtsyAccessRestricted("restricted")), \
                self.assertRaises(EtsyAccessRestricted):
            edit.open_listing_by_sku(self.driver, "ABC")
        self.assertEqual(edit.known.get("ABC"), "11")

    def test_sku_replace_remembers_the_new_sku(self):
        edit.known.put("ABC", "11")
        with patch.object(edit, "_set_field"), patch.object(edit, "save_listing", return_value="Published"):
            edit.update_sku(self.driver, "ABC", "XYZ", "")
        self.assertEqual((edit.known.get("ABC"), edit.known.get("XYZ")), ("", "11"))

    def test_human_check_and_restriction_have_their_own_exit_code(self):
        rows = [SimpleNamespace(store="AMH", sku="A", status="", detail="", row_number=2)]
        args = SimpleNamespace(store="", limit=0, no_vpn=True, skip_ip_check=True)
        for stop, code in ((HumanCheckTimeout("check"), 3), (EtsyAccessRestricted("no"), 4)):
            with patch.object(cl, "_load_config", return_value={}), patch.object(cl, "resolve_paths", return_value=(ROOT,) * 3), \
                    patch.object(cl, "store_lookup", return_value={"name": "AMH"}), \
                    patch.object(edit, "run_store_rows", side_effect=stop), \
                    patch.object(edit.etsy_output, "read_source", return_value=([], {})), \
                    patch.object(edit.etsy_output, "write_split", return_value=("", "")):
                self.assertEqual(edit.run_job(args, Path("x"), rows, Mock(), Path("x")), code)


class OwnChromeTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.status = Path(folder.name) / "status.json"
        self.clock, self.tabs, self.started, self.loaded = [1000.0], [], [], []
        self.opens, self.sign_in_at, self.waiting = True, None, ""
        for patcher in (
            patch.dict(os.environ, {"LISTING_BOT_STATUS": str(self.status)}),
            patch.object(cl, "chrome_tabs", lambda _p: list(self.tabs)), patch.object(cl, "let_go"),
            patch.object(cl, "take_back", self.attach), patch.object(cl, "tab_profile", side_effect=AssertionError("not needed")),
            patch.object(cl, "enter_pressed", return_value=False), patch.object(cl, "page_open", return_value=True),
            patch.object(cl.subprocess, "Popen", side_effect=self.chrome), patch.object(cl.time, "time", lambda: self.clock[0]),
            patch.object(cl.time, "sleep", self.sleep),
        ):
            patcher.start()
            self.addCleanup(patcher.stop)

    def attach(self, driver, _tab):
        driver.__dict__["execute"] = lambda command, params=None: self.loaded.append((params or {}).get("url")) or {"value": ""}

    def sleep(self, seconds):
        self.clock[0] += seconds
        if self.sign_in_at and self.clock[0] >= self.sign_in_at:
            self.waiting = json.loads(self.status.read_text())["waiting"]
            self.tabs[:] = [{"id": "1", "url": cl.ETSY_LISTINGS_URL}]

    def chrome(self, args):
        self.started.append(args)
        self.tabs[:] = [{"id": "1", "url": cl.ETSY_LISTINGS_URL if self.opens else "https://www.etsy.com/signin"}]

    def open_store(self):
        self.guard = Mock()
        return cl.open_store({"own_chrome": True, "debug_port": 9333}, Path("C:/bot/not there yet"), Path("x"),
                             {"name": "AMH", "chrome_profile": "Default"}, self.guard, use_vpn=False, check_ip=False,
                             chrome=Path("chrome.exe"))

    def test_the_bot_opens_chrome_and_goes_on_without_asking(self):
        with patch.object(cl, "tell_user") as asked:
            driver, why = self.open_store()
        self.assertEqual(why, "")
        self.assertFalse(asked.called)
        self.assertEqual((len(self.started), self.started[0][-1]), (1, cl.ETSY_LISTINGS_URL))
        self.assertTrue(self.guard.before_navigation.called)    # this page load counts for the pace too
        self.assertEqual(self.loaded, [])

    def test_signed_out_asks_the_person_and_goes_on_after_the_sign_in(self):
        self.opens, self.sign_in_at = False, self.clock[0] + 300
        driver, _ = self.open_store()
        self.assertIsNotNone(driver)
        self.assertIn("Sign in to Etsy", self.waiting)
        self.assertEqual(json.loads(self.status.read_text())["waiting"], "")

    def test_one_click_laptop_connects_the_chosen_ip_first_and_keeps_it(self):
        """No shop is opened before the chosen SoftEther connection is up and its IP is there."""
        cfg = {"own_chrome": True, "debug_port": 9333, "other_vpns": ["IQ"], "stores": {"AMH": {"vpn": "AMH"}}}
        info = {"name": "AMH", "chrome_profile": "Default", "vpn": "AMH", "ip": "9.9.9.9"}
        for ips, opened in ((["5.5.5.5", "9.9.9.9"], 1), (["5.5.5.5"], 0)):
            self.tabs[:], self.started[:], calls, left = [], [], [], list(ips)
            with patch.object(cl, "run_vpncmd", side_effect=lambda _v, parts, timeout=0: calls.append(parts) or Mock(returncode=0, stdout="", stderr="")), \
                    patch.object(cl, "vpn_account_status", side_effect=["down", "up"]), \
                    patch.object(cl, "close_chrome"), patch.object(cl, "read_ip", side_effect=lambda: left.pop(0) if len(left) > 1 else left[0]):
                driver, *_ = cl.open_store(cfg, Path("C:/bot/chrome"), Path("x"), info, Mock(), use_vpn=True, check_ip=True, chrome=Path("chrome.exe"))
                self.assertEqual((driver is not None, len(self.started)), (bool(opened), opened))
                self.assertEqual(calls, [["AccountDisconnect", "AMH"], ["AccountDisconnect", "IQ"], ["AccountConnect", "AMH"]])
                self.tabs[:] = []
                cl.close_store(cfg, Path("x"), None, use_vpn=True)
                self.assertEqual(len(calls), 3)     # the connection stays on: this laptop runs one store

    def test_another_store_open_in_the_same_chrome_is_not_used(self):
        with tempfile.TemporaryDirectory() as folder:
            for name in ("Default", "Profile 9"):
                (Path(folder) / name).mkdir()
                (Path(folder) / name / "Preferences").write_text("{}")
            self.assertTrue(cl.several_profiles(Path(folder)))
            self.tabs[:] = [{"id": "7", "url": cl.ETSY_LISTINGS_URL}]
            found = iter(["Default", "Profile 9"])

            def chrome(args):
                self.started.append(args)
                self.tabs.append({"id": "8", "url": cl.ETSY_LISTINGS_URL})

            with patch.object(cl, "tab_profile", side_effect=lambda _d: next(found)), patch.object(cl.subprocess, "Popen", side_effect=chrome):
                driver, *_ = cl.open_store({"own_chrome": True, "debug_port": 9333}, Path(folder), Path("x"), {"name": "AMH", "chrome_profile": "Profile 9"},
                                             Mock(), use_vpn=False, check_ip=False, chrome=Path("chrome.exe"))
        self.assertIsNotNone(driver)
        self.assertEqual(len(self.started), 1)
        self.assertIn("--profile-directory=Profile 9", self.started[0])

    def test_a_page_left_by_an_earlier_job_is_loaded_again(self):
        self.tabs[:] = [{"id": "1", "url": cl.ETSY_LISTINGS_URL}]
        self.open_store()
        self.assertEqual((self.started, self.loaded), ([], [cl.ETSY_LISTINGS_URL]))


if __name__ == "__main__":
    unittest.main()
