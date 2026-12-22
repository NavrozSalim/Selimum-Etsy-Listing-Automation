import itertools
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
from etsy_traffic import TrafficGuard, EtsyAccessRestricted, HumanCheckTimeout


class TrafficTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.guard = TrafficGuard(self.root, self.root / "profiles", "Default")

    def test_cooldown_survives_restart_and_isolates_profiles(self):
        with patch("etsy_traffic.time.time", return_value=100):
            self.guard.record_restriction()
            with self.assertRaises(EtsyAccessRestricted):
                TrafficGuard(self.root, self.root / "profiles", "Default").ensure_allowed()
            TrafficGuard(self.root, self.root / "profiles", "Other").ensure_allowed()
        with patch("etsy_traffic.time.time", return_value=107):
            self.guard.ensure_allowed()

    def test_existing_six_hour_state_uses_six_seconds(self):
        self.guard.path.parent.mkdir()
        self.guard.path.write_text('{"blocked_until": 21700}')
        with patch("etsy_traffic.time.time", return_value=105):
            with self.assertRaises(EtsyAccessRestricted):
                self.guard.ensure_allowed()
        with patch("etsy_traffic.time.time", return_value=107):
            self.guard.ensure_allowed()

    def test_corrupt_cooldown_fails_closed(self):
        self.guard.path.parent.mkdir()
        self.guard.path.write_text("broken")
        with self.assertRaises(EtsyAccessRestricted):
            self.guard.ensure_allowed()

    def test_navigation_spacing(self):
        with patch("etsy_traffic.time.monotonic", return_value=100), patch("etsy_traffic.random.uniform", return_value=10), patch("etsy_traffic.time.sleep") as sleep:
            self.guard.before_navigation()
            sleep.assert_not_called()
            self.guard.before_navigation()
            sleep.assert_called_once_with(10)

    def test_restriction_prevents_navigation_and_persists(self):
        driver = Mock(current_url="https://www.etsy.com/blocked", etsy_traffic_guard=self.guard)
        driver.execute_script.return_value = True
        with self.assertRaises(EtsyAccessRestricted):
            cl.navigate_etsy(driver, cl.ETSY_LISTINGS_URL)
        driver.get.assert_not_called()
        self.assertTrue(self.guard.path.exists())

    def test_same_page_is_not_reloaded(self):
        driver = Mock(current_url=cl.ETSY_LISTINGS_URL)
        with patch.object(cl, "wait_for_human_or_login"):
            self.assertFalse(cl.navigate_etsy(driver, cl.ETSY_LISTINGS_URL, reuse=True))
        driver.get.assert_not_called()

    def test_blocked_redirect_is_not_counted_as_saved(self):
        driver = Mock(current_url="https://www.etsy.com/blocked", etsy_traffic_guard=self.guard)
        driver.execute_script.return_value = True
        with patch.object(cl.time, "sleep"), self.assertRaises(EtsyAccessRestricted):
            cl._wait_for_save(driver, "https://www.etsy.com/listing-editor/edit/1")

    def test_missing_profile_fails_instead_of_creating_new(self):
        with self.assertRaisesRegex(RuntimeError, "profile does not exist"):
            cl.automation_user_data(self.root, "Missing")
        self.assertFalse((self.root / "Missing").exists())

    def test_existing_custom_profile_reused(self):
        (self.root / "Default").mkdir()
        self.assertEqual(cl.automation_user_data(self.root, "Default"), self.root)

    def test_invalid_pacing_falls_back(self):
        for value in ([float("nan"), 1], [-1, 2], [1, float("inf")], "12", [1]):
            self.assertEqual(cl.pacing_settings({"pacing": {"row_delay": value}})["row"], cl.ROW_PAUSE)
        self.assertEqual(cl.pacing_settings({"pacing": {"row_delay": [70, 25]}})["row"], (25, 70))

    def test_breaks_and_no_wait_after_last_row(self):
        with patch.object(cl.random, "uniform", side_effect=[25, 120]), patch.object(cl.time, "sleep") as sleep:
            cl.human_row_pause(12, 13, cl.pacing_settings({}))
            sleep.assert_called_once_with(145)
            cl.human_row_pause(13, 13, cl.pacing_settings({}))
            self.assertEqual(sleep.call_count, 1)

    def test_missing_sku_cached_then_expires(self):
        driver = SimpleNamespace(etsy_traffic_guard=self.guard)
        with patch.object(cl, "wait_for_human_or_login"), patch.object(edit, "_search_state", return_value=[]) as search, patch.object(edit.time, "monotonic", return_value=100):
            for sku in ("Missing", " MISSING "):
                with self.assertRaisesRegex(RuntimeError, "No listing"):
                    edit.open_listing_by_sku(driver, sku)
            self.assertEqual(search.call_count, len(edit.STATES))
        with patch.object(cl, "wait_for_human_or_login"), patch.object(edit, "_search_state", return_value=[]) as search, patch.object(edit.time, "monotonic", return_value=701):
            with self.assertRaises(RuntimeError):
                edit.open_listing_by_sku(driver, "missing")
            self.assertEqual(search.call_count, len(edit.STATES))

    def test_edit_cooldown_stops_before_browser_or_vpn(self):
        guard = TrafficGuard(self.root, self.root, "Default")
        guard.record_restriction()
        with patch.object(cl, "ROOT", self.root), patch.object(cl, "close_chrome") as close, patch.object(cl, "disconnect_all_vpns") as vpn:
            with self.assertRaises(EtsyAccessRestricted):
                edit.run_store_rows({}, self.root, self.root, self.root, {"name": "Test", "chrome_profile": "Default"}, [], Mock(), use_vpn=True, check_ip=False)
            close.assert_not_called()
            vpn.assert_not_called()

    def test_create_cooldown_stops_before_browser_or_vpn(self):
        guard = TrafficGuard(self.root, self.root, "Default")
        guard.record_restriction()
        with patch.object(cl, "ROOT", self.root), patch.object(cl, "close_chrome") as close, patch.object(cl, "disconnect_all_vpns") as vpn:
            with self.assertRaises(EtsyAccessRestricted):
                cl.process_store({}, self.root, self.root, self.root, {"name": "Test", "chrome_profile": "Default"}, [], use_vpn=True, check_ip=False)
            close.assert_not_called()
            vpn.assert_not_called()

    def test_edit_rows_share_pacing_and_skip_finished_rows(self):
        rows = [SimpleNamespace(status=s, sku=str(i), detail="") for i, s in enumerate(("OK", "", ""))]
        driver = Mock()
        with patch.object(cl, "ROOT", self.root), patch.object(cl, "open_store", return_value=(driver, "")), patch.object(cl, "close_store") as close, patch.object(cl, "wait_if_closed"), patch.object(cl, "human_row_pause") as pause:
            edit.run_store_rows({}, self.root, self.root, self.root, {"name": "Test", "chrome_profile": "Default"}, rows, Mock(return_value="Saved"), use_vpn=False, check_ip=False)
        self.assertEqual([call.args[:2] for call in pause.call_args_list], [(1, 2), (2, 2)])
        close.assert_called_once()
        self.assertTrue(all(row.status == "OK" for row in rows))

    def _open_store(self, vpn_state, ip, **patches):
        """open_store with everything outside Python replaced. Returns its result and the order of the steps."""
        steps = []
        def step(name, result=None):
            return Mock(side_effect=lambda *args, **kwargs: (steps.append(name), result)[1])
        info = {"name": "TEST", "chrome_profile": "Profile 1", "ip": "1.2.3.4", "vpn": "TEST"}
        fakes = dict(
            close_chrome=step("close chrome"), chrome_tabs=Mock(return_value=[]), vpn_account_status=Mock(return_value=vpn_state),
            disconnect_all_vpns=step("vpn off"), connect_store_vpn=step("vpn on", True), wait_for_vpn=Mock(return_value=True),
            read_ip=Mock(return_value=ip), wait_for_expected_ip=Mock(return_value=(True, "1.2.3.4")),
            automation_user_data=Mock(return_value=self.root), wait_for_user=step("wait for user"),
        )
        fakes.update(patches)
        with patch.multiple(cl, **fakes), patch.dict(cl._store, clear=True), patch.object(cl.time, "sleep"):
            return cl.open_store({}, self.root, self.root, info, self.guard, use_vpn=True, check_ip=True), steps

    def test_chrome_is_closed_before_the_vpn_changes(self):
        (driver, why), steps = self._open_store("down", "9.9.9.9")
        self.assertIsNotNone(driver)
        self.assertEqual(steps, ["close chrome", "vpn off", "vpn on", "wait for user"])

    def test_open_chrome_is_kept_when_vpn_and_ip_are_right(self):
        (driver, why), steps = self._open_store("up", "1.2.3.4")
        self.assertIsNotNone(driver)
        self.assertEqual(steps, ["wait for user"])

    def test_vpn_is_not_changed_while_chrome_is_still_open(self):
        (driver, why), steps = self._open_store("down", "9.9.9.9", chrome_tabs=Mock(return_value=[{"id": "1"}]))
        self.assertIsNone(driver)
        self.assertIn("could not be closed", why)
        self.assertEqual(steps, ["close chrome"])

    def test_nobody_opens_the_account(self):
        (driver, why), _ = self._open_store("up", "1.2.3.4", wait_for_user=Mock(side_effect=HumanCheckTimeout("not opened")))
        self.assertIsNone(driver)
        self.assertEqual(why, "not opened")

    def _wait_for_user(self, profile_found):
        driver = Mock(spec=["get", "back"])
        info = dict(port=1, name="TEST", profile="Profile 1", folder=self.root, ip="", guard=Mock(), checked=set(), wrong=set())
        tab = {"id": "A", "url": cl.ETSY_LISTINGS_URL, "title": "Etsy"}
        with patch.dict(cl._store, info, clear=True), patch.object(cl, "chrome_tabs", return_value=[tab]), patch.object(cl, "take_back") as take, \
                patch.object(cl, "page_open", return_value=True), patch.object(cl, "tab_profile", return_value=profile_found), \
                patch.object(cl, "tell_user"), patch.object(cl, "enter_pressed", return_value=False), patch.object(cl, "USER_WAIT_MINUTES", 2), \
                patch.object(cl.time, "sleep"), patch.object(cl.time, "time", side_effect=itertools.count(1000, 2)):
            try:
                cl.wait_for_user(driver)
                return driver, take, True
            except HumanCheckTimeout:
                return driver, take, False

    def test_bot_takes_over_the_page_the_user_opened(self):
        driver, take, opened = self._wait_for_user("Profile 1")
        self.assertTrue(opened)
        take.assert_called_once()
        driver.get.assert_called_once_with(cl.ETSY_LISTINGS_URL)

    def test_bot_does_not_touch_another_stores_profile(self):
        driver, take, opened = self._wait_for_user("Profile 2")
        self.assertFalse(opened)
        take.assert_called_once()
        driver.get.assert_not_called()

    def test_restricted_job_preserves_remaining_workbook(self):
        from openpyxl import Workbook, load_workbook
        source = self.root / "input.xlsx"
        book = Workbook()
        book.active.append(["Store", "SKU"])
        book.active.append(["Test", "done"])
        book.active.append(["Test", "blocked"])
        book.save(source)
        rows = [SimpleNamespace(store="Test", sku=sku, status=status, detail="", row_number=i) for i, sku, status in [(2, "done", "OK"), (3, "blocked", "")]]
        args = SimpleNamespace(store="", limit=0, no_vpn=True, skip_ip_check=True)
        out = self.root / "results"
        with patch.object(cl, "_load_config", return_value={}), patch.object(cl, "resolve_paths", return_value=(self.root,) * 3), patch.object(cl, "store_lookup", return_value={"name": "Test"}), patch.object(edit, "run_store_rows", side_effect=EtsyAccessRestricted("restricted")):
            self.assertEqual(edit.run_job(args, source, rows, Mock(), out), 3)
        book = load_workbook(next(out.glob("remain-to-update*.xlsx")), read_only=True)
        try:
            self.assertEqual(list(book.active.values), [("Store", "SKU"), ("Test", "blocked")])
        finally:
            book.close()

    def test_sku_rename_invalidates_cached_missing_target(self):
        self.guard.missing_skus["new"] = 999999
        driver = SimpleNamespace(etsy_traffic_guard=self.guard)
        with patch.object(edit, "open_listing_by_sku", return_value="active"), patch.object(edit, "_set_field"), patch.object(edit, "save_listing", return_value="Published"):
            self.assertEqual(edit.update_sku(driver, "old", "NEW", ""), "Published")
        self.assertNotIn("new", self.guard.missing_skus)


if __name__ == "__main__":
    unittest.main()
