import unittest
from unittest.mock import Mock, patch

from cultura_epimed.ui.main_window import CONVERSION_OPTIONS, MainWindow


class ConversionConfirmationTests(unittest.TestCase):
    def setUp(self):
        self.window = MainWindow.__new__(MainWindow)
        self.window.root = Mock()
        self.window._is_exiting = False
        self.window.choose_conversion = Mock()
        self.dialog = Mock()

    @patch("cultura_epimed.ui.main_window.messagebox.askyesno")
    def test_confirmed_conversion_opens_file_selection(self, askyesno):
        askyesno.return_value = True

        self.window._confirm_conversion("docx", self.dialog)

        self.dialog.grab_release.assert_called_once_with()
        self.dialog.destroy.assert_called_once_with()
        askyesno.assert_called_once_with(
            "Confirmar conversão",
            (
                "Você realmente deseja converter os arquivos de "
                "Word (docx) para Excel (xlsx)?"
            ),
            parent=self.window.root
        )
        self.window.choose_conversion.assert_called_once_with("docx")

    @patch("cultura_epimed.ui.main_window.messagebox.askyesno")
    def test_xls_confirmation_uses_updated_format_name(self, askyesno):
        askyesno.return_value = False

        self.window._confirm_conversion("xls", self.dialog)

        self.assertIn("Excel (97-2003)", askyesno.call_args.args[1])

    @patch("cultura_epimed.ui.main_window.messagebox.askyesno")
    def test_cancelled_conversion_does_not_open_file_selection(self, askyesno):
        askyesno.return_value = False

        self.window._confirm_conversion("csv", self.dialog)

        self.window.choose_conversion.assert_not_called()


class MainWindowExitTests(unittest.TestCase):
    def setUp(self):
        self.window = MainWindow.__new__(MainWindow)
        self.window.root = Mock()
        self.window._is_exiting = False

    @patch("cultura_epimed.ui.main_window.messagebox.askyesno")
    def test_confirmed_exit_stops_and_destroys_root(self, askyesno):
        askyesno.return_value = True

        self.window.exit_application()

        askyesno.assert_called_once_with(
            "Sair",
            "Deseja encerrar o sistema?",
            parent=self.window.root
        )
        self.window.root.quit.assert_called_once_with()
        self.window.root.destroy.assert_called_once_with()

    @patch("cultura_epimed.ui.main_window.messagebox.askyesno")
    def test_cancelled_exit_keeps_root_running(self, askyesno):
        askyesno.return_value = False

        self.window.exit_application()

        self.window.root.quit.assert_not_called()
        self.window.root.destroy.assert_not_called()

    @patch("cultura_epimed.ui.main_window.messagebox.askyesno")
    def test_exit_is_not_processed_more_than_once(self, askyesno):
        askyesno.return_value = True

        self.window.exit_application()
        self.window.exit_application()

        askyesno.assert_called_once()
        self.window.root.destroy.assert_called_once_with()


class ConversionOptionLabelTests(unittest.TestCase):
    def test_conversion_options_use_requested_labels(self):
        self.assertEqual(
            tuple(option[1] for option in CONVERSION_OPTIONS),
            (
                "Word para Excel",
                "Excel (97-2003) para Excel (Novo)",
                "PDF para Excel",
                "Csv para Excel"
            )
        )


class MergeModeSelectionTests(unittest.TestCase):
    def setUp(self):
        self.window = MainWindow.__new__(MainWindow)
        self.window.root = Mock()

    @patch("cultura_epimed.ui.main_window.messagebox.askyesnocancel")
    def test_yes_selects_linkage_mode(self, askyesnocancel):
        askyesnocancel.return_value = True

        self.assertEqual(
            self.window._select_match_mode(),
            "linkage"
        )

    @patch("cultura_epimed.ui.main_window.messagebox.askyesnocancel")
    def test_no_selects_exact_mode(self, askyesnocancel):
        askyesnocancel.return_value = False

        self.assertEqual(
            self.window._select_match_mode(),
            "exact"
        )

    @patch("cultura_epimed.ui.main_window.messagebox.askyesnocancel")
    def test_cancel_does_not_select_a_mode(self, askyesnocancel):
        askyesnocancel.return_value = None

        self.assertIsNone(self.window._select_match_mode())


if __name__ == "__main__":
    unittest.main()
