import unittest
from unittest.mock import Mock, patch

from cultura_epimed.ui.main_window import MainWindow


class ConversionConfirmationTests(unittest.TestCase):
    def setUp(self):
        self.window = MainWindow.__new__(MainWindow)
        self.window.root = Mock()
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
    def test_cancelled_conversion_does_not_open_file_selection(self, askyesno):
        askyesno.return_value = False

        self.window._confirm_conversion("csv", self.dialog)

        self.window.choose_conversion.assert_not_called()


if __name__ == "__main__":
    unittest.main()
