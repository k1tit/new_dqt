import logging
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import Mock, patch

from openpyxl import Workbook

from core.checker import FastDataQualityChecker
from main import run_owner_mini_reports


class OwnerMiniReportTests(unittest.TestCase):
    def test_owner_index_uses_only_rules_in_active_profile(self):
        project = Path(__file__).resolve().parents[1]
        checker = FastDataQualityChecker.__new__(FastDataQualityChecker)
        checker.output_dir = str(project)
        checker.logger = logging.getLogger(__name__)
        checker.rules_file = project / 'json files' / 'rules.json'

        by_owner = checker.get_rules_by_owner()
        self.assertEqual({'AUSP_601': {'RCCOMP_282.1', 'RCCONF_282.1'}}, by_owner['RTM_RED'])

        checker.rules_file = project / 'json files' / 'material_rules.json'
        self.assertNotIn('RTM_RED', checker.get_rules_by_owner())

    def test_menu_runs_only_selected_rules_and_leaves_full_output_untouched(self):
        with TemporaryDirectory() as output_dir:
            root = Path(output_dir)
            full = root / 'quality_check_report.xlsx'
            full.write_bytes(b'full report')
            customer = SimpleNamespace(
                output_dir=output_dir,
                rules_file='rules.json',
                get_rules_by_owner=Mock(return_value={
                    'DEO': {'KNVV': {'RCCOMP_278.1'}},
                    'RTM_RED': {'AUSP_601': {'RCCOMP_282.1', 'RCCONF_282.1'}},
                    'RTM_CCC': {'KNVV': {'RCCOMP_372.1'}},
                }),
            )
            material = SimpleNamespace(
                rules_file='material_rules.json',
                get_rules_by_owner=Mock(return_value={}),
            )
            mini = Mock(last_report_path='mini.xlsx')
            with patch('builtins.input', side_effect=['1, 4', '3, 1 1', '2026-12-03']), \
                    patch('main._refresh_handlers_before_run', return_value=mini) as refresh:
                run_owner_mini_reports(customer, [customer, material])
                run_dir = Path(refresh.call_args.kwargs['output_dir'])
                self.assertEqual(root / 'mini_reports', run_dir.parent)
                self.assertTrue(run_dir.is_dir())
                refresh.assert_called_once_with(customer, output_dir=str(run_dir))
            mini.run.assert_called_once_with(
                table_list=['KNVV', 'AUSP_601'],
                only_rule_codes={'RCCOMP_278.1', 'RCCOMP_282.1', 'RCCONF_282.1'},
                report_owners={'DEO', 'RTM_RED'},
            )
            self.assertEqual('2026-12-03T23:59:59', mini.reference_datetime.isoformat())
            self.assertEqual(b'full report', full.read_bytes())

    def test_empty_owner_selection_does_not_run_checks(self):
        checker = SimpleNamespace(
            get_rules_by_owner=Mock(return_value={'RTM_RED': {'AUSP_601': {'RCCOMP_282.1'}}}),
        )
        with patch('builtins.input', return_value='') as prompt, \
                patch('main._refresh_handlers_before_run') as refresh:
            run_owner_mini_reports(checker, [checker])
        prompt.assert_called_once()
        refresh.assert_not_called()

    def test_report_owner_section_does_not_include_unselected_owners(self):
        checker = FastDataQualityChecker.__new__(FastDataQualityChecker)
        wb = Workbook()
        summary = wb.active
        summary['A7'] = 'RCCOMP_282.1'
        summary['C7'] = 'RTM_RED'
        summary['G7'] = 1
        report = checker._create_report_sheet(
            wb, summary.title, 7, [], report_owners={'RTM_RED', 'New owner'},
        )
        self.assertEqual('RTM_RED', report['C8'].value)
        self.assertEqual('New owner', report['C10'].value)
        self.assertNotIn('RTM_CCC', [cell.value for cell in report['C']])


if __name__ == '__main__':
    unittest.main()
