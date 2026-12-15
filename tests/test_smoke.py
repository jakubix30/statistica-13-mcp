"""Smoke tests for Statistica 13 MCP server."""

import unittest

from statistica_mcp.constants import ANALYSIS_MODULES, resolve_analysis_id
from statistica_mcp.server import mcp


class TestConstantsAndServer(unittest.TestCase):
    def test_resolve_analysis_id(self):
        self.assertEqual(resolve_analysis_id("scBasicStatistics"), 1301)
        self.assertEqual(resolve_analysis_id("BasicStatistics"), 1301)
        self.assertEqual(resolve_analysis_id("anova"), 2601)
        self.assertEqual(resolve_analysis_id(1701), 1701)
        self.assertGreaterEqual(len(ANALYSIS_MODULES), 130)

    def test_unknown_module_raises(self):
        with self.assertRaises(ValueError):
            resolve_analysis_id("NonExistentModuleXYZ")

    def test_mcp_server_name(self):
        self.assertEqual(mcp.name, "statistica-13-mcp")


if __name__ == "__main__":
    unittest.main()
