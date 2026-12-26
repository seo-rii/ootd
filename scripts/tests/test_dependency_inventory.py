import unittest

from scripts.dependency_inventory import inventory


class InventoryTests(unittest.TestCase):
    def setUp(self):
        self.package = dict(name="dep", version="2.1", license="MIT OR Apache-2.0", id="dep@2.1",
                            source="registry+https://github.com/rust-lang/crates.io-index")

    def test_sorted_across_versions_and_omits_workspace_members(self):
        workspace = dict(self.package, source=None, id="local")
        previous = dict(self.package, version="1.0", id="dep@1.0")
        result = inventory(dict(packages=[self.package, workspace, previous],
                                workspace_members=["local"]))
        self.assertEqual(result, "dep\t1.0\tMIT OR Apache-2.0\ndep\t2.1\tMIT OR Apache-2.0\n")

    def test_unrecognized_sources_and_missing_metadata_need_review(self):
        for override in [dict(source=None), dict(source="git+https://example.org/dep"),
                         dict(license=None), dict(license=""), dict(license="MIT\nOther")]:
            with self.subTest(override=override), self.assertRaises(ValueError):
                inventory(dict(packages=[{**self.package, **override}], workspace_members=[]))
