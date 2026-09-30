"""
Comprehensive test suite for pq_clipboard.
Tests XML parsing/building, YAML/JSON serialization, scaffolding, folder import/export, and clipboard operations.
"""

import json
import os
import shutil
import tempfile
import unittest

from pq_clipboard.clipboard import get_clipboard
from pq_clipboard.core import (
    MashupMetadata,
    MashupPackage,
    QueryGroup,
    QueryItem,
    build_mashup_xml,
    build_plain_text_m,
    export_to_folder,
    from_yaml_or_json,
    import_from_folder,
    parse_mashup_xml,
    scaffold_from_m,
    to_yaml_str,
)


class TestPQClipboardCore(unittest.TestCase):

    def test_xml_roundtrip(self):
        xml_input = """<Mashup xmlns="http://schemas.microsoft.com/DataMashup">
  <Client>PBIDesktop</Client>
  <Version>2.128.0.0</Version>
  <MinVersion>2.25.0.0</MinVersion>
  <Culture>en-US</Culture>
  <SafeCombine>true</SafeCombine>
  <Items>
    <QueryGroup Name="Dimensions">
      <Description>Dimension Tables</Description>
      <Items>
        <Query Name="DimCustomer">
          <Formula><![CDATA[let
    Source = Sql.Database("server", "db"),
    Customers = Source{[Schema="dbo",Item="Customers"]}[Data]
in
    Customers]]></Formula>
          <Description>Customer Master</Description>
          <LoadToReport>true</LoadToReport>
          <IsParameterQuery>false</IsParameterQuery>
          <IsDirectQuery>false</IsDirectQuery>
        </Query>
      </Items>
    </QueryGroup>
    <Query Name="BaseUrl">
      <Formula><![CDATA["https://api.example.com" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]]]></Formula>
      <LoadToReport>false</LoadToReport>
      <IsParameterQuery>true</IsParameterQuery>
      <IsDirectQuery>false</IsDirectQuery>
    </Query>
  </Items>
</Mashup>"""

        pkg = parse_mashup_xml(xml_input)
        self.assertEqual(pkg.metadata.client, "PBIDesktop")
        self.assertEqual(pkg.metadata.culture, "en-US")
        self.assertEqual(len(pkg.items), 2)

        # Check group
        grp = pkg.items[0]
        self.assertIsInstance(grp, QueryGroup)
        self.assertEqual(grp.name, "Dimensions")
        self.assertEqual(len(grp.items), 1)

        # Check queries
        all_q = pkg.all_queries()
        self.assertEqual(len(all_q), 2)
        q1 = all_q[0]
        self.assertEqual(q1.name, "DimCustomer")
        self.assertEqual(q1.group, "Dimensions")
        self.assertTrue(q1.load_to_report)
        self.assertFalse(q1.is_parameter_query)
        self.assertIn("Sql.Database", q1.formula)

        q2 = all_q[1]
        self.assertEqual(q2.name, "BaseUrl")
        self.assertFalse(q2.load_to_report)
        self.assertTrue(q2.is_parameter_query)

        # Build XML back and re-parse
        xml_out = build_mashup_xml(pkg)
        reparsed = parse_mashup_xml(xml_out)
        self.assertEqual(len(reparsed.all_queries()), 2)
        self.assertEqual(reparsed.metadata.client, "PBIDesktop")
        self.assertEqual(reparsed.all_queries()[0].name, "DimCustomer")

    def test_scaffolding_from_single_m(self):
        m_code = """let
    Source = Csv.Document(File.Contents("sales.csv")),
    Headers = Table.PromoteHeaders(Source)
in
    Headers"""
        pkg = scaffold_from_m(m_code, default_name="FactSales", default_group="Facts")
        queries = pkg.all_queries()
        self.assertEqual(len(queries), 1)
        self.assertEqual(queries[0].name, "FactSales")
        self.assertEqual(queries[0].group, "Facts")
        self.assertTrue(queries[0].load_to_report)
        self.assertFalse(queries[0].is_parameter_query)

    def test_scaffolding_parameter_detection(self):
        m_code = '"100" meta [IsParameterQuery=true, Type="Number", IsParameterQueryRequired=true]'
        pkg = scaffold_from_m(m_code, default_name="Threshold")
        queries = pkg.all_queries()
        self.assertEqual(len(queries), 1)
        self.assertTrue(queries[0].is_parameter_query)
        self.assertFalse(queries[0].load_to_report)

    def test_scaffolding_section_syntax(self):
        m_code = """section Section1;

shared #"Query A" = let
    Source = 1
in
    Source;

shared QueryB = 2;
"""
        pkg = scaffold_from_m(m_code)
        queries = pkg.all_queries()
        self.assertEqual(len(queries), 2)
        self.assertEqual(queries[0].name, "Query A")
        self.assertEqual(queries[1].name, "QueryB")

    def test_scaffolding_comments_syntax(self):
        m_code = """// @Query: Customers [group=Staging] [load=false]
let
    Source = "customers"
in
    Source

// @Query: Orders [group=Staging]
let
    Source = "orders"
in
    Source
"""
        pkg = scaffold_from_m(m_code)
        queries = pkg.all_queries()
        self.assertEqual(len(queries), 2)
        self.assertEqual(queries[0].name, "Customers")
        self.assertEqual(queries[0].group, "Staging")
        self.assertFalse(queries[0].load_to_report)

        self.assertEqual(queries[1].name, "Orders")
        self.assertEqual(queries[1].group, "Staging")
        self.assertTrue(queries[1].load_to_report)

    def test_folder_export_and_import(self):
        pkg = scaffold_from_m(
            "let Source = 1 in Source",
            default_name="Q1",
            default_group="Staging/Subfolder"
        )
        with tempfile.TemporaryDirectory() as tmp_dir:
            export_to_folder(pkg, tmp_dir)
            manifest = os.path.join(tmp_dir, "manifest.json")
            self.assertTrue(os.path.exists(manifest))
            pq_file = os.path.join(tmp_dir, "Staging", "Subfolder", "Q1.pq")
            self.assertTrue(os.path.exists(pq_file))

            imported_pkg = import_from_folder(tmp_dir)
            queries = imported_pkg.all_queries()
            self.assertEqual(len(queries), 1)
            self.assertEqual(queries[0].name, "Q1")
            self.assertEqual(queries[0].group, "Staging/Subfolder")

    def test_yaml_export_and_json_roundtrip(self):
        pkg = scaffold_from_m("let Source = 100 in Source", default_name="TestQ")
        yaml_str = to_yaml_str(pkg)
        self.assertIn("TestQ", yaml_str)
        self.assertIn("metadata:", yaml_str)

        json_dict = pkg.to_dict()
        pkg_from_json = MashupPackage.from_dict(json_dict)
        self.assertEqual(len(pkg_from_json.all_queries()), 1)
        self.assertEqual(pkg_from_json.all_queries()[0].name, "TestQ")

    def test_clipboard_read_write_native(self):
        cb = get_clipboard()
        xml_test = '<Mashup xmlns="http://schemas.microsoft.com/DataMashup"><Client>UnitTest</Client></Mashup>'
        plain_test = 'let Source = "UnitTest" in Source'

        ok = cb.write(xml_test, plain_test)
        self.assertTrue(ok)

        read_mashup = cb.read_mashup()
        read_text = cb.read_text()
        self.assertEqual(read_mashup, xml_test)
        self.assertEqual(read_text, plain_test)


if __name__ == "__main__":
    unittest.main()
