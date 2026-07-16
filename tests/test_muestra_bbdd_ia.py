import ast
from pathlib import Path
import os
import stat
import tempfile
import unittest
from unittest.mock import patch

from addons.global_python_scripts import config_store
from addons.global_python_scripts.consultas import muestra_bbdd_ia
from addons.global_python_scripts.consultas.muestra_bbdd_ia import (
    ConnectionSettings,
    MySqlSampleExporter,
    SampleResult,
    SelectionModel,
    TableInfo,
    build_connection_kwargs,
    connection_description,
    deduplicate_rows,
    default_documents_directory,
    evenly_spaced_numeric_values,
    format_cell,
    quote_identifier,
    quote_table,
    spread_sample_offsets,
    validate_connection_settings,
)


class ConnectionSettingsTest(unittest.TestCase):
    def test_builds_plain_and_ssl_connections_without_leaking_password(self):
        plain = ConnectionSettings(" db.internal ", 3307, " analyst ", "secret", False)
        validated = validate_connection_settings(plain)
        kwargs = build_connection_kwargs(validated)

        self.assertEqual(validated.host, "db.internal")
        self.assertEqual(validated.user, "analyst")
        self.assertEqual(kwargs["port"], 3307)
        self.assertNotIn("ssl", kwargs)
        self.assertNotIn("secret", connection_description(validated))

        with tempfile.TemporaryDirectory() as tmpdir:
            pem = Path(tmpdir) / "ca.pem"
            pem.write_text("certificate", encoding="utf-8")
            secured = validate_connection_settings(
                ConnectionSettings("db.example", 3306, "reader", "secret", True, str(pem))
            )
            secured_kwargs = build_connection_kwargs(secured)

        self.assertEqual(secured_kwargs["ssl"]["ca"], str(pem.resolve()))
        self.assertTrue(secured_kwargs["ssl"]["check_hostname"])
        self.assertNotIn(str(pem), connection_description(secured))

    def test_rejects_incomplete_settings_and_missing_pem(self):
        with self.assertRaisesRegex(ValueError, "servidor"):
            validate_connection_settings(ConnectionSettings("", 3306, "u", "p"))
        with self.assertRaisesRegex(ValueError, "contraseña"):
            validate_connection_settings(ConnectionSettings("localhost", 3306, "u", ""))
        with self.assertRaisesRegex(ValueError, "puerto"):
            validate_connection_settings(ConnectionSettings("localhost", 70000, "u", "p"))
        with self.assertRaises(FileNotFoundError):
            validate_connection_settings(
                ConnectionSettings("localhost", 3306, "u", "p", True, "/no/existe/ca.pem")
            )

    def test_ssl_without_custom_ca_still_requests_tls(self):
        kwargs = build_connection_kwargs(ConnectionSettings("localhost", 3306, "u", "p", True))
        self.assertEqual(kwargs["ssl"], {"check_hostname": False})


class SelectionModelTest(unittest.TestCase):
    def setUp(self):
        self.model = SelectionModel()
        self.model.set_catalog(
            {
                "app": (
                    TableInfo("app", "clientes"),
                    TableInfo("app", "pedidos"),
                ),
                "vacia": (),
            }
        )

    def test_every_database_and_table_is_selected_by_default(self):
        self.assertEqual(self.model.database_state("app"), "all")
        self.assertEqual(self.model.database_state("vacia"), "all")
        self.assertTrue(self.model.table_selected("app", "clientes"))
        self.assertEqual(self.model.counts(), (2, 2, 2, 2))

    def test_table_toggle_updates_partial_and_empty_states(self):
        self.model.toggle_table("app", "clientes")
        self.assertEqual(self.model.database_state("app"), "partial")
        self.model.toggle_table("app", "pedidos")
        self.assertEqual(self.model.database_state("app"), "none")
        self.assertNotIn("app", self.model.selected_catalog())
        self.model.toggle_database("app")
        self.assertEqual(self.model.database_state("app"), "all")

    def test_select_all_and_clear_include_empty_databases(self):
        self.model.clear()
        self.assertEqual(self.model.selected_catalog(), {})
        self.model.select_all()
        self.assertIn("vacia", self.model.selected_catalog())
        self.assertEqual(self.model.selected_catalog()["vacia"], ())


class SampleHelpersTest(unittest.TestCase):
    def test_tk_widget_internal_padding_uses_single_screen_distances(self):
        source_path = Path(muestra_bbdd_ia.__file__)
        tree = ast.parse(source_path.read_text(encoding="utf-8"), filename=str(source_path))
        invalid: list[tuple[int, str]] = []
        for node in ast.walk(tree):
            if not isinstance(node, ast.Call) or not isinstance(node.func, ast.Attribute):
                continue
            if not isinstance(node.func.value, ast.Name) or node.func.value.id != "tk":
                continue
            for keyword in node.keywords:
                if keyword.arg in {"padx", "pady"} and isinstance(keyword.value, ast.Tuple):
                    invalid.append((node.lineno, keyword.arg))
        self.assertEqual(invalid, [])

    def test_identifiers_are_safely_quoted(self):
        self.assertEqual(quote_identifier("order-items"), "`order-items`")
        self.assertEqual(quote_identifier("odd`name"), "`odd``name`")
        self.assertEqual(quote_table("sales-2026", "order"), "`sales-2026`.`order`")

    def test_numeric_points_cover_the_primary_key_range(self):
        points = evenly_spaced_numeric_values(1, 100, 20, integral=True)
        self.assertEqual(points[0], 1)
        self.assertEqual(points[-1], 100)
        self.assertLessEqual(len(points), 20)
        self.assertEqual(points, sorted(set(points)))
        self.assertEqual(evenly_spaced_numeric_values(7, 7, 20, integral=True), [7])

    def test_offsets_are_spread_without_passing_the_end(self):
        offsets = spread_sample_offsets(1000, window_count=5, window_size=4)
        self.assertEqual(offsets[0], 0)
        self.assertEqual(offsets[-1], 996)
        self.assertEqual(len(offsets), 5)

    def test_rows_are_deduplicated_and_cells_are_txt_safe(self):
        rows = deduplicate_rows([{"id": 1}, {"id": 1}, {"id": 2}], limit=20)
        self.assertEqual(rows, ({"id": 1}, {"id": 2}))
        self.assertEqual(format_cell("uno\tdos\ntres"), "uno\\tdos\\ntres")
        self.assertEqual(format_cell(None), "NULL")

    def test_default_output_is_documents(self):
        self.assertEqual(
            default_documents_directory(Path("/tmp/example-home")),
            Path("/tmp/example-home/Documents"),
        )


class ReportGenerationTest(unittest.TestCase):
    class FakeCursor:
        def __enter__(self):
            return self

        def __exit__(self, _exc_type, _exc, _traceback):
            return False

    class FakeConnection:
        def __init__(self):
            self.cursor_value = ReportGenerationTest.FakeCursor()
            self.closed = False

        def cursor(self):
            return self.cursor_value

        def close(self):
            self.closed = True

    def test_report_contains_requested_sections_and_never_credentials(self):
        settings = ConnectionSettings("db.example", 3306, "reader", "super-secret", False)
        exporter = MySqlSampleExporter(settings)
        connection = self.FakeConnection()
        table = TableInfo("app", "clientes", estimated_rows=2)
        columns = [
            {
                "ORDINAL_POSITION": 1,
                "COLUMN_NAME": "id",
                "DATA_TYPE": "int",
                "COLUMN_TYPE": "int",
                "IS_NULLABLE": "NO",
                "COLUMN_DEFAULT": None,
                "EXTRA": "auto_increment",
                "CHARACTER_SET_NAME": None,
                "COLLATION_NAME": None,
                "COLUMN_COMMENT": "",
            }
        ]
        primary_key = [{"COLUMN_NAME": "id", "ORDINAL_POSITION": 1}]
        trigger = {
            "TRIGGER_NAME": "clientes_before_insert",
            "ACTION_TIMING": "BEFORE",
            "EVENT_MANIPULATION": "INSERT",
            "DEFINER": "reader@%",
            "ACTION_STATEMENT": "SET NEW.id = NEW.id",
        }
        routine = {
            "ROUTINE_NAME": "contar_clientes",
            "ROUTINE_TYPE": "PROCEDURE",
            "SQL_DATA_ACCESS": "READS SQL DATA",
            "IS_DETERMINISTIC": "NO",
            "SECURITY_TYPE": "DEFINER",
            "DEFINER": "reader@%",
            "ROUTINE_DEFINITION": "SELECT COUNT(*) FROM clientes",
        }

        with tempfile.TemporaryDirectory() as tmpdir, patch.object(
            muestra_bbdd_ia, "connect_mysql", return_value=connection
        ), patch.object(exporter, "_fetch_schema_info", return_value={
            "DEFAULT_CHARACTER_SET_NAME": "utf8mb4",
            "DEFAULT_COLLATION_NAME": "utf8mb4_unicode_ci",
        }), patch.object(exporter, "_fetch_create_table", return_value="CREATE TABLE `clientes` (`id` int PRIMARY KEY)"), patch.object(
            exporter, "_fetch_columns", return_value=columns
        ), patch.object(exporter, "_fetch_primary_key", return_value=primary_key), patch.object(
            exporter, "_fetch_foreign_keys", return_value=[]
        ), patch.object(exporter, "_fetch_triggers", return_value=[trigger]), patch.object(
            exporter, "_fetch_create_trigger", return_value="CREATE TRIGGER clientes_before_insert BEFORE INSERT"
        ), patch.object(
            exporter, "_sample_rows", return_value=SampleResult(({"id": 1}, {"id": 2}), "prueba variada")
        ), patch.object(exporter, "_fetch_routines", return_value=[routine]), patch.object(
            exporter, "_fetch_create_routine", return_value="CREATE PROCEDURE contar_clientes() SELECT 2"
        ):
            result = exporter.export({"app": (table,)}, Path(tmpdir))
            text = result.path.read_text(encoding="utf-8")

        self.assertTrue(connection.closed)
        self.assertEqual(result.path.name, "muestras_bbdd.txt")
        self.assertIn("ESTRUCTURA SQL", text)
        self.assertIn("COLUMNAS (1)", text)
        self.assertIn("PRIMARY KEY", text)
        self.assertIn("FOREIGN KEYS", text)
        self.assertIn("TRIGGERS", text)
        self.assertIn("PROCEDIMIENTOS Y FUNCIONES", text)
        self.assertIn("MUESTRA DE DATOS (2 filas; prueba variada)", text)
        self.assertNotIn("super-secret", text)


class ConfigStorePermissionsTest(unittest.TestCase):
    @unittest.skipIf(os.name == "nt", "Windows no aplica los bits POSIX del mismo modo")
    def test_saved_connection_settings_are_private_to_the_current_user(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            path = Path(tmpdir) / "data" / "python_scripts.json"
            with patch.object(config_store, "CONFIG_PATH", path):
                config_store.set_view_config("muestra_bbdd_ia", {"password": "secret"})

            self.assertTrue(path.is_file())
            self.assertEqual(stat.S_IMODE(path.stat().st_mode), 0o600)


if __name__ == "__main__":
    unittest.main()
