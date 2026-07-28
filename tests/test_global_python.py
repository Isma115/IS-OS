import ast
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch

from command_palette.addon_loader import load_addons
from command_palette.global_python import (
    configured_python_scripts,
    discover_python_scripts,
    launch_python_script,
    load_global_python_commands,
    python_scripts_addon_dir,
    resolve_python_executable,
)
from command_palette.global_python_runner import (
    _script_environment,
    _validated_paths,
    build_script_command,
    looks_like_window_script,
    parse_argparse_fields,
)
from command_palette.matcher import CommandMatcher
from command_palette.models import ExecutionContext
from command_palette.script_availability import ScriptAvailabilityStore


APP_ROOT = Path(__file__).resolve().parents[1]
REAL_SCRIPTS_ROOT = APP_ROOT / "addons" / "global_python_scripts"


class GlobalPythonCommandsTest(unittest.TestCase):
    def _project(self, temporary_directory: str) -> tuple[Path, Path]:
        app_root = Path(temporary_directory) / "IS-OS"
        scripts_root = app_root / "addons" / "global_python_scripts"
        scripts_root.mkdir(parents=True)
        (scripts_root / "manifest.json").write_text("{}", encoding="utf-8")
        (scripts_root / "handler.py").write_text("", encoding="utf-8")
        return app_root, scripts_root

    def test_scripts_location_is_inside_is_os_addons(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            app_root = Path(tmpdir) / "IS-OS"
            addons = app_root / "addons"
            self.assertEqual(
                python_scripts_addon_dir(addons),
                (addons / "global_python_scripts").resolve(),
            )

    def test_scripts_become_python_commands_and_infrastructure_is_ignored(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            _app_root, scripts_root = self._project(tmpdir)
            declarations = scripts_root / "declaraciones"
            declarations.mkdir()
            script = declarations / "importar_declaraciones.py"
            script.write_text("print('ok')", encoding="utf-8")
            (declarations / "__init__.py").write_text("", encoding="utf-8")
            (scripts_root / "config_store.py").write_text("", encoding="utf-8")
            cache = declarations / "__pycache__"
            cache.mkdir()
            (cache / "cache.py").write_text("", encoding="utf-8")

            commands, errors = load_global_python_commands(scripts_root)

            self.assertEqual(errors, [])
            self.assertEqual(discover_python_scripts(scripts_root), [script.resolve()])
            self.assertEqual(len(commands), 1)
            self.assertEqual(commands[0].definition.title, "Python importar declaraciones")
            self.assertEqual(commands[0].definition.examples, ("Python importar declaraciones",))
            self.assertTrue(all(alias.startswith("Python ") for alias in commands[0].definition.aliases))
            match = CommandMatcher(commands).search("Python importar declaraciones", limit=1)[0]
            self.assertEqual(match.command.definition.full_id, "global_python.declaraciones_importar_declaraciones")

    def test_duplicate_filenames_are_disambiguated_by_category(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            _app_root, scripts_root = self._project(tmpdir)
            for category in ("excel", "reportes"):
                directory = scripts_root / category
                directory.mkdir()
                (directory / "auditar.py").write_text("", encoding="utf-8")

            commands, errors = load_global_python_commands(scripts_root)

            self.assertEqual(errors, [])
            self.assertEqual(
                {command.definition.examples[0] for command in commands},
                {"Python excel auditar", "Python reportes auditar"},
            )
            self.assertEqual(len({command.definition.full_id for command in commands}), 2)

    def test_active_profile_loads_only_enabled_scripts_without_discovering_tree(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            _app_root, scripts_root = self._project(tmpdir)
            category = scripts_root / "declaraciones"
            category.mkdir()
            enabled = category / "activo.py"
            disabled = category / "desactivado.py"
            enabled.write_text("", encoding="utf-8")
            disabled.write_text("", encoding="utf-8")
            store = ScriptAvailabilityStore(Path(tmpdir) / "data" / "script_availability.json")
            store.save_profile(
                "principal",
                {
                    "declaraciones/activo.py": True,
                    "declaraciones/desactivado.py": False,
                },
                activate=True,
            )

            with patch("command_palette.global_python.discover_python_scripts") as discover:
                commands, errors = load_global_python_commands(scripts_root, store)

            discover.assert_not_called()
            self.assertEqual(errors, [])
            self.assertEqual([command.definition.title for command in commands], ["Python activo"])
            self.assertEqual(
                configured_python_scripts(scripts_root, store),
                ([enabled.resolve()], []),
            )

    def test_command_handler_starts_the_local_runner(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            app_root, scripts_root = self._project(tmpdir)
            directory = scripts_root / "declaraciones"
            directory.mkdir()
            script = directory / "importar_declaraciones.py"
            script.write_text("", encoding="utf-8")
            (app_root / "command_palette").mkdir()
            (app_root / "command_palette" / "global_python_runner.py").write_text("", encoding="utf-8")
            commands, _errors = load_global_python_commands(scripts_root)
            context = ExecutionContext(app_root=app_root, addon_dir=directory)

            with patch("command_palette.global_python.launch_python_script") as launch:
                result = commands[0].handler(commands[0].definition.command_id, {}, commands[0].definition.title, context)

            launch.assert_called_once_with(script.resolve(), scripts_root.resolve(), app_root)
            self.assertEqual(result, "Ventana abierta: Python importar declaraciones")

    def test_launcher_uses_is_os_runner_and_working_directory(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            app_root, scripts_root = self._project(tmpdir)
            directory = scripts_root / "consultas"
            directory.mkdir()
            script = directory / "herramienta.py"
            script.write_text("", encoding="utf-8")
            runner = app_root / "command_palette" / "global_python_runner.py"
            runner.parent.mkdir()
            runner.write_text("", encoding="utf-8")
            interpreter = Path(tmpdir) / "python"
            interpreter.write_text("", encoding="utf-8")

            with patch("command_palette.global_python.subprocess.Popen", return_value=Mock()) as popen:
                launch_python_script(script, scripts_root, app_root, python_executable=interpreter)

            command = popen.call_args.args[0]
            self.assertEqual(command[0], str(interpreter.absolute()))
            self.assertEqual(command[1], str(runner.resolve()))
            self.assertEqual(command[command.index("--app-root") + 1], str(app_root.resolve()))
            self.assertEqual(command[command.index("--scripts-root") + 1], str(scripts_root.resolve()))
            self.assertEqual(command[-1], str(script.resolve()))
            self.assertEqual(popen.call_args.kwargs["cwd"], str(app_root.resolve()))

    def test_virtualenv_interpreter_symlink_is_not_resolved_to_base_python(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            app_root = Path(tmpdir) / "IS-OS"
            interpreter = app_root / ".venv" / "bin" / "python"
            interpreter.parent.mkdir(parents=True)
            base_python = Path(tmpdir) / "base-python"
            base_python.write_text("", encoding="utf-8")
            interpreter.symlink_to(base_python)

            self.assertEqual(resolve_python_executable(app_root), interpreter.absolute())


class LocalRunnerTest(unittest.TestCase):
    def test_validated_paths_rejects_scripts_outside_the_addon(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            app_root = Path(tmpdir) / "IS-OS"
            scripts_root = app_root / "addons" / "global_python_scripts"
            scripts_root.mkdir(parents=True)
            (scripts_root / "manifest.json").write_text("{}", encoding="utf-8")
            outside = app_root / "outside.py"
            outside.write_text("", encoding="utf-8")

            with self.assertRaises(ValueError):
                _validated_paths(app_root, scripts_root, outside)

    def test_argparse_fields_and_command_are_built_without_importing_script(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            script = Path(tmpdir) / "tool.py"
            script.write_text(
                """
import argparse
parser = argparse.ArgumentParser()
parser.add_argument("input")
parser.add_argument("--verbose", action="store_true")
parser.add_argument("--tag", action="append")
parser.add_argument("--optional", nargs="?")
""",
                encoding="utf-8",
            )

            fields = parse_argparse_fields(script)
            command = build_script_command(
                script,
                fields,
                {"input": "datos.xlsx", "verbose": True, "tag": "uno dos", "optional": ""},
                "--limit 10",
            )

            self.assertEqual([field.dest for field in fields], ["input", "verbose", "tag", "optional"])
            self.assertIn("datos.xlsx", command)
            self.assertIn("--verbose", command)
            self.assertEqual(command.count("--tag"), 2)
            self.assertEqual(command[-2:], ["--limit", "10"])

            with self.assertRaisesRegex(ValueError, "input"):
                build_script_command(script, fields, {"input": ""})

    def test_window_scripts_are_detected_from_source(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            gui = Path(tmpdir) / "gui.py"
            cli = Path(tmpdir) / "cli.py"
            gui.write_text("root = tk.Tk()\nroot.mainloop()\n", encoding="utf-8")
            cli.write_text("print('ok')\n", encoding="utf-8")

            self.assertTrue(looks_like_window_script(gui))
            self.assertFalse(looks_like_window_script(cli))

    def test_script_environment_uses_is_os_root_and_local_env(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            app_root = Path(tmpdir) / "IS-OS"
            app_root.mkdir()
            env_file = app_root / ".env"
            env_file.write_text("EXAMPLE=1", encoding="utf-8")

            with patch.dict(os.environ, {}, clear=True):
                environment = _script_environment(app_root)

            self.assertEqual(environment["PYTHONPATH"], str(app_root))
            self.assertEqual(environment["HIDRASMART_ENV_PATH"], str(env_file))


class BundledScriptsTest(unittest.TestCase):
    def test_all_58_scripts_are_bundled_and_load_as_commands(self):
        scripts = discover_python_scripts(REAL_SCRIPTS_ROOT)
        commands, errors = load_global_python_commands(REAL_SCRIPTS_ROOT)

        self.assertEqual(errors, [])
        self.assertEqual(len(scripts), 58)
        self.assertEqual(len(commands), 58)
        self.assertEqual(len({command.definition.full_id for command in commands}), 58)
        self.assertTrue(all(command.definition.examples[0].startswith("Python ") for command in commands))
        self.assertTrue(all(str(script).startswith(str(APP_ROOT)) for script in scripts))
        match = CommandMatcher(commands).search("Python importar declaraciones", limit=1)[0]
        self.assertEqual(match.command.definition.full_id, "global_python.declaraciones_importar_declaraciones")
        self.assertEqual(match.score, 1.0)
        sample_match = CommandMatcher(commands).search("Python muestra bbdd ia", limit=1)[0]
        self.assertEqual(sample_match.command.definition.full_id, "global_python.consultas_muestra_bbdd_ia")

    def test_bundled_scripts_are_valid_python_and_do_not_import_document_shell(self):
        for path in REAL_SCRIPTS_ROOT.rglob("*.py"):
            if "__pycache__" in path.parts:
                continue
            source = path.read_text(encoding="utf-8")
            ast.parse(source, filename=str(path))
            self.assertNotRegex(source, r"(?m)^\s*(?:from|import)\s+PyScripts\b", msg=str(path))

    def test_regular_addon_loader_accepts_scripts_container(self):
        commands, errors = load_addons(APP_ROOT / "addons")
        self.assertEqual(errors, [])
        self.assertEqual(len(commands), 33)


if __name__ == "__main__":
    unittest.main()
