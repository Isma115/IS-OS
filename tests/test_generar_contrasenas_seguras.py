import math
import unittest

from addons.global_python_scripts.sistema.generar_contrasenas_seguras import (
    AMBIGUOUS_CHARACTERS,
    DIGITS,
    LOWERCASE,
    SYMBOLS,
    UPPERCASE,
    estimated_entropy_bits,
    generate_password,
    generate_passwords,
)


class SecurePasswordGeneratorTests(unittest.TestCase):
    def test_password_has_the_requested_length_and_every_selected_group(self) -> None:
        password = generate_password(32)

        self.assertEqual(len(password), 32)
        for group in (LOWERCASE, UPPERCASE, DIGITS, SYMBOLS):
            self.assertTrue(any(character in group for character in password))

    def test_ambiguous_characters_can_be_excluded(self) -> None:
        password = generate_password(80, exclude_ambiguous=True)

        self.assertFalse(set(password) & AMBIGUOUS_CHARACTERS)

    def test_invalid_lengths_categories_and_quantities_are_rejected(self) -> None:
        with self.assertRaises(ValueError):
            generate_password(3)
        with self.assertRaises(ValueError):
            generate_password(
                20,
                include_lowercase=False,
                include_uppercase=False,
                include_digits=False,
                include_symbols=False,
            )
        with self.assertRaises(ValueError):
            generate_passwords(0, 20)

    def test_batch_and_estimate_are_available_without_the_interface(self) -> None:
        passwords = generate_passwords(3, 20, include_symbols=False)

        self.assertEqual(len(passwords), 3)
        self.assertTrue(all(len(password) == 20 for password in passwords))
        self.assertAlmostEqual(estimated_entropy_bits(10, (LOWERCASE,)), 10 * math.log2(len(LOWERCASE)))


if __name__ == "__main__":
    unittest.main()
