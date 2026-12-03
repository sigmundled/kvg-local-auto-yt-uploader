import unittest

from access_control import AccessPolicyError, verify_access


class VerifyAccessTests(unittest.TestCase):
    def test_allows_exact_local_ipv4_match(self):
        verify_access(
            allowed_addresses=["192.0.2.10"],
            local_addresses=["192.0.2.10", "198.51.100.7"],
        )

    def test_denies_nonmatching_address_without_disclosing_values(self):
        with self.assertRaises(AccessPolicyError) as raised:
            verify_access(
                allowed_addresses=["192.0.2.10"],
                local_addresses=["198.51.100.7"],
            )
        self.assertNotIn("192.0.2.10", str(raised.exception))
        self.assertNotIn("198.51.100.7", str(raised.exception))

    def test_rejects_empty_or_invalid_allowlist(self):
        for values in ([], ["not-an-ip"], ["2001:db8::1"]):
            with self.subTest(values=values):
                with self.assertRaises(AccessPolicyError):
                    verify_access(
                        allowed_addresses=values,
                        local_addresses=["192.0.2.10"],
                    )

    def test_rejects_empty_local_address_list(self):
        with self.assertRaisesRegex(AccessPolicyError, "not connected"):
            verify_access(
                allowed_addresses=["192.0.2.10"],
                local_addresses=[],
            )


if __name__ == "__main__":
    unittest.main()
