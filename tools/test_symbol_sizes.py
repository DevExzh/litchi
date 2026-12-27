import unittest

from tools.symbol_sizes import function_name, groups


class SymbolSizesTests(unittest.TestCase):
    def test_qualified_receivers_stay_distinct(self):
        for receiver in ("a::A as p::Item", "b::B as q::Item"):
            method = f"<<{receiver}>::Type as core::fmt::Debug>::fmt"
            self.assertEqual(function_name(method), method)
        self.assertEqual(
            function_name("a::<impl <b::Reader<T> as io::Input<U>>::Stream>::read::<V>"),
            "a::<impl <b::Reader as io::Input>::Stream>::read",
        )

    def test_method_keeps_receiver_and_trait(self):
        self.assertEqual(
            function_name("<a::Reader<Vec<u8>> as io::Read>::read::h0123456789abcdef"),
            "<a::Reader as io::Read>::read",
        )
        self.assertEqual(
            function_name("a::<impl b::Reader<T>>::run::<fn() -> Vec<u8>>"),
            "a::<impl b::Reader>::run",
        )

    def test_groups_text_only_in_size_order(self):
        lines = [
            "0001 000b t a::Reader<R>::load",
            "0002 000f T b::parse",
            "0003 0006 t a::Reader<Cursor<&[u8]>>::load",
            "0004 0040 r DATA",
        ]
        self.assertEqual(list(groups(lines)), [(17, 2, "a::Reader::load"), (15, 1, "b::parse")])
