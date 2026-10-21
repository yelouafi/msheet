# @msheet/color

Dependency-free generic authored colors, named twelve-slot palettes, HSL tinting,
and value equality. RGB strings normalize to lowercase `#rrggbb`; theme specs
retain only their slot and optional tint. Zero and negative-zero tints are omitted.
Use `colorSpecKey` / `colorSpecsEqual` for authored identity: an RGB color and a
reference resolving to that RGB remain distinct.

`resolveColor` returns an opaque immutable value object, distinct from both
strings and authored specs. Unwrap it with `resolvedColorHex` only at a concrete
color or presentation boundary. The immutable Office 2013–2022 palette is the
default lookup; palette validation requires all twelve named RGB slots.
