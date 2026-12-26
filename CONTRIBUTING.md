# Add a shared conversion

[Suggest a unit](https://github.com/aceher-1/AConvert/issues/new?template=unit.yml) with one example, or [edit Units.txt on GitHub](https://github.com/aceher-1/AConvert/edit/main/Units.txt) and propose a pull request.

For a linear unit, add one line to the matching group. For example, to add weeks, use

```text
time|wk|604800|d|week weeks
```

- `time` groups mutually convertible units.
- `wk` is the case-sensitive symbol displayed in Word.
- `604800` is the number of base units in one week. The time base is seconds. Use a positive factor with a decimal point if needed.
- `d` is an existing canonical target in that group. AConvert calculates the reverse direction automatically.
- The optional last field contains alternate spellings separated by spaces. To recognize another spelling for an existing unit, append it to that row. Avoid duplicate symbols across groups.

Use no spaces around pipes. For a new dimension, add at least two rows pointing to each other. Check [Engine.cs](Engine.cs) for generated electrical, area, volume and data symbols. Offset units such as temperatures need conversion logic there.

Add an example like `Check("2 weeks","d","14 d");` inside Main in [Checks.cs](Checks.cs). Run `./build.ps1` on the Windows setup described in the README. Units are embedded during compilation. Shared additions reach users in the next installer they install. Local preferences stay on each PC.
