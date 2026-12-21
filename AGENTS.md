# Python formatting

Apply these rules to all Python files in this repository:

- Use tabs for every indentation level, including continuation lines. Do not use
  spaces for indentation. Treat a tab as four columns when checking line length.
- Keep lines within 88 columns. Wrap long arguments, collections, and expressions
  across multiple indented lines.
- Leave two blank lines between top-level functions and classes. Inside functions,
  use one blank line between distinct logical steps, after groups of variable
  initializations, before loops and `if` blocks, and before `return` statements.
- Use one space around operators and after commas, following PEP 8 horizontal
  spacing. Do not add spaces immediately inside parentheses or brackets. Preserve
  PEP 8 spacing for function defaults, keyword arguments, and unary operators.
- Preserve the contents of string literals, including meaningful whitespace in
  multiline strings, when formatting.

Keep formatting changes behavior-preserving and run the relevant tests afterward.
