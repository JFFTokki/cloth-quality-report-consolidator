"""Exercise the pure identifier helper without starting the extraction pipeline."""
import ast
import re
from pathlib import Path

tree = ast.parse(Path(__file__).with_name("extract_text.py").read_text())
functions = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in {"compact", "guess_report_no"}]
scope = {"re": re}
exec(compile(ast.Module(body=functions, type_ignores=[]), "report_identifier", "exec"), scope)
guess = scope["guess_report_no"]
assert guess("D E M O - X Y 9 9 0 0 0 0 0 1 B\n第1页 共4页\n批次号 DEMO99BATCH-0001", "") == "DEMO-XY99000001B"
assert guess("报告编号(No.): AB99000002 防伪码DEMO99", "") == "AB99000002"
assert guess("报告编号：WT99000000000003WT1\n款号200000000007", "") == "WT99000000000003WT1"
assert guess("报告编号：W09900000004\n20300102 0830", "") == "W09900000004"
assert guess("D E M O - X Y 9 9 0 0 0 0 0 1 B\n替代报告编号：DEMO-XY99000001", "") == "DEMO-XY99000001B"
print("spaced report number regression passed")
