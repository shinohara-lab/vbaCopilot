import sys
import argparse
from agent.adapter.excel_com_adapter import ExcelComAdapter
from agent.core.usecases.export_project_assets import export_project_assets
from agent.core.usecases.apply_changes_and_execute import apply_changes_and_execute

def main():
    parser = argparse.ArgumentParser(description="vbaCopilot CLI")
    subparsers = parser.add_subparsers(dest="command", help="Available commands")

    # init command
    init_parser = subparsers.add_parser("init", help="Initialize project from Excel file")
    init_parser.add_argument("excel_path", help="Path to the source Excel file (.xlsm)")
    init_parser.add_argument("--overwrite", action="store_true", help="Overwrite existing project")

    # run command
    run_parser = subparsers.add_parser("run", help="Apply changes and run macro")
    run_parser.add_argument("project_path", nargs="?", default=".", help="Path to the project directory (default: current directory)")
    run_parser.add_argument("--macro", help="Macro name to execute")
    run_parser.add_argument("--dry-run", action="store_true", help="Apply changes only, do not execute")

    args = parser.parse_args()

    if args.command == "init":
        try:
            export_project_assets(
                excel_path=args.excel_path,
                excel_adapter=ExcelComAdapter(),
                overwrite=args.overwrite
            )
            print("Project initialization complete.")
        except Exception as e:
            print(f"Error initializing project: {e}", file=sys.stderr)
            sys.exit(1)

    elif args.command == "run":
        try:
            apply_changes_and_execute(
                project_path=args.project_path,
                excel_adapter=ExcelComAdapter(),
                macro_name=args.macro,
                dry_run=args.dry_run
            )
            print("Execution complete.")
        except Exception as e:
            print(f"Error executing project: {e}", file=sys.stderr)
            sys.exit(1)
            
    else:
        parser.print_help()
        sys.exit(1)

if __name__ == "__main__":
    main()
