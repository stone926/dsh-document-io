import sys


def main():
    print(
        "Use the docio executable from the installed dsh-document-io package.\n"
        "Inspect: docio status --profile NAME\n"
        "Plan: docio setup --profile NAME --python PATH --uv PATH\n"
        "Execute a reviewed plan by adding --yes.\n"
        "Choose --download-python and/or --download-uv explicitly to permit "
        "private runtime and tool downloads.",
        file=sys.stderr,
    )
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
