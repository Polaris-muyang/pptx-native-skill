"""Build an editable .pptx or .potx from an unpacked PowerPoint package."""

import argparse
from lxml import etree

from office.pptx_package import repack_presentation


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory")
    parser.add_argument("output", help=".pptx or .potx matching the package's content type")
    parser.add_argument("--force", action="store_true", help="Replace an existing output file")
    args = parser.parse_args()
    try:
        print(repack_presentation(args.directory, args.output, replace=args.force))
    except (OSError, ValueError, etree.XMLSyntaxError) as error:
        parser.exit(1, f"Error: {error}\n")


if __name__ == "__main__":
    main()
