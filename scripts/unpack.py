"""Extract a PowerPoint package into a new directory."""

import argparse
import zipfile
from lxml import etree

from office.pptx_package import unpack_presentation


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", help=".pptx or .potx")
    parser.add_argument("directory", help="New directory for the extracted package")
    args = parser.parse_args()
    try:
        print(unpack_presentation(args.source, args.directory))
    except (OSError, ValueError, zipfile.BadZipFile, etree.XMLSyntaxError) as error:
        parser.exit(1, f"Error: {error}\n")


if __name__ == "__main__":
    main()
