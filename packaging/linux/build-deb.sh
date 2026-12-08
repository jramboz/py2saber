#!/usr/bin/env bash

set -euo pipefail
umask 022

PROJECT_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"

cd "${PROJECT_ROOT}"

PACKAGE_NAME="py2saber"

VERSION="$(python -c '
import tomllib
with open("pyproject.toml", "rb") as f:
    print(tomllib.load(f)["project"]["version"])
')"

PACKAGE_VERSION="${VERSION}-1"
ARCH="$(dpkg --print-architecture)"
GLIBC_VERSION="$(getconf GNU_LIBC_VERSION | awk '{print $2}')"

MAINTAINER="$(python -c '
import tomllib
with open("pyproject.toml", "rb") as f:
    author = tomllib.load(f)["project"]["authors"][0]
    print("{} <{}>".format(author["name"], author["email"]))
')"

OUTPUT_DIR="${PROJECT_ROOT}/dist-packages"
PYINSTALLER_BINARY="${PROJECT_ROOT}/dist/py2saber"

PACKAGE_ROOT="${PROJECT_ROOT}/build/deb/${PACKAGE_NAME}_${PACKAGE_VERSION}_${ARCH}"

DOC_DIR="${PACKAGE_ROOT}/usr/share/doc/${PACKAGE_NAME}"
MAN_DIR="${PACKAGE_ROOT}/usr/share/man/man1"

if [[ ! -x "${PYINSTALLER_BINARY}" ]]; then
    echo "Error: PyInstaller executable not found."
    echo "Run pyinstaller --clean --noconfirm py2saber-linux.spec first."
    exit 1
fi

case "${ARCH}" in
    amd64|arm64)
        ;;
    *)
        echo "Unsupported architecture: ${ARCH}"
        exit 1
        ;;
esac

dpkg --validate-version "${PACKAGE_VERSION}"

echo "Package: ${PACKAGE_NAME}"
echo "Version: ${PACKAGE_VERSION}"
echo "Architecture: ${ARCH}"
echo "Build glibc version: ${GLIBC_VERSION}"
echo "Maintainer: ${MAINTAINER}"

rm -rf "${PACKAGE_ROOT}"

mkdir -p \
    "${PACKAGE_ROOT}/DEBIAN" \
    "${PACKAGE_ROOT}/usr/bin" \
    "${DOC_DIR}" \
    "${MAN_DIR}" \
    "${OUTPUT_DIR}"

# Install standalone executable.
install -m 0755 \
    "${PYINSTALLER_BINARY}" \
    "${PACKAGE_ROOT}/usr/bin/py2saber"

# Install project documentation.
install -m 0644 \
    "${PROJECT_ROOT}/README.md" \
    "${DOC_DIR}/README.md"

# Install copyright and license information.
install -m 0644 \
    "${PROJECT_ROOT}/packaging/linux/copyright" \
    "${DOC_DIR}/copyright"

# Install manual page.
gzip -9n -c \
    "${PROJECT_ROOT}/packaging/linux/py2saber.1" \
    > "${MAN_DIR}/py2saber.1.gz"

chmod 0644 "${MAN_DIR}/py2saber.1.gz"

# Generate Debian changelog.
cat > "${DOC_DIR}/changelog.Debian" <<EOF
py2saber (${PACKAGE_VERSION}) unstable; urgency=medium

  * Automated upstream release.

 -- ${MAINTAINER}  $(LC_ALL=C date -R)
EOF

gzip -9n "${DOC_DIR}/changelog.Debian"

# Install Lintian overrides.
install -Dm 0644 \
    "${PROJECT_ROOT}/packaging/linux/lintian-overrides" \
    "${PACKAGE_ROOT}/usr/share/lintian/overrides/py2saber"

# Calculate installed package size.
INSTALLED_SIZE="$(du -sk "${PACKAGE_ROOT}/usr" | cut -f1)"

# Generate Debian package metadata.
cat > "${PACKAGE_ROOT}/DEBIAN/control" <<EOF
Package: ${PACKAGE_NAME}
Version: ${PACKAGE_VERSION}
Section: utils
Priority: optional
Architecture: ${ARCH}
Maintainer: ${MAINTAINER}
Homepage: https://github.com/jramboz/py2saber
Depends: libc6 (>= ${GLIBC_VERSION}), zlib1g
Installed-Size: ${INSTALLED_SIZE}
Description: command-line utility for OpenCore-based lightsabers
 py2saber is a utility for managing compatible OpenCore-based
 lightsabers, including configuration and sound files.
 .
 This package includes a standalone executable and does not
 require a separate Python installation.
EOF

chmod 0644 "${PACKAGE_ROOT}/DEBIAN/control"

PACKAGE_FILE="${OUTPUT_DIR}/${PACKAGE_NAME}_${PACKAGE_VERSION}_${ARCH}.deb"

dpkg-deb \
    --root-owner-group \
    -Zxz \
    --build "${PACKAGE_ROOT}" \
    "${PACKAGE_FILE}"

echo
echo "Package generated:"
echo "  ${PACKAGE_FILE}"