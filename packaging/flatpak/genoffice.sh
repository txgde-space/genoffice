#!/bin/sh
# GenOffice Flatpak launcher (packaging/flatpak, genoffice#1858). The first
# launch unpacks the extra-data deb into /app/extra/app, then Zypak runs the
# bundled Electron so its own sandbox works inside the Flatpak sandbox.
# Electron 38+ selects the native backend automatically. Preserve user flags.
if [ ! -x /app/extra/app/opt/GenOffice/genoffice ]; then
  /app/bin/apply_extra || exit 1
fi
exec /app/bin/zypak-wrapper.sh /app/extra/app/opt/GenOffice/genoffice "$@"
