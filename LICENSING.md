# Licensing notes

## This project

MIT licensed (see `LICENSE`). The extraction, classification, name
normalisation, annotation quarantine and nearest-text logic are original work.

## The DWG → DXF bridge

This tool shells out to the **ODA File Converter**, a free download from the Open
Design Alliance (https://www.opendesign.com/guestfiles/oda_file_converter). It is
not bundled here — the user installs it themselves. It is free for this use and
is the same conversion engine commercial CAD tools rely on. DXF input needs no
converter at all.

## Why not use an off-the-shelf DWG exporter binary

Some CAD-to-data toolkits ship a prebuilt `DwgExporter.exe`. Those binaries are
typically the ODA SDK wrapped under a **proprietary EULA** that restricts
commercial / revenue-generating / SaaS / white-label use and forbids
redistribution. This project deliberately does **not** depend on any such binary,
so it stays cleanly MIT-licensed and independent. The only external dependency is
the user's own install of the free ODA File Converter — or a DXF they export
themselves.

Nothing here is a substitute for reading those third-party licenses if you choose
to use them.
