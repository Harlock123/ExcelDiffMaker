## Installing

Each download is one self-contained program (no .NET install needed), with the README and licence. It's a console
program: run it from a terminal or command prompt.

- **Windows** (x64, Arm64): unzip `ExcelDiffMaker-win-*.zip` and run
  `ExcelDiffMaker.exe source.xlsx comparison.xlsx output.xlsx 5 Data`.
- **macOS** (Apple silicon `osx-arm64`, Intel `osx-x64`): `tar -xzf ExcelDiffMaker-osx-arm64.tar.gz` and run
  `./ExcelDiffMaker ...`. The first time, macOS won't run it because it isn't signed with an Apple developer ID:
  open **System Settings › Privacy & Security**, click **Allow Anyway** next to ExcelDiffMaker, and run it again.
  If that option doesn't appear, run `xattr -d com.apple.quarantine ExcelDiffMaker` once in the folder you
  unpacked it to.
- **Linux** (x64, Arm64): `tar -xzf ExcelDiffMaker-linux-x64.tar.gz` and run `./ExcelDiffMaker ...`.

`ExcelDiffMaker` with no arguments prints its usage, and `--version` prints the version.
