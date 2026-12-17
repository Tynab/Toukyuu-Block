# TOUKYUU BLOCK TOOL
Tool to help 西山 team of エマール group calculate ブロック of 東急 from 文化シャッター partner.

## MASK
<p align='center'>
<img src='pic/0.png'></img>
</p>

## INPUT
- Numbers below 30 are modules of 910 mm (`2.5` = 2275 mm). Numbers from 30 up are millimetres.
- To give millimetres below 30, add `mm` (`25mm`).
- `1,500`, `1500`, full-width `１５００` and decimals like `1500.5` are accepted. Anything else is asked again.
- An empty value or `0` goes back one step.
- The number of areas must be a whole number from 1 to 999.

## UPDATE
At start the app reads the latest version from `ver/Toukyuu Block` in the Tynab/Tynab repository.
When it is newer, the app asks first, then downloads the one `.msi` attached to the GitHub release
`v<version>` of this repository and runs it only when its SHA-256 matches the digest GitHub shows for that file.
When the release has no digest, or anything fails, the app keeps running and offers to open the release page.
Network calls time out after 10 seconds, and the download window closes with Esc or Alt+F4.

To publish an update: set the same version in `AssemblyInfo.vb`, the `.vbproj` and the setup project,
build the MSI, create the release `v<version>` with the MSI as its only `.msi` asset, then update `ver/Toukyuu Block`.

## BUILD
- App: `msbuild "TouKyuu Block\TouKyuu Block.vbproj" /p:Configuration=Release` (.NET Framework 4.8.1).
- Tests: `dotnet test "TouKyuu Block.Tests\TouKyuu Block.Tests.vbproj"`.
- Installer: build `TouKyuu Block Setup` in Visual Studio with the Installer Projects extension.
- CI builds the app and runs the tests on every pull request.
