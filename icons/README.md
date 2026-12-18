# Icon Resources

## Application Icon

The TabEx application icon (a folder stack with forward-navigation chevrons) is
drawn in one place, `tabexplorer/app_icon.py`, and used both at runtime and for
[TabEx.ico](TabEx.ico) (11 sizes, 16-256 px, covering every size Windows asks for
at 100%-250% scaling) and [TabEx.png](TabEx.png) (512 px). Small sizes use a
simplified, bolder drawing so the artwork fills the cell at every size.
[generate_icon.py](generate_icon.py) regenerates both from the repository root
(uses PyQt5, no Pillow needed):

```powershell
python icons/generate_icon.py
```

The build script uses `icons/TabEx.ico` for the EXE icon and bundles this
directory. No copy of the ICO is needed in the repository root.

## Toolbar Icons

SVG assets are unmodified Lucide icons from version 0.468.0:
https://github.com/lucide-icons/lucide/tree/0.468.0/icons

The upstream license is included in LICENSE. These assets are bundled with the
application and require no network access at runtime.

Git Bash, Command Prompt, Windows PowerShell and TortoiseGit use icons extracted
from their locally installed executables when available. Their artwork is not
redistributed here. The SVG files are used as distinct fallbacks if an executable
or its icon is unavailable. TortoiseGit Commit adds a small check badge to the
native icon to distinguish it from TortoiseGit Log.

The pinned-tab marker remains the original red pushpin (U+1F4CC).