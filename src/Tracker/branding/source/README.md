# Tracker icon source

The selected design is a true 3D scene: orange top book, smaller teal middle book, navy bottom book, and a polished rounded rectangular inspection tool revealing paired page connections. Covers, page blocks, six paper layers, pipe paths, frame and handle are triangle meshes. One fixed orthographic camera and one depth buffer preserve the book geometry; only the connection layer is masked by the opening. There is no refractive lens.

`TrackerIconScene.cs` contains the complete geometry, materials, studio lighting, soft shadow map, PNG renderer and OBJ/MTL export. It is a development asset and is excluded from the Tracker application build. The portable application embeds only the finished ICO and requires no renderer or icon folder.

Regenerate from `src/Tracker` with PowerShell 7 on Windows:

```powershell
pwsh -File .\branding\Draw-TrackerIcon.ps1
```

Outputs: `branding/Tracker.ico`, `branding/Tracker.png`, `branding/Tracker-preview.png`, and the final 3D render/model under `branding/rendered`. Finished ICO/PNG copies are also placed in `icons/`. `-SkipRender` repackages the existing render. All executable icon sizes (16, 20, 24, 32, 48, 64, 128, 256) preserve the artwork proportions.

`AlternativeBookIcon.ps1` retains the original upright-book alternative's drawing functions. Its approved `icons/a.ico` and `icons/a.png` are intentionally retained. The original `K.bmp` and `LK.bmp` remain embedded tree assets.
