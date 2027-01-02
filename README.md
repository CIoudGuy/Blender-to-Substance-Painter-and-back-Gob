# Blender to Substance Painter (and back) GoB

Send meshes from Blender to Substance 3D Painter and bring textures, skins, and meshes right back.

Updates are hosted at https://files.devalt.cloud/blender-to-substance-painter-and-back-gob (current version: `1.2.1`). Download `gob_blender_1.2.1.zip` and `gob_sp_1.2.1.zip` from this repo or from [Releases](https://github.com/CIoudGuy/Blender-to-Substance-Painter-and-back-Gob/releases/latest).

> **Keep both plugins matched**
> Install **both** the Blender add-on and Substance Painter plugin on the same version (`1.2.1` on both sides).

---

## Features
- **Multi-model isolation:** Export by scope (`Visible`, `Collection`, `Selected`, `Scene`) with separate `.spp` files per model.
- **Auto bake routing:** Pairs low-poly, high-poly, and cage meshes straight into Painter's baker.
- **Flexible texture return:** Per-set and per-map export overrides, saved presets, UDIM tiles, and skin variants.
- **Auto shader setup:** Builds and updates Blender Principled BSDF materials automatically on import.

| Platform | Blender | Substance 3D Painter |
| --- | --- | --- |
| Windows 11 *(macOS & Linux untested)* | `4.2` to `5.3.1` | `12.1.5` to `12.2.1` |

Please report any bugs you run into via [Issues](https://github.com/CIoudGuy/Blender-to-Substance-Painter-and-back-Gob/issues).

---

## Install

### Blender
1. Open `Edit > Preferences > Add-ons > Install from Disk`.
2. Select `gob_blender_1.2.1.zip` and enable **GoB SP Bridge**.

### Substance 3D Painter
1. Open `Python > Plugins Folder`.
2. Unzip `gob_sp_1.2.1.zip` so the `gob_sp` folder sits directly inside it.
3. Click `Python > Reload Plugins Folder` and enable `gob_sp` under the `Python` menu.

### Updating
Install the new zip for **both** Blender and Substance Painter. If updating from `1.0.0`, restart Blender and re-enable **GoB SP Bridge** in Preferences.

---

## Troubleshooting

> **A menu appeared on the side in Substance Painter. How do I hide it?**
> Go to `Window > Toolbars` and disable **Plugins**.

![Hide Plugins toolbar in Substance Painter](images/disable-plugins-toolbar.webp)

> **Installing gives `[WinError 2] ... addons\gob_bl.py`**
> Close Blender completely, reopen it, and re-enable **GoB SP Bridge** under `Edit > Preferences > Add-ons` (reinstall `gob_blender_1.2.1.zip` if needed). Nothing needs to be deleted by hand.
