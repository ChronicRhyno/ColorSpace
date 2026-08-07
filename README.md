# CᴏʟᴏʀSᴘᴀᴄᴇ
[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.21840969.svg)](https://doi.org/10.5281/zenodo.21840969)

**CᴏʟᴏʀSᴘᴀᴄᴇ** is a framework for developing crypto-steganography systems, ciphers, and document provenance models. As the logical progression of concrete poetry, it involves moving beyond visible text to hide text in the empty spaces of a document.

**What it does:**
The spaces in rich-text documents have formatting properties like font colors and text gradients, even though they are invisible to the reader. CᴏʟᴏʀSᴘᴀᴄᴇ involves translating messages into color values and applying them to the spaces between visible words, leaving the original document visibly unchanged.

I developed the **Coalescence Model** as a proof-of-concept that enables users to compress and hide up to 117 characters inside a *single* invisible space.
You can explore the manual mechanics in the [CᴏʟᴏʀSᴘᴀᴄᴇ whitepaper](ColorSpace.pdf), but it is much faster to use the included VBA terminal that automates the Coalescence model. I built it in VBA because it’s the only programming language I know, but the framework should be useable in other languages.

![ColorSpace VBA Terminal Preview](vba/ColorSpaceVBAterminal_screenshot.png)

---

## 🛠️ Quick Setup: Word UserForm & Launcher Macro

### 1. Enable Developer Tab
* **File** → **Options** → **Customize Ribbon** → Check **Developer** → **OK**.

### 2. Import Files (`ColorSpaceVBAterminal.frm`, `ColorSpaceVBAterminal.frx`, & `ActivateColorSpace.bas`)
> **Note:** Ensure that both `ColorSpaceVBAterminal.frm` and its binary companion file `ColorSpaceVBAterminal.frx` are kept in the same folder before importing. VBA will automatically reference the `.frx` file when you import the `.frm` file.

1. Press `Alt` + `F11` in Word to open the VBA editor.
2. Go to **File** → **Import File...** (or press `Ctrl` + `M`).
3. Select and import your **`ColorSpaceVBAterminal.frm`** file (the `ColorSpaceVBAterminal.frx` file will load automatically).
4. Go to **File** → **Import File...** again.
5. Select and import your **`ActivateColorSpace.bas`** file (the launcher macro).
6. Save (`Ctrl` + `S`) and close the VBA window.

### 3. Add Quick Access Button
1. Go to **File** → **Options** → **Quick Access Toolbar**.
2. Change *Choose commands from* to **Macros**.
3. Select the launcher macro (`ActivateColorSpace`) → Click **Add >>**.
4. *(Optional)* Click **Modify...** to give your button a custom icon and display name, then click **OK**.
---

## Trademark & Attribution Policy

I encourage you to use this framework to build, test, and distribute your own tools and models. However, to prevent user confusion regarding official support or hosting, you must follow these guidelines:

1. **Required Attribution:** Any public software or derivative work relying on this framework must include one of the following notices in its documentation or README:
Unicode: 	*"Built using CᴏʟᴏʀSᴘᴀᴄᴇ v1.0 by CʜʀᴏɴɪᴄRʜʏɴᴏ."*
Plain Text:	*"Built using ColorSpace v1.0 by ChronicRhyno."*

2. **No False Endorsement:** You may use the name to truthfully state compatibility or derivation, but you may not use my username or brand in a way that implies official endorsement or sponsorship.

The name **CʜʀᴏɴɪᴄRʜʏɴᴏ** and **CᴏʟᴏʀSᴘᴀᴄᴇ** are trademarks of CʜʀᴏɴɪᴄRʜʏɴᴏ. 

**Styling Note:** I prefer my username to be displayed in 'CʜʀᴏɴɪᴄRʜʏɴᴏ case' (PascalCase with small caps). Yes, there's a [VBA and Excel case formatter](https://github.com/ChronicRhyno/vba-coding-case-formatter) for that.

---

## License

This project uses dual licensing:

* **Code ([`ActivateColorSpace.bas`](vba/ActivateColorSpace.bas), [`ColorSpaceVBAterminal.frm`](vba/ColorSpaceVBAterminal.frm), and [`ColorSpaceVBAterminal.frx`](vba/ColorSpaceVBAterminal.frx)):** Licensed under the [GNU General Public License v3.0](LICENSE) — free to use, modify, and distribute.
* **Whitepaper ([`ColorSpace.pdf`](ColorSpace.pdf)):** Licensed under [Creative Commons Attribution-NoDerivatives 4.0 International (CC BY-ND 4.0)](https://creativecommons.org/licenses/by-nd/4.0/) — free to share and redistribute as long as it remains unedited and credited to **CʜʀᴏɴɪᴄRʜʏɴᴏ**.

---

If this project added some fun and color to your life, consider tossing a coffee my way to support ongoing development!

[![Support me on Ko-fi](https://ko-fi.com/img/githubbutton_sm.svg)](https://ko-fi.com/silvercalligrapher)

---

## Citation

If you use CᴏʟᴏʀSᴘᴀᴄᴇ or the Calico or Coalescence model in your research, please cite the whitepaper:

CʜʀᴏɴɪᴄRʜʏɴᴏ. (2026). *ColorSpace: A framework for developing cryptostego systems*. Zenodo. https://doi.org/10.5281/zenodo.21840969

```bibtex
@techreport{chronicrhyno_2026_21840969,
  author      = {CʜʀᴏɴɪᴄRʜʏɴᴏ},
  title       = {{ColorSpace: A Framework for Developing CryptoStego Systems}},
  institution = {Zenodo},
  year        = {2026},
  type        = {Whitepaper},
  doi         = {10.5281/zenodo.21840969},
  url         = {[https://doi.org/10.5281/zenodo.21840969](https://doi.org/10.5281/zenodo.21840969)}
}
