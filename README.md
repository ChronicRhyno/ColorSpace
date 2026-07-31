#$\color{#0E200F}{\text{C}}\color{#FF0000}{\text{ᴏ}}\color{#0E200F}{\text{ʟ}}\color{#00FF00}{\text{ᴏ}}\color{#0000FF}{\text{ʀ}}\colorbox{#0E200F}{\color{#FFFFFF}{\text{Sᴘᴀᴄᴇ}}}$

**ColorSpace is a framework for developing crypto-stego systems, ciphers, codec models, and other cool things like document provenance models.**

○	My life’s work involves increasing the positive impacts of existing text in human lives.
○	I call the art of doing so "ꜱᴄʀɪʙTᴏɢʀᴀᴘʜʏ."
●	CᴏʟᴏʀSᴘᴀᴄᴇ is the ultimate manifestation of that pursuit.

I developed two models as examples and proofs-of-concept: The *CᴏʟᴏʀSᴘᴀᴄᴇ Cᴀʟɪᴄᴏ Mᴏᴅᴇʟ* and the *CᴏʟᴏʀSᴘᴀᴄᴇ Cᴏᴀʟᴇꜱᴄᴇɴᴄᴇ Mᴏᴅᴇʟ*

You can apply these models manually using the tables in the PDF, but it's a lot more fun and easier using the VBA terminal.

**I hope you enjoy this fun new way of hiding up to 117 characters in a single space.**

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