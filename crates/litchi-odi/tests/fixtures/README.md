# ODI fixture provenance

| Fixture | Source | License |
| --- | --- | --- |
| `odf-1.4-normative-synthetic.fodi` | Hand-authored from the ODF 1.4 image-document grammar; no native producer | Apache-2.0 (this repository) |
| `odfdom-0.13.0-original.odi` | Generated locally with ODF Toolkit ODFDOM 0.13.0 (`org.odftoolkit:odfdom-java:0.13.0`, jar SHA-256 `c98c13fabb2ee67afd89d63177bdfbfc8304962f7ee9b7527d62cbe2000b4a5b`) via `OdfImageDocument.newImageDocument()` | Apache-2.0 (this repository) |
| `odfdom-0.13.0-changed.odi` | Generated locally with the same ODFDOM release: the original reloaded, only the frame's `draw:name` changed, then saved | Apache-2.0 (this repository) |
| `odfdom-0.13.0-generate.jsh` | JShell script that produced both `.odi` files | Apache-2.0 (this repository) |

ODFDOM itself is Apache-2.0. ZIP timestamps mean re-running the script does not
reproduce the archives byte for byte.
