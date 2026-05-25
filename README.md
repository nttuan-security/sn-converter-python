# SN Converter — Python Desktop App

Desktop app convert SN files (Excel / CSV / TSV / TXT) → CSV chuẩn cho WebNow Warranty plugin. Built with Python + Tkinter, cross-platform.

## Tải bản build sẵn

➡️ Xem [Releases](https://github.com/nttuan-security/sn-converter-python/releases)

- **Windows**: `SN-Converter.exe` — double-click chạy, không cần install
- **macOS**: `SN-Converter-1.0.0.dmg` — mở .dmg, drag vào Applications

## Tính năng

- Drop / chọn file: Excel, CSV, TSV, TXT
- Auto-detect cột Serial / SKU / Date / MFG
- Excel multi-group layout
- 2 mode MFG: **lấy từ file** hoặc **tự nhập cho cả lô**
- Convert + Refresh button rõ ràng
- Lưu CSV / Copy clipboard
- Lịch sử 20 lần convert gần nhất (lưu local trong `~/.sn_converter/history.json`)

## Build từ source

### Yêu cầu

- Python 3.10+
- `pip install -r requirements.txt`
- `pip install pyinstaller`

### Windows

```cmd
python -m PyInstaller build.spec
:: Output: dist\SN-Converter.exe (single file ~36MB)
```

### macOS

```bash
python -m PyInstaller build.spec
# Output: dist/SN Converter.app

# Đóng gói .dmg:
mkdir -p dist/dmg-root
cp -R "dist/SN Converter.app" dist/dmg-root/
ln -s /Applications dist/dmg-root/Applications
hdiutil create -volname "SN Converter" -srcfolder dist/dmg-root \
  -ov -format UDZO dist/SN-Converter-1.0.0.dmg
```

### Dev mode

```bash
pip install -r requirements.txt
python sn_converter.py
```

## License

MIT
