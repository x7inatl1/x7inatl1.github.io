# Bilingual Personal Profile

## How to update content

1. Edit `/Users/ADMIN/Documents/New project/content.xlsx`.
2. Run:

```bash
python3 scripts/sync_excel.py
```

3. Open `/Users/ADMIN/Documents/New project/index.html` in a browser.

## Notes

- The page supports Chinese and English switching.
- Edit the `ui_text` sheet to change page titles, labels, button text, and other fixed copy.
- Replace the `photo` field in the `profile` sheet with your own image path, for example `assets/my-photo.jpg`.
- If you want, you can place your own photo in `/Users/ADMIN/Documents/New project/assets/` and update the Excel file.
