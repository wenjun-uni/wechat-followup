# WeChat follow-up organizer

![WeChat Follow-up](showcase/cover.svg)

[简体中文](README.md) · [Architecture & roadmap · 中文](DEVELOPMENT.md) · [Checks](https://github.com/wenjun-uni/wechat-followup/actions/workflows/checks.yml) · [Releases](https://github.com/wenjun-uni/wechat-followup/releases)

Review duplicate rows, keep status notes and export a local spreadsheet. The app has no connection to WeChat and cannot send messages or friend requests.

## Try three rows

Download the repository, extract it and open `index.html` in a recent Chrome or Edge browser. Keep `app.js` and `xlsx.js` beside it. Paste these fictional records into the import box.

```csv
微信号,姓名,公司
demo_user_a,Sample A,Example
demo_user_a,Duplicate,Example
demo_user_b,Sample B,Example
```

Select **预览并去重**, check the column mapping, then choose **确认导入**. Expect two contacts. Change a status, undo it, add a note and export an Excel backup. Do not look up or contact the sample IDs.

## Data and portability

You can paste text or import an ordinary XLSX, CSV or TXT file. Provide a WeChat ID or phone number. Confirm identities and consent yourself. Use **勿打扰** for people who decline contact.

Browser storage is unencrypted and tied to the current environment. Export before moving the page or clearing browser data. Keep backups private. To produce a portable page with the scripts embedded, run `python3 build.py` with Python 3.9 or later. The resulting `dist/index.html` excludes saved contacts.

## Related projects

[Contact Sheet Review](https://github.com/wenjun-uni/contact-sheet-review) · [Xunmao](https://github.com/wenjun-uni/xunmao) · [All projects](https://github.com/wenjun-uni/wenjun-uni)

## License

[MIT](LICENSE) applies to the original code contributed here. Upstream code, third-party data, assets and trademarks retain their own terms.
