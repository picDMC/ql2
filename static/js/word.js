// Xuất biên bản ra file Microsoft Word: dựng HTML chuẩn Word (.doc) từ đúng nội dung dùng để in, mở được bằng Word và LibreOffice.
// Không cần máy chủ nên dùng được cả ở chế độ dùng thử. Muốn .docx: mở file trong Word rồi Lưu thành .docx.
(function () {
  const CSS = `
@page WordSection1 { size: 21cm 29.7cm; margin: 2cm 1.5cm 2cm 2.5cm; mso-page-orientation: portrait; }
div.WordSection1 { page: WordSection1; }
body { font-family: "Times New Roman", serif; font-size: 13pt; line-height: 1.3; }
p { margin: 3pt 0; }
h1 { text-align: center; font-size: 15pt; margin: 10pt 0 4pt; }
.center { text-align: center; } .right { text-align: right; } .qh { text-align: center; }
ul { margin: 3pt 0 3pt 18pt; }
.party { margin-top: 6pt; } .person { margin: 2pt 0 2pt 24pt; }
table { border-collapse: collapse; }
table.grid { width: 100%; font-size: 12pt; margin: 4pt 0; }
table.grid th, table.grid td { border: 1px solid #000; padding: 2pt 4pt; vertical-align: top; text-align: left; }
table.sign { width: 100%; margin-top: 12pt; }
table.sign td { text-align: center; vertical-align: top; padding: 3pt; }
.space { height: 56pt; } .cap { margin-top: 8pt; }
p.fit { margin: 1.5pt 0; line-height: 1.15; } p.fit-person { margin: 1pt 0 1pt 24pt; line-height: 1.15; }
`;
  function build(sheetsHtml) {
    const box = document.createElement('div'); box.innerHTML = sheetsHtml;
    box.querySelectorAll('table.grid').forEach((t) => { t.setAttribute('border', '1'); t.setAttribute('cellspacing', '0'); t.setAttribute('cellpadding', '4'); t.setAttribute('width', '100%'); });
    box.querySelectorAll('table.grid.stt').forEach((t) => t.querySelectorAll('tr').forEach((r) => { const c = r.children[0]; if (c) { c.setAttribute('width', '48'); c.style.width = '1.3cm'; c.style.textAlign = 'center'; } }));
    box.querySelectorAll('table.sign').forEach((t) => { t.setAttribute('border', '0'); t.setAttribute('cellspacing', '0'); t.setAttribute('width', '100%'); });
    box.querySelectorAll('.doc-BBNT-CV li').forEach((x) => { x.innerHTML = `<p>${x.innerHTML}</p>`; });
    box.querySelectorAll('.doc-BBNT-CV p:not([class]), .doc-BBNT-CV p.party, .doc-BBNT-CV p.person').forEach((p) => { p.className = p.className === 'person' ? 'fit-person' : 'fit'; });   // biên bản công việc nhiều mục: giãn dòng gọn để vừa một trang
    box.querySelectorAll('.doc-BBNT-CV table.sign').forEach((t) => { for (let p = t.previousElementSibling, i = 0; p && i < 3; p = p.previousElementSibling, i++) p.style.pageBreakAfter = 'avoid'; t.querySelectorAll('tr').forEach((r) => { r.style.pageBreakInside = 'avoid'; }); });   // không để riêng chữ ký sang trang sau
    const parts = [...box.querySelectorAll('section.sheet')].map((s) => `<div class="sheet">${s.innerHTML}</div>`);
    const brk = '<br clear="all" style="page-break-before:always; mso-break-type:page-break">';
    return `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="utf-8"><title>Hồ sơ chất lượng</title>
<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:Zoom>100</w:Zoom></w:WordDocument></xml><![endif]-->
<style>${CSS}</style></head><body><div class="WordSection1">${parts.join(brk)}</div></body></html>`;
  }
  function save(sheetsHtml, filename) {
    const blob = new Blob(['\ufeff', build(sheetsHtml)], { type: 'application/msword' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename;
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  }
  // Giữ n biên bản đầu (mỗi biên bản có thể dài nhiều trang). n rỗng = không giới hạn.
  function limit(sheetsHtml, n) {
    const box = document.createElement('div'); box.innerHTML = sheetsHtml;
    const all = [...box.querySelectorAll('section.sheet')], cut = !!n && all.length > n;
    if (cut) all.slice(n).forEach((s) => s.remove());
    return { html: cut ? box.innerHTML : sheetsHtml, total: all.length, cut };
  }
  window.QLWord = { build, save, limit };
})();
