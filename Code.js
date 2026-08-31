function doGet(e) {
  const html = HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('POSPQ - Manager')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  return html;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}