// Туузан дээрх «Хөрвүүлэх» товч (ExecuteFunction).
function openNotice(kind, n) {
  const url = new URL('notice.html', location.href);
  url.searchParams.set('k', kind);
  if (n != null) url.searchParams.set('n', n);
  Office.context.ui.displayDialogAsync(url.href, { height: 38, width: 30, displayInIframe: true }, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) return;
    const dlg = res.value;
    dlg.addEventHandler(Office.EventType.DialogMessageReceived, () => dlg.close());
  });
}

async function convertSelection(event) {
  try {
    const r = await MBApp.convertSelection(false);
    if (r.locked) openNotice(r.status.state);
    else if (r.empty) openNotice('empty');
    else if (r.tooBig) openNotice('toobig');
    else if (!r.changed) openNotice('nothing');
  } catch (e) {
    openNotice('error', String(e && e.message || e).slice(0, 200));
  }
  event.completed();
}

Office.onReady(() => {
  Office.actions.associate('convertSelection', convertSelection);
});
