/** 只有 Chrome 确认完成后才能显示保存路径。中断或超时都不能自动再下载一次。 */
export async function saveDocx({ url, filename }, downloads = chrome.downloads, timeout = 60_000) {
  const id = await downloads.download({ url, filename, saveAs: false, conflictAction: 'uniquify' });
  const deadline = Date.now() + timeout;
  for (;;) {
    const [item] = await downloads.search({ id });
    if (item?.state === 'complete') {
      return { ok: true, downloadId: id, path: item.filename ?? '' };
    }
    if (item?.state === 'interrupted') {
      throw new Error(item.error === 'USER_CANCELED' ? '已取消下载' : `下载中断（${item.error || '原因未知'}）`);
    }
    if (Date.now() >= deadline) throw new Error('尚未确认下载完成，请先检查浏览器下载列表，避免重复下载');
    await new Promise((resolve) => setTimeout(resolve, 250));
  }
}
