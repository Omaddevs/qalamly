// Pieces of the support page that are the same in every language of landing/texts/.

const icon = '<svg><use href="#i-down"/></svg>';
const file = (href, name, label) => `<a class="btn btn-brand" href="${href}" download="${name}" style="color:var(--ink);margin:0">${icon}${label}</a>`;
export const manifests = (word, excel, ppt) => `<p style="display:flex;flex-wrap:wrap;gap:10px">${file("manifest.xml", "qalamly.xml", word)}${file("manifest-excel.xml", "qalamly-excel.xml", excel)}${file("manifest-powerpoint.xml", "qalamly-powerpoint.xml", ppt)}</p>`;

const out = (href, label) => `<a href="${href}" target="_blank" rel="noopener">${label}</a>`;
export const WORD_NEW = out("https://word.new", "<b>word.new</b>");
export const EXCEL_NEW = out("https://excel.new", "<b>excel.new</b>");
export const PPT_NEW = out("https://powerpoint.new", "<b>powerpoint.new</b>");
export const TG = out("https://t.me/omadbek_egamberdiyev", "Telegram");
export const tgButton = (label) => `<p><a class="tg" href="https://t.me/omadbek_egamberdiyev" target="_blank" rel="noopener" style="margin-top:4px"><span><svg><use href="#i-tg"/></svg></span>${label}</a></p>`;

const wef = (app) => `<code>~/Library/Containers/com.microsoft.${app}/Data/Documents/wef</code>`;
export const WEF_WORD = wef("Word");
export const WEF_EXCEL = wef("Excel");
export const WEF_PPT = wef("Powerpoint");
export const WIN_CACHE = "<code>%LOCALAPPDATA%\\Microsoft\\Office\\16.0\\Wef\\</code>";
export const MAC_CACHE = "<code>~/Library/Containers/com.microsoft.Word/Data/Library/Caches</code>";
export const WIN_FILE = '<a href="qalamly-windows.cmd" download><b>qalamly-windows.cmd</b></a>';
export const WIN_REMOVE = '<a href="qalamly-windows-remove.cmd" download>qalamly-windows-remove.cmd</a>';
export const CTRL_Z = "<kbd>Ctrl</kbd>+<kbd>Z</kbd>";
export const CMD_Z = "<kbd>⌘</kbd>+<kbd>Z</kbd>";
