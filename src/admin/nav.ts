// Moving between admin pages: the page lives in the URL hash.

export const openUser = (id: string) => {
  window.location.hash = `users/${encodeURIComponent(id)}`;
};

/** Open the users list with this filter selected. */
export const openUsers = (filter: string) => {
  sessionStorage.setItem("qalamly.admin.filter", filter);
  window.location.hash = "users";
};

/** Open the support conversation with this account. */
export const openSupport = (userId: string) => {
  window.location.hash = `support/${encodeURIComponent(userId)}`;
};

/** Open the notifications page with a personal notification to this account ready to write. */
export const notifyUser = (user: { id: string; name: string | null; email: string | null; phone: string | null }) => {
  sessionStorage.setItem("qalamly.admin.noteTo", JSON.stringify(user));
  window.location.hash = "notifications";
};
