// Moving between admin pages: the page lives in the URL hash.

export const openUser = (id: string) => {
  window.location.hash = `users/${encodeURIComponent(id)}`;
};

/** Open the users list with this filter selected. */
export const openUsers = (filter: string) => {
  sessionStorage.setItem("qalamly.admin.filter", filter);
  window.location.hash = "users";
};
