export const formatDate = (isoString) => {
  if (!isoString) return "N/A";
  try {
    const date = new Date(isoString);
    const pad = (num) => String(num).padStart(2, "0");
    const day = pad(date.getDate());
    const month = pad(date.getMonth() + 1);
    const year = date.getFullYear();
    const hours = pad(date.getHours());
    const minutes = pad(date.getMinutes());
    const seconds = pad(date.getSeconds());
    return `${day}/${month}/${year} - ${hours}:${minutes}:${seconds}`;
  } catch (e) {
    return isoString;
  }
};

export const getMethodBadgeClass = (method) => {
  const methodMap = {
    'POST': 'method-post',
    'GET': 'method-get',
    'PUT': 'method-put',
    'DELETE': 'method-delete',
    'PATCH': 'method-patch'
  };
  return methodMap[method] || 'method-default';
};