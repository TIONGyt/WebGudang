export const DEFAULT_PAGE_SIZE = 50;

export interface PaginationMeta {
  page: number;
  pageSize: number;
  totalCount: number;
  totalPages: number;
  offset: number;
  startRow: number;
  endRow: number;
  baseUrl: string;
  pageParam: string;
}

export function buildQueryBaseUrl(
  pathname: string,
  params: Record<string, string | number | boolean | undefined | null>
): string {
  const qs = new URLSearchParams();
  for (const [key, val] of Object.entries(params)) {
    if (val === undefined || val === null || val === '' || val === false) continue;
    qs.set(key, String(val));
  }
  const str = qs.toString();
  return str ? `${pathname}?${str}` : pathname;
}

export function buildPagination(
  totalCount: number,
  rawPage: unknown,
  baseUrl: string,
  pageParam = 'page',
  pageSize = DEFAULT_PAGE_SIZE
): PaginationMeta {
  const safeTotal = Math.max(0, Math.floor(Number(totalCount) || 0));
  const safeSize = Math.max(1, Math.floor(Number(pageSize) || DEFAULT_PAGE_SIZE));
  const totalPages = Math.max(1, Math.ceil(safeTotal / safeSize));
  const parsed = Number(rawPage);
  const page = Number.isFinite(parsed) && parsed >= 1 ? Math.min(totalPages, Math.floor(parsed)) : 1;
  const offset = (page - 1) * safeSize;
  const startRow = safeTotal === 0 ? 0 : offset + 1;
  const endRow = Math.min(safeTotal, offset + safeSize);

  return {
    page,
    pageSize: safeSize,
    totalCount: safeTotal,
    totalPages,
    offset,
    startRow,
    endRow,
    baseUrl,
    pageParam,
  };
}

export function paginateArray<T>(
  items: T[],
  rawPage: unknown,
  baseUrl: string,
  pageParam = 'page',
  pageSize = DEFAULT_PAGE_SIZE
): { rows: T[]; pagination: PaginationMeta } {
  const pagination = buildPagination(items.length, rawPage, baseUrl, pageParam, pageSize);
  const rows = items.slice(pagination.offset, pagination.offset + pagination.pageSize);
  return { rows, pagination };
}
