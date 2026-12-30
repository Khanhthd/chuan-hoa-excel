import { useQueryClient } from "@tanstack/react-query";

/** Every screen that shows catalogs or uses them for cleaning. */
export function useRefreshCatalogs() {
  const queryClient = useQueryClient();
  return () =>
    Promise.all(
      ["datasets", "catalogs", "catalog-items", "catalog-lookups", "catalog-history"].map((key) =>
        queryClient.invalidateQueries({ queryKey: [key] }),
      ),
    );
}
