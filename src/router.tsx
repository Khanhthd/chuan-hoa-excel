import { QueryClient } from "@tanstack/react-query";
import { createHashHistory, createRouter } from "@tanstack/react-router";
import { routeTree } from "./routeTree.gen";

// Data is on this computer, so queries must also run without a network connection.
const queryClient = new QueryClient({
  defaultOptions: { queries: { networkMode: "always", retry: false } },
});

export const router = createRouter({
  routeTree,
  context: { queryClient },
  // GitHub Pages only serves files; a path after "#" never reaches it, so reloading works.
  history: createHashHistory(),
  scrollRestoration: true,
  defaultPreloadStaleTime: 0,
});

declare module "@tanstack/react-router" {
  interface Register {
    router: typeof router;
  }
}
