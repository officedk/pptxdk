// Each consuming package checks these options against its own Vitest peer dependencies.
export default {
  resolve: { conditions: ["source"] },
  ssr: { resolve: { conditions: ["source"] } },
  test: {
    environment: "node",
    include: ["test/**/*.test.{ts,tsx}"],
  },
};
