// Each consuming package checks these options against its own Vitest peer dependencies.
export default {
  test: {
    environment: "node",
    include: ["test/**/*.test.{ts,tsx}"],
  },
};
