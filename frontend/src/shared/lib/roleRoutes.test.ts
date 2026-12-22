import { describe, expect, it } from "vitest";

import { canAccessRoute, defaultRouteForRole } from "./roleRoutes";

describe("defaultRouteForRole", () => {
  it("sends production users to /production", () => {
    expect(defaultRouteForRole("production")).toBe("/production");
  });

  it("sends admin and manager users to /new", () => {
    expect(defaultRouteForRole("admin")).toBe("/new");
    expect(defaultRouteForRole("manager")).toBe("/new");
  });

  it("sends logistics users to /logistics", () => {
    expect(defaultRouteForRole("logistics")).toBe("/logistics");
  });

  it("sends accountant users to /gsm", () => {
    expect(defaultRouteForRole("accountant")).toBe("/gsm");
  });

  it("sends economist users to /prices", () => {
    expect(defaultRouteForRole("economist")).toBe("/prices");
  });

  it("falls back to /new for unknown roles", () => {
    expect(defaultRouteForRole(undefined)).toBe("/new");
    expect(defaultRouteForRole("guest")).toBe("/new");
  });
});

describe("canAccessRoute", () => {
  it("allows admin to access all guarded routes", () => {
    expect(canAccessRoute("admin", "/new")).toBe(true);
    expect(canAccessRoute("admin", "/archive")).toBe(true);
    expect(canAccessRoute("admin", "/production")).toBe(true);
  });

  it("allows manager only on commercial routes", () => {
    expect(canAccessRoute("manager", "/new")).toBe(true);
    expect(canAccessRoute("manager", "/archive")).toBe(true);
    expect(canAccessRoute("manager", "/production")).toBe(false);
  });

  it("allows production only on production route", () => {
    expect(canAccessRoute("production", "/new")).toBe(false);
    expect(canAccessRoute("production", "/archive")).toBe(false);
    expect(canAccessRoute("production", "/production")).toBe(true);
  });

  it("denies unknown and missing roles on guarded routes", () => {
    expect(canAccessRoute(undefined, "/new")).toBe(false);
    expect(canAccessRoute("guest", "/archive")).toBe(false);
    expect(canAccessRoute("guest", "/production")).toBe(false);
  });

  it("allows admin and logistics on logistics routes", () => {
    expect(canAccessRoute("admin", "/logistics")).toBe(true);
    expect(canAccessRoute("logistics", "/logistics")).toBe(true);
    expect(canAccessRoute("logistics", "/logistics/carriers")).toBe(true);
  });

  it("denies manager and production on logistics routes", () => {
    expect(canAccessRoute("manager", "/logistics")).toBe(false);
    expect(canAccessRoute("production", "/logistics")).toBe(false);
    expect(canAccessRoute("manager", "/logistics/carriers")).toBe(false);
    expect(canAccessRoute(undefined, "/logistics")).toBe(false);
  });

  it("allows admin and accountant on gsm route", () => {
    expect(canAccessRoute("admin", "/gsm")).toBe(true);
    expect(canAccessRoute("accountant", "/gsm")).toBe(true);
  });

  it("denies manager, production and logistics on gsm route", () => {
    expect(canAccessRoute("manager", "/gsm")).toBe(false);
    expect(canAccessRoute("production", "/gsm")).toBe(false);
    expect(canAccessRoute("logistics", "/gsm")).toBe(false);
    expect(canAccessRoute(undefined, "/gsm")).toBe(false);
  });

  it("allows admin and economist on prices route", () => {
    expect(canAccessRoute("admin", "/prices")).toBe(true);
    expect(canAccessRoute("economist", "/prices")).toBe(true);
  });

  it("denies manager, accountant and production on prices route", () => {
    expect(canAccessRoute("manager", "/prices")).toBe(false);
    expect(canAccessRoute("accountant", "/prices")).toBe(false);
    expect(canAccessRoute("production", "/prices")).toBe(false);
    expect(canAccessRoute("economist", "/new")).toBe(false);
    expect(canAccessRoute("economist", "/gsm")).toBe(false);
    expect(canAccessRoute(undefined, "/prices")).toBe(false);
  });

  it("normalizes paths without a leading slash", () => {
    expect(canAccessRoute("manager", "new")).toBe(true);
    expect(canAccessRoute("production", "production")).toBe(true);
    expect(canAccessRoute("manager", "production")).toBe(false);
  });

  it("allows any role on unguarded paths", () => {
    expect(canAccessRoute("production", "/login")).toBe(true);
    expect(canAccessRoute(undefined, "/unknown")).toBe(true);
  });

  it("allows admin and manager on balcony card routes including nested ids", () => {
    expect(canAccessRoute("admin", "/balcony-cards")).toBe(true);
    expect(canAccessRoute("manager", "/balcony-cards")).toBe(true);
    expect(canAccessRoute("admin", "/balcony-cards/1")).toBe(true);
    expect(canAccessRoute("manager", "/balcony-cards/12")).toBe(true);
  });

  it("denies production and other roles on balcony card routes", () => {
    expect(canAccessRoute("production", "/balcony-cards")).toBe(false);
    expect(canAccessRoute("production", "/balcony-cards/1")).toBe(false);
    expect(canAccessRoute("logistics", "/balcony-cards/1")).toBe(false);
    expect(canAccessRoute("accountant", "/balcony-cards")).toBe(false);
    expect(canAccessRoute("economist", "/balcony-cards/3")).toBe(false);
    expect(canAccessRoute(undefined, "/balcony-cards/1")).toBe(false);
  });
});
