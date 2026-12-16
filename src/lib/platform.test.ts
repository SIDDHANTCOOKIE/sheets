import { describe, expect, it } from "vitest";
import { routeOfAppLink } from "./platform";

describe("links the desktop app opens", () => {
  it("maps formstr-sheets:// and the public site to routes", () => {
    expect(routeOfAppLink("formstr-sheets://s/naddr1abc#nkeys=xyz")).toBe("/s/naddr1abc#nkeys=xyz");
    expect(routeOfAppLink("formstr-sheets://s/naddr1abc?x=1#nkeys=xyz")).toBe("/s/naddr1abc?x=1#nkeys=xyz");
    expect(routeOfAppLink("https://sheets.formstr.app/s/naddr1abc#nkeys=xyz")).toBe("/s/naddr1abc#nkeys=xyz");
  });

  it("leaves every other link to the browser", () => {
    expect(routeOfAppLink("https://example.com/s/naddr1abc")).toBeNull();
    expect(routeOfAppLink("https://sheets.formstr.app.evil.com/s/x")).toBeNull();
    expect(routeOfAppLink("not a url")).toBeNull();
  });
});
