import { afterEach, expect, it, vi } from "vitest";
import sample from "../public/sample.json";

afterEach(() => {
  vi.unstubAllGlobals();
  vi.resetModules();
});

async function openApp(
  load,
  verify = () =>
    Response.json({
      ok: true,
      verification: { formulaCount: 0, errors: [], assertions: [] },
      creditsCharged: 0,
    }),
) {
  const element = () => ({
    value: "",
    disabled: false,
    children: [],
    append(node) {
      this.children.push(node);
    },
    replaceChildren() {
      this.children = [];
    },
  });
  const nodes = {};
  const $ = (selector) => (nodes[selector] ??= element());
  vi.stubGlobal("document", {
    querySelector: $,
    querySelectorAll: (selector) =>
      selector.startsWith("#workbench")
        ? ["#sample", "#spec", "#verify"].map($)
        : [],
    createElement: element,
  });
  vi.stubGlobal("localStorage", { getItem() {}, setItem() {} });
  const request = vi.fn(verify);
  vi.stubGlobal("fetch", async (url, options) => {
    if (url === "/sample.json") return load();
    if (url === "/api/v1/credits/balance") return Response.json({});
    return request(options);
  });
  await import("../public/app.js");
  await new Promise((resolve) => setTimeout(resolve, 0));
  return { $, request };
}

const offline =
  "Sample unavailable offline — paste your JSON spec or click Sample to retry.";

it.each([
  ["network failure", () => Promise.reject(new TypeError("Failed to fetch"))],
  ["abort", () => Promise.reject(new DOMException("Aborted", "AbortError"))],
  ["HTTP failure", () => Response.json(sample, { status: 503 })],
  ["invalid JSON", () => new Response("<html>")],
  ["empty spec", () => Response.json({})],
])(
  "allows retry after sample %s and verifies only valid samples",
  async (_, fail) => {
    const load = vi.fn(fail);
    const { $, request } = await openApp(load);
    await vi.waitFor(() => expect($("#status").textContent).toBe(offline));
    expect($("#sample").disabled).toBe(false);
    $("#spec").value = "draft";
    await $("#sample").onclick();
    expect($("#spec").value).toBe("draft");
    expect(request).not.toHaveBeenCalled();
    load.mockImplementation(() => Response.json(sample));
    await $("#sample").onclick();
    expect(JSON.parse($("#spec").value)).toEqual(sample);
    expect(request.mock.calls[0][0].headers["X-ClearSheet-Sample"]).toBe("1");
    expect($("#state").textContent).toBe("✓ Verified");
    expect($("#sample").disabled).toBe(false);
  },
);

it.each([
  [502, "<html>", "Request failed (HTTP 502)"],
  [503, "", "Request failed (HTTP 503)"],
  [400, '{"error":"Bad spec"}', "Bad spec"],
  [200, "oops", "Invalid JSON response from server."],
  [200, "", "Invalid JSON response from server."],
])(
  "handles HTTP %i body %j and restores controls",
  async (status, body, message) => {
    const { $, request } = await openApp(
      () => Response.json(sample),
      () => new Response(body, { status }),
    );
    $("#spec").value = "{}";
    await $("#verify").onclick();
    expect(
      request.mock.calls[0][0].headers["X-ClearSheet-Sample"],
    ).toBeUndefined();
    expect($("#output").children[0].textContent).toBe(message);
    expect($("#spec").disabled).toBe(false);
    expect($("#verify").disabled).toBe(false);
  },
);

it.each([true, false])(
  "keeps Sample disabled until both requests finish (sample first %s)",
  async (first) => {
    const load = Promise.withResolvers();
    const verify = Promise.withResolvers();
    const { $, request } = await openApp(
      () => load.promise,
      () => verify.promise,
    );
    $("#spec").value = "{}";
    const running = $("#verify").onclick();
    expect(
      request.mock.calls[0][0].headers["X-ClearSheet-Sample"],
    ).toBeUndefined();
    async function finishSample() {
      load.resolve(Response.json(sample));
      await new Promise((resolve) => setTimeout(resolve, 0));
      await vi.waitFor(() => expect($("#lines").textContent).toBe("1"));
    }
    if (first) await finishSample();
    else {
      verify.resolve(new Response("", { status: 502 }));
      await running;
    }
    expect($("#sample").disabled).toBe(true);
    if (!first) await finishSample();
    else {
      verify.resolve(new Response("", { status: 502 }));
      await running;
    }
    expect($("#sample").disabled).toBe(false);
    expect($("#spec").value).toBe("{}");
  },
);

it("flags the preloaded workbook through formatting but not after editing", async () => {
  const { $, request } = await openApp(() => Response.json(sample));
  $("#format").onclick();
  await $("#compile").onclick();
  expect(request.mock.calls[0][0].headers["X-ClearSheet-Sample"]).toBe("1");
  $("#spec").value = $("#spec").value.replace("42000", "45000");
  await $("#compile").onclick();
  expect(request.mock.calls[1][0].headers).not.toHaveProperty(
    "X-ClearSheet-Sample",
  );
});

it("verifies and compiles imported data without the sample flag even for identical workbooks", async () => {
  const workbook = {
    sheets: [{ name: "Data", header: true, rows: [["Name"], ["Tea"]] }],
  };
  const { $, request } = await openApp(() => Response.json(workbook));
  $("#import-dialog").close = vi.fn();
  $("#paste").value = "Name\nTea";
  await $("#import-form").onsubmit({ preventDefault() {} });
  expect($("#state").textContent).toBe("✓ Verified");
  expect(JSON.parse($("#spec").value)).toEqual(workbook);
  await $("#compile").onclick();
  expect(request).toHaveBeenCalledTimes(2);
  for (const [options] of request.mock.calls)
    expect(options.headers).not.toHaveProperty("X-ClearSheet-Sample");
  await $("#sample").onclick();
  expect(request.mock.calls[2][0].headers["X-ClearSheet-Sample"]).toBe("1");
});
