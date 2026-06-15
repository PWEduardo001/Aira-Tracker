// A tiny pattern router (method + "/path/:param") with no dependencies.
// Handlers receive a `ctx` object and either return a value (-> 200 JSON),
// return a Reply (for custom status), or throw an ApiError.

export class Reply {
  constructor(status, body) {
    this.status = status;
    this.body = body;
  }
}

export const ok = (body) => new Reply(200, body);
export const created = (body) => new Reply(201, body);
export const noContent = () => new Reply(204, null);

function compile(pattern) {
  const keys = [];
  const regex = new RegExp(
    '^' +
      pattern
        .replace(/\/+$/, '')
        .replace(/[.*+?^${}()|[\]\\]/g, (m) => (m === '*' ? '*' : `\\${m}`))
        .replace(/\\\*/g, '.*')
        .replace(/:([A-Za-z0-9_]+)/g, (_, k) => {
          keys.push(k);
          return '([^/]+)';
        }) +
      '/?$',
  );
  return { regex, keys };
}

export class Router {
  constructor() {
    this.routes = [];
  }

  add(method, pattern, handler) {
    const { regex, keys } = compile(pattern);
    this.routes.push({ method: method.toUpperCase(), regex, keys, handler, pattern });
    return this;
  }

  get(p, h) { return this.add('GET', p, h); }
  post(p, h) { return this.add('POST', p, h); }
  patch(p, h) { return this.add('PATCH', p, h); }
  put(p, h) { return this.add('PUT', p, h); }
  delete(p, h) { return this.add('DELETE', p, h); }

  // Returns { handler, params } or null. If the path matches but the method
  // does not, returns { methodNotAllowed: true, allow: [...] }.
  match(method, pathname) {
    const path = pathname.replace(/\/+$/, '') || '/';
    let pathMatched = false;
    const allow = new Set();
    for (const route of this.routes) {
      const m = route.regex.exec(path);
      if (!m) continue;
      pathMatched = true;
      allow.add(route.method);
      if (route.method === method.toUpperCase()) {
        const params = {};
        route.keys.forEach((k, i) => {
          params[k] = decodeURIComponent(m[i + 1]);
        });
        return { handler: route.handler, params };
      }
    }
    if (pathMatched) return { methodNotAllowed: true, allow: [...allow] };
    return null;
  }
}
