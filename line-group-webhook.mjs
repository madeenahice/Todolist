export default {
  async fetch(request, env) {
    if (request.method !== "POST") {
      return new Response("Method not allowed", { status: 405 });
    }

    const signature = request.headers.get("x-line-signature");
    if (!signature || !env.LINE_CHANNEL_SECRET) {
      return new Response("Unauthorized", { status: 401 });
    }

    const body = await request.arrayBuffer();
    const key = await crypto.subtle.importKey(
      "raw",
      new TextEncoder().encode(env.LINE_CHANNEL_SECRET),
      { name: "HMAC", hash: "SHA-256" },
      false,
      ["verify"]
    );

    let valid;
    try {
      const signatureBytes = Uint8Array.from(atob(signature), char => char.charCodeAt(0));
      valid = await crypto.subtle.verify("HMAC", key, signatureBytes, body);
    } catch {
      return new Response("Invalid signature", { status: 401 });
    }
    if (!valid) return new Response("Invalid signature", { status: 401 });

    let payload;
    try {
      payload = JSON.parse(new TextDecoder().decode(body));
    } catch {
      return new Response("Invalid JSON", { status: 400 });
    }
    if (!Array.isArray(payload?.events)) {
      return new Response("Invalid events", { status: 400 });
    }

    for (const event of payload.events) {
      if (
        event?.type === "message" &&
        event.source?.type === "group" &&
        event.message?.type === "text" &&
        event.message.text?.trim() === "ทดสอบกลุ่ม Happy Paws"
      ) {
        console.log("GROUP_ID", event.source.groupId);
      }
    }
    return new Response("OK");
  }
};
