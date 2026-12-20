/**
 * Cloudflare Pages Function: /api/verify-license
 * Same-origin proxy to Gumroad License Verification API (POST https://api.gumroad.com/v2/licenses/verify).
 * Configure GUMROAD_PRODUCT_ID in Cloudflare Pages Environment Variables once Gumroad listing is live.
 */

const PLACEHOLDER_PRODUCT_ID = 'GUMROAD_PRODUCT_ID_PLACEHOLDER';

function jsonResponse(payload, status = 200) {
  return new Response(JSON.stringify(payload), {
    status,
    headers: {
      'content-type': 'application/json; charset=utf-8',
      'cache-control': 'no-store',
      'access-control-allow-origin': '*',
      'access-control-allow-methods': 'GET, POST, OPTIONS',
      'access-control-allow-headers': 'Content-Type'
    }
  });
}

export async function onRequestOptions() {
  return new Response(null, {
    status: 204,
    headers: {
      'access-control-allow-origin': '*',
      'access-control-allow-methods': 'GET, POST, OPTIONS',
      'access-control-allow-headers': 'Content-Type'
    }
  });
}

export async function onRequestGet({ env }) {
  const productId = (env && env.GUMROAD_PRODUCT_ID) || PLACEHOLDER_PRODUCT_ID;
  const configured = Boolean(productId && productId !== PLACEHOLDER_PRODUCT_ID);
  return jsonResponse({
    ok: true,
    service: 'thai-ecom-reconciler-license-verifier',
    configured,
    product_id_status: configured ? 'configured' : 'placeholder',
    methods: ['GET', 'POST']
  }, 200);
}

export async function onRequestPost({ request, env }) {
  let body;
  try {
    body = await request.json();
  } catch {
    return jsonResponse({ valid: false, error: 'INVALID_JSON', message: 'Invalid JSON request body.' }, 400);
  }

  const licenseKey = String(body?.license_key || '').trim();
  if (!licenseKey || licenseKey.length < 6) {
    return jsonResponse({
      valid: false,
      error: 'MISSING_LICENSE_KEY',
      message: 'กรุณากรอก License Key จาก Gumroad ให้ถูกต้อง (Please enter a valid Gumroad license key).'
    }, 400);
  }

  const productId = (env && env.GUMROAD_PRODUCT_ID) || PLACEHOLDER_PRODUCT_ID;
  if (!productId || productId === PLACEHOLDER_PRODUCT_ID) {
    return jsonResponse({
      valid: false,
      configured: false,
      error: 'PRODUCT_ID_NOT_CONFIGURED',
      message: 'License verification endpoint is live; awaiting GUMROAD_PRODUCT_ID environment configuration.'
    }, 503);
  }

  try {
    const form = new URLSearchParams({
      product_id: productId,
      license_key: licenseKey,
      increment_uses_count: body?.increment_uses_count === false ? 'false' : 'true'
    });

    const gumroadRes = await fetch('https://api.gumroad.com/v2/licenses/verify', {
      method: 'POST',
      headers: { 'content-type': 'application/x-www-form-urlencoded' },
      body: form.toString()
    });

    const data = await gumroadRes.json();
    if (!gumroadRes.ok || !data?.success) {
      return jsonResponse({
        valid: false,
        configured: true,
        error: 'INVALID_LICENSE',
        message: data?.message || 'License key ไม่ถูกต้องหรือถูกยกเลิกแล้ว'
      }, 200);
    }

    const purchase = data.purchase || {};
    if (purchase.refunded || purchase.chargebacked) {
      return jsonResponse({
        valid: false,
        configured: true,
        error: 'LICENSE_REVOKED',
        message: 'License นี้ถูกคืนเงินหรือยกเลิกแล้ว (Refunded/Chargebacked).'
      }, 200);
    }

    return jsonResponse({
      valid: true,
      configured: true,
      uses: data.uses || 1,
      license_key: licenseKey,
      tier: 'PRO',
      purchase: {
        email: purchase.email || null,
        sale_timestamp: purchase.sale_timestamp || null,
        variants: purchase.variants || null
      }
    }, 200);
  } catch (err) {
    return jsonResponse({
      valid: false,
      configured: true,
      error: 'UPSTREAM_ERROR',
      message: err?.message || 'Failed to reach Gumroad License API.'
    }, 502);
  }
}
