# Payment provider review — Uganda-based digital template store

**Last checked:** 2026-11-28  
**Constraint:** UGX 0 startup budget. Do not pay for a domain, subscription, application fee or ads. Do not create duplicate payment accounts.  
**Owner setup:** The owner previously marked “Choose a payment method for receiving customer payments” as complete, but did not identify the provider, KYC status, currency or payout route. That account must be identified before creating another.

## Findings

### Payhip + Flutterwave — currency mismatch is a blocker unless the account supports another currency
- Payhip supports Flutterwave for Uganda and lists Mobile Money Uganda and major cards.
- Payhip explicitly requires the Payhip store currency to match the Flutterwave account currency.
- Payhip's official supported currency list does **not** include UGX. It includes USD, GHS, KES, NGN and other currencies.
- Therefore, a Flutterwave account that can only transact in UGX cannot be connected to Payhip. If the owner's Flutterwave account supports a matching Payhip currency (for example USD), confirm that inside the account before proceeding.
- Payhip Free has no monthly charge but charges a 5% platform fee, in addition to Flutterwave processing fees.
- Sources: https://help.payhip.com/article/367-connect-your-flutterwave-account, https://help.payhip.com/article/234-store-language-and-currency and https://www.payhip.com/pricing

### PayPal / Gumroad
- PayPal Uganda's help page says some country accounts can send but cannot receive payments. Do not use PayPal as the Uganda seller payout route unless the actual account dashboard explicitly confirms receiving is enabled.
- Gumroad uses local bank payout only for listed countries; otherwise payout depends on PayPal. Uganda is not in its direct-bank payout table, so Gumroad is not a safe choice without a verified receiving route.
- Sources: https://www.paypal.com/ug/cshelp/article/why-does-my-paypal-account-have-only-send-capabilities-help1027 and https://gumroad.com/help/article/13-getting-paid

### Lemon Squeezy
- No longer accepts new sign-ups as of 2026-11-16 and will stop processing payments on 2027-03-31. Not suitable for a new store.
- Source: https://docs.lemonsqueezy.com/migration

### Paystack
- Its current official country list does not include Uganda as a live merchant market. Not suitable for this seller location.
- Sources: https://paystack.com/countries and https://support.paystack.com/en/articles/2130562

### Paddle — candidate, pending product/category and payout confirmation
- Uganda is not on Paddle's published unsupported-country list; Paddle says it works with software businesses outside those restricted countries.
- Paddle supports one-time digital products/downloads and acts as merchant of record, handling checkout, global tax collection/remittance, fraud and buyer support.
- Standard fee is 5% + USD 0.50 per checkout transaction, with no monthly fee.
- Payouts are monthly, with a minimum threshold of USD 100. Wire transfer or Payoneer are supported; USD is a payout currency. A USD wire to a Ugandan bank may incur a USD 15 SWIFT fee and bank/intermediary charges.
- Important eligibility question: this first product is an editable Excel business record-keeping template. Paddle's product taxonomy includes digital goods, but its AUP excludes regulated financial products/services and financial advice. This workbook does not provide financial advice or regulated services, but product acceptance must be confirmed with Paddle before relying on it.
- Sources: https://www.paddle.com/help/start/account-verification/which-countries-are-supported-by-paddle, https://developer.paddle.com/get-started/how-paddle-works/digital-products/, https://www.paddle.com/pricing, https://www.paddle.com/help/manage/get-paid/when-and-how-do-i-get-paid, https://www.paddle.com/help/manage/get-paid/can-i-be-paid-in-my-local-currency, https://www.paddle.com/help/start/intro-to-paddle/what-am-i-not-allowed-to-sell-on-paddle

### Dodo Payments — not selected
- Dodo's official policy supports templates and digital goods but prohibits unlicensed financial tools, tax calculators and financial advice. The finance tracker may be considered too close to that restricted area; do not apply with this product until Dodo confirms eligibility in writing.
- Sources: https://docs.dodopayments.com/miscellaneous/merchant-acceptance and https://dodopayments.com/pricing.html

### Whop — backup candidate, payout route to verify
- Whop says it supports creators in non-sanctioned countries and offers digital download delivery. Its published base card fee is 2.7% + USD 0.30, with additional international and FX fees.
- Its payout infrastructure includes international bank options, but the exact Uganda payout currency, route and fee must be confirmed in the owner's KYC dashboard. Do not assume UGX local payout is available.
- Sources: https://whop.com/network/ and https://web.whop.com/network/pricing/

## Current decision
1. First identify the payment provider the owner already set up.
2. If it is Flutterwave, inspect the actual account currency. If it is UGX-only, Payhip cannot match it; evaluate a custom Flutterwave checkout with secure automated delivery and review tax responsibilities.
3. If there is no working existing provider, test Paddle seller eligibility for this exact workbook and verify that the owner's bank can receive USD SWIFT wires before building around it.
4. Do not create a store or advertise a live checkout until payout and product approval are confirmed.
