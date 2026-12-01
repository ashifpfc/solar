# PC311_W_TY — Solar & Grid Command Center

Build **4.11.0** · a live monitoring dashboard for a rooftop net-metering solar plant.

The dashboard shows generation, household consumption, grid import and export,
self-sufficiency, tariff savings and avoided CO₂ — with a live single-line
diagram of the installation (array, both inverters, the measuring clamp, the
meter, the house and the grid), a power trend, a day-by-day register and CSV
export. The inverter makes shown on the diagram come from the configuration
sheet.

Every block on the page is a card. Press **Arrange** to move cards up or
down, set each one to a third, half, two thirds or the full width, or put
one away. The arrangement is kept in that browser, so a phone and a desk
machine can each be laid out to suit them.

## Files

| File | Purpose |
|---|---|
| `Code.gs` | Server side. Builds the workbook, stores readings, serves the dashboard and a small read/write API. |
| `index.html` | The dashboard itself. Runs hosted or as a static page linked to the backend. |
| `Tuya.gs` | Optional. Pulls live readings from a smart energy meter's cloud account every few minutes. |
| `Solax.gs` | Optional. Reads one inverter from its own cloud account so its output shows separately. |

## Installing the backend

1. Create a new spreadsheet, then open its script editor.
2. Replace the default script with the contents of `Code.gs`.
3. Add an HTML file named exactly `index` and paste `index.html` into it.
4. Save, then deploy as a web app — execute as yourself, access set to anyone.
5. Open the deployment address. Every sheet, header and configuration row is
   created automatically on first run.

## Using this static copy

This page can also run straight from the hosted link. On first open press
**Connect** and paste the deployment address ending in `/exec`. The link is
remembered in the browser, so it only has to be done once per device.

A direct link also works:

```
https://<user>.github.io/solar/?api=https://script.../exec
```

## Configuration

Nothing is hard coded. Tariff, export credit, currency, plant capacity,
consumer details, daylight window, emission factor and both refresh intervals
live in the `System_Config` sheet and can be edited from the Settings panel
inside the dashboard.

## Connecting a smart energy meter

Add `Tuya.gs` as a second script file and reload the spreadsheet. Reaching an
outside service needs a permission that is only requested the first time the
script tries it, so run `authorizeMeterAccess` once from the script editor and
approve the prompt. After that, use the menu: **Connect Energy Meter**, **Show Meter Data Points**, **Pull Reading
Now**, **Start Auto Pull**. Setup asks for the data centre, Access ID, Access
Secret and device identifier, and keeps them in the script's private property
store — never in a file, so nothing secret is published here.

The connector reads the meter's own published scaling, so values arrive in
watts and kWh without hand-tuning. Lifetime counters are converted into the
per-interval increases the workbook expects.

## Connecting an inverter

Create an application on the maker's developer portal; it issues a Client ID
and a Client Secret. Add `Solax.gs` as a further script file, reload the
spreadsheet, then use the menu: **Connect SolaX Inverter**, **Read SolaX
Now**, **Start SolaX Auto Pull**. Setup asks for the server address shown
under My Account on that portal, and those two credentials. The secret is
kept in the script's private property store.

The plant and the inverter are discovered automatically. Readings cover daily
and lifetime yield, imported and exported energy, rated power, online state
and any open alarms. This platform reports energy rather than instantaneous
power, so the diagram shows the day's yield for that inverter.

## Sending readings from a meter

Readings can be posted from any device or automation:

```
POST  <deployment address>
{
  "solar_power": 2400,
  "consumption_power": 1250,
  "forward_energy": 0.0035,
  "reverse_energy": 0.0019,
  "solar_kwh": 0.0067,
  "voltage": 231.4
}
```

Each day keeps a single accumulating row, so the workbook stays small however
long the system runs.

## Notes

- Solar output is held at zero outside the configured daylight window, so night
  readings never inflate generation figures.
- The graph refreshes locally every few seconds while energy totals are batched
  and written once per sync interval, which keeps the daily script quota intact.
- Anyone holding the deployment address can read and write the workbook, so
  treat it as a private address.
