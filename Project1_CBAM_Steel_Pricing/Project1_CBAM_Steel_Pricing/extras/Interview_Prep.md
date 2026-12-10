# Interview prep: model answers (numbers from CBAM_Calculator.xlsx, 8 Dec 2026)

**1. Who legally pays CBAM, the Indian exporter or the EU importer?**
The EU importer, as the authorised CBAM declarant, buys and surrenders the certificates. The exporter pays indirectly: buyers push the cost back through price, and GTRI expects exactly that. The exporter also controls the key input, the emissions data. Without verified data the importer must use default values, which cost far more. So the exporter's commercial position is shaped by a bill it never receives.

**2. Walk me through the certificate formula.**
Certificates per tonne = embedded emissions − (benchmark × CBAM factor × cross-sectoral correction factor). Cost per tonne = certificates × certificate price. For India CN 7208 in 2026 on default values: (4.28 × 1.10 − 1.370 × 0.975 × 1.00) = 3.372 certificates, × €77.65 = €262 per tonne. I floor certificates at zero so a very clean producer never gets a negative bill.

**3. Why does the CBAM factor matter so much in 2026 but almost not at all in 2034?**
The CBAM factor is the share of free allocation still granted to EU producers, and importers get a matching deduction. In 2026 the deduction is 1.370 × 0.975 = 1.336 tCO2/t, which sounds big, but it is small against 4.7 tCO2/t of default emissions. By 2034 the factor is zero, so the deduction vanishes and the importer pays for every tonne of embedded emissions. That is why cost keeps rising: default case from €262 in 2026 to €473 in 2034 at constant prices.

**4. What is the default-value mark-up for, and why does it rise?**
It makes default values deliberately more expensive than real data, to push exporters to measure and verify. It is 10% in 2026, 20% in 2027 and 30% from 2028. For India CN 7208 it lifts 4.28 to 4.71, 5.14 and 5.56 tCO2e/t. The rising schedule gives exporters time to set up monitoring and punishes delay. It applies only to the default case in my model.

**5. Why is the 15–22% price-cut headline misleading?**
GTRI's range is not wrong, but it describes the wrong exporter. In my model the verified-data cost is 14% of price in 2027 and 22% in 2030, which matches the headline. On default values it is 49% in 2027 and 62% in 2030, so an exporter who cannot verify is far worse off than the headline suggests. Note: this corrects my first draft, which assumed the headline fitted default values; the €665/t price reverses that.

**6. Can India's own carbon market reduce the CBAM bill?**
Not today. CBAM Article 9 lets an importer deduct a carbon price effectively paid in the country of origin, but no country's scheme had been recognised by the EU as of 12 October 2026, and India's CCTS is not recognised. The CCTS has also not traded yet: S&P Global (12 Nov 2026) expects the first trading window in March–April 2027, and a BEE director has said the scheme is designed to keep carbon costs around $10 per tonne, against over $75 for EU allowances. If the EU did recognise it, the deduction would be only the Indian price paid, so it would cut the bill by roughly a tenth of the EU price at most. In the model the deduction is zero. One new fact: the UK recognised the CCTS under its own CBAM (effective 1 Jan 2027), which shows recognition is possible.

**7. How did you get the unit value, and why does it matter?**
It turns euros per tonne into a share of price, which is what a buyer negotiates on. Official EU import data for CN 7208 from India (EU Trade Explorer) give €657/t in 2024, €579/t in 2025 and €544/t for January–September 2026, rising to €685 in August and €632 in September. My base is €665/t, the current spot level (Indian HRC booked late November 2026 at $720–725 CFR, Eurometal), which fits the latest customs months. I use €544 as the low case; at that price every percentage is about 22% higher. Customs values lag contracts, so I would refresh the number before signing.

**8. You used JSW's 2.42 tCO2/tcs as a verified value. That's Scope 1+2 per tonne of crude steel. Why is it valid for CN 7208 under CBAM?**
It is not a CBAM value, and I label it a proxy. A real value counts direct emissions of the specific product plus embedded precursor emissions, from installation data checked by an accredited verifier (Implementing Regulation 2025/2547, Art. 3). JSW's figure is a company-wide number per tonne of crude steel that includes Scope 2. I chose JSW as the base because it is a Karnataka producer with a filed FY2026 figure, and I tested the range of five Indian producers' reports: 2.18 (AM/NS India), 2.42 (JSW), 2.79 (Jindal), 3.01 (SAIL) and 3.2 (Tata Steel standalone). At €85 the 2027 verified cost runs from €75/t at 2.18 to €161/t at 3.20 (11% to 24% of price), still well below the €326/t default cost.

**9. Your €85 future price is an assumption. What happens at €60 and €120?**
The recommendation holds. At €60 the 2027 verified cost is €67/t (10% of price) and at €120 it is €134/t (20%); the default case is €230 and €460. A 50/50 split would be a 5% or 10% discount, so the discount scales with the price, which is why I recommend a clause tied to the Commission's weekly price rather than a fixed number. Verification also pays at every price: the highest breakeven in my grid is 614 t/yr, at €60 with a €100,000 annual cost.

**10. Would you rather sell this tonne to Germany or to the US under the 232 steel tariffs?**
On duty alone, Germany: in-quota steel pays no extra duty plus CBAM of about €95/t on verified data, while the US charges 50% under Section 232 on all steel, about €330/t at this price. The catch is the EU quota: since 1 July 2026 volumes above the quota pay a 50% duty, which would match the US. So the order is: secure in-quota volume first, then price CBAM. I did not model quotas, anti-dumping duties or freight. Note that Germany buys almost none of India's hot-rolled steel directly (about 40 t in 2025); Italy, Belgium, Spain and Denmark take 98%.
