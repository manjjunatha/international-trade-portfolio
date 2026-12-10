# Publishing kit: LinkedIn post, resume bullet, interview prep

All numbers are from `Apparel_Reallocation_Model.xlsx` (data checked to 6 Dec 2026).

## 1. LinkedIn post (post the week after the FTA signing; 176 words)

> The India–EU FTA is signed. What should a Bengaluru garment exporter actually do?
>
> I built a US-vs-Germany reallocation model for 10 apparel lines using DGCI&S TradeStat, Eurostat Comext, EU TARIC and US tariff data.
>
> Three findings:
> 1️⃣ The EU cut for Indian apparel is 9.6 points, not 12. Apparel still has GSP today, despite the headlines.
> 2️⃣ After the FTA, a cotton T-shirt pays 0% into Germany vs 26.5% into the US. Germany nets the same even at a price 15% below the US price.
> 3️⃣ The opening is China replacement, not Bangladesh. China pays 12% in the EU; Bangladesh keeps duty-free access to 2029+.
>
> My call: move 30% of capacity to Germany by FY2028, phased, led by MMF T-shirts, synthetic dresses and cotton T-shirts (€5.3 bn of German imports, India share 4%).
>
> What reverses it: German prices falling below 0.96x US prices, or the FTA slipping past 2028 while the US drops its tariff on India.
>
> Model, memo and sources on GitHub 👇 [link]
>
> #InternationalTrade #IndiaEUFTA #Apparel #Bengaluru #Exports

*Before posting: re-check the signed text for apparel staging and rules of origin, and update `4_Duties` if anything changed.*

## 2. Resume bullet (PRD Section 12, brackets filled)

> Built a US-vs-Germany reallocation model for Bengaluru apparel exports using DGCI&S, Eurostat Comext and EU/US tariff data; ranked **10** HS lines on duty-adjusted competitiveness after the India–EU FTA and recommended shifting **30%** of capacity to Germany, led by **MMF T-shirts, synthetic dresses and cotton T-shirts** worth **€5,345 Mn** in addressable imports.

## 3. Ten interview questions: model answers

**1. Who actually pays the import duty, the exporter or the buyer?**
Legally the importer of record pays it, which for FOB apparel is usually the European or US brand. Economically it is shared: the buyer pushes part of it back onto the supplier as a lower price. That share is the pass-through s in my model, set at 50% and tested at 30% and 70%. Because there is no public data on it for Indian apparel, I made it an explicit lever and showed that the 30% recommendation does not change across that range.

**2. How did you map HS, CN and HTS codes across markets?**
I compared everything at HS6, which is common to India's ITC-HS, the EU's CN8 and the US HTS. All three sources were on HS 2022 and none of my 10 lines changed in that revision. Below six digits I used CN8 only to get German piece counts and the HTS 8-digit lines only for US MFN rates, picking the main line and showing the range in the duty tab.

**3. Why unit value per kg and not per piece?**
For Germany I used both: per kg for the landed index across five origins, because Comext reports kg for every flow, and per piece for the US comparison, built from CN8 supplementary units. The US data push me to pieces: US net weights are mostly estimated, and they imply impossible numbers such as a 42-gram T-shirt. Babywear has no piece unit in the EU, so I dropped it from the cross-market price test. Per-kg values still hide quality differences, which I list as a limitation.

**4. Bangladesh keeps EU duty-free access until 2029. Doesn't that kill your case?**
It is even longer: graduation was deferred to November 2029 and the EU then gives three years of transition. But the FTA does not need to beat Bangladesh; it removes India's handicap against it and creates a 12-point advantage over China. Bangladesh lands 16–61% cheaper per kg on my top three lines, so India should compete on range, lead time and compliance, and the top lines were chosen where China or Türkiye, not only Bangladesh, hold big shares.

**5. Rules of origin: does fabric sourced from China kill the FTA benefit?**
It can. If the apparel rule requires the fabric itself to be originating, a garment cut from Chinese fabric would pay the 12% MFN rate, not 0%. The signed text is due on 16 December, so the first next step is to read the product-specific rules for my 10 lines. A Bengaluru exporter using Indian cotton or MMF fabric is in a strong position; one relying on imported Chinese fabric should cost that in before committing capacity.

**6. Why Germany and not France or the Netherlands?**
Germany is the EU's largest apparel import market and buys these 10 lines at €13.0 bn a year, and India's textile exports to Germany are already Rs 13,200 crore, so buyers and logistics exist. The Netherlands is mainly a re-export hub, which inflates its numbers. France is a reasonable next market; the model can be re-run by changing the Comext reporter code, which I list as a stretch goal.

**7. India is now level with Bangladesh in the US. Why move at all?**
Parity in the US is the floor, not an advantage: India still pays MFN plus 10% there, so 26.5% on a cotton T-shirt. After the FTA the same shirt pays 0% in Germany. On top of that, the US proposed on 25 November up to 25% on India, which would make the US worse. Concentration risk also matters: a benchmark Bengaluru exporter earns around 84% of export revenue in North America.

**8. Your 30–70% pass-through range is a guess. Show me how the recommendation changes at each end.**
It doesn't change: the matrix in tab 6_Decision gives 30% at s = 30%, 50% and 70% in all four scenarios. The margin gap after a 30% shift ranges from +0.43 to +0.71 of the US price. The harder test is removing the German price premium entirely; then only one cell fails, Delay at s = 30% (−0.002), where the rule drops to 20%. So the duty math alone almost carries the case, and the price premium is a cushion.

**9. The FTA isn't in force yet. Why commit capacity on a signature?**
I don't. The plan is phased: sample ranges and buyer work in Q1 2027, the first 10% only once the FTA is in force, and scaling to 30% by FY2028 only if German prices stay above 0.96x US prices. Scenario B tests a delay to 2028 with India paying the full 12% until then, and the call still holds because the US duty is higher. Waiting for entry into force before building buyer relationships would hand the first year to competitors.

**10. How would EU sustainability rules (due diligence, ecodesign) change this?**
They raise the cost of entry rather than change the direction. The EU forced-labour product ban applies from 14 December 2027, and due-diligence and ecodesign rules add traceability and documentation costs. I would budget for audits and fibre traceability in the German price, and they favour exporters with traceable Indian cotton or MMF over suppliers with opaque inputs. I did not model a cost number for them, which is a limitation.

*Follow-up quiz: ask me in chat for five follow-up questions, one at a time, and I'll grade your answers.*
