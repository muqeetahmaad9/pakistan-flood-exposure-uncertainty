// Builds Manuscript.docx and Highlights.docx for Environmental Risk.
// Usage: node make_manuscript.js <path to docx module> <output folder>
const fs = require('fs');
const D = require(process.argv[2]);
const OUTDIR = process.argv[3];
const { ImageRun, Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell, WidthType,
  BorderStyle, LineNumberRestartFormat, ShadingType, PageBreak, Footer, PageNumber } = D;

const FONT = 'Times New Roman';
// ---------------------------------------------------------------- references (all checked on Crossref / DataCite)
const REFS = {
  pdna: 'Government of Pakistan, Asian Development Bank, European Union, United Nations Development Programme, World Bank, Pakistan Floods 2022: Post-Disaster Needs Assessment, Ministry of Planning, Development and Special Initiatives, Islamabad, 2022.',
  otto: 'F.E.L. Otto, M. Zachariah, F. Saeed, A. Siddiqi, S. Kamil, H. Mushtaq, et al., Climate change increased extreme monsoon rainfall, flooding highly vulnerable communities in Pakistan, Environ. Res. Clim. 2 (2023) 025001. https://doi.org/10.1088/2752-5295/acbfd5',
  nanditha: 'J.S. Nanditha, A.P. Kushwaha, R. Singh, I. Malik, H. Solanki, D.S. Chuphal, et al., The Pakistan flood of August 2022: causes and implications, Earth\'s Future 11 (2023) e2022EF003230. https://doi.org/10.1029/2022EF003230',
  tellman: 'B. Tellman, J.A. Sullivan, C. Kuhn, A.J. Kettner, C.S. Doyle, G.R. Brakenridge, et al., Satellite imaging reveals increased proportion of population exposed to floods, Nature 596 (2021) 80–86. https://doi.org/10.1038/s41586-021-03695-w',
  rentschler: 'J. Rentschler, M. Salhab, B.A. Jafino, Flood exposure and poverty in 188 countries, Nat. Commun. 13 (2022) 3527. https://doi.org/10.1038/s41467-022-30727-4',
  fao: 'FAO, A Rapid Geospatial Flood Impact Assessment in Pakistan, 2022, Food and Agriculture Organization of the United Nations, Rome, 2022. https://doi.org/10.4060/cc2873en',
  akhtar: 'Z. Akhtar, U. Qazi, R. Sadiq, A. El-Sakka, M. Sajjad, F. Ofli, M. Imran, Mapping flood exposure, damage, and population needs using remote and social sensing: a case study of 2022 Pakistan floods, in: Proceedings of the ACM Web Conference 2023, ACM, New York, 2023, pp. 4120–4128. https://doi.org/10.1145/3543507.3583881',
  trigg: 'M.A. Trigg, C.E. Birch, J.C. Neal, P.D. Bates, A. Smith, C.C. Sampson, et al., The credibility challenge for global fluvial flood risk analysis, Environ. Res. Lett. 11 (2016) 094014. https://doi.org/10.1088/1748-9326/11/9/094014',
  bern18: 'M.V. Bernhofen, C. Whyman, M.A. Trigg, P.A. Sleigh, A.M. Smith, C.C. Sampson, et al., A first collective validation of global fluvial flood models for major floods in Nigeria and Mozambique, Environ. Res. Lett. 13 (2018) 104007. https://doi.org/10.1088/1748-9326/aae014',
  bern22: 'M.V. Bernhofen, S. Cooper, M. Trigg, A. Mdee, A. Carr, A. Bhave, et al., The role of global data sets for riverine flood risk management at national scales, Water Resour. Res. 58 (2022) e2021WR031555. https://doi.org/10.1029/2021WR031555',
  smith: 'A. Smith, P.D. Bates, O. Wing, C. Sampson, N. Quinn, J. Neal, New estimates of flood exposure in developing countries using high-resolution population data, Nat. Commun. 10 (2019) 1814. https://doi.org/10.1038/s41467-019-09282-y',
  leyk: 'S. Leyk, A.E. Gaughan, S.B. Adamo, A. de Sherbinin, D. Balk, S. Freire, et al., The spatial allocation of population: a review of large-scale gridded population data products and their fitness for use, Earth Syst. Sci. Data 11 (2019) 1385–1409. https://doi.org/10.5194/essd-11-1385-2019',
  archila: 'M.F. Archila Bustos, O. Hall, T. Niedomysl, U. Ernstson, A pixel level evaluation of five multitemporal global gridded population datasets: a case study in Sweden, 1990–2015, Popul. Environ. 42 (2020) 255–277. https://doi.org/10.1007/s11111-020-00360-8',
  mohanty: 'M.P. Mohanty, S.P. Simonovic, Understanding dynamics of population flood exposure in Canada with multiple high-resolution population datasets, Sci. Total Environ. 759 (2021) 143559. https://doi.org/10.1016/j.scitotenv.2020.143559',
  zhang: 'J. Zhang, Y. Xing, S.K. Mondal, T. Liu, Q. Lin, Evaluating the impact of gridded population datasets variability on flood exposure estimates across South Asia, Geomat. Nat. Hazards Risk 16 (2025) 2481996. https://doi.org/10.1080/19475705.2025.2481996',
  bersabe: 'J.T. Bersabe, B.W. Jun, Exploring the impact of multi-source gridded population datasets on flood-exposed population estimates in Gangnam, Seoul, ISPRS Int. J. Geo-Inf. 14 (2025) 262. https://doi.org/10.3390/ijgi14070262',
  unosat: '[dataset] UNOSAT, Preliminary satellite derived flood evolution assessment, Islamic Republic of Pakistan – population exposure by district (FL20220808PAK, updated 14 September 2022), United Nations Satellite Centre, Geneva, 2022. Humanitarian Data Exchange, https://data.humdata.org (accessed 18 December 2026).',
  bonafilia: 'D. Bonafilia, B. Tellman, T. Anderson, E. Issenberg, Sen1Floods11: a georeferenced dataset to train and test deep learning flood algorithms for Sentinel-1, in: 2020 IEEE/CVF Conference on Computer Vision and Pattern Recognition Workshops (CVPRW), IEEE, 2020, pp. 835–845. https://doi.org/10.1109/CVPRW50498.2020.00113',
  konapala: 'G. Konapala, S.V. Kumar, S. Khalique Ahmad, Exploring Sentinel-1 and Sentinel-2 diversity for flood inundation mapping using deep learning, ISPRS J. Photogramm. Remote Sens. 180 (2021) 163–173. https://doi.org/10.1016/j.isprsjprs.2021.08.016',
  mateo: 'G. Mateo-Garcia, J. Veitch-Michaelis, L. Smith, S.V. Oprea, G. Schumann, Y. Gal, et al., Towards global flood mapping onboard low cost satellites with machine learning, Sci. Rep. 11 (2021) 7249. https://doi.org/10.1038/s41598-021-86650-z',
  tauqeer: 'A. Tauqeer, H. Stephen, S. Ahmad, Flood extent mapping of the 2022 Sindh flood: a remote sensing analysis using SAR, optical data, and Google Engine platform, in: World Environmental and Water Resources Congress 2025, American Society of Civil Engineers, Reston, 2025, pp. 406–421. https://doi.org/10.1061/9780784486184.037',
  twele: 'A. Twele, W. Cao, S. Plank, S. Martinis, Sentinel-1-based flood mapping: a fully automated processing chain, Int. J. Remote Sens. 37 (2016) 2990–3004. https://doi.org/10.1080/01431161.2016.1192304',
  lakshmi: 'B. Lakshminarayanan, A. Pritzel, C. Blundell, Simple and scalable predictive uncertainty estimation using deep ensembles, in: Advances in Neural Information Processing Systems 30 (NIPS 2017), 2017. https://doi.org/10.48550/arXiv.1612.01474',
  guo: 'C. Guo, G. Pleiss, Y. Sun, K.Q. Weinberger, On calibration of modern neural networks, in: Proceedings of the 34th International Conference on Machine Learning, PMLR 70, 2017, pp. 1321–1330. https://doi.org/10.48550/arXiv.1706.04599',
  esa: 'European Space Agency, Mission ends for Copernicus Sentinel-1B satellite, ESA, 2022. https://www.esa.int/articles/about-us/directorates/earth-observation-programmes/copernicus/sentinel-1/mission-ends-for-copernicus-sentinel-1b-satellite (accessed 18 December 2026).',
  vovk05: 'V. Vovk, A. Gammerman, G. Shafer, Algorithmic Learning in a Random World, Springer, New York, 2005. https://doi.org/10.1007/b106715',
  lei: 'J. Lei, M. G\u2019Sell, A. Rinaldo, R.J. Tibshirani, L. Wasserman, Distribution-free predictive inference for regression, J. Am. Stat. Assoc. 113 (2018) 1094–1111. https://doi.org/10.1080/01621459.2017.1307116',
  angelopoulos: 'A.N. Angelopoulos, S. Bates, Conformal prediction: a gentle introduction, Found. Trends Mach. Learn. 16 (2023) 494–591. https://doi.org/10.1561/2200000101',
  vovk13: 'V. Vovk, Conditional validity of inductive conformal predictors, Mach. Learn. 92 (2013) 349–376. https://doi.org/10.1007/s10994-013-5355-6',
  gorelick: 'N. Gorelick, M. Hancher, M. Dixon, S. Ilyushchenko, D. Thau, R. Moore, Google Earth Engine: planetary-scale geospatial analysis for everyone, Remote Sens. Environ. 202 (2017) 18–27. https://doi.org/10.1016/j.rse.2017.06.031',
  gaul: '[dataset] FAO, Global Administrative Unit Layers (GAUL) 2015, level 2, Food and Agriculture Organization of the United Nations, 2015. Earth Engine catalogue ID FAO/GAUL/2015/level2.',
  tatem: 'A.J. Tatem, WorldPop, open data for spatial demography, Sci. Data 4 (2017) 170004. https://doi.org/10.1038/sdata.2017.4',
  pesaresi: 'M. Pesaresi, M. Schiavina, P. Politis, S. Freire, K. Krasnodębska, J.H. Uhl, et al., Advances on the Global Human Settlement Layer by joint assessment of Earth Observation and population survey data, Int. J. Digit. Earth 17 (2024) 2390454. https://doi.org/10.1080/17538947.2024.2390454',
  tiecke: 'T.G. Tiecke, X. Liu, A. Zhang, A. Gros, N. Li, G. Yetman, et al., Mapping the world population one building at a time, arXiv preprint (2017). https://doi.org/10.48550/arXiv.1712.05839',
  pekel: 'J.-F. Pekel, A. Cottam, N. Gorelick, A.S. Belward, High-resolution mapping of global surface water and its long-term changes, Nature 540 (2016) 418–422. https://doi.org/10.1038/nature20584',
  emsr: '[dataset] Copernicus Emergency Management Service, EMSR629: Flood in Pakistan, rapid mapping products for AOI01–AOI03, European Commission, 2022. https://mapping.emergency.copernicus.eu/activations/EMSR629 (accessed 17 December 2026).',
  ronneberger: 'O. Ronneberger, P. Fischer, T. Brox, U-Net: convolutional networks for biomedical image segmentation, in: Medical Image Computing and Computer-Assisted Intervention – MICCAI 2015, Lect. Notes Comput. Sci. 9351, Springer, Cham, 2015, pp. 234–241. https://doi.org/10.1007/978-3-319-24574-4_28',
  chen: 'L.-C. Chen, Y. Zhu, G. Papandreou, F. Schroff, H. Adam, Encoder-decoder with atrous separable convolution for semantic image segmentation, in: Computer Vision – ECCV 2018, Lect. Notes Comput. Sci. 11211, Springer, Cham, 2018, pp. 833–851. https://doi.org/10.1007/978-3-030-01234-2_49',
  saltelli: 'A. Saltelli, M. Ratto, T. Andres, F. Campolongo, J. Cariboni, D. Gatelli, M. Saisana, S. Tarantola, Global Sensitivity Analysis: The Primer, John Wiley & Sons, Chichester, 2008. https://doi.org/10.1002/9780470725184',
};
const order = [];
function cite(keys) {
  const nums = keys.split(',').map(k => k.trim()).map(k => {
    if (!REFS[k]) throw new Error('unknown ref ' + k);
    if (!order.includes(k)) order.push(k);
    return order.indexOf(k) + 1;
  }).sort((a, b) => a - b);
  const parts = []; let i = 0;
  while (i < nums.length) {
    let j = i; while (j + 1 < nums.length && nums[j + 1] === nums[j] + 1) j++;
    parts.push(j - i >= 2 ? `${nums[i]}–${nums[j]}` : (j > i ? `${nums[i]},${nums[j]}` : `${nums[i]}`));
    i = j + 1;
  }
  return '[' + parts.join(',') + ']';
}
// text markup: [@a,b] citations, *italic*, ^sup^, ~sub~, {{yellow highlight}}
function runs(text, base = {}) {
  text = text.replace(/\[@([^\]]+)\]/g, (_, k) => cite(k));
  const out = []; const re = /(\*[^*]+\*|\^[^^]+\^|~[^~]+~|\{\{[^}]+\}\})/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), font: FONT, size: 24, ...base }));
    const t = m[0];
    if (t[0] === '*') out.push(new TextRun({ text: t.slice(1, -1), italics: true, font: FONT, size: 24, ...base }));
    else if (t[0] === '^') out.push(new TextRun({ text: t.slice(1, -1), superScript: true, font: FONT, size: 24, ...base }));
    else if (t[0] === '~') out.push(new TextRun({ text: t.slice(1, -1), subScript: true, font: FONT, size: 24, ...base }));
    else out.push(new TextRun({ text: t.slice(2, -2), highlight: 'yellow', font: FONT, size: 24, ...base }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), font: FONT, size: 24, ...base }));
  return out;
}
const LS = { line: 360 };  // 1.5 line spacing
const P = (t, o = {}) => new Paragraph({ children: runs(t, o.run || {}), spacing: { after: 120, ...LS }, alignment: o.align || AlignmentType.JUSTIFIED, ...(o.p || {}) });
const H1 = t => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t, font: FONT, size: 26, bold: true })], spacing: { before: 280, after: 120 }, keepNext: true });
const H2 = t => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t, font: FONT, size: 24, bold: true, italics: true })], spacing: { before: 200, after: 100 }, keepNext: true });
const CAP = (lab, t) => new Paragraph({ children: [new TextRun({ text: lab + ' ', bold: true, font: FONT, size: 22 }), ...runs(t, { size: 22 })], spacing: { before: 120, after: 200, line: 300 }, alignment: AlignmentType.JUSTIFIED });

// ---------------------------------------------------------------- figures embedded above their captions
const FIGSIZE = { 1: [2992, 2240], 2: [2992, 1160], 3: [2992, 1200], 4: [2992, 1320] };
function FIG(n) {
  const [w, h] = FIGSIZE[n]; const W = 600;
  return new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 200, after: 60 },
    children: [new ImageRun({ type: 'png', data: fs.readFileSync(`${OUTDIR}/figures/Figure_${n}.png`),
      transformation: { width: W, height: Math.round(W * h / w) } })] });
}

// ---------------------------------------------------------------- tables
const border = { style: BorderStyle.SINGLE, size: 4, color: '000000' };
const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
function table(widths, rows, headRows = 1, groupRows = []) {
  const total = widths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: total, type: WidthType.DXA }, columnWidths: widths,
    rows: rows.map((r, i) => new TableRow({
      children: (groupRows.includes(i) ? [r[0]] : r).map((c, j) => new TableCell({
        width: { size: groupRows.includes(i) ? total : widths[j], type: WidthType.DXA },
        columnSpan: groupRows.includes(i) ? widths.length : 1,
        margins: { top: 40, bottom: 40, left: 80, right: 80 },
        borders: { top: i === 0 || i === headRows ? border : none, bottom: i === rows.length - 1 ? border : none, left: none, right: none },
        children: [new Paragraph({ alignment: j === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
          children: runs(String(c), { size: 20, bold: i < headRows || groupRows.includes(i) ? true : undefined, italics: groupRows.includes(i) ? true : undefined }) })],
      })),
    })),
  });
}

// ---------------------------------------------------------------- text
const TITLE = 'Why do satellite estimates of flood-exposed population disagree? Decomposing the uncertainty for the 2022 Pakistan floods';
const ABSTRACT = 'Satellite flood maps overlaid on gridded population data are a standard way to estimate how many people a flood has exposed. Yet estimates for the same event often differ by a factor of two or more, for reasons rarely made explicit. We quantified where this disagreement comes from for the 2022 floods in the lower Indus basin of Pakistan (Sindh, eastern Balochistan and south-west Punjab; 176,562 km², 56.5 million people). Flood water was mapped in Sentinel-1 radar images for four 12-day windows between 13 August and 30 September 2022 with ten deep-learning models (five U-Net and five DeepLabV3+ networks trained on Sen1Floods11) and checked against Copernicus EMSR629 expert maps (critical success index 0.49–0.70). Exposure was then computed for all 1,800 combinations of AI model, flood reference, image date, population map (WorldPop, GHSL, Meta HRSL) and counting rule. Estimates ranged from 1.0 to 21.9 million people. A variance decomposition attributed 34% of the spread to the counting rule, 29% to the image date, 24% to the population map and only 6% to the AI model; the pre-flood reference contributed almost nothing. A Mondrian split-conformal range for map error, calibrated on hand-labelled chips, gave 4.7–20.9 million people around the baseline estimate of 9.8 million, almost four times wider than the spread among the ten models. Removing the single Sentinel-1 orbit that observed 55% of the population at the flood peak lowered exposure by 91%, or by 29% if the gap was filled from the next window. A United Nations estimate for the same area (18.8 million) was reproduced only when every partly flooded 100 m cell was counted in full and flood extents were accumulated over all dates. Exposure figures should therefore be reported together with their counting rule, date, population layer, data gaps and a model-error range.';
const KEYWORDS = 'Flood exposure; Sentinel-1; Deep learning; Conformal prediction; Gridded population; Uncertainty; Pakistan';

const body = [];
const add = (...x) => body.push(...x);

add(H1('1. Introduction'));
add(P('In the 2022 monsoon season, Pakistan experienced one of the most destructive floods in its history. Record rainfall in July and August inundated large parts of Sindh and eastern Balochistan, and the Post-Disaster Needs Assessment reported about 33 million people affected, 1,739 deaths and damages and losses of more than US$30 billion [@pdna]. Attribution studies found that climate change probably increased the extreme rainfall that caused the flood [@otto,nanditha]. During such an event, disaster managers need to know quickly how many people are in flooded areas and where they are. These numbers are increasingly produced by overlaying satellite flood maps on gridded population data, an approach that has been applied from single events to global flood archives [@tellman,rentschler] and was used for the 2022 Pakistan floods by humanitarian agencies and researchers [@fao,akhtar].'));
add(P('The resulting numbers often disagree. Global flood models give different hazard extents for the same event [@trigg,bern18,bern22], and the choice of gridded population product changes exposure estimates substantially, because the products distribute people differently within administrative units [@smith,leyk,archila,mohanty,zhang,bersabe]. For the 2022 floods, the figure most often quoted, 33 million people affected [@pdna], is a different quantity from satellite-derived exposure; the United Nations Satellite Centre (UNOSAT), for example, estimated about 24 million people exposed nationally in late August [@unosat]. Users of such figures are rarely told how much of the difference comes from the flood map itself and how much comes from choices that have nothing to do with image analysis, such as which date is mapped, which population layer is used and how partly flooded cells are counted.'));
add(P('Sentinel-1 radar sees through clouds and has become the main source of rapid flood maps, first with automated thresholding [@twele] and now with deep-learning models trained on hand-labelled data, which map flood water accurately across many regions [@bonafilia,konapala,mateo], and they have been applied to the 2022 Sindh flood [@tauqeer]. These models are usually evaluated with pixel scores such as the intersection over union (IoU), which do not say how map errors propagate into a count of exposed people. Ensembles of models trained with different random seeds are often used as a measure of uncertainty [@lakshmi], but neural networks are frequently miscalibrated [@guo], and the spread between similar models may understate the real error of a map in a new region. In addition, satellite coverage is not guaranteed: after the failure of Sentinel-1B in December 2021, only Sentinel-1A was operating in 2022 [@esa], so each location was revisited only every 12 days, and a missed pass could leave parts of the flood unobserved.'));
add(P('This study asks a simple question: when satellite-based estimates of flood-exposed population disagree, where does the disagreement come from? Using the 2022 Pakistan floods as a test case, we (i) computed exposed population for all combinations of five analyst choices (AI model, flood reference, image date, population map and counting rule); (ii) decomposed the spread of the estimates into the contribution of each choice; (iii) attached a distribution-free conformal range for model error [@vovk05,lei,angelopoulos] and compared it with the spread of a model ensemble; (iv) tested the effect of a missing satellite pass; and (v) compared our estimates with the UNOSAT district figures for the same area. The aim is not to produce one more number, but to show which choices matter most and how exposure figures should be reported so that they can be compared.'));

add(H1('2. Study area and data'));
add(H2('2.1. Study area'));
add(P('The study area covers the lower Indus basin, where the flood was most extensive (Fig. 1). It comprises 27 districts in the FAO GAUL 2015 boundaries [@gaul]: all districts of Sindh, the flood-affected districts of eastern Balochistan (Jaffarabad, including present-day Sohbatpur; Nasirabad; Jhal Magsi; and Kachhi/Bolan) and Dera Ghazi Khan and Rajanpur in Punjab. The area is 176,562 km² and had 56.5 million inhabitants according to WorldPop 2020. Most of it is flat irrigated plain, with rice and cotton fields, scattered villages on slightly raised ground and the cities of Karachi, Hyderabad, Sukkur and Larkana.'));
add(H2('2.2. Sentinel-1 radar images'));
add(P('Sentinel-1 ground range detected images (interferometric wide swath, VV and VH polarisations) were accessed in Google Earth Engine [@gorelick] and converted to decibels, clipped to −40 to 5 dB, as in the training data. A dry-season reference image was formed as the per-pixel median of all images from 20 April to 10 June 2022. The flood period was split into four 12-day windows, matching the repeat cycle of Sentinel-1A in 2022 [@esa]: 13–25 August (w1), 25 August–6 September (w2), 6–18 September (w3) and 18–30 September 2022 (w4). In each window, each pixel took its most recent observation, and the acquisition date and relative orbit of that observation were stored. Images were resampled to a grid of 1/12,000° (about 9 m) and processed in 2,605 tiles of 1,000 × 1,000 pixels (about 9 km). All 100 m cells of the study area were observed in every window.'));
add(H2('2.3. Training data'));
add(P('The models were trained on the hand-labelled part of Sen1Floods11 [@bonafilia], which contains 446 Sentinel-1 chips of 512 × 512 pixels at 10 m from 11 flood events with expert water labels. We used the dataset\u2019s standard training, validation and test splits; the Bolivia event is held out completely in this dataset and serves as an independent test of transfer to a new region.'));
add(H2('2.4. Population data'));
add(P('Three open gridded population products for 2020, the latest year common to all three, were used: WorldPop (unconstrained, 100 m) [@tatem], the Global Human Settlement Layer population grid GHS-POP R2023A (100 m) [@pesaresi] and the Meta High Resolution Settlement Layer (HRSL, 30 m) [@tiecke]. Each was converted to population density, averaged to a common 3 arc-second grid (about 100 m) aligned with the flood grid and multiplied by cell area, which preserves totals. A small number of negative fill values in GHSL along the coast were set to zero. The products give 56.5 million (WorldPop), 58.1 million (GHSL) and 54.3 million (HRSL) people in the study area.'));
add(H2('2.5. Reference data'));
add(P('Two independent references were used. First, the Copernicus Emergency Management Service delineation maps of activation EMSR629 [@emsr] cover three areas of interest around Larkana (AOI01), Shikarpur (AOI02) and Jacobabad (AOI03), all of them severely flooded. Second, UNOSAT published district tables of population exposed to satellite-detected flood water, based on WorldPop 2020, for 25–31 August and 1–7 September 2022 [@unosat]. Permanent water was taken from the JRC Global Surface Water occurrence layer (occurrence ≥ 90%) [@pekel].'));
add(FIG(1), CAP('Fig. 1.', 'Study area and the flood of the first window (13–25 August 2022). (a) Flooded fraction of each 1 km cell (U-Net ensemble, flood reference A); cells with less than 1% flooding are left blank. (b) People exposed per 1 km cell (WorldPop 2020, counting rule R1), on a logarithmic scale. (c) Share of each district\u2019s population exposed (WorldPop 2020, rule R1); values are printed for districts with 40% or more. Red outlines in (a) and (b) show the Copernicus EMSR629 areas of interest. District boundaries are from FAO GAUL 2015. Map lines delineate study areas and do not necessarily depict accepted national boundaries.'));

add(H1('3. Methods'));
add(H2('3.1. Flood mapping models'));
add(P('Two segmentation architectures with a ResNet-34 encoder were trained: U-Net [@ronneberger] and DeepLabV3+ [@chen]. Each architecture was trained five times with different random seeds (0–4), giving ten models. The inputs were the normalised VV and VH backscatter; training used random 256 × 256 crops with horizontal and vertical flips, a combined binary cross-entropy and Dice loss, the AdamW optimiser (learning rate 10^−3^, weight decay 10^−4^) with a cosine schedule for 80 epochs, and the checkpoint with the best validation IoU was kept. The ensemble prediction of each architecture is the mean probability of its five models. A pixel was classed as water when the probability exceeded 0.5. Accuracy on Sen1Floods11 is reported as IoU, and calibration as the expected calibration error (ECE) over ten probability bins [@guo]. Against EMSR629, the critical success index (CSI = TP/(TP + FP + FN), equal to IoU) was computed at 9 m within each area of interest for every window.'));
add(H2('3.2. Exposed population under different analyst choices'));
add(P('For every 100 m cell, the flooded fraction *f* is the share of its 100 pixels classed as flood water. Five analyst choices were varied:'));
add(P('*AI model* – each of the ten single models (the two ensembles were also computed but used only as baselines). *Flood reference* – (A) water in the window but not in the dry-season image; (B) water in the window minus JRC permanent water; (C) all water in the window, with no reference. *Image date* – the four windows w1–w4, plus a "maximum" option that takes, for each cell, the largest flooded fraction of the four windows, mimicking cumulative flood-extent products. *Population map* – WorldPop, GHSL or HRSL. *Counting rule* – (R1) area-weighted: population × *f*; (R2) any flooded pixel: the whole population of a cell is counted if *f* > 0; (R3) majority at 100 m: counted if *f* ≥ 0.5; (R4) majority at 1 km: the population of a 1 km cell is counted if its mean *f* ≥ 0.5.'));
add(P('This gives 10 × 3 × 5 × 3 × 4 = 1,800 single-model estimates. The baseline estimate uses the U-Net ensemble, reference A, rule R1, WorldPop and the window with the largest exposure (w1).'));
add(H2('3.3. Decomposing the disagreement'));
add(P('Because the design is fully crossed and balanced, the total sum of squares of the 1,800 estimates can be split into main effects [@saltelli]. For choice *j* with levels *l*, the main-effect share is S~j~ = Σ~l~ n~l~ (ȳ~l~ − ȳ)² / Σ~i~ (y~i~ − ȳ)², where ȳ~l~ is the mean of the n~l~ estimates at level *l* and ȳ is the grand mean. The remainder, 1 − Σ~j~ S~j~, is attributed to interactions. The share of the architecture (U-Net vs DeepLabV3+) was computed in the same way as a part of the AI-model share. Because shares depend on which options are included, the decomposition was repeated after removing the most extreme options (rule R2, the "maximum" date, GHSL, and all three together), for each architecture separately, and on log-transformed exposure. A one-at-a-time analysis was also made, changing one choice at a time from the baseline.'));
add(H2('3.4. Conformal range for model error'));
add(P('The spread among ten models trained on the same data measures only part of the map error. We therefore built a conformal prediction range for the flooded share of an area [@vovk05,lei,angelopoulos]. For each Sen1Floods11 chip with more than 25% labelled pixels, the predicted water share *s* (ensemble) and the true share *t* were computed, and the score r = ln[(t + κ)/(s + κ)] with κ = 0.01 was used, so that the range scales with the predicted share. With *n* calibration scores sorted in increasing order, the lower and upper bounds of a 90% range (α = 0.1) are the ⌊(n + 1)α/2⌋-th and ⌈(n + 1)(1 − α/2)⌉-th scores, which gives finite-sample coverage of at least 90% under exchangeability. Because errors differ between nearly dry and heavily flooded areas, a Mondrian (group-conditional) version [@vovk13] calibrates each of three groups of predicted share (< 2%, 2–10% and ≥ 10%) separately; a group with fewer than 20 calibration chips would be merged with its neighbour. Coverage was first checked by calibrating on the validation split and testing on the test split and the Bolivia event; the final range was calibrated on the validation and test splits together (171 chips) and tested on Bolivia (15 chips). As an external check, the ratio of true to predicted flooded area in each EMSR629 area of interest (precision/recall) was compared with the range.'));
add(P('To apply the range to the study area, each 9 km tile received the bounds of its predicted share group, and the tile\u2019s baseline exposure was multiplied by the lower and upper ratios (bound/predicted share). The tile values were then summed. Summing the bounds assumes that errors in all tiles move in the same direction, so the range for the total is conservative.'));
add(H2('3.5. Missing satellite pass'));
add(P('For the peak window, each 100 m cell is associated with the relative orbit of its latest observation. For each orbit, we computed the change in baseline exposure if the cells it observed were (i) left without data, so that their exposure is lost, or (ii) filled with the flood map of the next window, a common practical fix.'));
add(H2('3.6. Comparison with UNOSAT'));
add(P('UNOSAT reports exposure for the current districts of Pakistan, several of which were created after 2015. Current districts were therefore merged to match the GAUL 2015 units (for example, Larkana with Kambar Shahdad Kot, Jacobabad with Kashmore, Dadu with Jamshoro, Thatta with Sujawal and the six Karachi districts into one), giving 23 comparable units. Our estimate for the second window (25 August–6 September), which overlaps the UNOSAT dates, was compared with UNOSAT using totals and Pearson and Spearman correlations.'));

add(H1('4. Results'));
add(H2('4.1. Model skill'));
add(P('Both architectures reached similar accuracy on Sen1Floods11 (Table 1). On the held-out Bolivia event, the DeepLabV3+ ensemble was more accurate (IoU 0.678 vs 0.613) and better calibrated (ECE 0.028 vs 0.049) than the U-Net ensemble. Against the EMSR629 expert maps, the best window gave a CSI of 0.60–0.62 near Larkana, 0.69–0.70 near Shikarpur and 0.49–0.50 near Jacobabad, with the two architectures within 0.02 of each other. Both ensembles mapped about 30,400–30,500 km² of new flood water (rule A) in the first window, 17% of the study area. With DeepLabV3+, the area fell to 26,600, 21,871 and 15,561 km² in the following windows as water receded.'));
add(new Paragraph({ children: [new TextRun({ text: 'Table 1. ', bold: true, font: FONT, size: 22 }), ...runs('Accuracy of the two model ensembles on Sen1Floods11 (IoU and expected calibration error, ECE) and against the Copernicus EMSR629 expert maps (critical success index, CSI, best of the four windows), with the resulting flood area and baseline exposure.', { size: 22 })], spacing: { before: 200, after: 80, line: 300 }, keepNext: true }));
add(table([4200, 2400, 2400], [
  ['Metric', 'U-Net ensemble', 'DeepLabV3+ ensemble'],
  ['Sen1Floods11', '', ''],
  ['IoU / ECE, validation split', '0.632 / 0.025', '0.638 / 0.019'],
  ['IoU / ECE, test split', '0.668 / 0.026', '0.668 / 0.022'],
  ['IoU / ECE, Bolivia (held out)', '0.613 / 0.049', '0.678 / 0.028'],
  ['EMSR629 (CSI)', '', ''],
  ['AOI01 Larkana', '0.597', '0.618'],
  ['AOI02 Shikarpur', '0.692', '0.699'],
  ['AOI03 Jacobabad', '0.491', '0.496'],
  ['Study area, 13–25 August 2022', '', ''],
  ['New flood water, reference A (km²)', '30,478', '30,392'],
  ['People exposed, R1, WorldPop (million)', '9.79', '10.08'],
], 1, [1, 5, 9]));

add(H2('4.2. How many people were exposed?'));
add(P('At the baseline (U-Net ensemble, reference A, rule R1, WorldPop, 13–25 August), 9.79 million people were exposed, 17.3% of the population of the study area. The DeepLabV3+ ensemble gave 10.08 million (+3%). The same flood maps gave only 3.40 million people (5.9%) with GHSL and 4.55 million (8.4%) with HRSL. Exposure was highest in the first window and declined to 7.66, 6.22 and 4.48 million in the following windows; the cell-wise maximum over all windows gave 12.46 million (Fig. 2). Counting every cell with any flooded pixel (R2) raised the first-window estimate to 14.87 million, and to 19.28 million when combined with the maximum over all dates. The majority rules gave slightly lower values than R1 (9.61 million for R3 and 8.56 million for R4). The most exposed districts were Larkana (2.04 million), Jacobabad (1.49 million) and Shikarpur (1.01 million), where 63–69% of the district population was exposed (Fig. 1c).'));
add(P('Across all 1,800 single-model combinations, the estimates ranged from 1.04 to 21.88 million people, a factor of 21 between the lowest and the highest.'));
add(FIG(2), CAP('Fig. 2.', 'People exposed in the study area by image date and counting rule, for each population map (flood reference A). Lines show the U-Net ensemble; shaded bands show the range of the ten single models (shown for R1 and R2 only, for clarity). Stars show the UNOSAT estimates for the same area (WorldPop 2020) for 25–31 August and 1–7 September 2022.'));

add(H2('4.3. Where does the disagreement come from?'));
add(P('The counting rule explained 34% of the variance of the 1,800 estimates, the image date 29%, the population map 24% and the AI model 6%; the flood reference explained 0.1% and interactions 7% (Fig. 3). Within the AI-model share, the difference between the two architectures explained only 0.05%; almost all of it came from differences between seeds of the same architecture, in particular among the DeepLabV3+ models (11% when only DeepLabV3+ models were analysed, against 0.9% for U-Net only).'));
add(P('The robustness analysis showed which of these results are stable. The large counting-rule share was caused almost entirely by rule R2: without R2, the rule share fell to 0.6%, and the image date (40%) and population map (37%) dominated. The image date and population map remained important in every subset (15–40% and 16–37%, respectively). Removing the "maximum" date reduced the date share to 15%, and removing GHSL reduced the population-map share to 16%. The AI-model share ranged from 1% to 19%, and the flood-reference share never exceeded 0.4%. The results on a log scale were similar to those on the original scale.'));
add(P('The one-at-a-time analysis around the baseline (Table 2) gave the same ranking. Changing the date moved the estimate between 4.48 and 12.46 million, the population map between 3.40 and 9.79 million, the counting rule between 8.56 and 14.87 million and the AI model between 7.19 and 11.55 million, while the flood reference changed it by less than 3% (9.79–10.04 million).'));
add(FIG(3), CAP('Fig. 3.', 'Share of the variance of exposed population explained by each analyst choice (main effects), for all 1,800 single-model combinations and for subsets that remove the most extreme options, use only one architecture or use log-transformed exposure. Numbers are percentages (shown when ≥ 7%). The flood-reference share is below 0.5% in all cases and is barely visible.'));

add(H2('4.4. Model-error range'));
add(P('The single-group conformal range, calibrated on the validation and test chips, allowed the true flooded share to lie between 0.52 and 3.67 times the predicted share. The Mondrian version gave group-specific multipliers of 0.70–5.81 for nearly dry areas (< 2% predicted water, 88 chips), 0.13–8.44 for areas with 2–10% water (38 chips) and 0.53–2.11 for heavily flooded areas (≥ 10%, 45 chips). At the flood peak, 45%, 17% and 38% of the tiles fell in these three groups. When calibrated on the validation split alone, the U-Net Mondrian range covered 98.8% of the test chips and 93.3% of the Bolivia chips (target 90%). Calibrated on validation and test together, it covered 12 of the 15 Bolivia chips (80%); with so few chips, this estimate is uncertain. For DeepLabV3+, coverage was 86.7–93.3% in all checks. Against EMSR629, the ratio of true to predicted flooded area lay inside the range in all 12 cases (3 areas × 2 architectures × 2 windows) for the first two windows, which are closest to the Copernicus image dates. It fell outside in some later windows, when the water had receded relative to the Copernicus maps.'));
add(P('Applied to the study area, the baseline of 9.79 million people had a 90% model-error range of 4.74–20.90 million (Mondrian) or 4.91–21.80 million (single group). For the DeepLabV3+ ensemble, the range was 3.94–19.29 million around 10.08 million. These ranges are almost four times wider than the spread among the ten single models at the baseline (7.19–11.55 million). Expressed as multipliers, the models disagreed by a factor of 0.73–1.18 around the baseline, while the conformal range implied 0.48–2.14.'));

add(H2('4.5. Missing satellite pass'));
add(P('In the first window, three relative orbits observed nearly all of the study area. Orbit 144 provided the latest image for cells holding 55% of the population and 91% of the baseline exposure. Without this pass, the exposure estimate would have fallen by 90.7% (Table 2). Filling the gap with the next window reduced the loss to 29.4%, because much of the water had receded by then. Orbits 78 (36% of the population) and 71 (8%) changed the estimate by −6.9% and −2.3% if left blank, and by +6.1% and +1.6% if filled.'));
add(new Paragraph({ children: [new TextRun({ text: 'Table 2. ', bold: true, font: FONT, size: 22 }), ...runs('Sensitivity of the baseline exposure (U-Net ensemble, reference A, rule R1, WorldPop, 13–25 August 2022: 9.79 million people) to one analyst choice at a time, the 90% conformal model-error range and the effect of a missing Sentinel-1 orbit.', { size: 22 })], spacing: { before: 200, after: 80, line: 300 }, keepNext: true }));
add(table([3900, 2300, 2800], [
  ['Item', 'People exposed (million) or change', 'Option giving lowest / highest value'],
  ['One choice changed, others at baseline', '', ''],
  ['Flood reference (3 options)', '9.79–10.04', 'A / C'],
  ['AI model (10 single models)', '7.19–11.55', 'DeepLabV3+ models 4 / 3'],
  ['Counting rule (4 rules)', '8.56–14.87', 'R4 / R2'],
  ['Population map (3 maps)', '3.40–9.79', 'GHSL / WorldPop'],
  ['Image date (4 windows + maximum)', '4.48–12.46', '18–30 Sep / maximum'],
  ['90% conformal range for model error', '', ''],
  ['U-Net, single group', '4.91–21.80', 'around 9.79'],
  ['U-Net, Mondrian (3 groups)', '4.74–20.90', 'around 9.79'],
  ['DeepLabV3+, Mondrian (3 groups)', '3.94–19.29', 'around 10.08'],
  ['Orbit missing (share of population observed)', '', ''],
  ['Orbit 144 (55%)', '−90.7% / −29.4%', 'left blank / filled from next window'],
  ['Orbit 78 (36%)', '−6.9% / +6.1%', 'left blank / filled from next window'],
  ['Orbit 71 (8%)', '−2.3% / +1.6%', 'left blank / filled from next window'],
], 1, [1, 7, 11]));

add(H2('4.6. Comparison with UNOSAT'));
add(P('For the study area, UNOSAT reported 18.83 million people exposed on 25–31 August and 18.29 million on 1–7 September 2022. Our baseline rule for the overlapping window (R1, 25 August–6 September) gave 7.66 million, 2.5 times less. At the district level, however, the two agreed closely in ranking (Spearman ρ = 0.90, Pearson r = 0.93; Fig. 4a), and UNOSAT was higher than our estimate by a median factor of 2.4 in all units except Karachi. The difference in totals was explained by the counting rule and the date: counting the whole population of any partly flooded cell (R2) raised our estimate to 12.91 million, and R2 combined with the maximum over all dates gave 19.28 million, within 3% of UNOSAT (Fig. 4b). Both products used WorldPop 2020, so the population map did not contribute to this difference.'));
add(FIG(4), CAP('Fig. 4.', 'Comparison with UNOSAT (WorldPop 2020 in both cases). (a) People exposed per district (23 units after merging districts created since 2015) from this study (25 August–6 September, rule R1, U-Net ensemble) and from UNOSAT (25–31 August). The dashed line is 1:1 and the dotted line 2:1. (b) Totals for the study area under three of our counting options and from UNOSAT.'));

add(H1('5. Discussion'));
add(H2('5.1. The disagreement is mostly about definitions, not algorithms'));
add(P('The main result is that the largest differences between exposure estimates for the 2022 floods came from choices that are made after the flood map is produced: how a partly flooded cell is counted, which date or combination of dates is used and which population layer is chosen. Together, these explained 86% of the variance, while the AI model explained 6% and the pre-flood reference almost nothing. This means that two estimates can differ by a factor of two to three even if they use the same satellite images and equally good flood maps. The comparison with UNOSAT illustrates this well: the district rankings agreed (ρ = 0.90), and the difference in totals disappeared when our counting rule and date accumulation were changed. Neither number is wrong; they measure different things. The area-weighted rule R1 estimates the number of people living on flooded land, whereas the any-pixel rule R2 over all dates is closer to the number of people living in neighbourhoods that were touched by water at some time during the event.'));
add(P('The population map mattered more than expected. With the same flood maps, GHSL gave about one third and HRSL about one half of the WorldPop estimate. GHSL and HRSL concentrate people in built-up cells, while WorldPop spreads people more evenly over cells. In the lower Indus plain, flood water detected by radar lies mostly in fields, and villages often sit on slightly raised ground or are not mapped as water because buildings scatter the radar signal. Layers that place people only in built-up cells therefore count fewer people in water. This agrees with earlier findings that the population layer can change flood exposure estimates substantially, especially in rural areas [@smith,mohanty,zhang,bersabe], and it shows that the choice of layer should be stated whenever exposure is reported.'));
add(P('The flood reference, by contrast, hardly mattered (< 3%). In the dry season before the flood, little water was present outside the Indus and its canals, so removing pre-flood water or JRC permanent water changed little. This may be different in wetter regions or in seasons when rice fields are irrigated.'));
add(H2('5.2. Model ensembles understate map error'));
add(P('A common way to show the uncertainty of an AI flood map is to compare several models or seeds. Here, ten models trained on the same data agreed within a factor of 0.73–1.18 around the baseline, and the architecture made almost no difference. The conformal range, which is based on how well the predicted water share matched the true share on independent labelled chips, implied a factor of about 0.48–2.14. Seed and architecture spread therefore covered less than a third of the likely model error. Low disagreement between models trained on the same data does not mean that the map is right; the models can share the same errors, for example in vegetation or built-up areas where radar cannot see water. The conformal range has a clear meaning: under exchangeability, it contains the true flooded share of at least 90% of new areas. The EMSR629 check, in which the true flooded area fell inside the range in all cases for the first two windows, supports its use in this region. The Mondrian version narrowed the range only slightly in this study, because nearly dry and moderately flooded tiles still had wide group ranges; with more labelled chips per group, the gain would probably be larger.'));
add(H2('5.3. Missing passes are a hidden source of error'));
add(P('With a single Sentinel-1 satellite, one orbit supplied the latest image for most of the flooded population at the peak. Had that pass failed, the estimate would have dropped by 91%; filling the gap from the next window still lost 29%, because the flood was receding. Such gaps are invisible in a final number unless coverage is reported. Exposure products should therefore state, for each date, which parts of the area were observed and how gaps were filled. Combining passes from several orbits or sensors, as in the "maximum" option, reduces this risk but increases the estimate, because it accumulates water seen on different dates.'));
add(H2('5.4. Recommendations for reporting exposure'));
add(P('Based on these results, we suggest that satellite-based exposure figures used in disaster response include at least: (1) the counting rule (area-weighted, any-pixel or majority, and the cell size); (2) the image dates and whether extents were accumulated over time; (3) the population layer and its year; (4) the observed share of the area and how gaps were filled; and (5) a model-error range, for example a conformal range calibrated on labelled data, rather than the spread of an ensemble alone. Reporting these items costs little and makes it possible to compare figures from different agencies, such as the UNOSAT and Copernicus products and national situation reports, during the response.'));
add(H2('5.5. Limitations'));
add(P('Several limitations should be noted. The population maps describe 2020 and do not account for growth or for displacement during the flood. Radar cannot detect water under dense vegetation or between buildings, so all rules probably underestimate exposure in villages and towns; Karachi, where our estimate exceeded UNOSAT\u2019s, shows that urban areas are uncertain in both directions. The models were trained on Sen1Floods11, which contains no Pakistani events; the conformal range assumes that Sen1Floods11 chips are exchangeable with tiles of the study area, and the chips (about 5 km) are smaller than our tiles (about 9 km). The final coverage check rests on only 15 Bolivia chips, and the EMSR629 check covers three areas mapped on single dates. The methods used by UNOSAT were not available to us in detail, so the agreement with our R2 option shows consistency, not identity. Finally, the variance shares depend on which options are included; we tested this with several subsets, but other studies with other options may find different shares. The ranking that date and population layer are always important, and the flood reference is not, held in every subset we tested.'));

add(H1('6. Conclusions'));
add(P('For the 2022 Pakistan floods, satellite-based estimates of people exposed in the lower Indus basin ranged from 1.0 to 21.9 million, depending on reasonable analyst choices. Most of this range came from the counting rule, the image date and the population map; the choice of AI model and pre-flood reference mattered much less. However, the error of the flood map itself is larger than the spread of a model ensemble suggests, and a conformal range of roughly half to twice the baseline is a more honest statement of it. A single missed satellite pass could have removed most of the exposed population from the estimate. A widely used UN figure could be reproduced when the same definitions were applied. Exposure estimates are therefore most useful when they are reported together with their definitions, their data gaps and a calibrated range for model error.'));

// ---------------------------------------------------------------- declarations (before references)
const decl = [];
const addD = (...x) => decl.push(...x);
addD(H1('CRediT authorship contribution statement'));
addD(P('{{Muqeet Ahmad: Conceptualization, Methodology, Software, Formal analysis, Investigation, Visualization, Writing – original draft. Hizbullah Khan Jadoon: Validation, Data curation, Writing – review & editing. [Authors to confirm.]}}'));
addD(H1('Declaration of generative AI and AI-assisted technologies in the manuscript preparation process'));
addD(P('During the preparation of this work the authors used Claude (Anthropic) to help write the analysis code and to draft and edit the text. After using this tool, the authors reviewed and edited the content as needed and take full responsibility for the content of the published article.'));
addD(H1('Funding'));
addD(P('This research did not receive any specific grant from funding agencies in the public, commercial, or not-for-profit sectors.'));
addD(H1('Declaration of competing interest'));
addD(P('The authors declare that they have no known competing financial interests or personal relationships that could have appeared to influence the work reported in this paper.'));
addD(H1('Data availability'));
addD(P('All input data are openly available: Sen1Floods11, Sentinel-1 (Copernicus, via Google Earth Engine), WorldPop, GHSL, Meta HRSL, JRC Global Surface Water, FAO GAUL, Copernicus EMSR629 and the UNOSAT exposure tables. The notebooks used for training, mapping and the exposure analysis, and the derived result tables, are available at https://github.com/muqeetahmaad9/pakistan-flood-exposure-uncertainty.'));
addD(H1('Acknowledgements'));
addD(P('We thank the providers of the open data used in this study: the Sen1Floods11 team, the Copernicus programme and Emergency Management Service, UNOSAT, WorldPop, the Joint Research Centre of the European Commission, Meta and CIESIN, and Google Earth Engine.'));

// ---------------------------------------------------------------- assemble
const front = [
  new Paragraph({ children: [new TextRun({ text: TITLE, bold: true, font: FONT, size: 32 })], spacing: { after: 240, line: 360 } }),
  new Paragraph({ children: [new TextRun({ text: 'Muqeet Ahmad', font: FONT, size: 24 }), new TextRun({ text: 'a,*', superScript: true, font: FONT, size: 24 }),
    new TextRun({ text: ', Hizbullah Khan Jadoon', font: FONT, size: 24 }), new TextRun({ text: 'a', superScript: true, font: FONT, size: 24 })], spacing: { after: 120 } }),
  new Paragraph({ children: [new TextRun({ text: 'a', superScript: true, font: FONT, size: 22 }), new TextRun({ text: ' National Disaster Management Authority (NDMA), Islamabad, Pakistan', italics: true, font: FONT, size: 22 })], spacing: { after: 120 } }),
  new Paragraph({ children: [new TextRun({ text: '* Corresponding author. E-mail addresses: muqeetahmad155@gmail.com (M. Ahmad), hizbullahkj1998@gmail.com (H.K. Jadoon).', font: FONT, size: 22 })], spacing: { after: 360 } }),
  new Paragraph({ children: [new TextRun({ text: 'Abstract', bold: true, font: FONT, size: 26 })], spacing: { after: 120 } }),
  P(ABSTRACT),
  new Paragraph({ children: [new TextRun({ text: 'Keywords: ', bold: true, font: FONT, size: 24 }), new TextRun({ text: KEYWORDS, font: FONT, size: 24 })], spacing: { before: 120, after: 240 } }),
];
const refs = [H1('References'), ...order.map((k, i) => new Paragraph({
  children: runs(`[${i + 1}] ${REFS[k]}`, { size: 22 }), spacing: { after: 80, line: 276 }, indent: { left: 567, hanging: 567 } }))];
const unused = Object.keys(REFS).filter(k => !order.includes(k));
if (unused.length) console.log('UNUSED refs:', unused.join(', '));

const doc = new Document({
  styles: { default: { document: { run: { font: FONT, size: 24 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 26, bold: true }, paragraph: { spacing: { before: 280, after: 120 }, keepNext: true, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 24, bold: true, italics: true }, paragraph: { spacing: { before: 200, after: 100 }, keepNext: true, outlineLevel: 1 } }] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } },
      lineNumbers: { countBy: 1, restart: LineNumberRestartFormat.CONTINUOUS } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 20 })] })] }) },
    children: [...front, ...body, ...decl, ...refs],
  }],
});
Packer.toBuffer(doc).then(b => { const MN = process.argv[4] || "Manuscript.docx"; fs.writeFileSync(`${OUTDIR}/${MN}`, b); console.log(MN + " written"); });

// word counts
const words = s => s.replace(/\[@[^\]]+\]/g, '').split(/\s+/).filter(Boolean).length;
const src = fs.readFileSync(__filename, 'utf8');
console.log('abstract words:', words(ABSTRACT));

// ---------------------------------------------------------------- highlights
const HL = ['Exposure to the 2022 Pakistan floods ranged 1.0–21.9 million across analyst choices',
  'Counting rule, image date and population map explain most of the disagreement',
  'The AI model explains only 6%; model ensembles understate the flood-map error',
  'A conformal range gives 4.7–20.9 million people around a 9.8 million baseline',
  'One missed Sentinel-1 pass could have removed 91% of the exposed population'];
HL.forEach(h => console.log(h.length, h));
const hdoc = new Document({ sections: [{ children: [
  new Paragraph({ children: [new TextRun({ text: 'Highlights', bold: true, font: FONT, size: 28 })], spacing: { after: 200 } }),
  ...HL.map(h => new Paragraph({ bullet: { level: 0 }, children: [new TextRun({ text: h, font: FONT, size: 24 })], spacing: { after: 120 } }))] }] });
Packer.toBuffer(hdoc).then(b => { fs.writeFileSync(`${OUTDIR}/Highlights.docx`, b); console.log('Highlights.docx written'); });
module.exports = { body };
