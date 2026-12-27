export type Category = "RM" | "PM";

export type ClassificationSuggestion = {
  category: Category;
  sub_category: string;
  confidence: "high" | "medium" | "low";
  reason: string;
};

export function suggestClassification(
  itemName: string,
  uom = ""
): ClassificationSuggestion {
  const name = itemName.toUpperCase();
  const unit = uom.toUpperCase();

  // --- PM Rules ---
  if (/\b(CTN|CARTON|MASTER\s*CTN|INNER\s*CTN)\b/.test(name)) {
    return {
      category: "PM",
      sub_category: "Carton",
      confidence: "high",
      reason: "Matched carton keyword (CTN/CARTON)",
    };
  }
  if (/\b(BARCODE|BAR\s*CTN|BAR\s*CODE)\b/.test(name)) {
    return {
      category: "PM",
      sub_category: "Barcode",
      confidence: "high",
      reason: "Matched barcode keyword",
    };
  }
  if (/\b(IML|LABEL)\b/.test(name)) {
    return {
      category: "PM",
      sub_category: "Label / IML",
      confidence: "high",
      reason: "Matched IML/Label keyword",
    };
  }
  if (/\b(STICKER|STK)\b/.test(name)) {
    return {
      category: "PM",
      sub_category: "Sticker",
      confidence: "high",
      reason: "Matched sticker keyword",
    };
  }
  if (/\b(AIR\s*BUBBLE|BUBBLE\s*BAG|NON\s*WOVEN\s*BAG|BAG)\b/.test(name) && /(\d+\s*("|''|IN|X|CM|MM))/.test(name)) {
    return {
      category: "PM",
      sub_category: "Bag",
      confidence: "high",
      reason: "Matched bag keyword with dimensions",
    };
  }
  if (/\b(POLY|LDPE\s*POLY|PP\s*POLY|SHRINK|POUCH)\b/.test(name)) {
    return {
      category: "PM",
      sub_category: "Poly",
      confidence: "high",
      reason: "Matched poly/shrink/pouch keyword",
    };
  }
  if (/\b(MRP)\b/.test(name)) {
    return {
      category: "PM",
      sub_category: "MRP",
      confidence: "high",
      reason: "Matched MRP tag keyword",
    };
  }
  if (/\b(SCREW|BOLT|NUT|WASHER|HINGE|CLIP|SPRING|MAGNET|RIVET|WHEEL|CASTER|HANDLE|HOOK|ZIPPER|LOCK)\b/.test(name)) {
    return {
      category: "PM",
      sub_category: "Hardware / Component",
      confidence: "medium",
      reason: "Matched hardware/component keyword",
    };
  }
  if (/\b(TAPE|GUM|STRAPPING|STRETCH\s*FILM|BOPP|FOAM|THERMOCOL|PARTITION|DIVIDER|PAD)\b/.test(name)) {
    return {
      category: "PM",
      sub_category: "Other PM",
      confidence: "medium",
      reason: "Matched packaging consumable keyword",
    };
  }

  // --- RM Rules ---
  if (/\b(MB|M\.B|MASTER\s*BATCH|MASTERBATCH|COOL\s*GRAY|PANTONE|COLORANT|PIGMENT)\b/.test(name)) {
    return {
      category: "RM",
      sub_category: "MB",
      confidence: "high",
      reason: "Matched masterbatch/color keyword",
    };
  }
  if (/\b(CRUSH|CHIPS|SCRAP|RECYCLE|REGRIND|REPRO)\b/.test(name)) {
    return {
      category: "RM",
      sub_category: "Chips / Crush / Scrap",
      confidence: "high",
      reason: "Matched crush/chips/scrap/recycle keyword",
    };
  }
  if (/\b(FILLER|CACO3|CALCIUM|TALC)\b/.test(name)) {
    return {
      category: "RM",
      sub_category: "Filler",
      confidence: "high",
      reason: "Matched filler keyword",
    };
  }
  if (/\b(PP|HDPE|LDPE|LLDPE|ABS|HIPS|GPPS|PVC|PET|POM|NYLON|PC|TPR|TPE|EVA|RESIN|VIRGIN|COPOLYMER|HOMOPOLYMER)\b/.test(name) || unit === "KG" || unit === "KILOGRAM") {
    return {
      category: "RM",
      sub_category: "Resin / Virgin RM",
      confidence: unit === "KG" || unit === "KILOGRAM" ? "medium" : "high",
      reason: unit === "KG" || unit === "KILOGRAM" ? "Matched KG unit (likely RM/Resin)" : "Matched resin polymer keyword",
    };
  }
  if (/\b(BODY|LID|COVER|CAP|TOP|BASE|PART|INSERT|TRAY|FRAME|DOOR|WHEEL|SFG)\b/.test(name)) {
    return {
      category: "RM",
      sub_category: "SFG",
      confidence: "low",
      reason: "Matched molded component keyword (verify SFG vs FG/PM)",
    };
  }

  return {
    category: "PM",
    sub_category: "Other PM",
    confidence: "low",
    reason: "No strong rule match — please verify manually",
  };
}
