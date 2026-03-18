const mongoose = require("mongoose");
const ExcelJS = require("exceljs");
const XLSX = require("xlsx");

const Project = require("../models/Project");
const GoogleSerpRanking = require("../models/GoogleSerpRanking");
const GoogleSerpFeaturedSnippet = require("../models/GoogleSerpFeaturedSnippet");
const GoogleSerpPeopleAlsoAsk = require("../models/GoogleSerpPeopleAlsoAsk");
const GoogleSerpAIOverview = require("../models/GoogleSerpAIOverview");
const GoogleSerpShopping = require("../models/GoogleSerpShopping");
const GoogleSerpTopStories = require("../models/GoogleSerpTopStories");
const GoogleSerpLocalPack = require("../models/GoogleSerpLocalPack");
const GoogleSerpVideo = require("../models/GoogleSerpVideo");
const GoogleSerpImages = require("../models/GoogleSerpImages");
const GoogleSerpShortVideos = require("../models/GoogleSerpShortVideos");
const GoogleSerpDiscussionsAndForums = require("../models/GoogleSerpDiscussionsAndForums");
const { extractIdentifier, isOwnedByProject, buildAllowedExcelKeywordSet, buildExcelContext, normalizeDomain, generateCacheKey, getCachedData, buildOptimizedKeywordStatsAggregation, fetchSerpTableDataSimple, normalizeBrandName, readExcelFile } = require("../utils/helper");
const GoogleSerpApp = require("../models/GoogleSerpApp");
const ProjectMetricsDaily = require("../models/ProjectMetricsDaily");
const SearchVolume = require("../models/SearchVolume");
const Keyword = require("../models/Keyword");
const KeywordDailyTS = require("../models/KeywordDailyTS");


const SERP_FEATURE_LABELS = {
  featured_snippet: "Featured Snippet",
  people_also_ask: "People Also Ask",
  ai_overview: "AI Overview",
  videos: "Videos",
  images: "Images",
  top_stories: "Top Stories",
  local_pack: "Local Pack",
  shopping: "Shopping",
  discussions_forums: "Discussions / Forums",
  app_pack: "App Pack"
};

const getChangePercent = (current, previous) => {
  if (!previous || previous === 0) return 0;
  return Math.round(((current - previous) / previous) * 100);
};

const getTrendDirection = (change) => {
  if (change > 0) return "up";
  if (change < 0) return "down";
  return "flat";
};

const formatSigned = (num) => {
  if (num > 0) return `+${num}`;
  return `${num}`; // includes 0 and negatives
};

const normalizeKeyword = (k) =>
  String(k || "").trim().toLowerCase();

exports.getKeywordSummary = async (req, res) => {
  try {
    const { project, startDate, endDate } = req.query;

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    const projectObjectId = new mongoose.Types.ObjectId(project);

    /* ------------------------------
       1) Load Project
    ------------------------------ */
    const projects = await Project.findById(projectObjectId).lean();
    if (!projects) {
      return res.status(404).json({ message: "Project not found" });
    }

    /* ------------------------------
       2) Excel Context + Filters
    ------------------------------ */
    const {
      filteredData,
      keywordBrandMap,
      excelKeywords
    } = await buildExcelContext(project, req.query);

    const rawSet = buildAllowedExcelKeywordSet({
      excelKeywords,
      keywordBrandMap,
      filteredData,
      filterQuery: req.query
    });

    const hasExcelFilters =
      Boolean(req.query.brand) ||
      Boolean(req.query.category) ||
      Boolean(req.query.bucket) ||
      Boolean(req.query.tag) ||
      Boolean(req.query.keyword);

    const normalizeKeyword = (k) => String(k || "").trim().toLowerCase();

    const allowedExcelKeywordSet = new Set(
      Array.from(rawSet).map(normalizeKeyword)
    );

    const normalizeDomain = (url) =>
      url
        .replace(/^https?:\/\//, "")
        .replace(/^www\./, "")
        .replace(/\/$/, "")
        .toLowerCase()
        .trim();

    const cleanDomain = normalizeDomain(projects.project_url);

    const baseMatch = {
      project_id: projectObjectId
    };

    if (allowedExcelKeywordSet.size > 0) {
      baseMatch.$expr = {
        $in: [
          { $toLower: "$keyword" },
          Array.from(allowedExcelKeywordSet)
        ]
      };
    }

    /* ------------------------------
      3) Resolve Comparison Dates (T, T-1, T-2)
   ------------------------------ */

    let dateT, dateTMinus1, dateTMinus2;
    let availableDates = [];

    // Get all unique dates from the database
    const allDates = await GoogleSerpRanking.aggregate([
      {
        $match: {
          project_id: projectObjectId,
          ...(baseMatch.$expr && { $expr: baseMatch.$expr })
        }
      },
      {
        $project: {
          day: {
            $dateToString: {
              format: "%Y-%m-%d",
              date: "$created_at"
            }
          }
        }
      },
      {
        $group: {
          _id: "$day"
        }
      },
      {
        $sort: { _id: -1 } // Sort descending (latest first)
      }
    ]);

    if (!allDates.length) {
      return res.json({
        total_keywords: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Total unique keywords ranking in the selected date range",
          message: "No data available"
        },
        without_changes: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords with same rank in both dates",
          message: "No data available"
        },
        raised: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords with improved ranking",
          message: "No data available"
        },
        dropped: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords with declined ranking",
          message: "No data available"
        },
        new_keywords: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords that gained ranking",
          message: "No data available"
        },
        lost: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords that lost ranking",
          message: "No data available"
        },
        average_position: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Average ranking position",
          message: "No data available"
        }
      });
    }

    availableDates = allDates.map(d => d._id);

    // CASE A → User passed specific dates
    if (startDate && endDate) {
      dateT = endDate;           // Latest (T)
      dateTMinus1 = startDate;   // Previous (T-1)

      // Find T-2 from available dates (date before T-1)
      const tMinus1Index = availableDates.indexOf(dateTMinus1);
      if (tMinus1Index !== -1 && tMinus1Index + 1 < availableDates.length) {
        dateTMinus2 = availableDates[tMinus1Index + 1];
      } else {
        dateTMinus2 = null;
      }
    }
    // CASE B → Auto mode (use latest 3 available dates)
    else {
      dateT = availableDates[0] || null;           // Latest date (T)
      dateTMinus1 = availableDates[1] || null;     // T-1
      dateTMinus2 = availableDates[2] || null;     // T-2
    }

    // Check minimum data requirement
    if (!dateT || !dateTMinus1) {
      // Only one date available - cannot calculate metrics
      return res.json({
        total_keywords: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Total unique keywords ranking in the selected date range",
          message: "Insufficient data - need at least 2 dates for comparison"
        },
        without_changes: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords with same rank in both dates",
          message: "Insufficient data"
        },
        raised: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords with improved ranking",
          message: "Insufficient data"
        },
        dropped: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords with declined ranking",
          message: "Insufficient data"
        },
        new_keywords: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords that gained ranking",
          message: "Insufficient data"
        },
        lost: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Keywords that lost ranking",
          message: "Insufficient data"
        },
        average_position: {
          value: 0,
          change: "N/A",
          trend: "N/A",
          tooltip: "Average ranking position",
          message: "Insufficient data"
        }
      });
    }

    const hasTrendData = Boolean(dateTMinus2); // Need 3 dates for trend

    // Create date ranges for queries
    const dateTStart = new Date(`${dateT}T00:00:00.000Z`);
    const dateTEnd = new Date(`${dateT}T23:59:59.999Z`);
    const dateTMinus1Start = new Date(`${dateTMinus1}T00:00:00.000Z`);
    const dateTMinus1End = new Date(`${dateTMinus1}T23:59:59.999Z`);

    let dateTMinus2Start, dateTMinus2End;
    if (dateTMinus2) {
      dateTMinus2Start = new Date(`${dateTMinus2}T00:00:00.000Z`);
      dateTMinus2End = new Date(`${dateTMinus2}T23:59:59.999Z`);
    }

    /* ------------------------------
       4) GET RANKING DATA FOR ALL DATES (T, T-1, T-2)
    ------------------------------ */
    const matchConditions = [
      { created_at: { $gte: dateTStart, $lte: dateTEnd } },
      { created_at: { $gte: dateTMinus1Start, $lte: dateTMinus1End } }
    ];

    if (dateTMinus2) {
      matchConditions.push({ created_at: { $gte: dateTMinus2Start, $lte: dateTMinus2End } });
    }

    const rankingData = await GoogleSerpRanking.aggregate([
      {
        $match: {
          project_id: projectObjectId,
          $or: matchConditions,
          ...(baseMatch.$expr && { $expr: baseMatch.$expr })
        }
      },
      {
        $addFields: {
          keyword_lc: { $toLower: "$keyword" },
          normalizedDomain: {
            $toLower: {
              $replaceAll: {
                input: {
                  $replaceAll: {
                    input: {
                      $replaceAll: {
                        input: "$domain",
                        find: "https://",
                        replacement: ""
                      }
                    },
                    find: "http://",
                    replacement: ""
                  }
                },
                find: "www.",
                replacement: ""
              }
            }
          },
          correctedRankGroup: {
            $cond: [
              { $eq: ["$rank_group", 0] },
              1,
              "$rank_group"
            ]
          },
          dateLabel: {
            $cond: [
              {
                $and: [
                  { $gte: ["$created_at", dateTStart] },
                  { $lte: ["$created_at", dateTEnd] }
                ]
              },
              "T",
              {
                $cond: [
                  {
                    $and: [
                      { $gte: ["$created_at", dateTMinus1Start] },
                      { $lte: ["$created_at", dateTMinus1End] }
                    ]
                  },
                  "T-1",
                  "T-2"
                ]
              }
            ]
          }
        }
      },
      {
        $match: {
          normalizedDomain: cleanDomain
        }
      },
      {
        $group: {
          _id: {
            keyword: "$keyword_lc",
            dateLabel: "$dateLabel"
          },
          bestRank: { $min: "$correctedRankGroup" }
        }
      },
      {
        $group: {
          _id: "$_id.keyword",
          rankT: {
            $min: {
              $cond: [
                { $eq: ["$_id.dateLabel", "T"] },
                "$bestRank",
                null
              ]
            }
          },
          rankTMinus1: {
            $min: {
              $cond: [
                { $eq: ["$_id.dateLabel", "T-1"] },
                "$bestRank",
                null
              ]
            }
          },
          rankTMinus2: {
            $min: {
              $cond: [
                { $eq: ["$_id.dateLabel", "T-2"] },
                "$bestRank",
                null
              ]
            }
          }
        }
      }
    ]);

    /* ------------------------------
       5) BUILD COMPLETE KEYWORD INVENTORY AND RANKING MAP
    ------------------------------ */

    // Create a map from ranking data for quick lookup
    const rankingKeywordMap = new Map();
    rankingData.forEach(r => {
      rankingKeywordMap.set(r._id, {
        rankT: r.rankT ?? null,
        rankTMinus1: r.rankTMinus1 ?? null,
        rankTMinus2: r.rankTMinus2 ?? null
      });
    });

    // Get ALL keywords from inventory
    let allInventoryKeywords;

    if (hasExcelFilters) {
      // When filters are applied, use the filtered set
      allInventoryKeywords = allowedExcelKeywordSet;
    } else {
      // No filters - get ALL keywords from excelKeywords
      // This is the complete inventory regardless of ranking
      allInventoryKeywords = new Set(
        excelKeywords.map(kw => {
          // Handle different possible structures
          const keywordText = kw.keyword || kw.Keyword || kw;
          return normalizeKeyword(keywordText);
        }).filter(k => k) // Remove empty strings
      );
    }

    /* ------------------------------
       6) PROCESS ALL KEYWORDS FROM INVENTORY
    ------------------------------ */

    // Arrays to store keywords with their rank changes
    // Current period (T vs T-1)
    const newKeywords = [];
    const raisedKeywords = [];
    const droppedKeywords = [];
    const withoutChangeKeywords = [];
    const lostKeywords = [];

    // Previous period (T-1 vs T-2) - for trend calculation
    const prevNewKeywords = [];
    const prevRaisedKeywords = [];
    const prevDroppedKeywords = [];
    const prevWithoutChangeKeywords = [];
    const prevLostKeywords = [];

    let rankSumT = 0, rankCountT = 0;
    let rankSumTMinus1 = 0, rankCountTMinus1 = 0;
    let rankSumTMinus2 = 0, rankCountTMinus2 = 0;

    // Total keywords tracking
    const totalKeywords = allInventoryKeywords.size;

    // Process EVERY keyword in the inventory
    allInventoryKeywords.forEach(keyword => {
      // Get ranking data for this keyword (will be all nulls if never ranked)
      const rankData = rankingKeywordMap.get(keyword) || {
        rankT: null,
        rankTMinus1: null,
        rankTMinus2: null
      };

      const rankT = rankData.rankT;
      const rankTMinus1 = rankData.rankTMinus1;
      const rankTMinus2 = rankData.rankTMinus2;

      // Calculate averages for all dates (only for keywords with actual ranks)
      if (rankT !== null) {
        rankSumT += rankT;
        rankCountT++;
      }

      if (rankTMinus1 !== null) {
        rankSumTMinus1 += rankTMinus1;
        rankCountTMinus1++;
      }

      if (rankTMinus2 !== null) {
        rankSumTMinus2 += rankTMinus2;
        rankCountTMinus2++;
      }

      /* ========================================
         CURRENT PERIOD METRICS (T vs T-1)
      ======================================== */

      // NEW KEYWORD → no T-1 rank but has T rank
      if (rankTMinus1 === null && rankT !== null) {
        newKeywords.push({
          keyword,
          previous_rank: null,
          latest_rank: rankT,
          rank_change: null
        });
      }
      // LOST KEYWORD → had T-1 rank but no T rank
      else if (rankTMinus1 !== null && rankT === null) {
        lostKeywords.push({
          keyword,
          previous_rank: rankTMinus1,
          latest_rank: null,
          rank_change: null
        });
      }
      // WITHOUT CHANGE → both same rank OR both NULL
      else if (rankT === rankTMinus1) {
        // This includes:
        // 1. Both are null (keyword never ranked in either period)
        // 2. Both have the same rank value
        withoutChangeKeywords.push({
          keyword,
          previous_rank: rankTMinus1,
          latest_rank: rankT,
          rank_change: 0,
          status: rankT === null ? 'not_ranking' : 'same_rank'
        });
      }
      // RAISED (improved - rank went down numerically)
      else if (rankT !== null && rankTMinus1 !== null && rankT < rankTMinus1) {
        raisedKeywords.push({
          keyword,
          previous_rank: rankTMinus1,
          latest_rank: rankT,
          rank_change: rankT - rankTMinus1
        });
      }
      // DROPPED (declined - rank went up numerically)
      else if (rankT !== null && rankTMinus1 !== null && rankT > rankTMinus1) {
        droppedKeywords.push({
          keyword,
          previous_rank: rankTMinus1,
          latest_rank: rankT,
          rank_change: rankT - rankTMinus1
        });
      }

      /* ========================================
         PREVIOUS PERIOD METRICS (T-1 vs T-2) - For Trend
      ======================================== */
      if (hasTrendData) {
        // NEW KEYWORD in T-1 → no T-2 rank but has T-1 rank
        if (rankTMinus2 === null && rankTMinus1 !== null) {
          prevNewKeywords.push(keyword);
        }
        // LOST KEYWORD in T-1 → had T-2 rank but no T-1 rank
        else if (rankTMinus2 !== null && rankTMinus1 === null) {
          prevLostKeywords.push(keyword);
        }
        // WITHOUT CHANGE in previous period → both same OR both NULL
        else if (rankTMinus1 === rankTMinus2) {
          prevWithoutChangeKeywords.push(keyword);
        }
        // RAISED in previous period
        else if (rankTMinus1 !== null && rankTMinus2 !== null && rankTMinus1 < rankTMinus2) {
          prevRaisedKeywords.push(keyword);
        }
        // DROPPED in previous period
        else if (rankTMinus1 !== null && rankTMinus2 !== null && rankTMinus1 > rankTMinus2) {
          prevDroppedKeywords.push(keyword);
        }
      }
    });

    // Calculate average positions
    const averagePositionT = rankCountT > 0 ? Number((rankSumT / rankCountT).toFixed(2)) : 0;
    const averagePositionTMinus1 = rankCountTMinus1 > 0 ? Number((rankSumTMinus1 / rankCountTMinus1).toFixed(2)) : 0;
    const averagePositionTMinus2 = rankCountTMinus2 > 0 ? Number((rankSumTMinus2 / rankCountTMinus2).toFixed(2)) : 0;

    /* ------------------------------
       7) VERIFY SUM EQUALS TOTAL KEYWORDS
    ------------------------------ */
    const calculatedSum = newKeywords.length +
      lostKeywords.length +
      raisedKeywords.length +
      droppedKeywords.length +
      withoutChangeKeywords.length;

    /* ------------------------------
       8) CALCULATE CHANGES AND TRENDS
    ------------------------------ */

    // Helper function to calculate change and trend
    const calculateMetricChangeTrend = (currentValue, previousValue) => {
      if (!hasTrendData) {
        return {
          change: "N/A",
          trend: "N/A"
        };
      }

      const changeValue = currentValue - previousValue;
      const changePercent = getChangePercent(currentValue, previousValue);

      return {
        change: changePercent,
        trend: getTrendDirection(changePercent)
      };
    };

    // Calculate changes for each metric
    const newKeywordsMetrics = calculateMetricChangeTrend(newKeywords.length, prevNewKeywords.length);
    const raisedKeywordsMetrics = calculateMetricChangeTrend(raisedKeywords.length, prevRaisedKeywords.length);
    const droppedKeywordsMetrics = calculateMetricChangeTrend(droppedKeywords.length, prevDroppedKeywords.length);
    const withoutChangeMetrics = calculateMetricChangeTrend(withoutChangeKeywords.length, prevWithoutChangeKeywords.length);
    const lostKeywordsMetrics = calculateMetricChangeTrend(lostKeywords.length, prevLostKeywords.length);

    const avgPosChange = hasTrendData
      ? getChangePercent(averagePositionT, averagePositionTMinus1)
      : "N/A";
    const avgPosTrend = hasTrendData
      ? getTrendDirection(avgPosChange)
      : "N/A";

    // Count keywords by status in without_changes
    const withoutChangeSameRank = withoutChangeKeywords.filter(kw => kw.status === 'same_rank').length;
    const withoutChangeNotRanking = withoutChangeKeywords.filter(kw => kw.status === 'not_ranking').length;

    return res.json({
      comparison_info: {
        date_T: dateT,
        date_T_minus_1: dateTMinus1,
        date_T_minus_2: dateTMinus2 || null,
        has_trend_data: hasTrendData,
        message: hasTrendData
          ? "Full trend data available (3 dates)"
          : "Limited data - showing metrics without trend (2 dates only)"
      },
      validation: {
        total_keywords: totalKeywords,
        calculated_sum: calculatedSum,
        sum_matches: calculatedSum === totalKeywords,
        breakdown: {
          new: newKeywords.length,
          lost: lostKeywords.length,
          raised: raisedKeywords.length,
          dropped: droppedKeywords.length,
          without_change: withoutChangeKeywords.length
        }
      },
      total_keywords: {
        value: totalKeywords,
        change: "0",
        trend: "flat",
        tooltip: "Total unique keywords in the keyword inventory",
        note: "This is an inventory count, not a time-based metric"
      },
      new_keywords: {
        value: newKeywords.length,
        change: newKeywordsMetrics.change,
        trend: newKeywordsMetrics.trend,
        tooltip: `Keywords that appeared in ${dateT} but not in ${dateTMinus1}: COUNT(keyword WHERE rank_T IS NOT NULL AND rank_T-1 IS NULL)`,
        previous_period_count: hasTrendData ? prevNewKeywords.length : null,
        examples: newKeywords.slice(0, 5).map(kw => ({
          keyword: kw.keyword,
          rank_at_T: kw.latest_rank
        }))
      },
      raised: {
        value: raisedKeywords.length,
        change: raisedKeywordsMetrics.change,
        trend: raisedKeywordsMetrics.trend,
        tooltip: `Keywords with improved ranking (lower rank number) comparing ${dateT} vs ${dateTMinus1}: COUNT(keyword WHERE rank_T < rank_T-1)`,
        previous_period_count: hasTrendData ? prevRaisedKeywords.length : null,
        examples: raisedKeywords.slice(0, 5).map(kw => ({
          keyword: kw.keyword,
          from_rank: kw.previous_rank,
          to_rank: kw.latest_rank,
          improvement: Math.abs(kw.rank_change)
        }))
      },
      dropped: {
        value: droppedKeywords.length,
        change: droppedKeywordsMetrics.change,
        trend: droppedKeywordsMetrics.trend,
        tooltip: `Keywords with declined ranking (higher rank number) comparing ${dateT} vs ${dateTMinus1}: COUNT(keyword WHERE rank_T > rank_T-1)`,
        previous_period_count: hasTrendData ? prevDroppedKeywords.length : null,
        examples: droppedKeywords.slice(0, 5).map(kw => ({
          keyword: kw.keyword,
          from_rank: kw.previous_rank,
          to_rank: kw.latest_rank,
          decline: kw.rank_change
        }))
      },
      without_changes: {
        value: withoutChangeKeywords.length,
        change: withoutChangeMetrics.change,
        trend: withoutChangeMetrics.trend,
        tooltip: `Keywords with identical rank OR no ranking in both ${dateT} and ${dateTMinus1}: COUNT(keyword WHERE rank_T = rank_T-1 OR (rank_T IS NULL AND rank_T-1 IS NULL))`,
        previous_period_count: hasTrendData ? prevWithoutChangeKeywords.length : null,
        breakdown: {
          same_rank: withoutChangeSameRank,
          not_ranking: withoutChangeNotRanking
        },
        examples: withoutChangeKeywords.slice(0, 5).map(kw => ({
          keyword: kw.keyword,
          rank: kw.latest_rank,
          status: kw.status
        }))
      },
      lost: {
        value: lostKeywords.length,
        change: lostKeywordsMetrics.change,
        trend: lostKeywordsMetrics.trend,
        tooltip: `Keywords that lost their ranking position comparing ${dateT} vs ${dateTMinus1}: COUNT(keyword WHERE rank_T IS NULL AND rank_T-1 IS NOT NULL)`,
        previous_period_count: hasTrendData ? prevLostKeywords.length : null,
        examples: lostKeywords.slice(0, 5).map(kw => ({
          keyword: kw.keyword,
          previous_rank: kw.previous_rank
        }))
      },
      average_position: {
        value: averagePositionT,
        change: avgPosChange,
        trend: avgPosTrend,
        tooltip: `Average ranking position at ${dateT}: AVG(MIN(rank_group) per keyword WHERE domain = project_domain AND rank IS NOT NULL)`,
        value_T: averagePositionT,
        value_T_minus_1: averagePositionTMinus1,
        value_T_minus_2: hasTrendData ? averagePositionTMinus2 : null,
        note: "Average excludes keywords with null ranks"
      }
    });

  } catch (err) {
    console.error("Summary API Error:", err);
    res.status(500).json({ message: "Server error" });
  }
};

const FEATURE_MAP = [
  { key: "featured_snippet", label: "Featured Snippet", model: GoogleSerpFeaturedSnippet },
  { key: "people_also_ask", label: "People Also Ask", model: GoogleSerpPeopleAlsoAsk },
  { key: "ai_overview", label: "AI Overview", model: GoogleSerpAIOverview },
  { key: "local_pack", label: "Local Pack", model: GoogleSerpLocalPack },
  { key: "video_pack", label: "Video Pack", model: GoogleSerpVideo },
  { key: "app_pack", label: "App Pack", model: GoogleSerpApp },
  { key: "image_pack", label: "Image Pack", model: GoogleSerpImages },
  { key: "short_videos", label: "Short Videos", model: GoogleSerpShortVideos },
  { key: "discussions_forums", label: "Discussions & Forums", model: GoogleSerpDiscussionsAndForums },
  { key: "shopping", label: "Shopping", model: GoogleSerpShopping },
  { key: "top_stories", label: "Top Stories", model: GoogleSerpTopStories },
];

// exports.getSerpFeatureSummary = async (req, res) => {
//   try {
//     const { project, startDate, endDate } = req.query;
//     if (!project) return res.status(400).json({ message: "project is required" });

//     const projectObjectId = new mongoose.Types.ObjectId(project);

//     const projectDoc = await Project.findById(projectObjectId).lean();
//     if (!projectDoc) return res.status(404).json({ message: "Project not found" });

//     const { filteredData, keywordBrandMap, excelKeywords } = await buildExcelContext(project, req.query);
//     const allowedExcelKeywordSet = buildAllowedExcelKeywordSet({
//       excelKeywords, keywordBrandMap, filteredData, filterQuery: req.query
//     });

//     const baseMatch = { project_id: projectObjectId };
//     let allowedKeywordsLower = null;

//     if (allowedExcelKeywordSet.size > 0) {
//       const keywords = Array.from(allowedExcelKeywordSet);
//       allowedKeywordsLower = new Set(keywords.map(k => k.toLowerCase()));

//       const keywordVariants = [...new Set([
//         ...keywords,
//         ...keywords.map(k => k.toLowerCase())
//       ])];

//       baseMatch.keyword = { $in: keywordVariants };
//     }

//     // ── Step 1: Get available dates from ranking collection
//     const availableDatesRaw = await GoogleSerpRanking.aggregate([
//       { $match: baseMatch },
//       {
//         $group: {
//           _id: { $dateToString: { format: "%Y-%m-%d", date: "$created_at" } }
//         }
//       },
//       { $sort: { _id: -1 } },
//       { $limit: 10 }
//     ]);

//     const sortedDates = availableDatesRaw.map(d => d._id); // descending: latest first

//     if (sortedDates.length === 0) {
//       return res.json({
//         total_keywords: 0,
//         features: {},
//         distribution: [],
//         message: "No data available"
//       });
//     }

//     // ── Step 2: Resolve T and T-1 only
//     let dateT, dateTMinus1;

//     if (startDate && endDate) {
//       dateT = endDate;
//       // If same date passed for both, treat as single date — no T-1
//       dateTMinus1 = startDate !== endDate ? startDate : null;

//       // If T-1 not in sortedDates (not crawled), set to null
//       if (dateTMinus1 && !sortedDates.includes(dateTMinus1)) {
//         dateTMinus1 = null;
//       }
//     } else {
//       // Auto mode — latest = T, second latest = T-1
//       dateT      = sortedDates[0] || null;
//       dateTMinus1 = sortedDates[1] || null;
//     }

//     if (!dateT) {
//       return res.json({ message: "No data available" });
//     }

//     const hasTM1 = Boolean(dateTMinus1);

//     // ── Step 3: Helper — date range for a single day
//     const toRange = (dateStr) => ({
//       $gte: new Date(`${dateStr}T00:00:00.000Z`),
//       $lte: new Date(`${dateStr}T23:59:59.999Z`)
//     });

//     // ── Step 4: Build dates array — only what we have
//     const datesToFetch = [
//       { label: "T",   dateStr: dateT },
//       ...(hasTM1 ? [{ label: "T-1", dateStr: dateTMinus1 }] : [])
//     ];

//     // ── Step 5: Precompute project identifiers once
//     const projectIdentifiers = buildProjectIdentifiers(projectDoc);

//     // ── Step 6: Fetch all dates in parallel
//     const allDateResults = await Promise.all(
//       datesToFetch.map(({ dateStr }) =>
//         getFeatureDataForDate(dateStr, baseMatch, projectIdentifiers, allowedKeywordsLower, toRange)
//       )
//     );

//     const dataTResult      = allDateResults[0];
//     const dataTMinus1Result = hasTM1 ? allDateResults[1] : null;

//     // ── Step 7: Build features result
//     const featuresResult = {};

//     for (const feature of FEATURE_MAP) {
//       const dataT   = dataTResult.featuresResult[feature.key];
//       const dataTM1 = dataTMinus1Result?.featuresResult[feature.key] || null;

//       const covT   = calcCoverage(dataT);
//       const covTM1 = dataTM1 ? calcCoverage(dataTM1) : null;

//       featuresResult[feature.key] = {
//         // ── Current values (always present)
//         opportunity_keywords: dataT.opportunity_keywords,
//         ranked_keywords:      dataT.ranked_keywords,
//         coverage:             covT,

//         // ── T breakdown (always present)
//         T: {
//           opportunity_keywords: dataT.opportunity_keywords,
//           ranked_keywords:      dataT.ranked_keywords,
//           coverage:             covT
//         },

//         // ── T-1 breakdown (only if T-1 data exists)
//         ...(dataTM1 && {
//           "T-1": {
//             opportunity_keywords: dataTM1.opportunity_keywords,
//             ranked_keywords:      dataTM1.ranked_keywords,
//             coverage:             covTM1
//           },
//           // ── Change only makes sense when T-1 exists
//           change_T_vs_T1: {
//             opportunity_keywords: dataT.opportunity_keywords - dataTM1.opportunity_keywords,
//             ranked_keywords:      dataT.ranked_keywords - dataTM1.ranked_keywords,
//             coverage:             covT - covTM1
//           }
//         })
//       };
//     }

//     // ── Step 8: Pie distribution — always from T data
//     const totalRanked = FEATURE_MAP.reduce(
//       (sum, f) => sum + dataTResult.featuresResult[f.key].ranked_keywords, 0
//     );

//     const pie = FEATURE_MAP
//       .filter(f => dataTResult.featuresResult[f.key].ranked_keywords > 0)
//       .map(f => {
//         const ranked = dataTResult.featuresResult[f.key].ranked_keywords;
//         return {
//           name:                  f.label,
//           ranked_keywords:       ranked,
//           total_ranked_keywords: totalRanked,
//           percentage:            totalRanked > 0
//             ? Math.round((ranked / totalRanked) * 100)
//             : 0
//         };
//       });

//     // ── Step 9: Response
//     return res.json({
//       comparison_info: {
//         date_T:         dateT,
//         date_T_minus_1: dateTMinus1 || null,
//         has_T1_data:    hasTM1,         // frontend uses this to show/hide comparison
//         firstDataDate:  sortedDates[sortedDates.length - 1]
//       },
//       total_keywords: {
//         T: dataTResult.totalKeywords,
//         // ── Only include T-1 totals and change if T-1 exists
//         ...(dataTMinus1Result && {
//           "T-1": dataTMinus1Result.totalKeywords,
//           change_T_vs_T1: dataTResult.totalKeywords - dataTMinus1Result.totalKeywords
//         })
//       },
//       features:     featuresResult,
//       distribution: pie
//     });

//   } catch (err) {
//     console.error("SERP Feature Summary Error:", err);
//     return res.status(500).json({ message: "Server error" });
//   }
// };

exports.getSerpFeatureSummary = async (req, res) => {
  try {
    const { project, startDate, endDate } = req.query;

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    const projectObjectId = new mongoose.Types.ObjectId(project);

    const projectDoc = await Project.findById(projectObjectId).lean();
    if (!projectDoc) {
      return res.status(404).json({ message: "Project not found" });
    }

    const {
      filteredData,
      keywordBrandMap,
      excelKeywords
    } = await buildExcelContext(project, req.query);

    const allowedExcelKeywordSet = buildAllowedExcelKeywordSet({
      excelKeywords,
      keywordBrandMap,
      filteredData,
      filterQuery: req.query
    });

    const baseMatch = { project_id: projectObjectId };
    let allowedKeywordsLower = null;

    if (allowedExcelKeywordSet.size > 0) {
      const keywords = Array.from(allowedExcelKeywordSet);

      allowedKeywordsLower = new Set(
        keywords.map(k => k.toLowerCase())
      );

      const keywordVariants = [
        ...new Set([
          ...keywords,
          ...keywords.map(k => k.toLowerCase())
        ])
      ];

      baseMatch.keyword = { $in: keywordVariants };
    }

    /* =====================================================
       STEP 1: Get Available Dates
    ===================================================== */

    const availableDatesRaw = await GoogleSerpRanking.aggregate([
      { $match: baseMatch },
      {
        $group: {
          _id: {
            $dateToString: {
              format: "%Y-%m-%d",
              date: "$created_at"
            }
          }
        }
      },
      { $sort: { _id: -1 } },
      { $limit: 10 }
    ]);

    const sortedDates = availableDatesRaw.map(d => d._id);

    if (sortedDates.length === 0) {
      return res.json({
        total_keywords: 0,
        features: {},
        distribution: [],
        message: "No data available"
      });
    }

    /* =====================================================
       STEP 2: Resolve T and T-1
    ===================================================== */

    let dateT, dateTMinus1;

    if (startDate && endDate) {
      dateT = endDate;
      dateTMinus1 = startDate !== endDate ? startDate : null;

      if (dateTMinus1 && !sortedDates.includes(dateTMinus1)) {
        dateTMinus1 = null;
      }
    } else {
      dateT = sortedDates[0] || null;
      dateTMinus1 = sortedDates[1] || null;
    }

    if (!dateT) {
      return res.json({ message: "No data available" });
    }

    const hasComparison =
      sortedDates.length > 1 && Boolean(dateTMinus1);

    /* =====================================================
       STEP 3: Helper — Date Range Builder
    ===================================================== */

    const toRange = (dateStr) => ({
      $gte: new Date(`${dateStr}T00:00:00.000Z`),
      $lte: new Date(`${dateStr}T23:59:59.999Z`)
    });

    /* =====================================================
       STEP 4: Fetch Required Dates Only
    ===================================================== */

    const datesToFetch = [
      { label: "T", dateStr: dateT },
      ...(hasComparison
        ? [{ label: "T-1", dateStr: dateTMinus1 }]
        : [])
    ];

    const projectIdentifiers =
      buildProjectIdentifiers(projectDoc);

    const allDateResults = await Promise.all(
      datesToFetch.map(({ dateStr }) =>
        getFeatureDataForDate(
          dateStr,
          baseMatch,
          projectIdentifiers,
          allowedKeywordsLower,
          toRange
        )
      )
    );

    const dataTResult = allDateResults[0];
    const dataTMinus1Result = hasComparison
      ? allDateResults[1]
      : null;

    /* =====================================================
       STEP 5: Build Feature Results
    ===================================================== */

    const featuresResult = {};

    for (const feature of FEATURE_MAP) {

      const dataT = dataTResult.featuresResult[feature.key];
      const covT = calcCoverage(dataT);

      const baseFeature = {
        opportunity_keywords: dataT.opportunity_keywords,
        ranked_keywords: dataT.ranked_keywords,
        coverage: covT,
        T: {
          opportunity_keywords: dataT.opportunity_keywords,
          ranked_keywords: dataT.ranked_keywords,
          coverage: covT
        }
      };

      if (hasComparison && dataTMinus1Result) {

        const dataTM1 =
          dataTMinus1Result.featuresResult[feature.key];
        const covTM1 = calcCoverage(dataTM1);

        baseFeature["T-1"] = {
          opportunity_keywords: dataTM1.opportunity_keywords,
          ranked_keywords: dataTM1.ranked_keywords,
          coverage: covTM1
        };

        baseFeature.change_T_vs_T1 = {
          opportunity_keywords:
            dataT.opportunity_keywords -
            dataTM1.opportunity_keywords,
          ranked_keywords:
            dataT.ranked_keywords -
            dataTM1.ranked_keywords,
          coverage: covT - covTM1
        };
      }

      featuresResult[feature.key] = baseFeature;
    }

    /* =====================================================
       STEP 6: Distribution (Always from T)
    ===================================================== */

    const totalRanked = FEATURE_MAP.reduce(
      (sum, f) =>
        sum +
        dataTResult.featuresResult[f.key]
          .ranked_keywords,
      0
    );

    const pie = FEATURE_MAP
      .filter(
        f =>
          dataTResult.featuresResult[f.key]
            .ranked_keywords > 0
      )
      .map(f => {
        const ranked =
          dataTResult.featuresResult[f.key]
            .ranked_keywords;

        return {
          name: f.label,
          ranked_keywords: ranked,
          total_ranked_keywords: totalRanked,
          percentage:
            totalRanked > 0
              ? Math.round((ranked / totalRanked) * 100)
              : 0
        };
      });

    /* =====================================================
       STEP 7: Final Response
    ===================================================== */

    const response = {
      comparison_info: {
        date_T: dateT,
        firstDataDate:
          sortedDates[sortedDates.length - 1],
        has_trend_data: hasComparison
      },
      total_keywords: {
        T: dataTResult.totalKeywords
      },
      features: featuresResult,
      distribution: pie
    };

    if (hasComparison && dataTMinus1Result) {
      response.comparison_info.date_T_minus_1 =
        dateTMinus1;

      response.total_keywords["T-1"] =
        dataTMinus1Result.totalKeywords;

      response.total_keywords.change_T_vs_T1 =
        dataTResult.totalKeywords -
        dataTMinus1Result.totalKeywords;
    }

    return res.json(response);

  } catch (err) {
    console.error("SERP Feature Summary Error:", err);
    return res.status(500).json({
      message: "Server error"
    });
  }
};

async function getFeatureDataForDate(dateStr, baseMatch, projectIdentifiers, allowedKeywordsLower, toRange) {
  const dateMatch = { ...baseMatch, created_at: toRange(dateStr) };

  const masterKeywordsRaw = await GoogleSerpRanking.distinct("keyword", dateMatch);

  // ✅ Lowercase all, then intersect with allowed set only if filter exists
  const masterKeywordSet = new Set(
    masterKeywordsRaw
      .map(k => k?.toLowerCase?.() ?? k)
      .filter(k => {
        // allowedKeywordsLower === null means no filter — keep everything
        if (allowedKeywordsLower === null) return true;
        return allowedKeywordsLower.has(k);
      })
  );
  const totalKeywords = masterKeywordSet.size;

  const featureResults = await Promise.all(
    FEATURE_MAP.map(feature =>
      getFeatureStats(feature, dateMatch, masterKeywordSet, projectIdentifiers)
    )
  );

  const featuresResult = {};
  FEATURE_MAP.forEach((feature, i) => {
    featuresResult[feature.key] = featureResults[i];
  });

  return { totalKeywords, featuresResult };
}

// ── Per-feature stats
async function getFeatureStats(feature, dateMatch, masterKeywordSet, projectIdentifiers) {
  const ownershipMatch = buildOwnershipMatchForSummary(feature.key, projectIdentifiers);

  const [opportunityRaw, rankedRaw] = await Promise.all([
    feature.model.distinct("keyword", dateMatch),
    ownershipMatch
      ? feature.model.distinct("keyword", { ...dateMatch, ...ownershipMatch })
      : Promise.resolve([])
  ]);

  const normalizeList = (arr) =>
    [...new Set(arr.map(k => k?.toLowerCase?.() ?? k))];

  const opportunity = normalizeList(opportunityRaw).filter(k => masterKeywordSet.has(k));
  const ranked = normalizeList(rankedRaw).filter(k => masterKeywordSet.has(k));

  return {
    opportunity_keywords: opportunity.length,
    ranked_keywords: ranked.length
  };
}

// ── Build project identifiers once per request
function buildProjectIdentifiers(projectDoc) {
  return {
    domain: normalizeDomain(projectDoc.project_url),  // e.g. "uidai.gov.in"
    brand: normalizeBrandName(projectDoc.project_name), // e.g. "uidai"
    appId: projectDoc.app_id || null
  };
}

// ── DB-level ownership filter per feature
function buildOwnershipMatchForSummary(featureKey, projectIdentifiers) {
  const { domain, appId, brand } = projectIdentifiers;

  switch (featureKey) {

    case "featured_snippet":
    case "people_also_ask":
    case "discussions_forums":
    case "top_stories":
      return domain
        ? { domain: { $in: [domain, `www.${domain}`] } }
        : null;

    case "short_videos":
      // Has domain field — match by domain
      return domain
        ? { domain: { $in: [domain, `www.${domain}`] } }
        : null;

    case "ai_overview":
      return domain
        ? {
          $or: [
            { domain: { $in: [domain, `www.${domain}`] } },
            { url: { $regex: escapeRegex(domain), $options: "i" } }
          ]
        }
        : null;

    case "video_pack":
      // ✅ source = channel/uploader name e.g. "Technology Gyan"
      // domain matching won't work — match by brand name in source field
      // OR if you store your own videos, match by url containing your domain
      if (!brand && !domain) return null;
      const videoConds = [];
      if (brand) videoConds.push({ source: { $regex: escapeRegex(brand), $options: "i" } });
      if (domain) videoConds.push({ url: { $regex: escapeRegex(domain), $options: "i" } });
      return { $or: videoConds };

    case "image_pack":
      // url is the image source URL — match domain within it
      return domain
        ? { url: { $regex: escapeRegex(domain), $options: "i" } }
        : null;

    case "shopping":
      return domain
        ? {
          $or: [
            { source: { $in: [domain, `www.${domain}`] } },
            { domain: { $in: [domain, `www.${domain}`] } }
          ]
        }
        : null;

    case "local_pack": {
      const conditions = [];
      if (domain) conditions.push({ domain: { $in: [domain, `www.${domain}`] } });
      if (brand) conditions.push({ title: { $regex: escapeRegex(brand), $options: "i" } });
      return conditions.length ? { $or: conditions } : null;
    }

    case "app_pack":
      return appId ? { app_id: appId } : null;

    default:
      return null;
  }
}

function calcCoverage(data) {
  if (!data || data.opportunity_keywords === 0) return 0;
  return Math.round((data.ranked_keywords / data.opportunity_keywords) * 100);
}

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

exports.getVisibilityTrend = async (req, res) => {
  try {
    const { project, endDate } = req.query;

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    const projectDoc = await Project.findById(project)
      .select("project_url")
      .lean();

    if (!projectDoc) {
      return res.status(404).json({ message: "Project not found" });
    }

    const projectObjectId = new mongoose.Types.ObjectId(project);

    /* -----------------------------------
       1) Build Excel Keyword Filter
    ----------------------------------- */

    const {
      filteredData,
      keywordBrandMap,
      excelKeywords
    } = await buildExcelContext(project, req.query);

    const rawSet = buildAllowedExcelKeywordSet({
      excelKeywords,
      keywordBrandMap,
      filteredData,
      filterQuery: req.query
    });

    const allowedKeywords = Array.from(rawSet || []);

    /* -----------------------------------
       2) Resolve Anchor Date (INDEX SAFE)
    ----------------------------------- */

    let anchorDate;

    if (endDate) {
      anchorDate = new Date(`${endDate}T23:59:59.999Z`);
    } else {
      const latest = await GoogleSerpRanking
        .find({ project_id: projectObjectId })
        .sort({ created_at: -1 })
        .limit(1)
        .select("created_at")
        .lean();

      if (!latest.length) {
        return res.json({ success: true, data: [] });
      }

      anchorDate = latest[0].created_at;
    }

    /* -----------------------------------
       3) Compute Last 7 Days Range
    ----------------------------------- */

    const end = new Date(anchorDate);
    const start = new Date(anchorDate);
    start.setDate(start.getDate() - 6);
    start.setHours(0, 0, 0, 0);


    /* -----------------------------------
       4) Domain Variants (No $replaceAll)
    ----------------------------------- */

    const normalizeDomain = (url) =>
      url
        .replace(/^https?:\/\//, "")
        .replace(/^www\./, "")
        .replace(/\/$/, "")
        .trim();

    const cleanDomain = normalizeDomain(projectDoc.project_url);

    const domainVariants = [
      cleanDomain,
      `www.${cleanDomain}`,
      `https://${cleanDomain}`,
      `http://${cleanDomain}`,
      `https://www.${cleanDomain}`,
      `http://www.${cleanDomain}`
    ];

    /* -----------------------------------
       5) FINAL INDEX-FRIENDLY MATCH
    ----------------------------------- */

    const match = {
      project_id: projectObjectId,
      created_at: { $gte: start, $lte: end },
      // domain: { $in: domainVariants }
    };

    if (allowedKeywords.length > 0) {
      match.$or = allowedKeywords.map(k => ({
        keyword: {
          $regex: `^${k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`,
          $options: "i"
        }
      }));
    }
    /* -----------------------------------
       6) Optimized Aggregation
    ----------------------------------- */

    const pipeline = [
      { $match: match },

      {
        $group: {
          _id: {
            day: {
              $dateToString: {
                format: "%Y-%m-%d",
                date: "$created_at"
              }
            },
            keyword: { $toLower: "$keyword" }
          },
          bestRank: {
            $min: {
              $cond: [
                { $in: ["$domain", domainVariants] },
                "$rank_group",
                null
              ]
            }
          }
        }
      }
    ];

    if (allowedKeywords.length > 0) {
      pipeline.push({
        $match: {
          "_id.keyword": {
            $in: allowedKeywords.map(k => k.toLowerCase())
          }
        }
      });
    }

    pipeline.push(
      {
        $group: {
          _id: "$_id.day",
          totalKeywords: { $sum: 1 },
          rankedKeywords: {
            $sum: {
              $cond: [{ $ne: ["$bestRank", null] }, 1, 0]
            }
          },
          avgPosition: {
            $avg: {
              $cond: [{ $ne: ["$bestRank", null] }, "$bestRank", null]
            }
          },
          top1: {
            $sum: {
              $cond: [
                { $and: [{ $ne: ["$bestRank", null] }, { $lte: ["$bestRank", 1] }] },
                1,
                0
              ]
            }
          },
          top2_3: {
            $sum: {
              $cond: [
                {
                  $and: [
                    { $ne: ["$bestRank", null] },
                    { $gte: ["$bestRank", 2] },
                    { $lte: ["$bestRank", 3] }
                  ]
                },
                1,
                0
              ]
            }
          },
          top4_5: {
            $sum: {
              $cond: [
                {
                  $and: [
                    { $ne: ["$bestRank", null] },
                    { $gte: ["$bestRank", 4] },
                    { $lte: ["$bestRank", 5] }
                  ]
                },
                1,
                0
              ]
            }
          },
          top6_10: {
            $sum: {
              $cond: [
                {
                  $and: [
                    { $ne: ["$bestRank", null] },
                    { $gte: ["$bestRank", 6] },
                    { $lte: ["$bestRank", 10] }
                  ]
                },
                1,
                0
              ]
            }
          },
          outOf10: {
            $sum: {
              $cond: [
                {
                  $or: [
                    { $eq: ["$bestRank", null] },
                    { $gt: ["$bestRank", 10] }
                  ]
                },
                1,
                0
              ]
            }
          }
        }
      },
      { $sort: { _id: 1 } }
    );

    const trend = await GoogleSerpRanking.aggregate(pipeline);
    /* -----------------------------------
       7) Format Response
    ----------------------------------- */

    const formatted = trend.map(d => ({
      date: d._id,
      avgPosition: d.avgPosition
        ? Number(d.avgPosition.toFixed(2))
        : 0,
      visibility:
        d.totalKeywords > 0
          ? Math.round(
            ((d.top1 + d.top2_3 + d.top4_5 + d.top6_10) /
              d.totalKeywords) *
            100
          )
          : 0,
      rankDistribution: {
        top1: d.top1 || 0,
        top2_3: d.top2_3 || 0,
        top4_5: d.top4_5 || 0,
        top6_10: d.top6_10 || 0,
        outOf10: d.outOf10 || 0
      }
    }));

    return res.json({
      success: true,
      data: formatted
    });

  } catch (error) {
    console.error("Visibility Trend API Error:", error);
    return res.status(500).json({ message: "Server error" });
  }
};

exports.getKeywordRankingTable = async (req, res) => {
  try {
    const { project, startDate, endDate, searchTerm, bucket, page = 1, limit = 10 } = req.query;

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    const projectObjectId = new mongoose.Types.ObjectId(project);

    /* ---------------------------------------------------
       Helpers
    --------------------------------------------------- */

    const normalizeKeyword = (k) =>
      String(k || "").trim().toLowerCase();

    const normalizeDomain = (url) =>
      url
        .replace(/^https?:\/\//, "")
        .replace(/^www\./, "")
        .replace(/\/$/, "")
        .toLowerCase()
        .trim();

    /* ---------------------------------------------------
       Load Project
    --------------------------------------------------- */

    const projectDoc = await Project.findById(projectObjectId).lean();
    if (!projectDoc) return res.status(404).json({ message: "Project not found" });

    const cleanDomain = normalizeDomain(projectDoc.project_url);

    /* ---------------------------------------------------
       Excel Context
    --------------------------------------------------- */

    const { filteredData, keywordBrandMap, excelKeywords } =
      await buildExcelContext(project, req.query);

    const rawSet = buildAllowedExcelKeywordSet({
      excelKeywords,
      keywordBrandMap,
      filteredData,
      filterQuery: req.query
    });

    const excelSet = new Set(
      Array.from(rawSet).map(normalizeKeyword)
    );

    /* ---------------------------------------------------
       Date Bounds - FIXED TO HANDLE USER-PROVIDED DATES
    --------------------------------------------------- */

    let latestStart, latestEnd, prevStart, prevEnd;
    let comparisonStartDate, comparisonEndDate; // ← For UI display

    // CASE A → User passed dates
    if (startDate && endDate) {
      // Latest (endDate) - for current rankings
      latestStart = new Date(`${endDate}T00:00:00.000Z`);
      latestEnd = new Date(`${endDate}T23:59:59.999Z`);

      // Previous (startDate) - for comparison/trending
      prevStart = new Date(`${startDate}T00:00:00.000Z`);
      prevEnd = new Date(`${startDate}T23:59:59.999Z`);

      comparisonStartDate = startDate;
      comparisonEndDate = endDate;
    }
    // CASE B → Auto mode (get latest and previous crawl days)
    else {
      const dayBounds = await GoogleSerpRanking.aggregate([
        { $match: { project_id: projectObjectId } },
        {
          $project: {
            day: {
              $dateToString: { format: "%Y-%m-%d", date: "$created_at" }
            }
          }
        },
        {
          $group: {
            _id: null,
            minDay: { $min: "$day" },
            maxDay: { $max: "$day" }
          }
        }
      ]);

      if (!dayBounds.length) {
        return res.json({
          summary: { all_keywords: excelSet.size, top_3: 0, trending_up: 0, trending_down: 0 },
          rows: [],
          pagination: { page: Number(page), limit: Number(limit), total: 0 },
          dateRange: { startDate: null, endDate: null }
        });
      }

      const { minDay, maxDay } = dayBounds[0];

      // Latest day
      latestStart = new Date(`${maxDay}T00:00:00.000Z`);
      latestEnd = new Date(`${maxDay}T23:59:59.999Z`);

      // Get the actual previous crawl day (not just minDay)
      const daysAgg = await GoogleSerpRanking.aggregate([
        { $match: { project_id: projectObjectId } },
        {
          $project: {
            day: {
              $dateToString: { format: "%Y-%m-%d", date: "$created_at" }
            }
          }
        },
        { $group: { _id: "$day" } },
        { $sort: { _id: -1 } },
        { $limit: 2 }
      ]);

      // If we have 2 days → real previous day
      if (daysAgg.length >= 2) {
        const prevDay = daysAgg[1]._id;
        prevStart = new Date(`${prevDay}T00:00:00.000Z`);
        prevEnd = new Date(`${prevDay}T23:59:59.999Z`);
        comparisonStartDate = prevDay;
      }
      // Else → fallback to minDay
      else {
        prevStart = new Date(`${minDay}T00:00:00.000Z`);
        prevEnd = new Date(`${minDay}T23:59:59.999Z`);
        comparisonStartDate = minDay;
      }

      comparisonEndDate = maxDay;
    }

    /* ---------------------------------------------------
       Fetch Rankings For ALL Keywords
    --------------------------------------------------- */

    const rankingRows = await GoogleSerpRanking.aggregate([
      {
        $match: {
          project_id: projectObjectId,
          created_at: {
            $gte: prevStart,
            $lte: latestEnd
          }
        }
      },

      {
        $addFields: {
          keyword_lc: { $toLower: "$keyword" },
          normalizedDomain: {
            $toLower: {
              $replaceAll: {
                input: {
                  $replaceAll: {
                    input: {
                      $replaceAll: { input: "$domain", find: "https://", replacement: "" }
                    },
                    find: "http://",
                    replacement: ""
                  }
                },
                find: "www.",
                replacement: ""
              }
            }
          }
        }
      },

      {
        $group: {
          _id: "$keyword_lc",
          minDate: { $min: "$created_at" },
          maxDate: { $max: "$created_at" },

          allRecords: {
            $push: {
              created_at: "$created_at",
              rank_group: "$rank_group",
              normalizedDomain: "$normalizedDomain",
              url: "$url"
            }
          }
        }
      },

      {
        $project: {
          keyword: "$_id",

          latestRank: {
            $min: {
              $map: {
                input: {
                  $filter: {
                    input: "$allRecords",
                    as: "r",
                    cond: {
                      $and: [
                        { $gte: ["$$r.created_at", latestStart] },
                        { $lte: ["$$r.created_at", latestEnd] },
                        { $eq: ["$$r.normalizedDomain", cleanDomain] }
                      ]
                    }
                  }
                },
                as: "f",
                in: "$$f.rank_group"
              }
            }
          },

          firstRank: {
            $min: {
              $map: {
                input: {
                  $filter: {
                    input: "$allRecords",
                    as: "r",
                    cond: {
                      $and: [
                        { $gte: ["$$r.created_at", prevStart] },
                        { $lte: ["$$r.created_at", prevEnd] },
                        { $eq: ["$$r.normalizedDomain", cleanDomain] }
                      ]
                    }
                  }
                },
                as: "f",
                in: "$$f.rank_group"
              }
            }
          },

          urls: {
            $reduce: {
              input: {
                $map: {
                  input: {
                    $filter: {
                      input: "$allRecords",
                      as: "r",
                      cond: { $eq: ["$$r.normalizedDomain", cleanDomain] }
                    }
                  },
                  as: "u",
                  in: "$$u.url"
                }
              },
              initialValue: [],
              in: {
                $cond: [
                  { $in: ["$$this", "$$value"] },
                  "$$value",
                  { $concatArrays: ["$$value", ["$$this"]] }
                ]
              }
            }
          }
        }
      }
    ]);

    const rankingMap = {};
    rankingRows.forEach(r => {
      rankingMap[r.keyword] = {
        latestRank: r.latestRank ?? null,
        firstRank: r.firstRank ?? null,
        urls: r.urls || []
      };
    });

    /* ---------------------------------------------------
       CALCULATE SUMMARY COUNTS FROM ALL DATABASE KEYWORDS
    --------------------------------------------------- */

    const top3Count = rankingRows.filter(
      r => r.latestRank && r.latestRank <= 3
    ).length;

    const trendingUpCount = rankingRows.filter(r => {
      // Case 1: Had a rank before and improved (lower number = better)
      if (r.latestRank && r.firstRank && r.latestRank < r.firstRank) {
        return true;
      }
      // Case 2: Was not ranked before (null) and now has a valid rank
      if (r.latestRank && r.firstRank === null) {
        return true;
      }
      return false;
    }).length;

    const trendingDownCount = rankingRows.filter(r => {
      // Case 1: Had a rank before and got worse (higher number = worse)
      if (r.latestRank && r.firstRank && r.latestRank > r.firstRank) {
        return true;
      }
      // Case 2: Had a rank before but now lost it (became null)
      if (r.latestRank === null && r.firstRank) {
        return true;
      }
      return false;
    }).length;

    /* ---------------------------------------------------
       SERP FEATURES
    --------------------------------------------------- */

    const serpFeatureMap = {};

    for (const feature of FEATURE_MAP) {
      const rows = await feature.model.aggregate([
        {
          $match: {
            project_id: projectObjectId,
            created_at: { $gte: latestStart, $lte: latestEnd }
          }
        },
        {
          $addFields: {
            keyword_lc: { $toLower: "$keyword" }
          }
        },
        {
          $group: {
            _id: "$keyword_lc",
            docs: { $push: "$$ROOT" }
          }
        }
      ]);

      for (const row of rows) {
        let owned = false;

        for (const doc of row.docs) {
          const identifiers = extractIdentifier(feature.key, doc);

          if (Array.isArray(identifiers)) {
            for (const id of identifiers) {
              if (isOwnedByProject(id, projectDoc)) {
                owned = true;
                break;
              }
            }
          } else if (identifiers) {
            if (isOwnedByProject(identifiers, projectDoc)) {
              owned = true;
            }
          }

          if (owned) break;
        }

        if (owned) {
          if (!serpFeatureMap[row._id]) {
            serpFeatureMap[row._id] = [];
          }
          serpFeatureMap[row._id].push(feature.key);
        }
      }
    }

    /* ---------------------------------------------------
       SEARCH VOLUME
    --------------------------------------------------- */

    const volumeDocs = await SearchVolume.aggregate([
      { $match: { project_id: projectObjectId } },
      { $unwind: "$results" },
      {
        $project: {
          keyword: { $toLower: "$results.keyword" },
          search_volume: "$results.search_volume",
          competition: "$results.competition",
          competition_index: "$results.competition_index"
        }
      }
    ]);

    const volumeMap = {};
    volumeDocs.forEach(v => (volumeMap[v.keyword] = v));

    /* ---------------------------------------------------
       BUILD FINAL KEYWORD LIST (Excel filtered for display)
    --------------------------------------------------- */

    let allKeywords = Array.from(excelSet).map(k => {
      const rank = rankingMap[k] || {};
      const vol = volumeMap[k] || {};

      return {
        keyword: k,
        latestRank: rank.latestRank ?? null,
        firstRank: rank.firstRank ?? null,
        urls: rank.urls || [],
        serp_features: serpFeatureMap[k] || [],
        search_volume: vol.search_volume || 0,
        difficulty: vol.competition || null,
        difficulty_index: vol.competition_index || null
      };
    });

    /* ---------------------------------------------------
       SEARCH FILTER
    --------------------------------------------------- */

    if (searchTerm) {
      const q = normalizeKeyword(searchTerm);
      allKeywords = allKeywords.filter(k => k.keyword.includes(q));
    }

    /* ---------------------------------------------------
       BUCKET FILTER
    --------------------------------------------------- */

    if (bucket === "top_3") {
      allKeywords = allKeywords.filter(k => k.latestRank && k.latestRank <= 3);
    }

    if (bucket === "trending_up") {
      allKeywords = allKeywords.filter(k => {
        // Include improved rankings OR newly ranked keywords
        if (k.latestRank && k.firstRank && k.latestRank < k.firstRank) {
          return true;
        }
        if (k.latestRank && k.firstRank === null) {
          return true;
        }
        return false;
      });
    }

    if (bucket === "trending_down") {
      allKeywords = allKeywords.filter(k => {
        // Include worsened rankings OR lost rankings
        if (k.latestRank && k.firstRank && k.latestRank > k.firstRank) {
          return true;
        }
        if (k.latestRank === null && k.firstRank) {
          return true;
        }
        return false;
      });
    }

    /* ---------------------------------------------------
       SORT & PAGINATE
    --------------------------------------------------- */

    allKeywords.sort((a, b) => (a.latestRank || 999) - (b.latestRank || 999));

    const paginated = allKeywords.slice((page - 1) * limit, page * limit);

    /* ---------------------------------------------------
       FINAL ROWS
    --------------------------------------------------- */

    const rows = paginated.map(k => {
      const change =
        k.firstRank && k.latestRank ? k.firstRank - k.latestRank : 0;

      return {
        keyword: k.keyword,
        position: k.latestRank,
        previous_position: k.firstRank,
        trend: {
          change,
          direction: change > 0 ? "up" : change < 0 ? "down" : "flat",
          absolute_change: Math.abs(change)
        },
        urls: k.urls,
        urls_count: k.urls.length,
        serp_features: k.serp_features,
        search_volume: k.search_volume,
        difficulty: k.difficulty,
        difficulty_index: k.difficulty_index
      };
    });

    /* ---------------------------------------------------
       RESPONSE
    --------------------------------------------------- */

    return res.json({
      summary: {
        all_keywords: excelSet.size,
        top_3: top3Count,
        trending_up: trendingUpCount,
        trending_down: trendingDownCount
      },
      rows,
      pagination: {
        page: Number(page),
        limit: Number(limit),
        total: allKeywords.length
      },
      dateRange: [
        comparisonStartDate,
        comparisonEndDate
      ]
    });

  } catch (err) {
    console.error("Combined API Error:", err);
    res.status(500).json({ message: "Server error" });
  }
};

exports.getKeywordRankingTableV2 = async (req, res) => {
  try {
    const {
      project,
      startDate,
      endDate,
      searchTerm,
      bucket,
      page = 1,
      limit = 10
    } = req.query;

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    const pageNum = Math.max(1, parseInt(page) || 1);
    const limitNum = Math.max(1, parseInt(limit) || 10);

    const projectObjectId = new mongoose.Types.ObjectId(project);

    /* ---------------------------------------------------
       Load Project
    --------------------------------------------------- */

    const projectDoc = await Project.findById(projectObjectId)
      .select("project_url project_name")
      .lean();

    if (!projectDoc) {
      return res.status(404).json({ message: "Project not found" });
    }

    console.log(projectDoc, "projectDoc")

    /* ---------------------------------------------------
       Excel Context  (brand / category / subCategory filter)
    --------------------------------------------------- */

    const { filteredData, keywordBrandMap, excelKeywords } =
      await buildExcelContext(project, req.query);

    console.log(filteredData, "filteredData")

    const rawSet = buildAllowedExcelKeywordSet({
      excelKeywords,
      keywordBrandMap,
      filteredData,
      filterQuery: req.query
    });

    const excelSet = new Set(
      Array.from(rawSet).map(k => String(k || "").trim().toLowerCase())
    );

    /* ---------------------------------------------------
       Resolve Date Bounds
    --------------------------------------------------- */

    let latestDate, prevDate, comparisonStartDate, comparisonEndDate;

    if (startDate && endDate) {
      latestDate = endDate;
      prevDate = startDate;
      comparisonStartDate = startDate;
      comparisonEndDate = endDate;
    } else {
      const recentDays = await KeywordDailyTS.aggregate([
        { $match: { "meta.project_id": projectObjectId } },
        {
          $group: {
            _id: {
              $dateToString: { format: "%Y-%m-%d", date: "$date" }
            }
          }
        },
        { $sort: { _id: -1 } },
        { $limit: 2 }
      ]);

      if (!recentDays.length) {
        return res.json({
          summary: {
            all_keywords: excelSet.size,
            top_3: 0,
            trending_up: 0,
            trending_down: 0
          },
          rows: [],
          pagination: { page: pageNum, limit: limitNum, total: 0 },
          dateRange: [null, null]
        });
      }

      latestDate = recentDays[0]._id;
      prevDate = recentDays.length >= 2 ? recentDays[1]._id : latestDate;
      comparisonStartDate = prevDate;
      comparisonEndDate = latestDate;
    }

    /* ---------------------------------------------------
       Date Range Helpers
    --------------------------------------------------- */

    const dayRange = (dateStr) => ({
      $gte: new Date(`${dateStr}T00:00:00.000Z`),
      $lte: new Date(`${dateStr}T23:59:59.999Z`)
    });

    /* ---------------------------------------------------
       Fetch Latest + Previous Docs
       Scope BOTH queries to excelSet keywords so everything
       is consistent from the start.
    --------------------------------------------------- */

    const excelKeywordArray = Array.from(excelSet);

    const [latestDocs, prevDocs] = await Promise.all([
      KeywordDailyTS.find({
        "meta.project_id": projectObjectId,
        "meta.keyword_lc": { $in: excelKeywordArray },
        date: dayRange(latestDate)
      })
        .select("meta.keyword_lc best_rank best_url all_project_ranks search_metrics")
        .lean(),

      KeywordDailyTS.find({
        "meta.project_id": projectObjectId,
        "meta.keyword_lc": { $in: excelKeywordArray },
        date: dayRange(prevDate)
      })
        .select("meta.keyword_lc best_rank")
        .lean()
    ]);

    /* ---------------------------------------------------
       Build Lookup Maps
    --------------------------------------------------- */

    const latestMap = new Map();
    for (const doc of latestDocs) {
      latestMap.set(doc.meta.keyword_lc, doc);
    }

    const prevMap = new Map();
    for (const doc of prevDocs) {
      prevMap.set(doc.meta.keyword_lc, doc.best_rank ?? null);
    }

    /* ---------------------------------------------------
       Build Full Keyword List  (excelSet is the source of truth)
       This is the single list used for BOTH summary counts
       AND table display — they will always be in sync.
       --------------------------------------------------- */
    const allKeywords = excelKeywordArray.map(keyword => {
      const latest = latestMap.get(keyword);
      const prevRank = prevMap.get(keyword) ?? null;
      const metrics = latest?.search_metrics || {};

      return {
        keyword,
        latestRank: latest?.best_rank ?? null,
        firstRank: prevRank,
        urls: (latest?.all_project_ranks || []).map(r => r.url),
        search_volume: metrics.search_volume || 0,
        difficulty: metrics.competition || null,
        difficulty_index: metrics.competition_index || null
      };
    });

    /* ---------------------------------------------------
       Summary Counts
       Calculated from allKeywords (excelSet scope) so the
       badge numbers always match what the bucket filter returns.
    --------------------------------------------------- */

    const isTop3 = k => k.latestRank !== null && k.latestRank <= 3;
    const isTrendingUp = k =>
      (k.latestRank && k.firstRank && k.latestRank < k.firstRank) ||
      (k.latestRank && k.firstRank === null);
    const isTrendingDown = k =>
      (k.latestRank && k.firstRank && k.latestRank > k.firstRank) ||
      (k.latestRank === null && k.firstRank);

    const top3Count = allKeywords.filter(isTop3).length;
    const trendingUpCount = allKeywords.filter(isTrendingUp).length;
    const trendingDownCount = allKeywords.filter(isTrendingDown).length;

    /* ---------------------------------------------------
       Search Filter
    --------------------------------------------------- */

    let filtered = allKeywords;

    if (searchTerm) {
      const q = String(searchTerm).trim().toLowerCase();
      filtered = filtered.filter(k => k.keyword.includes(q));
    }

    /* ---------------------------------------------------
       Bucket Filter  (uses the same predicates as summary counts)
    --------------------------------------------------- */

    if (bucket === "top_3") filtered = filtered.filter(isTop3);
    if (bucket === "trending_up") filtered = filtered.filter(isTrendingUp);
    if (bucket === "trending_down") filtered = filtered.filter(isTrendingDown);

    /* ---------------------------------------------------
       Sort & Paginate
    --------------------------------------------------- */

    filtered.sort((a, b) => (a.latestRank || 999) - (b.latestRank || 999));

    console.log(filtered, "filtered")

    const total = filtered.length;
    const paginated = filtered.slice(
      (pageNum - 1) * limitNum,
      pageNum * limitNum
    );

    /* ---------------------------------------------------
       Build Response Rows
    --------------------------------------------------- */

    const rows = paginated.map(k => {
      const change =
        k.firstRank && k.latestRank ? k.firstRank - k.latestRank : 0;

      return {
        keyword: k.keyword,
        position: k.latestRank,
        previous_position: k.firstRank,
        trend: {
          change,
          direction: change > 0 ? "up" : change < 0 ? "down" : "flat",
          absolute_change: Math.abs(change)
        },
        urls: k.urls,
        urls_count: k.urls.length,
        search_volume: k.search_volume,
        difficulty: k.difficulty,
        difficulty_index: k.difficulty_index
      };
    });

    /* ---------------------------------------------------
       Response
    --------------------------------------------------- */

    return res.json({
      summary: {
        all_keywords: excelSet.size,
        top_3: top3Count,
        trending_up: trendingUpCount,
        trending_down: trendingDownCount
      },
      rows,
      pagination: {
        page: pageNum,
        limit: limitNum,
        total
      },
      dateRange: [comparisonStartDate, comparisonEndDate]
    });

  } catch (err) {
    console.error("Keyword Ranking Table Error:", err);
    return res.status(500).json({ message: "Server error" });
  }
};

/**
 * GET /api/serp-features-by-keywords
 *
 * Accepts EXACTLY the same query params as getKeywordRankingTableV2
 * so the frontend can fire both calls with the same params.
 *
 * Query params:
 *   project      (required)
 *   startDate    (optional) YYYY-MM-DD
 *   endDate      (optional) YYYY-MM-DD
 *   searchTerm   (optional)
 *   bucket       (optional) top_3 | trending_up | trending_down
 *   page         (optional, default 1)
 *   limit        (optional, default 10)
 *   brand        (optional)
 *   category     (optional)
 *   subCategory  (optional)
 *
 * Response:
 * {
 *   date: "2026-02-13",
 *   serp_features: {
 *     "emi calculator": ["featured_snippet", "people_also_ask"],
 *     "personal loan":  ["ai_overview"],
 *     ...
 *   }
 * }
 */

// ─────────────────────────────────────────────
// BACKEND  —  getSerpFeaturesByKeywords
// ─────────────────────────────────────────────

exports.getSerpFeaturesByKeywordsV2 = async (req, res) => {
  try {
    const { project, keywords, endDate } = req.query;

    /* ---------------------------------------------------
       Validation
    --------------------------------------------------- */

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    if (!keywords) {
      return res.status(400).json({ message: "keywords is required (comma-separated)" });
    }

    const projectObjectId = new mongoose.Types.ObjectId(project);

    // Parse keyword list sent from frontend (current page only)
    const pageKeywords = keywords
      .split(",")
      .map(k => k.trim().toLowerCase())
      .filter(Boolean);

    if (!pageKeywords.length) {
      return res.status(400).json({ message: "keywords list is empty" });
    }

    /* ---------------------------------------------------
       Load Project  (needed for ownership check only)
    --------------------------------------------------- */

    const projectDoc = await Project.findById(projectObjectId)
      .select("project_url project_name app_id")
      .lean();

    if (!projectDoc) {
      return res.status(404).json({ message: "Project not found" });
    }

    /* ---------------------------------------------------
       Resolve Target Date
       Use endDate passed from frontend (already resolved
       by ranking table), else auto-detect.
    --------------------------------------------------- */

    let targetDate = endDate || null;

    if (!targetDate) {
      const latestDates = await Promise.all(
        FEATURE_MAP.map(f =>
          f.model
            .findOne({ project_id: projectObjectId }, { created_at: 1 })
            .sort({ created_at: -1 })
            .lean()
            .then(doc =>
              doc ? new Date(doc.created_at).toISOString().split("T")[0] : null
            )
        )
      );
      targetDate = latestDates.filter(Boolean).sort().reverse()[0] ?? null;
    }

    if (!targetDate) {
      const empty = {};
      pageKeywords.forEach(k => (empty[k] = []));
      return res.json({ date: null, serp_features: empty });
    }

    const serpDateRange = {
      $gte: new Date(`${targetDate}T00:00:00.000Z`),
      $lte: new Date(`${targetDate}T23:59:59.999Z`)
    };

    /* ---------------------------------------------------
       Pre-build project identifiers once
    --------------------------------------------------- */

    const projectIdentifiers = {
      domain: projectDoc.project_url ? normalizeDomain(projectDoc.project_url) : null,
      brand: projectDoc.project_name || null,
      appId: projectDoc.app_id || null
    };

    /* ---------------------------------------------------
       Query all 11 feature collections IN PARALLEL
       Only for the current page's keywords (max 10-50)
       — no rank data, no pagination, no excel context
    --------------------------------------------------- */

    const featureResults = await Promise.all(
      FEATURE_MAP.map(async feature => {
        const rows = await feature.model
          .find({
            project_id: projectObjectId,
            keyword: { $in: pageKeywords },
            created_at: serpDateRange
          })
          .select(buildSelectFields(feature.key))
          .lean();

        // Group docs by keyword
        const kwMap = new Map();
        for (const doc of rows) {
          const kw = String(doc.keyword || "").toLowerCase();
          if (!kwMap.has(kw)) kwMap.set(kw, []);
          kwMap.get(kw).push(doc);
        }

        // Check ownership per keyword — break as soon as owned
        const ownedKeywords = new Set();

        for (const [kw, docs] of kwMap.entries()) {
          for (const doc of docs) {
            const identifiers = extractIdentifier(feature.key, doc);
            if (!identifiers) continue;

            const matched = Array.isArray(identifiers)
              ? identifiers.some(id => isOwnedByProject(id, projectIdentifiers))
              : isOwnedByProject(identifiers, projectIdentifiers);

            if (matched) {
              ownedKeywords.add(kw);
              break;
            }
          }
        }

        return { featureKey: feature.key, ownedKeywords };
      })
    );

    /* ---------------------------------------------------
       Merge into final map  keyword → [feature keys]
    --------------------------------------------------- */

    const serpFeatureMap = {};
    pageKeywords.forEach(k => (serpFeatureMap[k] = []));

    for (const { featureKey, ownedKeywords } of featureResults) {
      for (const kw of ownedKeywords) {
        if (serpFeatureMap[kw] !== undefined) {
          serpFeatureMap[kw].push(featureKey);
        }
      }
    }

    /* ---------------------------------------------------
       Response
    --------------------------------------------------- */

    return res.json({
      date: targetDate,
      serp_features: serpFeatureMap
    });

  } catch (err) {
    console.error("SERP Features By Keywords Error:", err);
    return res.status(500).json({ message: "Server error" });
  }
};

/* -------------------------------------------------------
   Only fetch fields needed for ownership check per feature
------------------------------------------------------- */
function buildSelectFields(featureKey) {
  const base = { keyword: 1, created_at: 1 };

  switch (featureKey) {
    case "featured_snippet":
    case "people_also_ask":
      return { ...base, domain: 1 };

    case "ai_overview":
    case "short_videos":
    case "discussions_forums":
    case "top_stories":
      return { ...base, domain: 1, url: 1 };

    case "local_pack":
      return { ...base, domain: 1, title: 1 };

    case "video_pack":
      return { ...base, source: 1, url: 1 };

    case "image_pack":
      return { ...base };

    case "app_pack":
      return { ...base, app_id: 1 };

    case "shopping":
      return { ...base, source: 1, domain: 1 };

    default:
      return { ...base, domain: 1 };
  }
}


exports.getSovDashboard = async (req, res) => {
  try {
    const { project, startDate, endDate, competitor: competitorDomain } = req.query;

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    const projectObjectId = new mongoose.Types.ObjectId(project);

    /* ------------------------------
       1) Load Project
    ------------------------------ */
    const projects = await Project.findById(projectObjectId).lean();
    if (!projects) {
      return res.status(404).json({ message: "Project not found" });
    }

    /* ------------------------------
       2) Excel Context + Filters
    ------------------------------ */
    const {
      filteredData,
      keywordBrandMap,
      excelKeywords
    } = await buildExcelContext(project, req.query);

    const rawSet = buildAllowedExcelKeywordSet({
      excelKeywords,
      keywordBrandMap,
      filteredData,
      filterQuery: req.query
    });

    const normalizeKeyword = (k) => String(k || "").trim().toLowerCase();

    const allowedExcelKeywordSet = new Set(
      Array.from(rawSet).map(normalizeKeyword)
    );

    const ALL_KEYWORDS = Array.from(allowedExcelKeywordSet);
    const ALL_KEYWORDS_SET = new Set(ALL_KEYWORDS);

    /* ============================================================
       2. SEARCH VOLUME MAP
    ============================================================ */

    const svDocs = await SearchVolume.find({ project_id: projectObjectId }).lean();
    const svMap = {};

    svDocs.forEach(doc => {
      (doc.results || []).forEach(r => {
        if (r.keyword) {
          svMap[r.keyword.toLowerCase()] = r.search_volume || 0;
        }
      });
    });

    /* ============================================================
       3. NORMALIZE DOMAIN
    ============================================================ */

    const sanitizeDomainParam = (val) => {
      if (
        val === null ||
        val === undefined ||
        val === "" ||
        val === "null" ||
        val === "undefined"
      ) {
        return null;
      }
      return val;
    };


    const normalizeDomain = (url) => {
      if (!url) return null;

      return String(url)
        .replace(/^https?:\/\//, "")
        .replace(/^www\./, "")
        .replace(/\/$/, "")
        .toLowerCase()
        .trim();
    };

    const sanitizedCompetitor = sanitizeDomainParam(competitorDomain);

    const cleanDomain = normalizeDomain(
      sanitizedCompetitor || projects.project_url
    );

    if (!cleanDomain) {
      console.warn("⚠️ cleanDomain resolved to null, falling back to project domain");
    }

    /* ============================================================
       4. RESOLVE DATE RANGE
    ============================================================ */

    let days = [];

    const hasUserDates =
      typeof startDate === "string" &&
      startDate.trim() !== "" &&
      typeof endDate === "string" &&
      endDate.trim() !== "";

    if (hasUserDates) {
      // User selected date range - get all dates between start and end
      const crawlDays = await GoogleSerpRanking.aggregate([
        {
          $match: {
            project_id: projectObjectId,
            status: "Completed",
            created_at: {
              $gte: new Date(`${startDate}T00:00:00.000Z`),
              $lte: new Date(`${endDate}T23:59:59.999Z`)
            }
          }
        },
        {
          $project: {
            day: {
              $dateToString: {
                format: "%Y-%m-%d",
                date: "$created_at"
              }
            }
          }
        },
        { $group: { _id: "$day" } },
        { $sort: { _id: 1 } }
      ]);

      days = crawlDays.map(d => d._id);
    } else {
      // Auto mode: find latest 5 dates
      const latestDates = await GoogleSerpRanking.aggregate([
        {
          $match: {
            project_id: projectObjectId,
            status: "Completed",
          },
        },
        {
          $group: {
            _id: {
              $dateToString: {
                format: "%Y-%m-%d",
                date: "$created_at",
              },
            },
          },
        },
        { $sort: { _id: -1 } },
        { $limit: 5 },
      ]);

      if (latestDates.length === 0) {
        return res.json({
          data: [],
          uniqueDates: [],
          uniqueDomains: [],
          totalTasks: 0,
        });
      }

      days = latestDates.map(d => d._id).reverse(); // oldest to newest
    }

    /* ============================================================
       5. BASE MATCH STAGE
    ============================================================ */

    const baseMatch = {
      project_id: projectObjectId,
      status: "Completed"
    };

    if (ALL_KEYWORDS_SET.size > 0) {
      baseMatch.$expr = {
        $in: [
          { $toLower: "$keyword" },
          ALL_KEYWORDS
        ]
      };
    }

    /* ============================================================
       6. GET ALL UNIQUE DOMAINS
    ============================================================ */
    /* ============================================================
   7. AGGREGATION PIPELINE - CORRECTED RANKING LOGIC WITH rank_group 0 -> 1
============================================================ */

    const pipeline = [
      {
        $match: {
          ...baseMatch,
          $expr: {
            $and: [
              baseMatch.$expr || { $literal: true },
              {
                $in: [
                  {
                    $dateToString: {
                      format: "%Y-%m-%d",
                      date: "$created_at"
                    }
                  },
                  days
                ]
              }
            ]
          }
        }
      },

      {
        $addFields: {
          keyword_lc: { $toLower: "$keyword" },
          normalizedDomain: {
            $toLower: {
              $replaceAll: {
                input: {
                  $replaceAll: {
                    input: {
                      $replaceAll: {
                        input: "$domain",
                        find: "https://",
                        replacement: ""
                      }
                    },
                    find: "http://",
                    replacement: ""
                  }
                },
                find: "www.",
                replacement: ""
              }
            }
          },
          day: {
            $dateToString: {
              format: "%Y-%m-%d",
              date: "$created_at"
            }
          },
          // CRITICAL FIX: Convert rank_group 0 to 1
          correctedRankGroup: {
            $cond: [
              { $eq: ["$rank_group", 0] },
              1,
              "$rank_group"
            ]
          }
        }
      },

      {
        $addFields: {
          isOwnDomain: {
            $eq: ["$normalizedDomain", cleanDomain]
          }
        }
      },

      // Get best rank per keyword per day for own domain ONLY
      {
        $group: {
          _id: { day: "$day", keyword: "$keyword_lc" },
          bestRank: {
            $min: {
              $cond: ["$isOwnDomain", "$correctedRankGroup", null]
            }
          }
        }
      },

      // Classify into rank groups
      {
        $addFields: {
          rankGroup: {
            $switch: {
              branches: [
                {
                  case: { $eq: ["$bestRank", 1] },
                  then: "Rank 1"
                },
                {
                  case: {
                    $and: [
                      { $ne: ["$bestRank", null] },
                      { $gte: ["$bestRank", 2] },
                      { $lte: ["$bestRank", 3] }
                    ]
                  },
                  then: "Rank 2-3"
                },
                {
                  case: {
                    $and: [
                      { $ne: ["$bestRank", null] },
                      { $gte: ["$bestRank", 4] },
                      { $lte: ["$bestRank", 5] }
                    ]
                  },
                  then: "Rank 4-5"
                },
                {
                  case: {
                    $and: [
                      { $ne: ["$bestRank", null] },
                      { $gte: ["$bestRank", 6] },
                      { $lte: ["$bestRank", 10] }
                    ]
                  },
                  then: "Rank 6-10"
                },
              ],
              default: "Rank Beyond 10"
            }
          }
        }
      },

      // Aggregate by date and rank group
      {
        $group: {
          _id: {
            date: "$_id.day",
            rankGroup: "$rankGroup",
          },
          keywords: { $addToSet: "$_id.keyword" },
          keywordCount: { $sum: 1 },
          rankSum: {
            $sum: {
              $cond: [
                { $ne: ["$bestRank", null] },
                "$bestRank",
                101
              ]
            }
          },
        },
      },
    ];

    const agg = await GoogleSerpRanking.aggregate(pipeline).allowDiskUse(true);

    /* ============================================================
       8. BUILD BASE STRUCTURE
    ============================================================ */

    const rankGroups = {
      "Rank 1": {},
      "Rank 2-3": {},
      "Rank 4-5": {},
      "Rank 6-10": {},
      "Rank Beyond 10": {},
      Total: {},
    };

    const dateKeywordMap = {}; // { date -> Set(keywords) }

    agg.forEach(row => {
      const { date, rankGroup } = row._id;
      const { keywordCount, rankSum, keywords } = row;

      if (!dateKeywordMap[date]) {
        dateKeywordMap[date] = new Set();
      }

      keywords.forEach(k => dateKeywordMap[date].add(k));

      const groupSV = keywords.reduce(
        (sum, kw) => sum + (svMap[kw] || 0),
        0
      );

      rankGroups[rankGroup][`${date}_keywordCount`] = keywordCount;
      rankGroups[rankGroup][`${date}_rankSum`] = rankSum;
      rankGroups[rankGroup][`${date}_searchVolume`] = groupSV;

      rankGroups.Total[`${date}_keywordCount`] =
        (rankGroups.Total[`${date}_keywordCount`] || 0) + keywordCount;

      rankGroups.Total[`${date}_rankSum`] =
        (rankGroups.Total[`${date}_rankSum`] || 0) + rankSum;

      rankGroups.Total[`${date}_searchVolume`] =
        (rankGroups.Total[`${date}_searchVolume`] || 0) + groupSV;
    });

    /* ============================================================
       9. PATCH MISSING KEYWORDS → Rank Beyond 10
    ============================================================ */

    days.forEach(date => {
      if (!dateKeywordMap[date]) {
        dateKeywordMap[date] = new Set();
      }

      const present = dateKeywordMap[date];
      const missing = ALL_KEYWORDS.filter(k => !present.has(k));

      if (!missing.length) return;

      const missingSV = missing.reduce(
        (sum, kw) => sum + (svMap[kw] || 0),
        0
      );

      const missingCount = missing.length;

      rankGroups["Rank Beyond 10"][`${date}_keywordCount`] =
        (rankGroups["Rank Beyond 10"][`${date}_keywordCount`] || 0) + missingCount;

      rankGroups["Rank Beyond 10"][`${date}_rankSum`] =
        (rankGroups["Rank Beyond 10"][`${date}_rankSum`] || 0) + (missingCount * 101);

      rankGroups["Rank Beyond 10"][`${date}_searchVolume`] =
        (rankGroups["Rank Beyond 10"][`${date}_searchVolume`] || 0) + missingSV;

      rankGroups.Total[`${date}_keywordCount`] =
        (rankGroups.Total[`${date}_keywordCount`] || 0) + missingCount;

      rankGroups.Total[`${date}_rankSum`] =
        (rankGroups.Total[`${date}_rankSum`] || 0) + (missingCount * 101);

      rankGroups.Total[`${date}_searchVolume`] =
        (rankGroups.Total[`${date}_searchVolume`] || 0) + missingSV;
    });

    /* ============================================================
       10. SOV & AVG RANK
    ============================================================ */

    const finalDates = days.sort((a, b) => new Date(b) - new Date(a));

    finalDates.forEach(date => {
      const totalSV = rankGroups.Total[`${date}_searchVolume`] || 0;

      Object.values(rankGroups).forEach(group => {
        const sv = group[`${date}_searchVolume`] || 0;
        const kw = group[`${date}_keywordCount`] || 0;
        const rs = group[`${date}_rankSum`] || 0;

        group[`${date}_sov`] =
          totalSV > 0 ? `${((sv * 100) / totalSV).toFixed(2)}%` : "0%";

        group[`${date}_avgRank`] =
          kw > 0 ? Math.round(rs / kw) : 0;
      });
    });

    /* ============================================================
       11. RESPONSE
    ============================================================ */

    res.json({
      data: Object.entries(rankGroups).map(([rankGroup, data]) => ({
        rankGroup,
        ...data,
      })),
      uniqueDates: finalDates,
      // uniqueDomains: uniqueDomains,
      domainInfo: {
        // total: uniqueDomains.length,
        yourDomain: cleanDomain,
        // isYourDomainPresent: uniqueDomains.includes(cleanDomain)
      },
      totalTasks: ALL_KEYWORDS.length * finalDates.length,
    });

  } catch (err) {
    console.error("getSovDashboard error:", err);
    res.status(500).json({ error: err.message || "Server error" });
  }
};


// export keyword table data in sheet
// exports.exportKeywordRanking = async (req, res) => {
//   try {
//     // 👇 reuse same params (NO page/limit)
//     req.query.page = 1;
//     req.query.limit = 1000000;

//     // 👇 call existing API logic internally
//     const data = await new Promise((resolve, reject) => {
//       exports.getKeywordRankingTable(
//         req,
//         {
//           json: resolve
//         }
//       );
//     });

//     const rows = data.rows || [];
//     const dateRange = data.dateRange || [];

//     /* -------------------------------
//        CREATE XLSX
//     -------------------------------- */
//     const workbook = new ExcelJS.Workbook();
//     const sheet = workbook.addWorksheet("Keyword Rankings");

//     // Header row
//     sheet.columns = [
//       { header: "Keyword", key: "keyword", width: 30 },
//       { header: "Position", key: "position", width: 12 },
//       { header: "Previous Position", key: "previous_position", width: 18 },
//       { header: "Trend", key: "trend", width: 12 },
//       { header: "SERP Features", key: "serp_features", width: 30 },
//       { header: "Search Volume", key: "search_volume", width: 16 },
//       { header: "Difficulty", key: "difficulty", width: 12 },
//       { header: "Difficulty Index", key: "difficulty_index", width: 18 },
//       { header: "URLs", key: "urls", width: 40 }
//     ];

//     // Data rows
//     rows.forEach(r => {
//       sheet.addRow({
//         keyword: r.keyword,
//         position: r.position ?? "-",
//         previous_position: r.previous_position ?? "-",
//         trend:
//           r.trend.direction === "up"
//             ? `+${r.trend.absolute_change}`
//             : r.trend.direction === "down"
//               ? `-${r.trend.absolute_change}`
//               : "0",
//         serp_features: (r.serp_features || [])
//           .map(f => SERP_FEATURE_LABELS[f] || f)
//           .join(", "),
//         search_volume: r.search_volume ?? 0,
//         difficulty: r.difficulty ?? "",
//         difficulty_index: r.difficulty_index ?? "",
//         urls: (r.urls || []).join(", ")
//       });
//     });

//     // Styling header
//     sheet.getRow(1).font = { bold: true };

//     /* -------------------------------
//        SEND FILE
//     -------------------------------- */
//     const fileName = `Keyword_Rankings_${dateRange.join("_")}.xlsx`;

//     res.setHeader(
//       "Content-Type",
//       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
//     );
//     res.setHeader(
//       "Content-Disposition",
//       `attachment; filename="${fileName}"`
//     );

//     await workbook.xlsx.write(res);
//     res.end();

//   } catch (err) {
//     console.error("exportKeywordRankingXlsx error:", err);
//     res.status(500).json({ message: "Export failed" });
//   }
// };

/**
 * GET /api/summary/export-keyword-ranking
 *
 * Same query params as getKeywordRankingTableV2 — no page/limit needed.
 * Fetches ALL keywords, resolves SERP features for all of them in parallel,
 * then streams an XLSX file.
 */
exports.exportKeywordRanking = async (req, res) => {
  try {
    const {
      project,
      startDate,
      endDate,
      searchTerm,
      bucket
    } = req.query;

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    const projectObjectId = new mongoose.Types.ObjectId(project);

    /* ---------------------------------------------------
       Load Project
    --------------------------------------------------- */

    const projectDoc = await Project.findById(projectObjectId)
      .select("project_url project_name app_id")
      .lean();

    if (!projectDoc) {
      return res.status(404).json({ message: "Project not found" });
    }

    /* ---------------------------------------------------
       Excel Context  (brand / category / subCategory filter)
    --------------------------------------------------- */

    const { filteredData, keywordBrandMap, excelKeywords } =
      await buildExcelContext(project, req.query);

    const rawSet = buildAllowedExcelKeywordSet({
      excelKeywords,
      keywordBrandMap,
      filteredData,
      filterQuery: req.query
    });

    const excelSet = new Set(
      Array.from(rawSet).map(k => String(k || "").trim().toLowerCase())
    );

    const excelKeywordArray = Array.from(excelSet);

    if (!excelKeywordArray.length) {
      return res.status(404).json({ message: "No keywords found for given filters" });
    }

    /* ---------------------------------------------------
       Resolve Date Bounds  (same logic as ranking table)
    --------------------------------------------------- */

    let latestDate, prevDate, comparisonStartDate, comparisonEndDate;

    if (startDate && endDate) {
      latestDate = endDate;
      prevDate = startDate;
      comparisonStartDate = startDate;
      comparisonEndDate = endDate;
    } else {
      const recentDays = await KeywordDailyTS.aggregate([
        { $match: { "meta.project_id": projectObjectId } },
        {
          $group: {
            _id: { $dateToString: { format: "%Y-%m-%d", date: "$date" } }
          }
        },
        { $sort: { _id: -1 } },
        { $limit: 2 }
      ]);

      if (!recentDays.length) {
        return res.status(404).json({ message: "No ranking data found" });
      }

      latestDate = recentDays[0]._id;
      prevDate = recentDays.length >= 2 ? recentDays[1]._id : latestDate;
      comparisonStartDate = prevDate;
      comparisonEndDate = latestDate;
    }

    const dayRange = (dateStr) => ({
      $gte: new Date(`${dateStr}T00:00:00.000Z`),
      $lte: new Date(`${dateStr}T23:59:59.999Z`)
    });

    /* ---------------------------------------------------
       Fetch Latest + Previous Docs (ALL keywords, no pagination)
    --------------------------------------------------- */

    const [latestDocs, prevDocs] = await Promise.all([
      KeywordDailyTS.find({
        "meta.project_id": projectObjectId,
        "meta.keyword_lc": { $in: excelKeywordArray },
        date: dayRange(latestDate)
      })
        .select("meta.keyword_lc best_rank best_url all_project_ranks search_metrics")
        .lean(),

      KeywordDailyTS.find({
        "meta.project_id": projectObjectId,
        "meta.keyword_lc": { $in: excelKeywordArray },
        date: dayRange(prevDate)
      })
        .select("meta.keyword_lc best_rank")
        .lean()
    ]);

    const latestMap = new Map(latestDocs.map(d => [d.meta.keyword_lc, d]));
    const prevMap = new Map(prevDocs.map(d => [d.meta.keyword_lc, d.best_rank ?? null]));

    /* ---------------------------------------------------
       Build Full Keyword List
    --------------------------------------------------- */

    let allKeywords = excelKeywordArray.map(keyword => {
      const latest = latestMap.get(keyword);
      const prevRank = prevMap.get(keyword) ?? null;
      const metrics = latest?.search_metrics || {};

      return {
        keyword,
        latestRank: latest?.best_rank ?? null,
        firstRank: prevRank,
        urls: (latest?.all_project_ranks || []).map(r => r.url),
        search_volume: metrics.search_volume || 0,
        difficulty: metrics.competition || null,
        difficulty_index: metrics.competition_index || null
      };
    });

    /* ---------------------------------------------------
       Apply same filters as table (search + bucket)
    --------------------------------------------------- */

    if (searchTerm) {
      const q = String(searchTerm).trim().toLowerCase();
      allKeywords = allKeywords.filter(k => k.keyword.includes(q));
    }

    const isTop3 = k => k.latestRank !== null && k.latestRank <= 3;
    const isTrendingUp = k =>
      (k.latestRank && k.firstRank && k.latestRank < k.firstRank) ||
      (k.latestRank && k.firstRank === null);
    const isTrendingDown = k =>
      (k.latestRank && k.firstRank && k.latestRank > k.firstRank) ||
      (k.latestRank === null && k.firstRank);

    if (bucket === "top_3") allKeywords = allKeywords.filter(isTop3);
    if (bucket === "trending_up") allKeywords = allKeywords.filter(isTrendingUp);
    if (bucket === "trending_down") allKeywords = allKeywords.filter(isTrendingDown);

    // Sort same as table
    allKeywords.sort((a, b) => (a.latestRank || 999) - (b.latestRank || 999));

    /* ---------------------------------------------------
       Fetch SERP Features for ALL keywords in parallel
       (same logic as getSerpFeaturesByKeywords but for full list)
    --------------------------------------------------- */

    const allKeywordNames = allKeywords.map(k => k.keyword);

    // Resolve SERP target date
    let serpTargetDate = latestDate;
    if (!serpTargetDate) {
      const latestDates = await Promise.all(
        FEATURE_MAP.map(f =>
          f.model
            .findOne({ project_id: projectObjectId }, { created_at: 1 })
            .sort({ created_at: -1 })
            .lean()
            .then(doc =>
              doc ? new Date(doc.created_at).toISOString().split("T")[0] : null
            )
        )
      );
      serpTargetDate = latestDates.filter(Boolean).sort().reverse()[0] ?? null;
    }

    const serpFeatureMap = {};
    allKeywordNames.forEach(k => (serpFeatureMap[k] = []));

    if (serpTargetDate && allKeywordNames.length > 0) {
      const serpDateRange = {
        $gte: new Date(`${serpTargetDate}T00:00:00.000Z`),
        $lte: new Date(`${serpTargetDate}T23:59:59.999Z`)
      };

      const projectIdentifiers = {
        domain: projectDoc.project_url ? normalizeDomain(projectDoc.project_url) : null,
        brand: projectDoc.project_name || null,
        appId: projectDoc.app_id || null
      };

      // Query all 11 SERP feature collections in parallel
      const featureResults = await Promise.all(
        FEATURE_MAP.map(async feature => {
          const rows = await feature.model
            .find({
              project_id: projectObjectId,
              keyword: { $in: allKeywordNames },
              created_at: serpDateRange
            })
            .select(buildSerpSelectFields(feature.key))
            .lean();

          // Group by keyword
          const kwMap = new Map();
          for (const doc of rows) {
            const kw = String(doc.keyword || "").toLowerCase();
            if (!kwMap.has(kw)) kwMap.set(kw, []);
            kwMap.get(kw).push(doc);
          }

          // Check ownership
          const ownedKeywords = new Set();
          for (const [kw, docs] of kwMap.entries()) {
            for (const doc of docs) {
              const identifiers = extractIdentifier(feature.key, doc);
              if (!identifiers) continue;

              const matched = Array.isArray(identifiers)
                ? identifiers.some(id => isOwnedByProject(id, projectIdentifiers))
                : isOwnedByProject(identifiers, projectIdentifiers);

              if (matched) {
                ownedKeywords.add(kw);
                break;
              }
            }
          }

          return { featureKey: feature.key, ownedKeywords };
        })
      );

      // Merge into serpFeatureMap
      for (const { featureKey, ownedKeywords } of featureResults) {
        for (const kw of ownedKeywords) {
          if (serpFeatureMap[kw] !== undefined) {
            serpFeatureMap[kw].push(featureKey);
          }
        }
      }
    }

    /* ---------------------------------------------------
       Build XLSX
    --------------------------------------------------- */

    const workbook = new ExcelJS.Workbook();
    workbook.creator = "SERP Dashboard";
    workbook.created = new Date();

    const sheet = workbook.addWorksheet("Keyword Rankings");

    // Column definitions
    sheet.columns = [
      { header: "Keyword", key: "keyword", width: 35 },
      { header: "Position", key: "position", width: 12 },
      { header: "Previous Position", key: "previous_position", width: 18 },
      { header: "Trend", key: "trend", width: 12 },
      { header: "SERP Features", key: "serp_features", width: 40 },
      { header: "Search Volume", key: "search_volume", width: 16 },
      { header: "Difficulty", key: "difficulty", width: 14 },
      { header: "Difficulty Index", key: "difficulty_index", width: 18 },
      { header: "URLs", key: "urls", width: 50 }
    ];

    // Style header row
    const headerRow = sheet.getRow(1);
    headerRow.font = { bold: true, color: { argb: "FFFFFFFF" } };
    headerRow.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF1F4E79" }
    };
    headerRow.alignment = { vertical: "middle", horizontal: "center" };
    headerRow.height = 20;

    // Data rows
    allKeywords.forEach((k, i) => {
      const change =
        k.firstRank && k.latestRank ? k.firstRank - k.latestRank : 0;

      const trendStr =
        change > 0 ? `+${change}` :
          change < 0 ? `${change}` :
            "0";

      const row = sheet.addRow({
        keyword: k.keyword,
        position: k.latestRank ?? "-",
        previous_position: k.firstRank ?? "-",
        trend: trendStr,
        serp_features: serpFeatureMap[k.keyword]
          .map(f => SERP_FEATURE_LABELS[f] || f)
          .join(", ") || "-",
        search_volume: k.search_volume ?? 0,
        difficulty: k.difficulty ?? "-",
        difficulty_index: k.difficulty_index ?? "-",
        urls: (k.urls || []).join(", ") || "-"
      });

      // Alternate row background
      if (i % 2 === 1) {
        row.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FFF2F2F2" }
        };
      }

      // Color trend cell
      const trendCell = row.getCell("trend");
      if (change > 0) {
        trendCell.font = { color: { argb: "FF008000" }, bold: true }; // green
      } else if (change < 0) {
        trendCell.font = { color: { argb: "FFCC0000" }, bold: true }; // red
      }
    });

    // Freeze header row
    sheet.views = [{ state: "frozen", ySplit: 1 }];

    // Auto filter on header
    sheet.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: 1, column: sheet.columns.length }
    };

    /* ---------------------------------------------------
       Stream XLSX Response
    --------------------------------------------------- */

    const fileName = `Keyword_Rankings_${comparisonStartDate}_to_${comparisonEndDate}.xlsx`;

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="${fileName}"`
    );

    await workbook.xlsx.write(res);
    res.end();

  } catch (err) {
    console.error("exportKeywordRanking error:", err);
    res.status(500).json({ message: "Export failed" });
  }
};

/* ─────────────────────────────────────────────────────────────────
   Only fetch fields needed for SERP ownership check per feature
───────────────────────────────────────────────────────────────── */
function buildSerpSelectFields(featureKey) {
  const base = { keyword: 1, created_at: 1 };
  switch (featureKey) {
    case "featured_snippet":
    case "people_also_ask": return { ...base, domain: 1 };
    case "ai_overview":
    case "short_videos":
    case "discussions_forums":
    case "top_stories": return { ...base, domain: 1, url: 1 };
    case "local_pack": return { ...base, domain: 1, title: 1 };
    case "video_pack": return { ...base, source: 1, url: 1 };
    case "image_pack": return { ...base };
    case "app_pack": return { ...base, app_id: 1 };
    case "shopping": return { ...base, source: 1, domain: 1 };
    default: return { ...base, domain: 1 };
  }
}

// raw Data google serp rankings api
exports.exportSerpRaw = async (req, res) => {
  try {
    const { project, startDate, endDate } = req.query;

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    const projectObjectId = new mongoose.Types.ObjectId(project);

    /* ----------------------------------
       Build match filter
    ---------------------------------- */
    const match = {
      project_id: projectObjectId
    };

    if (startDate && endDate) {
      match.created_at = {
        $gte: new Date(`${startDate}T00:00:00.000Z`),
        $lte: new Date(`${endDate}T23:59:59.999Z`)
      };
    }

    /* ----------------------------------
       Fetch data (LEAN + STREAM SAFE)
    ---------------------------------- */
    const cursor = GoogleSerpRanking.find(match)
      .select({
        keyword: 1,
        rank_group: 1,
        // domain: 1,
        // title: 1,
        url: 1,
        // breadcrumb: 1,
        // website_name: 1,
        // description: 1,
        // _id: 0
      })
      .lean()
      .cursor();

    /* ----------------------------------
       Create workbook
    ---------------------------------- */
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("SERP Raw Data");

    sheet.columns = [
      { header: "Keyword", key: "keyword", width: 30 },
      { header: "Rank", key: "rank_group", width: 10 },
      // { header: "Domain", key: "domain", width: 28 },
      // { header: "Title", key: "title", width: 40 },
      { header: "URL", key: "url", width: 45 },
      // { header: "Breadcrumb", key: "breadcrumb", width: 30 },
      // { header: "Website Name", key: "website_name", width: 25 },
      // { header: "Description", key: "description", width: 50 }
    ];

    sheet.getRow(1).font = { bold: true };

    /* ----------------------------------
       Stream rows (memory-safe)
    ---------------------------------- */
    for await (const doc of cursor) {
      sheet.addRow({
        keyword: doc.keyword || "",
        rank_group: doc.rank_group ?? "",
        // domain: doc.domain || "",
        // title: doc.title || "",
        url: doc.url || "",
        // breadcrumb: doc.breadcrumb || "",
        // website_name: doc.website_name || "",
        // description: doc.description || ""
      });
    }

    /* ----------------------------------
       Send file
    ---------------------------------- */
    const fileName = `SERP_Raw_${project}_${Date.now()}.xlsx`;

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="${fileName}"`
    );

    await workbook.xlsx.write(res);
    res.end();

  } catch (err) {
    console.error("exportSerpRawXlsx error:", err);
    res.status(500).json({ message: "Export failed" });
  }
};

// Serp Unified
async function resolveLatestDate(projectId) {
  let latest = null;

  for (const f of FEATURE_MAP) {
    const doc = await f.model
      .findOne({ project_id: projectId })
      .sort({ created_at: -1 })
      .select({ created_at: 1 })
      .lean();

    if (doc?.created_at && (!latest || doc.created_at > latest)) {
      latest = doc.created_at;
    }
  }

  if (!latest) return null;

  const day = latest.toISOString().slice(0, 10);
  return {
    start: new Date(`${day}T00:00:00.000Z`),
    end: new Date(`${day}T23:59:59.999Z`)
  };
}

// async function fetchFeatureStatusForKeywords({
//   feature,
//   projectId,
//   dateRange,
//   project,
//   keywords
// }) {
//   if (!keywords.length) return new Map();

//   const rows = await feature.model.aggregate([
//     {
//       $match: {
//         project_id: projectId,
//         created_at: { $gte: dateRange.start, $lte: dateRange.end },
//         $expr: {
//           $in: [
//             { $toLower: "$keyword" },
//             keywords
//           ]
//         }
//       }
//     },
//     {
//       $group: {
//         _id: { $toLower: "$keyword" },
//         docs: { $push: "$$ROOT" }
//       }
//     }
//   ]);

//   const map = new Map();

//   for (const row of rows) {
//     let owned = false;

//     for (const doc of row.docs) {
//       // 🔑 EXTRACT identifier(s)
//       const identifier = extractIdentifier(feature.key, doc);

//       if (!identifier) continue;

//       // LOCAL PACK → array of identifiers
//       if (Array.isArray(identifier)) {
//         for (const id of identifier) {
//           if (isOwnedByProject(id, project)) {
//             owned = true;
//             break;
//           }
//         }
//       }
//       // ALL OTHER FEATURES → single identifier
//       else {
//         if (isOwnedByProject(identifier, project)) {
//           owned = true;
//         }
//       }

//       if (owned) break;
//     }

//     // keyword exists → Y or N
//     map.set(row._id, owned ? "Y" : "N");
//   }

//   return map;
// }

async function fetchFeatureStatusForKeywords({
  feature,
  projectId,
  dateRange,
  project,   // raw projectDoc
  keywords
}) {
  if (!keywords.length) return new Map();

  // ✅ FIX: build normalized identifiers ONCE here, not inside the loop
  const projectIdentifiers = {
    domain: project.project_url ? normalizeDomain(project.project_url) : null,
    brand: project.project_name || null,
    appId: project.app_id || null
  };

  const rows = await feature.model.aggregate([
    {
      $match: {
        project_id: projectId,
        created_at: { $gte: dateRange.start, $lte: dateRange.end },
        $expr: {
          $in: [{ $toLower: "$keyword" }, keywords]
        }
      }
    },
    {
      $group: {
        _id: { $toLower: "$keyword" },
        docs: { $push: "$$ROOT" }
      }
    }
  ]);

  const map = new Map();

  for (const row of rows) {
    let owned = false;

    for (const doc of row.docs) {
      const identifier = extractIdentifier(feature.key, doc);
      if (!identifier) continue;

      if (Array.isArray(identifier)) {
        // local_pack → array of identifiers
        for (const id of identifier) {
          if (isOwnedByProject(id, projectIdentifiers)) { // ✅ projectIdentifiers
            owned = true;
            break;
          }
        }
      } else {
        if (isOwnedByProject(identifier, projectIdentifiers)) { // ✅ projectIdentifiers
          owned = true;
        }
      }

      if (owned) break;
    }

    // keyword exists in this feature → Y (owned) or N (not owned)
    map.set(row._id, owned ? "Y" : "N");
  }

  return map;
}

async function fetchRankingMetricsForKeywords({
  projectId,
  dateRange,
  project,
  keywords
}) {
  if (!keywords.length) return new Map();

  const projectDomain = normalizeDomain(project.project_url);

  const rows = await GoogleSerpRanking.aggregate([
    {
      $match: {
        project_id: projectId,
        created_at: { $gte: dateRange.start, $lte: dateRange.end },
        $expr: {
          $in: [{ $toLower: "$keyword" }, keywords]
        }
      }
    },
    {
      $group: {
        _id: { $toLower: "$keyword" },
        docs: { $push: "$$ROOT" }
      }
    }
  ]);

  const map = new Map();

  for (const row of rows) {
    let bestRank = null;
    let bestRankUrl = null;

    for (const doc of row.docs) {
      const docDomain = normalizeDomain(doc.domain);
      if (!docDomain || docDomain !== projectDomain) continue;

      const rank = Number(doc.rank_group);
      if (!rank || Number.isNaN(rank)) continue;

      if (bestRank === null || rank < bestRank) {
        bestRank = rank;
        bestRankUrl = doc.url || null;
      }
    }

    map.set(row._id, {
      minRank: bestRank,
      url: bestRankUrl
    });
  }

  return map;
}

exports.getUnifiedRankingDashboardV2 = async (req, res) => {
  try {
    const { project: projectId, page = 1, limit = 10, search = "" } = req.query;

    if (!projectId) {
      return res.status(400).json({ message: "projectId is required" });
    }

    const projectObjId = new mongoose.Types.ObjectId(projectId);
    const projectDoc = await Project.findById(projectObjId).lean();
    if (!projectDoc) {
      return res.status(404).json({ message: "Project not found" });
    }
    /* ---------------------------
       1) Resolve Latest Date
    ---------------------------- */
    const dateRange = await resolveLatestDate(projectObjId);
    if (!dateRange) {
      return res.json({
        rows: [],
        pagination: { page: 1, limit, total: 0 },
        total_keywords: 0,
        dateRange: null
      });
    }


    /* ---------------------------
       2) Keyword Inventory (Excel)
    ---------------------------- */
    const { excelKeywords } = await buildExcelContext(projectObjId, req.query);

    let allKeywords = excelKeywords
      .map(k => String(k.keyword || k).toLowerCase().trim())
      .filter(Boolean);

    /* ---------------------------
 GLOBAL Feature Maps (ALL keywords)
---------------------------- */
    const globalFeatureMaps = {};

    await Promise.all(
      FEATURE_MAP.map(async feature => {
        globalFeatureMaps[feature.key] = await fetchFeatureStatusForKeywords({
          feature,
          projectId: projectObjId,
          dateRange,
          project: projectDoc,
          keywords: allKeywords   // 👈 ALL keywords
        });
      })
    );

    /* ---------------------------
   GLOBAL Summary (ALL keywords)
---------------------------- */
    let totalFeatures = 0;   // Y + N
    let ownedFeatures = 0;   // Y only

    for (const featureKey of Object.keys(globalFeatureMaps)) {
      const featureMap = globalFeatureMaps[featureKey];

      for (const status of featureMap.values()) {
        if (status === "Y" || status === "N") {
          totalFeatures++;
        }
        if (status === "Y") {
          ownedFeatures++;
        }
      }
    }

    const avgFeaturesPerKeyword =
      allKeywords.length > 0
        ? Number((totalFeatures / allKeywords.length).toFixed(1))
        : 0;

    const featureCoverage =
      totalFeatures > 0
        ? Math.round((ownedFeatures / totalFeatures) * 100)
        : 0;

    const summary = {
      total_features: totalFeatures,
      owned_features: ownedFeatures,
      avg_features_per_keyword: avgFeaturesPerKeyword,
      feature_coverage: featureCoverage
    };

    if (search) {
      const s = search.toLowerCase().trim();
      allKeywords = allKeywords.filter(k => k.includes(s));
    }

    const pageNum = Math.max(1, Number(page));
    const perPage = Math.min(100, Number(limit));
    const skip = (pageNum - 1) * perPage;
    const paginatedKeywords = allKeywords.slice(skip, skip + perPage);

    /* ---------------------------
       3) Feature Ownership Maps
    ---------------------------- */
    const featureMaps = {};
    await Promise.all(
      FEATURE_MAP.map(async feature => {
        featureMaps[feature.key] = await fetchFeatureStatusForKeywords({
          feature,
          projectId: projectObjId,
          dateRange,
          project: projectDoc,
          keywords: paginatedKeywords
        });
      })
    );

    /* ---------------------------
       4) Ranking Metrics (NEW)
    ---------------------------- */
    const rankingMetricsMap = await fetchRankingMetricsForKeywords({
      projectId: projectObjId,
      dateRange,
      project: projectDoc,
      keywords: paginatedKeywords
    });

    /* ---------------------------
       5) Build Rows
    ---------------------------- */
    const rows = paginatedKeywords.map(keyword => {
      const rankingMetrics = rankingMetricsMap.get(keyword) || {};

      return {
        keyword,
        position: rankingMetrics.minRank ?? null,
        url: rankingMetrics.url ?? null,
        serpFeatures: FEATURE_MAP.map(feature => ({
          key: feature.key,
          name: feature.label,
          status: featureMaps[feature.key].has(keyword)
            ? featureMaps[feature.key].get(keyword)
            : "NA"
        }))
      };
    });

    return res.json({
      rows,
      pagination: {
        page: pageNum,
        limit: perPage,
        total: allKeywords.length
      },
      total_keywords: allKeywords.length,
      dateRange: [dateRange.start, dateRange.end],
      summary
    });

  } catch (err) {
    console.error("Unified Ranking Dashboard Error:", err);
    return res.status(500).json({ message: "Server error" });
  }
};


// export serp unified data
exports.exportUnifiedRankingDashboardV2 = async (req, res) => {
  try {
    const { project: projectId, search = "" } = req.query;

    if (!projectId) {
      return res.status(400).json({ message: "projectId is required" });
    }

    const projectObjId = new mongoose.Types.ObjectId(projectId);
    const projectDoc = await Project.findById(projectObjId).lean();
    if (!projectDoc) {
      return res.status(404).json({ message: "Project not found" });
    }

    /* ---------------------------
       1) Resolve Latest Date
    ---------------------------- */
    const dateRange = await resolveLatestDate(projectObjId);
    if (!dateRange) {
      return res.status(404).json({ message: "No data found" });
    }

    /* ---------------------------
       2) Get ALL Keywords
    ---------------------------- */
    const { excelKeywords } = await buildExcelContext(projectObjId, req.query);

    let allKeywords = excelKeywords
      .map(k => String(k.keyword || k).toLowerCase().trim())
      .filter(Boolean);

    if (search) {
      const s = search.toLowerCase().trim();
      allKeywords = allKeywords.filter(k => k.includes(s));
    }

    /* ---------------------------
       3) Feature Maps (ALL keywords)
    ---------------------------- */
    const featureMaps = {};

    await Promise.all(
      FEATURE_MAP.map(async feature => {
        featureMaps[feature.key] = await fetchFeatureStatusForKeywords({
          feature,
          projectId: projectObjId,
          dateRange,
          project: projectDoc,
          keywords: allKeywords
        });
      })
    );

    /* ---------------------------
       4) Ranking Metrics
    ---------------------------- */
    const rankingMetricsMap = await fetchRankingMetricsForKeywords({
      projectId: projectObjId,
      dateRange,
      project: projectDoc,
      keywords: allKeywords
    });

    /* ---------------------------
       5) Prepare Excel Rows
    ---------------------------- */
    const rows = [];

    for (const keyword of allKeywords) {

      const rankingMetrics = rankingMetricsMap.get(keyword) || {};

      const serpStatuses = FEATURE_MAP.map(feature => {
        const rawStatus = featureMaps[feature.key].has(keyword)
          ? featureMaps[feature.key].get(keyword)
          : "NA";

        // Convert labels
        if (rawStatus === "Y") return "Owned by Brand";
        if (rawStatus === "N") return "Feature Present";
        return "Feature Absent";
      });

      // SERP %
      const validStatuses = FEATURE_MAP.map(feature =>
        featureMaps[feature.key].has(keyword)
          ? featureMaps[feature.key].get(keyword)
          : "NA"
      ).filter(s => s === "Y" || s === "N");

      const totalY = validStatuses.filter(s => s === "Y").length;
      const totalN = validStatuses.filter(s => s === "N").length;

      const percentage =
        validStatuses.length > 0
          ? Math.round((totalY / validStatuses.length) * 100)
          : 0;

      const serpPercentage =
        validStatuses.length > 0
          ? `${totalY}/${totalY + totalN} (${percentage}%)`
          : "0";

      const row = {
        Keyword: keyword,
        Position: rankingMetrics.minRank ?? "",
        URL: rankingMetrics.url ?? "",
        SERP: serpPercentage
      };

      FEATURE_MAP.forEach((feature, index) => {
        row[feature.label] = serpStatuses[index];
      });

      rows.push(row);
    }

    /* ---------------------------
       6) Create Workbook
    ---------------------------- */
    const worksheet = XLSX.utils.json_to_sheet(rows);

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      "Unified Dashboard"
    );

    const buffer = XLSX.write(workbook, {
      type: "buffer",
      bookType: "xlsx"
    });

    /* ---------------------------
       7) Send File
    ---------------------------- */
    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );

    res.setHeader(
      "Content-Disposition",
      `attachment; filename=Unified_SERP_${new Date()
        .toISOString()
        .slice(0, 10)}.xlsx`
    );

    res.setHeader("Content-Length", buffer.length);

    return res.send(buffer);

  } catch (err) {
    console.error("Unified Export Error:", err);
    return res.status(500).json({ message: "Server error" });
  }
};


/**************************SERP Features New **********************/

/**
 * SERP Feature Configuration Map
 */
const SERP_FEATURE_CONFIG = {
  featured_snippet: {
    model: GoogleSerpFeaturedSnippet,
    label: "Featured Snippet",
    fields: {
      keyword: 1,
      domain: 1,
      featured_title: 1,
      title: 1,
      url: 1,
      rank_group: 1,
      created_at: 1
    },
    groupByField: "keyword"
  },

  people_also_ask: {
    model: GoogleSerpPeopleAlsoAsk,
    label: "People Also Ask",
    fields: {
      keyword: 1,
      question: 1,
      question_rank: 1,
      domain: 1,
      answer: 1,
      url: 1,
      url_rank: 1,
      created_at: 1
    },
    groupByField: "url"
  },

  ai_overview: {
    model: GoogleSerpAIOverview,
    label: "AI Overview",
    fields: {
      keyword: 1,
      rank: 1,
      url: 1,
      source: 1,
      domain: 1,
      title: 1,
      text: 1,
      created_at: 1
    },
    groupByField: "url"
  },

  video_pack: {
    model: GoogleSerpVideo,
    label: "Video Pack",
    fields: {
      keyword: 1,
      source: 1,
      title: 1,
      timestamp: 1,
      url: 1,
      rank: 1,
      created_at: 1
    },
    groupByField: "url"
  },

  image_pack: {
    model: GoogleSerpImages,
    label: "Image Pack",
    fields: {
      keyword: 1,
      alt: 1,
      url: 1,
      image_url: 1,
      rank: 1,
      created_at: 1
    },
    groupByField: "rank"
  },

  local_pack: {
    model: GoogleSerpLocalPack,
    label: "Local Pack",
    fields: {
      keyword: 1,
      rank_group: 1,
      title: 1,
      description: 1,
      domain: 1,
      phone: 1,
      url: 1,
      cid: 1,
      rating: 1,
      created_at: 1
    },
    groupByField: "rank_group"
  },

  shopping: {
    model: GoogleSerpShopping,
    label: "Shopping",
    fields: {
      keyword: 1,
      title: 1,
      price: 1,
      source: 1,
      description: 1,
      marketplace: 1,
      marketplace_url: 1,
      url: 1,
      rating: 1,
      rank: 1,
      created_at: 1
    },
    groupByField: "rank"
  },

  short_videos: {
    model: GoogleSerpShortVideos,
    label: "Short Videos",
    fields: {
      keyword: 1,
      title: 1,
      url: 1,
      domain: 1,
      source: 1,
      rank: 1,
      created_at: 1
    },
    groupByField: "rank"
  },

  app_pack: {
    model: GoogleSerpApp,
    label: "App Pack",
    fields: {
      keyword: 1,
      title: 1,
      description: 1,
      url: 1,
      price: 1,
      app_id: 1,
      rank: 1,
      created_at: 1
    },
    groupByField: "rank"
  },

  top_stories: {
    model: GoogleSerpTopStories,
    label: "Top Stories",
    fields: {
      keyword: 1,
      source: 1,
      domain: 1,
      title: 1,
      date: 1,
      url: 1,
      image_url: 1,
      badges: 1,
      rank: 1,
      created_at: 1
    },
    groupByField: "rank"
  },

  discussions_forums: {
    model: GoogleSerpDiscussionsAndForums,
    label: "Discussions & Forums",
    fields: {
      keyword: 1,
      title: 1,
      url: 1,
      domain: 1,
      source: 1,
      description: 1,
      posts_count: 1,
      rank: 1,
      created_at: 1
    },
    groupByField: "rank"
  }
};

/**
 * Main API Controller - Unified SERP Feature Data Endpoint (OPTIMIZED)
 */
// exports.getSerpFeatureNewData = async (req, res) => {
//   try {
//     let {
//       project,
//       feature,
//       startDate,
//       endDate,
//       brand,
//       category,
//       subCategory,
//       page = 1,
//       limit = 10
//     } = req.query;

//     // Convert to numbers and ensure they're valid
//     const pageNum = parseInt(page) || 1;
//     const limitNum = parseInt(limit) || 10;

//     // Validate page and limit
//     if (pageNum < 1) {
//       return res.status(400).json({
//         success: false,
//         message: "page must be >= 1"
//       });
//     }

//     if (limitNum < 1 || limitNum > 1000) {
//       return res.status(400).json({
//         success: false,
//         message: "limit must be between 1 and 1000"
//       });
//     }

//     // Validation
//     if (!project) {
//       return res.status(400).json({
//         success: false,
//         message: "project is required"
//       });
//     }

//     if (!feature) {
//       return res.status(400).json({
//         success: false,
//         message: "feature parameter is required"
//       });
//     }


//     const featureConfig = SERP_FEATURE_CONFIG[feature];
//     if (!featureConfig) {
//       return res.status(400).json({
//         success: false,
//         message: `Invalid feature: ${feature}`,
//         available_features: Object.keys(SERP_FEATURE_CONFIG)
//       });
//     }

//     // Generate cache key
//     const cacheKey = generateCacheKey(req.query);

//     // Try to get cached data
//     const result = await getCachedData(cacheKey, async () => {
//       return await fetchSerpFeatureData(
//         project,
//         feature,
//         featureConfig,
//         req.query,
//         parseInt(page),
//         parseInt(limit)
//       );
//     });

//     return res.json(result);

//   } catch (err) {
//     console.error("SERP Feature Data Error:", err);
//     return res.status(500).json({
//       success: false,
//       message: "Server error",
//       error: process.env.NODE_ENV === 'development' ? err.message : undefined
//     });
//   }
// };

function mapFeatureToCompetitorKey(featureKey) {
  const mapping = {
    image_pack: "images",
    video_pack: "videos",
  };

  return mapping[featureKey] || featureKey;
}

// /**
//  * Core data fetching function (extracted for caching)
//  */
// async function fetchSerpFeatureData(projectId, feature, featureConfig, queryParams, page, limit) {
//   const projectObjectId = new mongoose.Types.ObjectId(projectId);

//   /* --------------------------------
//      1) Load Project & Competitors
//   -------------------------------- */
//   const projectDoc = await Project.findById(projectObjectId)
//     .select('project_url project_name competitors app_id')
//     .lean();

//   if (!projectDoc) {
//     throw new Error("Project not found");
//   }


//   // const featureCompetitors =
//   //   projectDoc.competitors?.[feature] || [];

//   const competitorKey = mapFeatureToCompetitorKey(feature);

//   const featureCompetitors =
//     projectDoc.competitors?.[competitorKey] || [];


//   const competitorDomains = featureCompetitors
//     .slice(0, 3)
//     .map(c => normalizeDomain(c.domain || c));

//   const allowedDomains = [projectDoc.project_url, ...competitorDomains];

//   /* --------------------------------
//      2) Get Latest Date for Project (OPTIMIZED)
//   -------------------------------- */
//   const latestDate = await getLatestDateOptimized(
//     featureConfig.model,
//     projectObjectId
//   );

//   if (!latestDate) {
//     return {
//       success: true,
//       data: {
//         cards: {
//           total_keywords: 0,
//           total_appearances: 0,
//           your_domain: {
//             appearances: 0,
//             coverage: "0%"
//           },
//           competitors: []
//         },
//         table: {
//           keywords: [],
//           pagination: {
//             current_page: page,
//             total_pages: 0,
//             total_records: 0,
//             per_page: limit
//           }
//         }
//       },
//       message: "No data available for this feature"
//     };
//   }

//   /* --------------------------------
//      3) Build Excel Context & Filters
//   -------------------------------- */
//   const {
//     filteredData,
//     keywordBrandMap,
//     excelKeywords
//   } = await buildExcelContext(projectId, queryParams);

//   const allowedExcelKeywordSet = buildAllowedExcelKeywordSet({
//     excelKeywords,
//     keywordBrandMap,
//     filteredData,
//     filterQuery: queryParams
//   });

//   /* --------------------------------
//      4) Build Match Query
//   -------------------------------- */
//   const baseMatch = buildBaseMatch(
//     projectObjectId,
//     latestDate,
//     allowedExcelKeywordSet,
//     queryParams
//   );

//   /* --------------------------------
//      5) Calculate Card Data (OPTIMIZED)
//   -------------------------------- */
//   const cardData = await calculateCardDataOptimized(
//     featureConfig.model,
//     baseMatch,
//     projectDoc,
//     featureConfig,
//     feature
//   );

//   /* --------------------------------
//      6) Fetch Table Data (OPTIMIZED)
//   -------------------------------- */
//   const tableData = await fetchSerpTableDataSimple(
//     featureConfig.model,
//     baseMatch,
//     featureConfig.fields,
//     feature,          // ✅ actual feature key
//     projectDoc,       // ✅ pass project
//     page,
//     limit
//   );

//   /* --------------------------------
//      7) Return Response
//   -------------------------------- */
//   return {
//     success: true,
//     data: {
//       feature_name: featureConfig.label,
//       feature_key: feature,
//       latest_date: latestDate,
//       cards: cardData,
//       table: tableData
//     }
//   };
// }

// /**
//  * OPTIMIZED: Get latest date using indexed query
//  */
// const latestDateCache = new Map(); // or use Redis

// async function getLatestDateOptimized(Model, projectObjectId) {
//   const cacheKey = `${Model.modelName}:${projectObjectId}`;

//   if (latestDateCache.has(cacheKey)) {
//     return latestDateCache.get(cacheKey);
//   }

//   const result = await Model.findOne(
//     { project_id: projectObjectId },
//     { created_at: 1 }
//   )
//     .sort({ created_at: -1 })
//     .lean()
//     .exec();

//   const date = result
//     ? new Date(result.created_at).toISOString().split("T")[0]
//     : null;

//   // Cache for 5 minutes
//   latestDateCache.set(cacheKey, date);
//   setTimeout(() => latestDateCache.delete(cacheKey), 5 * 60 * 1000);

//   return date;
// }

// /**
//  * Build base match query
//  */
// // Working function
// function buildBaseMatch(projectObjectId, latestDate, allowedKeywords, queryParams) {
//   const baseMatch = {
//     project_id: projectObjectId,
//     created_at: {
//       $gte: new Date(`${latestDate}T00:00:00.000Z`),
//       $lte: new Date(`${latestDate}T23:59:59.999Z`)
//     }
//   };

//   // Apply keyword filters
//   if (allowedKeywords && allowedKeywords.size > 0) {
//     baseMatch.keyword = { $in: Array.from(allowedKeywords) };
//   }

//   // Apply brand filter
//   if (queryParams?.brand) {
//     baseMatch.brand = queryParams.brand;
//   }

//   return baseMatch;
// }

// /**
//  * OPTIMIZED: Calculate Card Data
//  */
async function calculateCardDataOptimized(
  Model,
  baseMatch,
  projectDoc,
  featureConfig,
  featureKey
) {
  // 1️⃣ Fetch all docs for that day
  const docs = await Model.find(baseMatch).lean();

  if (!docs.length) {
    return {
      total_keywords: 0,
      total_appearances: 0,
      your_domain: { name: null, appearances: 0, coverage: "0.00%" },
      competitors: []
    };
  }

  // 2️⃣ Build normalized project identifiers ONCE
  //    ← THIS WAS THE BUG: old code passed raw projectDoc which has
  //      `project_url` / `project_name`, not `domain` / `brand`
  const projectIdentifiers = {
    domain: projectDoc.project_url ? normalizeDomain(projectDoc.project_url) : null,
    brand: projectDoc.project_name || null,
    appId: projectDoc.app_id || null
  };

  // 3️⃣ Group docs by keyword
  const keywordMap = new Map();
  for (const doc of docs) {
    if (!keywordMap.has(doc.keyword)) keywordMap.set(doc.keyword, []);
    keywordMap.get(doc.keyword).push(doc);
  }

  const totalKeywords = keywordMap.size;
  const totalAppearances = docs.length;

  // 4️⃣ Pre-normalize competitors upfront
  const competitorKey = mapFeatureToCompetitorKey(featureKey);
  const featureCompetitors = (projectDoc.competitors?.[competitorKey] || []).slice(0, 3);

  const competitors = featureCompetitors.map(comp => ({
    domain: normalizeDomain(comp.domain || comp),
    brand: comp.brand || comp,
    appId: comp.app_id || null
  }));

  // 5️⃣ Extract identifiers ONCE per doc; store in keyword→identifiers map
  const keywordIdentifiers = new Map();
  for (const doc of docs) {
    const id = extractIdentifier(featureKey, doc);
    const kw = doc.keyword;
    if (!keywordIdentifiers.has(kw)) keywordIdentifiers.set(kw, []);
    keywordIdentifiers.get(kw).push(id);
  }

  // 6️⃣ Single pass — resolve ownership for project + all competitors at once
  let yourCount = 0;
  const compCounts = new Array(competitors.length).fill(0);

  for (const identifierList of keywordIdentifiers.values()) {
    let yourOwned = false;
    const compOwned = new Array(competitors.length).fill(false);

    for (const id of identifierList) {
      if (!id) continue;

      // Check project — ✅ now passing projectIdentifiers, not projectDoc
      if (!yourOwned) {
        const matched = Array.isArray(id)
          ? id.some(i => isOwnedByProject(i, projectIdentifiers))
          : isOwnedByProject(id, projectIdentifiers);
        if (matched) yourOwned = true;
      }

      // Check competitors
      for (let ci = 0; ci < competitors.length; ci++) {
        if (compOwned[ci]) continue;
        const comp = competitors[ci];

        const matched = Array.isArray(id)
          ? id.some(i => {
            if (!i) return false;
            if (i.type === "domain") return i.value === comp.domain;
            if (i.type === "app") return i.value === comp.appId;
            return false;
          })
          : (() => {
            if (!id) return false;
            if (id.type === "domain") return id.value === comp.domain;
            if (id.type === "app") return id.value === comp.appId;
            return false;
          })();

        if (matched) compOwned[ci] = true;
      }

      // Early exit if all parties resolved
      if (yourOwned && compOwned.every(Boolean)) break;
    }

    if (yourOwned) yourCount++;
    for (let ci = 0; ci < competitors.length; ci++) {
      if (compOwned[ci]) compCounts[ci]++;
    }
  }

  // 7️⃣ Build response
  const pct = count =>
    totalKeywords > 0
      ? ((count / totalKeywords) * 100).toFixed(2)
      : "0.00";

  return {
    total_keywords: totalKeywords,
    total_appearances: totalAppearances,
    your_domain: {
      brand: projectDoc.project_name,
      domain: projectIdentifiers.domain,   // normalized
      appearances: yourCount,
      coverage: `${pct(yourCount)}%`
    },
    competitors: competitors.map((comp, ci) => ({
      domain: comp.domain,
      brand: comp.brand,
      appearances: compCounts[ci],
      coverage: `${pct(compCounts[ci])}%`
    }))
  };
}
// /**
//  * Get Available SERP Features
//  */
// exports.getAvailableFeatures = async (req, res) => {
//   try {
//     const features = Object.entries(SERP_FEATURE_CONFIG).map(([key, config]) => ({
//       key,
//       label: config.label,
//       fields: Object.keys(config.fields)
//     }));

//     return res.json({
//       success: true,
//       data: features
//     });
//   } catch (err) {
//     console.error("Get Available Features Error:", err);
//     return res.status(500).json({
//       success: false,
//       message: "Server error"
//     });
//   }
// };


/* ─────────────────────────────────────────────────────────────────
   Helper: latest date cache (5 min TTL)
───────────────────────────────────────────────────────────────── */
const latestDateCache = new Map();

async function getLatestDateOptimized(Model, projectObjectId) {
  const cacheKey = `${Model.modelName}:${projectObjectId}`;
  if (latestDateCache.has(cacheKey)) return latestDateCache.get(cacheKey);

  const result = await Model.findOne(
    { project_id: projectObjectId },
    { created_at: 1 }
  ).sort({ created_at: -1 }).lean().exec();

  const date = result
    ? new Date(result.created_at).toISOString().split("T")[0]
    : null;

  latestDateCache.set(cacheKey, date);
  setTimeout(() => latestDateCache.delete(cacheKey), 5 * 60 * 1000);
  return date;
}

/* ─────────────────────────────────────────────────────────────────
   Helper: build base mongo match
───────────────────────────────────────────────────────────────── */
function buildBaseMatch(projectObjectId, latestDate, allowedKeywords) {
  const baseMatch = {
    project_id: projectObjectId,
    created_at: {
      $gte: new Date(`${latestDate}T00:00:00.000Z`),
      $lte: new Date(`${latestDate}T23:59:59.999Z`)
    }
  };

  // brand/category/subCategory filtering is handled via excelKeywordSet —
  // do NOT add brand directly to mongo match (SERP docs don't have a brand field)
  if (allowedKeywords && allowedKeywords.size > 0) {
    baseMatch.keyword = { $in: Array.from(allowedKeywords) };
  }

  return baseMatch;
}

/* ═══════════════════════════════════════════════════════════════
   API 1 — getSerpFeatureNewData  (table + cards)
═══════════════════════════════════════════════════════════════ */
exports.getSerpFeatureNewData = async (req, res) => {
  try {
    const {
      project,
      feature,
      page = 1,
      limit = 10
    } = req.query;

    const pageNum = parseInt(page) || 1;
    const limitNum = parseInt(limit) || 10;

    if (pageNum < 1) {
      return res.status(400).json({ success: false, message: "page must be >= 1" });
    }
    if (limitNum < 1 || limitNum > 1000) {
      return res.status(400).json({ success: false, message: "limit must be between 1 and 1000" });
    }
    if (!project) {
      return res.status(400).json({ success: false, message: "project is required" });
    }
    if (!feature) {
      return res.status(400).json({ success: false, message: "feature parameter is required" });
    }

    const featureConfig = SERP_FEATURE_CONFIG[feature];
    if (!featureConfig) {
      return res.status(400).json({
        success: false,
        message: `Invalid feature: ${feature}`,
        available_features: Object.keys(SERP_FEATURE_CONFIG)
      });
    }

    const cacheKey = generateCacheKey(req.query);
    const result = await getCachedData(cacheKey, async () => {
      return await fetchSerpFeatureData(
        project,
        feature,
        featureConfig,
        req.query,   // ← full query including brand/category/subCategory
        pageNum,
        limitNum
      );
    });

    return res.json(result);

  } catch (err) {
    console.error("SERP Feature Data Error:", err);
    return res.status(500).json({
      success: false,
      message: "Server error",
      error: process.env.NODE_ENV === "development" ? err.message : undefined
    });
  }
};

/* ─────────────────────────────────────────────────────────────────
   Core fetcher for getSerpFeatureNewData
───────────────────────────────────────────────────────────────── */
async function fetchSerpFeatureData(projectId, feature, featureConfig, queryParams, page, limit) {
  const projectObjectId = new mongoose.Types.ObjectId(projectId);

  /* 1) Project */
  const projectDoc = await Project.findById(projectObjectId)
    .select("project_url project_name competitors app_id")
    .lean();
  if (!projectDoc) throw new Error("Project not found");

  /* 2) Latest date */
  const latestDate = await getLatestDateOptimized(featureConfig.model, projectObjectId);
  if (!latestDate) {
    return {
      success: true,
      data: {
        cards: {
          total_keywords: 0, total_appearances: 0,
          your_domain: { appearances: 0, coverage: "0%" },
          competitors: []
        },
        table: {
          keywords: [],
          pagination: { current_page: page, total_pages: 0, total_records: 0, per_page: limit }
        }
      },
      message: "No data available for this feature"
    };
  }

  /* 3) Excel context — brand/category/subCategory filtering happens here */
  const { filteredData, keywordBrandMap, excelKeywords } =
    await buildExcelContext(projectId, queryParams);

  const allowedExcelKeywordSet = buildAllowedExcelKeywordSet({
    excelKeywords,
    keywordBrandMap,
    filteredData,
    filterQuery: queryParams
  });

  /* 4) Base mongo match — scoped to allowed keywords, NO brand field */
  const baseMatch = buildBaseMatch(projectObjectId, latestDate, allowedExcelKeywordSet);

  /* 5) Cards */
  const cardData = await calculateCardDataOptimized(
    featureConfig.model,
    baseMatch,
    projectDoc,
    featureConfig,
    feature
  );

  /* 6) Table */
  const tableData = await fetchSerpTableDataSimple(
    featureConfig.model,
    baseMatch,
    featureConfig.fields,
    feature,
    projectDoc,
    page,
    limit
  );

  return {
    success: true,
    data: {
      feature_name: featureConfig.label,
      feature_key: feature,
      latest_date: latestDate,
      cards: cardData,
      table: tableData
    }
  };
}


/**
 * Export serp features table data in excel
 */

exports.downloadSerpFeatureTableExcel = async (req, res) => {
  try {
    const {
      project,
      feature,
      page,
      limit,
      ...filters
    } = req.query;

    if (!project) {
      return res.status(400).json({ success: false, message: "project is required" });
    }

    if (!feature) {
      return res.status(400).json({ success: false, message: "feature parameter is required" });
    }

    const featureConfig = SERP_FEATURE_CONFIG[feature];

    if (!featureConfig) {
      return res.status(400).json({
        success: false,
        message: `Invalid feature: ${feature}`
      });
    }

    // 🔥 Fetch ALL filtered data (ignore pagination)
    const result = await fetchSerpFeatureData(
      project,
      feature,
      featureConfig,
      filters,
      1,
      100000
    );

    const tableData = result?.data?.table?.keywords || [];

    if (!tableData.length) {
      return res.status(404).json({
        success: false,
        message: "No data available for download"
      });
    }

    /* --------------------------------
       Prepare Data for Excel
    -------------------------------- */

    const fields = Object.keys(featureConfig.fields);

    const formattedData = tableData.map(row => {
      const obj = {};
      fields.forEach(field => {
        obj[field] = row[field] ?? "";
      });
      return obj;
    });

    // Create worksheet
    const worksheet = XLSX.utils.json_to_sheet(formattedData);

    // Create workbook
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, featureConfig.label);

    // Generate buffer
    const excelBuffer = XLSX.write(workbook, {
      type: "buffer",
      bookType: "xlsx",
    });

    /* --------------------------------
       Send File Properly
    -------------------------------- */

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );

    res.setHeader(
      "Content-Disposition",
      `attachment; filename=${feature}_serp_data.xlsx`
    );

    res.setHeader("Content-Length", excelBuffer.length);

    return res.send(excelBuffer);

  } catch (err) {
    console.error("Download SERP Excel Error:", err);
    return res.status(500).json({
      success: false,
      message: "Server error"
    });
  }
};

/*********export serp features raw data */
exports.downloadSerpFeatureTableRawExcel = async (req, res) => {
  try {
    const { project, feature, startDate, endDate } = req.query;

    if (!project) {
      return res.status(400).json({ success: false, message: "project is required" });
    }

    if (!feature) {
      return res.status(400).json({ success: false, message: "feature is required" });
    }

    const featureConfig = SERP_FEATURE_CONFIG[feature];
    if (!featureConfig) {
      return res.status(400).json({
        success: false,
        message: `Invalid feature: ${feature}`,
      });
    }

    const Model = featureConfig.model;
    const projectObjectId = new mongoose.Types.ObjectId(project);

    /* --------------------------------
       1️⃣ Determine Date Range
    -------------------------------- */

    let match = { project_id: projectObjectId };

    if (startDate && endDate) {
      match.created_at = {
        $gte: new Date(`${startDate}T00:00:00.000Z`),
        $lte: new Date(`${endDate}T23:59:59.999Z`),
      };
    } else {
      // 🔥 Get latest available date automatically
      const latestDoc = await Model.findOne(
        { project_id: projectObjectId },
        { created_at: 1 }
      )
        .sort({ created_at: -1 })
        .lean();

      if (!latestDoc) {
        return res.status(404).json({
          success: false,
          message: "No data found",
        });
      }

      const latestDate = new Date(latestDoc.created_at)
        .toISOString()
        .split("T")[0];

      match.created_at = {
        $gte: new Date(`${latestDate}T00:00:00.000Z`),
        $lte: new Date(`${latestDate}T23:59:59.999Z`),
      };
    }

    /* --------------------------------
       2️⃣ Fetch Only Table Fields
    -------------------------------- */

    const projection = featureConfig.fields;

    const tableData = await Model.find(match, projection).lean();

    if (!tableData.length) {
      return res.status(404).json({
        success: false,
        message: "No data available",
      });
    }

    /* --------------------------------
       3️⃣ Format Data for Excel
    -------------------------------- */

    const fields = Object.keys(featureConfig.fields);

    const formattedData = tableData.map(row => {
      const obj = {};
      fields.forEach(field => {
        obj[field] = row[field] ?? "";
      });
      return obj;
    });

    const worksheet = XLSX.utils.json_to_sheet(formattedData);

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      featureConfig.label
    );

    const buffer = XLSX.write(workbook, {
      type: "buffer",
      bookType: "xlsx",
    });

    /* --------------------------------
       4️⃣ Send File
    -------------------------------- */

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );

    res.setHeader(
      "Content-Disposition",
      `attachment; filename=${feature}_table_data.xlsx`
    );

    res.setHeader("Content-Length", buffer.length);

    return res.send(buffer);

  } catch (err) {
    console.error("Table Export Error:", err);
    return res.status(500).json({
      success: false,
      message: "Server error",
    });
  }
};

/**********  Serp Features SOV Dashboard ********/
// exports.getSerpFeatureSOV = async (req, res) => {
//   try {
//     const { project, feature } = req.query;

//     if (!project) {
//       return res.status(400).json({ success: false, message: "project is required" });
//     }

//     if (!feature) {
//       return res.status(400).json({ success: false, message: "feature is required" });
//     }

//     const featureConfig = SERP_FEATURE_CONFIG[feature];
//     if (!featureConfig) {
//       return res.status(400).json({
//         success: false,
//         message: `Invalid feature: ${feature}`
//       });
//     }

//     const data = await calculateSerpFeatureSOV(project, feature, featureConfig, req.query);

//     return res.json({
//       success: true,
//       data
//     });

//   } catch (err) {
//     console.error("SOV Error:", err);
//     return res.status(500).json({
//       success: false,
//       message: "Server error"
//     });
//   }
// };

// async function calculateSerpFeatureSOV(projectId, featureKey, featureConfig) {

//   const projectObjectId = new mongoose.Types.ObjectId(projectId);

//   const projectDoc = await Project.findById(projectObjectId)
//     .select("project_url competitors app_id project_name")
//     .lean();

//   if (!projectDoc) throw new Error("Project not found");

//   const Model = featureConfig.model;

//   // ------------------------------------------------
//   // 1️⃣ Get Latest Date
//   // ------------------------------------------------
//   const latestDoc = await Model.findOne(
//     { project_id: projectObjectId },
//     { created_at: 1 }
//   )
//     .sort({ created_at: -1 })
//     .lean();

//   if (!latestDoc) return emptySOVResponse();

//   const latestDate = new Date(latestDoc.created_at);
//   const startOfDay = new Date(latestDate.setUTCHours(0, 0, 0, 0));
//   const endOfDay = new Date(latestDate.setUTCHours(23, 59, 59, 999));

//   // ------------------------------------------------
//   // 2️⃣ Get All Docs For That Day
//   // ------------------------------------------------
//   const rows = await Model.find({
//     project_id: projectObjectId,
//     created_at: { $gte: startOfDay, $lte: endOfDay }
//   }).lean();

//   if (!rows.length) return emptySOVResponse();

//   // ------------------------------------------------
//   // 3️⃣ Group Docs By Keyword
//   // ------------------------------------------------
//   const keywordMap = new Map();

//   for (const doc of rows) {
//     if (!keywordMap.has(doc.keyword)) {
//       keywordMap.set(doc.keyword, []);
//     }
//     keywordMap.get(doc.keyword).push(doc);
//   }

//   const allKeywords = new Set(keywordMap.keys());
//   const totalKeywords = allKeywords.size;

//   // ------------------------------------------------
//   // 4️⃣ Search Volume Map
//   // ------------------------------------------------
//   const searchVolDocs = await SearchVolume.find({
//     project_id: projectObjectId,
//     status: "Completed"
//   }).lean();

//   const volMap = {};
//   for (const doc of searchVolDocs) {
//     for (const r of doc.results || []) {
//       if (r.keyword && r.search_volume) {
//         volMap[r.keyword.toLowerCase()] = r.search_volume;
//       }
//     }
//   }

//   const volumeForKeywords = (set) => {
//     let total = 0;
//     for (const kw of set) {
//       total += volMap[kw.toLowerCase()] || 0;
//     }
//     return total;
//   };

//   const opportunityVolume = volumeForKeywords(allKeywords);

//   // ------------------------------------------------
//   // 5️⃣ Helper → Owned Keyword Set
//   // ------------------------------------------------
//   const ownedKeywordSet = (ownershipChecker) => {

//     const resultSet = new Set();

//     for (const [keyword, docs] of keywordMap.entries()) {

//       let owned = false;

//       for (const doc of docs) {

//         const identifiers = extractIdentifier(featureKey, doc);

//         if (!identifiers) continue;

//         if (Array.isArray(identifiers)) {
//           if (identifiers.some(id => ownershipChecker(id))) {
//             owned = true;
//           }
//         } else {
//           if (ownershipChecker(identifiers)) {
//             owned = true;
//           }
//         }

//         if (owned) break;
//       }

//       if (owned) resultSet.add(keyword);
//     }

//     return resultSet;
//   };

//   // ------------------------------------------------
//   // 6️⃣ Your Domain
//   // ------------------------------------------------
//   const projectIdentifiers = {
//     domain: projectDoc.project_url ? normalizeDomain(projectDoc.project_url) : null,
//     brand: projectDoc.project_name || null,
//     appId: projectDoc.app_id || null
//   };

//   const yourKeywords = ownedKeywordSet(id =>
//     isOwnedByProject(id, projectIdentifiers)  // ← was projectDoc, now projectIdentifiers
//   );
//   const yourVolume = volumeForKeywords(yourKeywords);

//   // ------------------------------------------------
//   // 7️⃣ Competitors (Top 3)
//   // ------------------------------------------------
//   // const featureCompetitors =
//   //   projectDoc.competitors?.[featureKey] || [];


//   const competitorKey = mapFeatureToCompetitorKey(featureKey);

//   const featureCompetitors =
//     projectDoc.competitors?.[competitorKey] || [];


//   const competitorData = [];

//   for (const comp of featureCompetitors.slice(0, 3)) {

//     const compDomain = normalizeDomain(comp.domain || comp);
//     const compBrand = comp.brand || comp;

//     const compKeywords = ownedKeywordSet(id => {

//       if (id.type === "domain") {
//         return normalizeDomain(id.value) === compDomain;
//       }

//       if (id.type === "app") {
//         return id.value === comp.app_id;
//       }

//       return false;
//     });

//     const vol = volumeForKeywords(compKeywords);

//     competitorData.push({
//       domain: compDomain,
//       brand: compBrand,
//       keywords: compKeywords.size,
//       volume: vol,
//       sov: opportunityVolume
//         ? Number(((vol / opportunityVolume) * 100).toFixed(2))
//         : 0
//     });
//   }

//   // ------------------------------------------------
//   // 8️⃣ Final Response
//   // ------------------------------------------------
//   return {
//     latest_date: startOfDay.toISOString().split("T")[0],
//     table: {
//       Opportunity: {
//         keywords: totalKeywords,
//         volume: opportunityVolume,
//         sov: 100
//       },
//       YourDomain: {
//         domain: projectDoc.project_url,
//         brand: projectDoc.project_name,
//         keywords: yourKeywords.size,
//         volume: yourVolume,
//         sov: opportunityVolume
//           ? Number(((yourVolume / opportunityVolume) * 100).toFixed(2))
//           : 0
//       },
//       Competitors: competitorData
//     }
//   };
// }


// function emptySOVResponse() {
//   return {
//     latest_date: null,
//     table: {
//       Opportunity: { keywords: 0, volume: 0, sov: 0 },
//       YourDomain: { keywords: 0, volume: 0, sov: 0 },
//       Competitors: []
//     }
//   };
// }


/* ═══════════════════════════════════════════════════════════════
   API 2 — getSerpFeatureSOV  (SOV table)
═══════════════════════════════════════════════════════════════ */
exports.getSerpFeatureSOV = async (req, res) => {
  try {
    const { project, feature } = req.query;

    if (!project) {
      return res.status(400).json({ success: false, message: "project is required" });
    }
    if (!feature) {
      return res.status(400).json({ success: false, message: "feature is required" });
    }

    const featureConfig = SERP_FEATURE_CONFIG[feature];
    if (!featureConfig) {
      return res.status(400).json({ success: false, message: `Invalid feature: ${feature}` });
    }

    // ✅ pass full req.query so brand/category/subCategory are forwarded
    const data = await calculateSerpFeatureSOV(project, feature, featureConfig, req.query);

    return res.json({ success: true, data });

  } catch (err) {
    console.error("SOV Error:", err);
    return res.status(500).json({ success: false, message: "Server error" });
  }
};

/* ─────────────────────────────────────────────────────────────────
   Core calculator for getSerpFeatureSOV
───────────────────────────────────────────────────────────────── */
async function calculateSerpFeatureSOV(projectId, featureKey, featureConfig, queryParams = {}) {
  const projectObjectId = new mongoose.Types.ObjectId(projectId);

  /* 1) Project */
  const projectDoc = await Project.findById(projectObjectId)
    .select("project_url competitors app_id project_name")
    .lean();
  if (!projectDoc) throw new Error("Project not found");

  const Model = featureConfig.model;

  /* 2) Latest date */
  const latestDate = await getLatestDateOptimized(Model, projectObjectId);
  if (!latestDate) return emptySOVResponse();

  /* 3) Excel context — brand/category/subCategory filtering happens here */
  const { filteredData, keywordBrandMap, excelKeywords } =
    await buildExcelContext(projectId, queryParams);

  const allowedKeywordSet = buildAllowedExcelKeywordSet({
    excelKeywords,
    keywordBrandMap,
    filteredData,
    filterQuery: queryParams
  });

  /* 4) Fetch docs scoped to allowed keywords, NO brand field on mongo match */

  const baseMatch = buildBaseMatch(projectObjectId, latestDate, allowedKeywordSet);
  const rows = await Model.find(baseMatch).lean();
  if (!rows.length) return emptySOVResponse();

  /* 5) Group by keyword */
  const keywordMap = new Map();
  for (const doc of rows) {
    if (!keywordMap.has(doc.keyword)) keywordMap.set(doc.keyword, []);
    keywordMap.get(doc.keyword).push(doc);
  }

  const allKeywords = new Set(keywordMap.keys());
  const totalKeywords = allKeywords.size;

  /* 6) Search volume map */
  const searchVolDocs = await SearchVolume.find({
    project_id: projectObjectId,
    status: "Completed"
  }).lean();

  const volMap = {};
  for (const doc of searchVolDocs) {
    for (const r of doc.results || []) {
      if (r.keyword && r.search_volume) {
        volMap[r.keyword.toLowerCase()] = r.search_volume;
      }
    }
  }

  const volumeForKeywords = (set) => {
    let total = 0;
    for (const kw of set) total += volMap[kw.toLowerCase()] || 0;
    return total;
  };

  const opportunityVolume = volumeForKeywords(allKeywords);

  /* 7) Owned keyword set helper */
  const ownedKeywordSet = (ownershipChecker) => {
    const resultSet = new Set();
    for (const [keyword, docs] of keywordMap.entries()) {
      let owned = false;
      for (const doc of docs) {
        const identifiers = extractIdentifier(featureKey, doc);
        if (!identifiers) continue;
        if (Array.isArray(identifiers)) {
          if (identifiers.some(id => ownershipChecker(id))) owned = true;
        } else {
          if (ownershipChecker(identifiers)) owned = true;
        }
        if (owned) break;
      }
      if (owned) resultSet.add(keyword);
    }
    return resultSet;
  };

  /* 8) Your domain — ✅ normalized projectIdentifiers, not raw projectDoc */
  const projectIdentifiers = {
    domain: projectDoc.project_url ? normalizeDomain(projectDoc.project_url) : null,
    brand: projectDoc.project_name || null,
    appId: projectDoc.app_id || null
  };

  const yourKeywords = ownedKeywordSet(id => isOwnedByProject(id, projectIdentifiers));
  const yourVolume = volumeForKeywords(yourKeywords);

  /* 9) Competitors */
  const competitorKey = mapFeatureToCompetitorKey(featureKey);
  // const featureCompetitors = projectDoc.competitors?.[competitorKey] || [];
  const featureCompetitors = (projectDoc.competitors?.[competitorKey] || [])
    .filter(comp => comp.brand && comp.brand.trim() !== "" && comp.domain && comp.domain.trim() !== "");
  const competitorData = [];

  for (const comp of featureCompetitors.slice(0, 3)) {
    // const compDomain = normalizeDomain(comp.domain || comp);
    const compDomain = normalizeDomain(comp.domain || comp);
    const compBrand = comp.brand || comp;

    const compKeywords = ownedKeywordSet(id => {
      if (id.type === "domain") return normalizeDomain(id.value) === compDomain;
      if (id.type === "app") return id.value === comp.app_id;
      return false;
    });
    const vol = volumeForKeywords(compKeywords);
    competitorData.push({
      domain: compDomain,
      brand: compBrand,
      keywords: compKeywords.size,
      volume: vol,
      sov: opportunityVolume
        ? Number(((vol / opportunityVolume) * 100).toFixed(2))
        : 0
    });
  }

  /* 10) Response */
  return {
    latest_date: latestDate,
    table: {
      Opportunity: {
        keywords: totalKeywords,
        volume: opportunityVolume,
        sov: 100
      },
      YourDomain: {
        domain: normalizeDomain(projectDoc.project_url),
        brand: projectDoc.project_name,
        keywords: yourKeywords.size,
        volume: yourVolume,
        sov: opportunityVolume
          ? Number(((yourVolume / opportunityVolume) * 100).toFixed(2))
          : 0
      },
      Competitors: competitorData
    }
  };
}

/* ─────────────────────────────────────────────────────────────────
   Empty SOV response
───────────────────────────────────────────────────────────────── */
function emptySOVResponse() {
  return {
    latest_date: null,
    table: {
      Opportunity: { keywords: 0, volume: 0, sov: 0 },
      YourDomain: { keywords: 0, volume: 0, sov: 0 },
      Competitors: []
    }
  };
}




















/**************Serp features analytics table (Brand, category and sub Category wise)*********** */
/**
 * Helper: Fetch unique dates from SERP collections
 */
async function fetchUniqueDates(projectObjId) {
  try {
    const allDates = await Promise.all(
      FEATURE_MAP.map(feature =>
        feature.model
          .distinct('date', { project: projectObjId })
      )
    );

    const uniqueDatesSet = new Set();
    allDates.flat().forEach(date => {
      if (date) {
        const dateStr = new Date(date).toISOString().split('T')[0];
        uniqueDatesSet.add(dateStr);
      }
    });

    return Array.from(uniqueDatesSet).sort((a, b) => new Date(b) - new Date(a));
  } catch (err) {
    console.error('Error fetching unique dates:', err);
    return [];
  }
}

/**
 * Helper: Fetch SERP feature status for all keywords in date range
 * Returns a Map: keyword => { Y: count, N: count }
 * Uses the correct ownership calculation based on extractIdentifier and isOwnedByProject
 */
// async function fetchFeatureStatusForAllKeywords(projectObjId, dateRange, allKeywords, project) {
//   const keywordFeatureMap = new Map();

//   // Initialize map
//   allKeywords.forEach(kw => {
//     keywordFeatureMap.set(kw, { Y: 0, N: 0 });
//   });

//   await Promise.all(
//     FEATURE_MAP.map(async feature => {
//       const records = await feature.model
//         .find({
//           project_id: projectObjId,
//           created_at: { $gte: dateRange.start, $lte: dateRange.end },
//           keyword: { $in: allKeywords }
//         })
//         .lean();

//       // Track ownership status per keyword for this feature
//       // Structure: Map<keyword, hasOwnership: boolean>
//       const keywordOwnershipMap = new Map();

//       records.forEach(record => {
//         const kw = String(record.keyword || '').toLowerCase().trim();
//         if (!keywordFeatureMap.has(kw)) return;

//         // Extract identifier(s) based on feature type
//         const identifiers = extractIdentifier(feature.key, record);

//         // Handle both single identifier and array of identifiers (for local_pack)
//         const identifierArray = Array.isArray(identifiers) ? identifiers : [identifiers];

//         // Check if any identifier matches project ownership
//         let owned = false;
//         for (const identifier of identifierArray) {
//           if (identifier && isOwnedByProject(identifier, project)) {
//             owned = true;
//             break;
//           }
//         }

//         // If this keyword is owned even once, mark it as owned for this feature
//         if (owned) {
//           keywordOwnershipMap.set(kw, true);
//         } else {
//           // Only set to false if we haven't seen it as owned yet
//           if (!keywordOwnershipMap.has(kw)) {
//             keywordOwnershipMap.set(kw, false);
//           }
//         }
//       });

//       // Now add the deduplicated counts to the main map
//       keywordOwnershipMap.forEach((hasOwnership, kw) => {
//         const status = hasOwnership ? 'Y' : 'N';
//         const current = keywordFeatureMap.get(kw);
//         current[status]++;
//         keywordFeatureMap.set(kw, current);
//       });
//     })
//   );

//   return keywordFeatureMap;
// }

async function fetchFeatureStatusForAllKeywords(projectObjId, dateRange, allKeywords, project) {
  const keywordFeatureMap = new Map();

  // Initialize map
  allKeywords.forEach(kw => {
    keywordFeatureMap.set(kw, { Y: 0, N: 0 });
  });

  // ✅ FIX: build normalized identifiers ONCE outside all loops
  // projectDoc has project_url/project_name — isOwnedByProject expects domain/brand/appId
  const projectIdentifiers = {
    domain: project.project_url ? normalizeDomain(project.project_url) : null,
    brand: project.project_name || null,
    appId: project.app_id || null
  };

  await Promise.all(
    FEATURE_MAP.map(async feature => {
      const records = await feature.model
        .find({
          project_id: projectObjId,
          created_at: { $gte: dateRange.start, $lte: dateRange.end },
          keyword: { $in: allKeywords }
        })
        .lean();

      // Track ownership per keyword for this feature
      const keywordOwnershipMap = new Map();

      records.forEach(record => {
        const kw = String(record.keyword || "").toLowerCase().trim();
        if (!keywordFeatureMap.has(kw)) return;

        const identifiers = extractIdentifier(feature.key, record);
        const identifierArray = Array.isArray(identifiers) ? identifiers : [identifiers];

        let owned = false;
        for (const identifier of identifierArray) {
          if (identifier && isOwnedByProject(identifier, projectIdentifiers)) { // ✅ fixed
            owned = true;
            break;
          }
        }

        if (owned) {
          keywordOwnershipMap.set(kw, true);
        } else {
          if (!keywordOwnershipMap.has(kw)) {
            keywordOwnershipMap.set(kw, false);
          }
        }
      });

      // Merge into main map
      keywordOwnershipMap.forEach((hasOwnership, kw) => {
        const status = hasOwnership ? "Y" : "N";
        const current = keywordFeatureMap.get(kw);
        current[status]++;
        keywordFeatureMap.set(kw, current);
      });
    })
  );

  return keywordFeatureMap;
}

/**
 * Main API Controller
 */
exports.getSerpFeatureAnalytics = async (req, res) => {
  try {
    const {
      project: projectId,
      tab, // 'category_only', 'category_brand', 'category_subcategory'
      startDate,
      endDate,
      brand, // Filter: 'Branded' or 'UnBranded'
      category, // Filter: 'DPF', 'GL', 'PL', etc.
      subCategory, // Filter: 'Generic', 'Product', etc.
      page = 1,
      limit = 10
    } = req.query;

    if (!projectId) {
      return res.status(400).json({ message: "projectId is required" });
    }

    const projectObjId = new mongoose.Types.ObjectId(projectId);
    const projectDoc = await Project.findById(projectObjId).lean();

    if (!projectDoc) {
      return res.status(404).json({ message: "Project not found" });
    }

    /* ---------------------------
       1) Resolve Date Range
    ---------------------------- */
    const dateRange = await resolveLatestDate(projectObjId, startDate, endDate);

    if (!dateRange) {
      return res.json({
        data: [],
        count: 0,
        summary: {},
        uniqueDates: [],
        uniqueCategories: [],
        uniqueSubCategories: [],
        selectedDate: null,
        tab,
        pagination: { currentPage: 1, perPage: limit, totalPages: 0, totalRecords: 0 }
      });
    }

    /* ---------------------------
       2) Build Keyword Inventory
    ---------------------------- */
    const excelRows = await readExcelFile(projectId);
    // Apply filters
    let filteredKeywords = excelRows.filter(k => k.Keywords);

    if (brand) {
      filteredKeywords = filteredKeywords.filter(k =>
        String(k.Brand).toLowerCase() === brand.toLowerCase()
      );
    }

    if (category) {
      filteredKeywords = filteredKeywords.filter(k =>
        String(k.Category).toUpperCase() === category.toUpperCase()
      );
    }

    if (subCategory) {
      filteredKeywords = filteredKeywords.filter(k =>
        String(k.SubCategory).toLowerCase() === subCategory.toLowerCase()
      );
    }

    // Extract unique values for frontend
    const uniqueCategories = [...new Set(filteredKeywords.map(k => k.Category).filter(Boolean))];
    const uniqueSubCategories = [...new Set(filteredKeywords.map(k => k.SubCategory).filter(Boolean))];

    /* ---------------------------
       3) Fetch SERP Feature Data
    ---------------------------- */
    const allKeywordStrings = filteredKeywords.map(k =>
      String(k.Keywords || '').toLowerCase().trim()
    ).filter(Boolean);

    /* ---------------------------
       4) Fetch Unique Dates
    ---------------------------- */
    const uniqueDates = await fetchUniqueDates(projectObjId);

    // Early return if no keywords after filtering
    if (allKeywordStrings.length === 0) {
      return res.json({
        data: [],
        count: 0,
        summary: {},
        uniqueDates,
        uniqueCategories,
        uniqueSubCategories,
        selectedDate: dateRange.end,
        tab,
        pagination: { currentPage: 1, perPage: limit, totalPages: 0, totalRecords: 0 }
      });
    }

    const featureStatusMap = await fetchFeatureStatusForAllKeywords(
      projectObjId,
      dateRange,
      allKeywordStrings,
      projectDoc  // Pass project document for ownership checking
    );

    /* ---------------------------
       5) Group Data Based on Tab
    ---------------------------- */
    let groupedData;

    switch (tab) {
      case 'category_only':
        groupedData = groupByCategoryOnly(filteredKeywords, featureStatusMap);
        break;
      case 'category_brand':
        groupedData = groupByCategoryBrand(filteredKeywords, featureStatusMap);
        break;
      case 'category_subcategory':
        groupedData = groupByCategorySubCategory(filteredKeywords, featureStatusMap);
        break;
      default:
        groupedData = groupByCategoryOnly(filteredKeywords, featureStatusMap);
    }

    /* ---------------------------
       6) Pagination
    ---------------------------- */
    const pageNum = Math.max(1, Number(page));
    const perPage = Math.min(100, Number(limit));
    const totalRecords = groupedData.data.length;
    const totalPages = Math.ceil(totalRecords / perPage);
    const startIndex = (pageNum - 1) * perPage;
    const paginatedData = groupedData.data.slice(startIndex, startIndex + perPage);

    /* ---------------------------
       7) Response
    ---------------------------- */
    return res.json({
      data: paginatedData,
      count: paginatedData.length,
      summary: groupedData.summary,
      uniqueDates,
      uniqueCategories,
      uniqueSubCategories,
      selectedDate: dateRange.end,
      tab,
      pagination: {
        currentPage: pageNum,
        perPage,
        totalPages,
        totalRecords
      }
    });

  } catch (err) {
    console.error("SERP Feature Analytics Error:", err);
    return res.status(500).json({ message: "Server error", error: err.message });
  }
};

/* ---------------------------
   GROUPING FUNCTIONS
---------------------------- */

/**
 * Group by Category Only
 */
function groupByCategoryOnly(keywords, featureStatusMap) {
  const categoryMap = new Map();

  keywords.forEach(kw => {
    const cat = kw.Category || 'Unknown';
    const kwStr = String(kw.Keywords || '').toLowerCase().trim();

    if (!categoryMap.has(cat)) {
      categoryMap.set(cat, {
        category: cat,
        keywords: new Set(),
        totalY: 0,
        totalN: 0
      });
    }

    const group = categoryMap.get(cat);
    group.keywords.add(kwStr);

    const featureStatus = featureStatusMap.get(kwStr) || { Y: 0, N: 0 };
    group.totalY += featureStatus.Y;
    group.totalN += featureStatus.N;
  });

  const data = Array.from(categoryMap.values()).map(group => {
    const totalYN = group.totalY + group.totalN;
    const serpPercentageValue = totalYN > 0
      ? Number(((group.totalY / totalYN) * 100).toFixed(2))
      : 0;

    return {
      category: group.category,
      keywordCount: group.keywords.size,
      serpPercentage: `${group.totalY}/${totalYN} (${serpPercentageValue.toFixed(2)}%)`,
      serpPercentageValue,
      totalY: group.totalY,
      totalN: group.totalN,
      totalYN
    };
  });

  // Calculate summary
  const totalKeywords = keywords.length;
  const totalY = data.reduce((sum, item) => sum + item.totalY, 0);
  const totalN = data.reduce((sum, item) => sum + item.totalN, 0);
  const totalYN = totalY + totalN;
  const overallSerpPercentage = totalYN > 0
    ? ((totalY / totalYN) * 100).toFixed(2)
    : "0.00";
  const averageSerpPercentage = data.length > 0
    ? (data.reduce((sum, item) => sum + item.serpPercentageValue, 0) / data.length).toFixed(2)
    : "0.00";

  return {
    data,
    summary: {
      totalCategories: data.length,
      totalKeywords,
      totalY,
      totalN,
      averageSerpPercentage,
      overallSerpPercentage
    }
  };
}

/**
 * Group by Category + Brand
 */
function groupByCategoryBrand(keywords, featureStatusMap) {
  const groupMap = new Map();

  keywords.forEach(kw => {
    const cat = kw.Category || 'Unknown';
    const brand = kw.Brand || 'Unknown';
    const key = `${brand}|${cat}`;
    const kwStr = String(kw.Keywords || '').toLowerCase().trim();

    if (!groupMap.has(key)) {
      groupMap.set(key, {
        Brand: brand,
        Category: cat,
        keywords: new Set(),
        totalY: 0,
        totalN: 0
      });
    }

    const group = groupMap.get(key);
    group.keywords.add(kwStr);

    const featureStatus = featureStatusMap.get(kwStr) || { Y: 0, N: 0 };
    group.totalY += featureStatus.Y;
    group.totalN += featureStatus.N;
  });

  const data = Array.from(groupMap.values()).map(group => {
    const totalYN = group.totalY + group.totalN;
    const serpPercentageValue = totalYN > 0
      ? Number(((group.totalY / totalYN) * 100).toFixed(2))
      : 0;

    return {
      Brand: group.Brand,
      category: group.Category,
      keywordCount: group.keywords.size,
      serpPercentage: `${group.totalY}/${totalYN} (${serpPercentageValue.toFixed(2)}%)`,
      serpPercentageValue,
      totalY: group.totalY,
      totalN: group.totalN,
      totalYN
    };
  });

  // Calculate summary
  const totalKeywords = keywords.length;
  const totalY = data.reduce((sum, item) => sum + item.totalY, 0);
  const totalN = data.reduce((sum, item) => sum + item.totalN, 0);
  const brandedGroups = data.filter(item =>
    item.Brand.toLowerCase() === 'branded'
  ).length;
  const unBrandedGroups = data.filter(item =>
    item.Brand.toLowerCase() === 'unbranded'
  ).length;
  const brandedKeywords = data
    .filter(item => item.Brand.toLowerCase() === 'branded')
    .reduce((sum, item) => sum + item.keywordCount, 0);
  const unBrandedKeywords = data
    .filter(item => item.Brand.toLowerCase() === 'unbranded')
    .reduce((sum, item) => sum + item.keywordCount, 0);
  const averageSerpPercentage = data.length > 0
    ? (data.reduce((sum, item) => sum + item.serpPercentageValue, 0) / data.length).toFixed(2)
    : "0.00";

  return {
    data,
    summary: {
      totalGroups: data.length,
      totalKeywords,
      totalY,
      totalN,
      brandedGroups,
      unBrandedGroups,
      brandedKeywords,
      unBrandedKeywords,
      averageSerpPercentage
    }
  };
}

/**
 * Group by Category + SubCategory
 */
function groupByCategorySubCategory(keywords, featureStatusMap) {
  const groupMap = new Map();

  keywords.forEach(kw => {
    const cat = kw.Category || 'Unknown';
    const subCat = kw.SubCategory || 'Unknown';
    const key = `${cat}|${subCat}`;
    const kwStr = String(kw.Keywords || '').toLowerCase().trim();

    if (!groupMap.has(key)) {
      groupMap.set(key, {
        category: cat,
        subCategory: subCat,
        keywords: new Set(),
        totalY: 0,
        totalN: 0
      });
    }

    const group = groupMap.get(key);
    group.keywords.add(kwStr);

    const featureStatus = featureStatusMap.get(kwStr) || { Y: 0, N: 0 };
    group.totalY += featureStatus.Y;
    group.totalN += featureStatus.N;
  });

  const data = Array.from(groupMap.values()).map(group => {
    const totalYN = group.totalY + group.totalN;
    const serpPercentageValue = totalYN > 0
      ? Number(((group.totalY / totalYN) * 100).toFixed(2))
      : 0;

    return {
      category: group.category,
      subCategory: group.subCategory,
      keywordCount: group.keywords.size,
      serpPercentage: `${group.totalY}/${totalYN} (${serpPercentageValue.toFixed(2)}%)`,
      serpPercentageValue,
      totalY: group.totalY,
      totalN: group.totalN,
      totalYN
    };
  });

  // Calculate summary
  const totalKeywords = keywords.length;
  const totalY = data.reduce((sum, item) => sum + item.totalY, 0);
  const totalN = data.reduce((sum, item) => sum + item.totalN, 0);
  const averageSerpPercentage = data.length > 0
    ? (data.reduce((sum, item) => sum + item.serpPercentageValue, 0) / data.length).toFixed(2)
    : "0.00";

  return {
    data,
    summary: {
      totalGroups: data.length,
      totalKeywords,
      totalY,
      totalN,
      averageSerpPercentage
    }
  };
}








/*******************************
 * New Test Mterics api
 * 
 * 
 * 
 */

exports.getKeywordSummaryMetrics = async (req, res) => {
  try {
    const { project, startDate, endDate, brand, category, subCategory } = req.query;

    if (!project) {
      return res.status(400).json({ success: false, message: "project is required" });
    }

    const projectId = new mongoose.Types.ObjectId(project);
    const KeywordDailyTS = mongoose.connection.db.collection("keyword_daily_ts");

    /* =====================================================
       HELPER: Normalize rank (0 → 1, null → null)
    ===================================================== */

    const normalizeRank = (rank) => {
      if (rank === null || rank === undefined) return null;
      if (rank === 0) return 1;
      return rank;
    };

    /* =====================================================
       1️⃣ Build Meta Filter
    ===================================================== */

    const metaFilter = {
      "meta.project_id": projectId,
      ...(brand && { "meta.brand": brand }),
      ...(category && { "meta.category": category }),
      ...(subCategory && { "meta.subCategory": subCategory })
    };

    /* =====================================================
       2️⃣ Resolve Chart Date Range
    ===================================================== */

    let chartStartDate, chartEndDate;

    if (startDate && endDate) {
      chartStartDate = new Date(`${startDate}T00:00:00.000Z`);
      chartEndDate = new Date(`${endDate}T23:59:59.999Z`);
    } else {
      const latestDates = await KeywordDailyTS.aggregate([
        { $match: metaFilter },
        {
          $group: {
            _id: { $dateToString: { format: "%Y-%m-%d", date: "$date" } }
          }
        },
        { $sort: { _id: -1 } },
        { $limit: 7 }
      ]).toArray();

      if (!latestDates.length) {
        return res.json({ success: true, data: [], ...emptyCards() });
      }

      const sortedDates = latestDates.map(d => d._id).sort();
      chartStartDate = new Date(`${sortedDates[0]}T00:00:00.000Z`);
      chartEndDate = new Date(`${sortedDates[sortedDates.length - 1]}T23:59:59.999Z`);
    }

    /* =====================================================
       3️⃣ Fetch All Dates In Range (sorted)
    ===================================================== */

    const allDatesRaw = await KeywordDailyTS.aggregate([
      {
        $match: {
          date: { $gte: chartStartDate, $lte: chartEndDate },
          ...metaFilter
        }
      },
      {
        $group: {
          _id: { $dateToString: { format: "%Y-%m-%d", date: "$date" } }
        }
      },
      { $sort: { _id: 1 } }
    ]).toArray();

    const allDates = allDatesRaw.map(d => d._id);

    if (!allDates.length) {
      return res.json({ success: true, data: [], ...emptyCards() });
    }

    /* =====================================================
       4️⃣ Build Chart Data (per date aggregation)
    ===================================================== */

    const chartRaw = await KeywordDailyTS.aggregate([
      {
        $match: {
          date: { $gte: chartStartDate, $lte: chartEndDate },
          ...metaFilter
        }
      },
      // ✅ Replace the entire chart $group with this
      {
        $group: {
          _id: {
            date: { $dateToString: { format: "%Y-%m-%d", date: "$date" } },
            keyword: "$meta.keyword_lc"   // group by date + keyword first
          },
          best_rank: {
            $min: {
              $cond: [{ $eq: ["$best_rank", 0] }, 1, "$best_rank"]
            }
          }
        }
      },
      // Then re-group by date only
      {
        $group: {
          _id: "$_id.date",
          totalKeywords: { $sum: 1 },
          rankedPositions: {
            $push: {
              $cond: [{ $ne: ["$best_rank", null] }, "$best_rank", "$$REMOVE"]
            }
          },
          top1: { $sum: { $cond: [{ $eq: ["$best_rank", 1] }, 1, 0] } },
          top2_3: { $sum: { $cond: [{ $and: [{ $gte: ["$best_rank", 2] }, { $lte: ["$best_rank", 3] }] }, 1, 0] } },
          top4_5: { $sum: { $cond: [{ $and: [{ $gte: ["$best_rank", 4] }, { $lte: ["$best_rank", 5] }] }, 1, 0] } },
          top6_10: { $sum: { $cond: [{ $and: [{ $gte: ["$best_rank", 6] }, { $lte: ["$best_rank", 10] }] }, 1, 0] } },
          outOf10: { $sum: { $cond: [{ $or: [{ $eq: ["$best_rank", null] }, { $gt: ["$best_rank", 10] }] }, 1, 0] } }
        }
      },
      {
        $addFields: {
          avgPosition: { $avg: "$rankedPositions" },
          inTop10Count: {
            $add: ["$top1", "$top2_3", "$top4_5", "$top6_10"]
          }
        }
      },
      {
        $addFields: {
          visibility: {
            $cond: [
              { $gt: ["$totalKeywords", 0] },
              {
                $round: [
                  { $multiply: [{ $divide: ["$inTop10Count", "$totalKeywords"] }, 100] },
                  0
                ]
              },
              0
            ]
          }
        }
      },
      { $sort: { _id: 1 } }
    ]).toArray();

    const chart = chartRaw.map(d => ({
      date: d._id,
      avgPosition: Number((d.avgPosition || 0).toFixed(2)),
      visibility: d.visibility || 0,
      rankDistribution: {
        top1: d.top1 || 0,
        top2_3: d.top2_3 || 0,
        top4_5: d.top4_5 || 0,
        top6_10: d.top6_10 || 0,
        outOf10: d.outOf10 || 0
      },
      totalKeywords: d.totalKeywords || 0,
      distributionTotal: (d.top1 || 0) + (d.top2_3 || 0) + (d.top4_5 || 0) + (d.top6_10 || 0) + (d.outOf10 || 0)
    }));

    /* =====================================================
       5️⃣ Resolve T, T-1, T-2 dates for card metrics
       T-2 may fall outside chart range — fetch separately
    ===================================================== */

    const dateT = allDates[allDates.length - 1];
    const dateTM1 = allDates[allDates.length - 2] || null;

    // T-2: use third last from chart range if available,
    // otherwise look for the closest date before chartStartDate
    let dateTM2 = allDates[allDates.length - 3] || null;

    if (!dateTM2) {
      const extraDate = await KeywordDailyTS.aggregate([
        {
          $match: {
            date: { $lt: chartStartDate },
            ...metaFilter
          }
        },
        {
          $group: {
            _id: { $dateToString: { format: "%Y-%m-%d", date: "$date" } }
          }
        },
        { $sort: { _id: -1 } },
        { $limit: 1 }
      ]).toArray();

      dateTM2 = extraDate[0]?._id || null;
    }

    /* =====================================================
       6️⃣ Fetch Raw Keyword Rows Per Date
    ===================================================== */

    const getDateData = async (dateStr) => {
      if (!dateStr) return null;

      const start = new Date(`${dateStr}T00:00:00.000Z`);
      const end = new Date(`${dateStr}T23:59:59.999Z`);

      // ✅ Group by keyword_lc, take best rank
      return await KeywordDailyTS.aggregate([
        {
          $match: { date: { $gte: start, $lte: end }, ...metaFilter }
        },
        {
          $group: {
            _id: "$meta.keyword_lc",
            best_rank: {
              $min: {
                $cond: [
                  { $eq: ["$best_rank", 0] },
                  1,          // treat 0 as 1
                  "$best_rank"
                ]
              }
            }
          }
        },
        {
          $project: {
            _id: 0,
            keyword_lc: "$_id",
            best_rank: 1
          }
        }
      ]).toArray();
    };

    const [currentRows, prevRows, prev2Rows] = await Promise.all([
      getDateData(dateT),
      getDateData(dateTM1),
      getDateData(dateTM2)
    ]);

    /* =====================================================
       7️⃣ Build Metrics From Raw Rows
       metricsT   = T vs T-1   (current period)
       metricsTM1 = T-1 vs T-2 (previous period, used for trend)
    ===================================================== */

    const buildMetricsFromRows = (curr, prev) => {
      if (!curr) return null;

      const prevMap = {};
      if (prev) {
        prev.forEach(k => {
          const kw = k.keyword_lc;
          // ✅ Keep best (lowest) rank per keyword
          const r = normalizeRank(k.best_rank);
          if (!(kw in prevMap) || (r !== null && (prevMap[kw] === null || r < prevMap[kw]))) {
            prevMap[kw] = r;
          }
        });
      }

      // ✅ Deduplicate curr by keyword_lc first, keeping best rank
      const currMap = new Map();
      for (const row of curr) {
        const kw = row.keyword_lc;
        const r = normalizeRank(row.best_rank);
        if (!currMap.has(kw)) {
          currMap.set(kw, r);
        } else {
          const existing = currMap.get(kw);
          if (r !== null && (existing === null || r < existing)) {
            currMap.set(kw, r);
          }
        }
      }

      let total = 0, newKw = 0, lost = 0, raised = 0, dropped = 0, without = 0;
      let avgSum = 0, avgCount = 0;

      for (const [kw, rankT] of currMap.entries()) {
        total++;
        const rankPrev = prev ? (prevMap[kw] ?? null) : null;

        if (rankT !== null) { avgSum += rankT; avgCount++; }

        if (rankT !== null && rankPrev === null) newKw++;
        else if (rankT === null && rankPrev !== null) lost++;
        else if (rankT !== null && rankPrev !== null) {
          if (rankT < rankPrev) raised++;
          else if (rankT > rankPrev) dropped++;
          else without++;
        } else {
          without++; // both null
        }
      }

      return {
        total_keywords: total,
        new_keywords: newKw,
        lost,
        raised,
        dropped,
        without_change: without,
        average_position: avgCount ? Number((avgSum / avgCount).toFixed(2)) : 0
      };
    };

    const metricsT = buildMetricsFromRows(currentRows, prevRows);
    const metricsTM1 = buildMetricsFromRows(prevRows, prev2Rows);

    /* =====================================================
       8️⃣ Make Card Helper
       change = metricsT.value - metricsTM1.value
       trend  = direction of that change (up/down/flat)
    ===================================================== */

    // const makeCard = (tooltip, currVal, prevPeriodVal) => {
    //   const hasCurr = currVal !== undefined && currVal !== null;
    //   const hasPrev = prevPeriodVal !== undefined && prevPeriodVal !== null;

    //   const change = hasCurr && hasPrev
    //     ? Number((currVal - prevPeriodVal).toFixed(2))
    //     : "N/A";

    //   let trend = "N/A";
    //   if (hasCurr && hasPrev) {
    //     const diff = currVal - prevPeriodVal;
    //     trend = diff > 0 ? "up" : diff < 0 ? "down" : "flat";
    //   }

    //   return {
    //     value: hasCurr ? currVal : 0,
    //     change,
    //     trend,
    //     tooltip,
    //     ...(!hasCurr && { message: "No data available" })
    //   };
    // };

    const makeCard = (tooltip, currVal, prevPeriodVal, hasTM2) => {
      const hasCurr = currVal !== undefined && currVal !== null;
      const hasPrev = prevPeriodVal !== undefined && prevPeriodVal !== null;

      // ✅ Only calculate change/trend if T-2 exists
      const canShowTrend = hasCurr && hasPrev && hasTM2;

      const change = canShowTrend
        ? Number((currVal - prevPeriodVal).toFixed(2))
        : "N/A";

      let trend = "N/A";
      if (canShowTrend) {
        const diff = currVal - prevPeriodVal;
        trend = diff > 0 ? "up" : diff < 0 ? "down" : "flat";
      }

      return {
        value: hasCurr ? currVal : 0,
        change,
        trend,
        tooltip,
        ...(!hasCurr && { message: "No data available" })
      };
    };

    // ✅ Pass hasTM2 flag to every card
    const hasTM2 = Boolean(dateTM2 && metricsTM1);

    const cards = metricsT ? {
      total_keywords: makeCard("Total unique keywords ranking in the selected date range", metricsT.total_keywords, metricsTM1?.total_keywords, hasTM2),
      new_keywords: makeCard("Keywords that gained ranking", metricsT.new_keywords, metricsTM1?.new_keywords, hasTM2),
      raised: makeCard("Keywords with improved ranking", metricsT.raised, metricsTM1?.raised, hasTM2),
      dropped: makeCard("Keywords with declined ranking", metricsT.dropped, metricsTM1?.dropped, hasTM2),
      lost: makeCard("Keywords that lost ranking", metricsT.lost, metricsTM1?.lost, hasTM2),
      without_changes: makeCard("Keywords with same rank in both dates", metricsT.without_change, metricsTM1?.without_change, hasTM2),
      average_position: makeCard("Average ranking position", metricsT.average_position, metricsTM1?.average_position, hasTM2),
    } : emptyCards();

    // const cards = metricsT ? {
    //   total_keywords: makeCard("Total unique keywords ranking in the selected date range", metricsT.total_keywords, metricsTM1?.total_keywords),
    //   new_keywords: makeCard("Keywords that gained ranking", metricsT.new_keywords, metricsTM1?.new_keywords),
    //   raised: makeCard("Keywords with improved ranking", metricsT.raised, metricsTM1?.raised),
    //   dropped: makeCard("Keywords with declined ranking", metricsT.dropped, metricsTM1?.dropped),
    //   lost: makeCard("Keywords that lost ranking", metricsT.lost, metricsTM1?.lost),
    //   without_changes: makeCard("Keywords with same rank in both dates", metricsT.without_change, metricsTM1?.without_change),
    //   average_position: makeCard("Average ranking position", metricsT.average_position, metricsTM1?.average_position),
    // } : emptyCards();

    /* =====================================================
       9️⃣ Response
    ===================================================== */

    return res.json({
      success: true,
      comparison_info: {
        date_T: dateT || null,
        date_T_minus_1: dateTM1 || null,
        date_T_minus_2: dateTM2 || null
      },
      // ✅ Add raw counts for T and T-1 alongside cards
      counts: {
        T: metricsT ? {
          date: dateT,
          total_keywords: metricsT.total_keywords,
          new_keywords: metricsT.new_keywords,
          raised: metricsT.raised,
          dropped: metricsT.dropped,
          lost: metricsT.lost,
          without_change: metricsT.without_change,
          average_position: metricsT.average_position
        } : null,
        "T-1": metricsTM1 ? {
          date: dateTM1,
          total_keywords: metricsTM1.total_keywords,
          new_keywords: metricsTM1.new_keywords,
          raised: metricsTM1.raised,
          dropped: metricsTM1.dropped,
          lost: metricsTM1.lost,
          without_change: metricsTM1.without_change,
          average_position: metricsTM1.average_position
        } : null
      },
      ...cards,
      data: chart
    });

  } catch (err) {
    console.error("Keyword Chart Metrics Error:", err);
    return res.status(500).json({ success: false, message: "Server error" });
  }
};

/* =====================================================
   Helper: Empty Cards (no data state)
===================================================== */

const emptyCards = () => ({
  total_keywords: { value: 0, change: "N/A", trend: "N/A", tooltip: "Total unique keywords ranking in the selected date range", message: "No data available" },
  new_keywords: { value: 0, change: "N/A", trend: "N/A", tooltip: "Keywords that gained ranking", message: "No data available" },
  raised: { value: 0, change: "N/A", trend: "N/A", tooltip: "Keywords with improved ranking", message: "No data available" },
  dropped: { value: 0, change: "N/A", trend: "N/A", tooltip: "Keywords with declined ranking", message: "No data available" },
  lost: { value: 0, change: "N/A", trend: "N/A", tooltip: "Keywords that lost ranking", message: "No data available" },
  without_changes: { value: 0, change: "N/A", trend: "N/A", tooltip: "Keywords with same rank in both dates", message: "No data available" },
  average_position: { value: 0, change: "N/A", trend: "N/A", tooltip: "Average ranking position", message: "No data available" }
});


// sov dashboard api from keyword ts daily collection
exports.getSovDashboardV2 = async (req, res) => {
  try {
    const {
      project,
      startDate,
      endDate,
      competitor: competitorDomain,
      brand,
      category,
      subCategory
    } = req.query;

    if (!project) {
      return res.status(400).json({ message: "project is required" });
    }

    const projectObjectId = new mongoose.Types.ObjectId(project);

    /* ============================================================
       1. LOAD PROJECT
    ============================================================ */
    const projectDoc = await Project.findById(projectObjectId).lean();
    if (!projectDoc) {
      return res.status(404).json({ message: "Project not found" });
    }

    /* ============================================================
       2. EXCEL CONTEXT + KEYWORD FILTER
    ============================================================ */
    const { filteredData, keywordBrandMap, excelKeywords } =
      await buildExcelContext(project, req.query);

    const rawSet = buildAllowedExcelKeywordSet({
      excelKeywords,
      keywordBrandMap,
      filteredData,
      filterQuery: req.query
    });

    const ALL_KEYWORDS = [...new Set(Array.from(rawSet).map(k =>
      String(k || "").trim().toLowerCase()
    ))];
    const ALL_KEYWORDS_SET = new Set(ALL_KEYWORDS);

    /* ============================================================
       3. RESOLVE DOMAIN
    ============================================================ */
    const sanitizeDomainParam = (val) =>
      (!val || val === "null" || val === "undefined") ? null : val;

    const normalizeDomain = (url) => {
      if (!url) return null;
      return String(url)
        .replace(/^https?:\/\//, "")
        .replace(/^www\./, "")
        .replace(/\/$/, "")
        .toLowerCase()
        .trim();
    };

    const sanitizedCompetitor = sanitizeDomainParam(competitorDomain);
    const cleanDomain = normalizeDomain(
      sanitizedCompetitor || projectDoc.project_url
    );

    /* ============================================================
       4. RESOLVE DATE RANGE
    ============================================================ */

    // Base match without date — used to find available dates
    const baseDateMatch = { "meta.project_id": projectObjectId };

    if (ALL_KEYWORDS_SET.size > 0) {
      baseDateMatch["meta.keyword_lc"] = { $in: ALL_KEYWORDS };
    }

    // Apply meta filters directly — no $expr needed since fields are indexed
    if (brand) baseDateMatch["meta.brand"] = brand;
    if (category) baseDateMatch["meta.category"] = category;
    if (subCategory) baseDateMatch["meta.subCategory"] = subCategory;

    let days = [];

    const hasUserDates =
      typeof startDate === "string" && startDate.trim() !== "" &&
      typeof endDate === "string" && endDate.trim() !== "";

    if (hasUserDates) {
      const crawlDays = await KeywordDailyTS.aggregate([
        {
          $match: {
            ...baseDateMatch,
            date: {
              $gte: new Date(`${startDate}T00:00:00.000Z`),
              $lte: new Date(`${endDate}T23:59:59.999Z`)
            }
          }
        },
        {
          $group: {
            _id: { $dateToString: { format: "%Y-%m-%d", date: "$date" } }
          }
        },
        { $sort: { _id: 1 } }
      ]);
      days = crawlDays.map(d => d._id);
    } else {
      const latestDates = await KeywordDailyTS.aggregate([
        { $match: baseDateMatch },
        {
          $group: {
            _id: { $dateToString: { format: "%Y-%m-%d", date: "$date" } }
          }
        },
        { $sort: { _id: -1 } },
        { $limit: 5 }
      ]);

      if (latestDates.length === 0) {
        return res.json({
          data: [],
          uniqueDates: [],
          domainInfo: { yourDomain: cleanDomain },
          totalTasks: 0
        });
      }

      days = latestDates.map(d => d._id).reverse();
    }

    /* ============================================================
       5. MAIN AGGREGATION
       keyword_daily_ts already has best_rank pre-computed
       so we just need to group by date + rankGroup
    ============================================================ */
    const pipeline = [
      {
        $match: {
          ...baseDateMatch,
          // ✅ Match by date range instead of exact timestamp
          date: {
            $gte: new Date(`${days[0]}T00:00:00.000Z`),
            $lte: new Date(`${days[days.length - 1]}T23:59:59.999Z`)
          }
        }
      },
      {
        $addFields: {
          day: { $dateToString: { format: "%Y-%m-%d", date: "$date" } },
          effectiveRank: {
            $cond: {
              if: { $eq: [cleanDomain, normalizeDomain(projectDoc.project_url)] },
              then: {
                // ✅ treat 0 as 1, anything else >0 as-is, null/missing as 101
                $cond: [
                  { $gt: ["$best_rank", 0] },
                  "$best_rank",
                  {
                    $cond: [
                      { $eq: ["$best_rank", 0] },
                      1,    // ✅ 0 → 1
                      101   // null/missing → not ranked
                    ]
                  }
                ]
              },
              else: {
                $let: {
                  vars: {
                    compEntry: {
                      $first: {
                        $filter: {
                          input: { $ifNull: ["$competitors", []] },
                          as: "c",
                          cond: { $eq: ["$$c.domain", cleanDomain] }
                        }
                      }
                    }
                  },
                  in: {
                    $cond: [
                      {
                        $and: [
                          { $ne: ["$$compEntry", null] },
                          { $gte: ["$$compEntry.best_rank", 0] }  // ✅ changed $gt to $gte
                        ]
                      },
                      {
                        // ✅ treat competitor best_rank 0 as 1 too
                        $cond: [
                          { $eq: ["$$compEntry.best_rank", 0] },
                          1,
                          "$$compEntry.best_rank"
                        ]
                      },
                      101
                    ]
                  }
                }
              }
            }
          }
        }
      },

      // ✅ Filter to only the exact days we want AFTER extracting day string
      // This handles gaps — e.g. if range is Feb 9-13 but Feb 10 has no data
      {
        $match: {
          day: { $in: days }
        }
      },

      {
        $addFields: {
          rankGroup: {
            $switch: {
              branches: [
                { case: { $eq: ["$effectiveRank", 1] }, then: "Rank 1" },
                { case: { $and: [{ $gte: ["$effectiveRank", 2] }, { $lte: ["$effectiveRank", 3] }] }, then: "Rank 2-3" },
                { case: { $and: [{ $gte: ["$effectiveRank", 4] }, { $lte: ["$effectiveRank", 5] }] }, then: "Rank 4-5" },
                { case: { $and: [{ $gte: ["$effectiveRank", 6] }, { $lte: ["$effectiveRank", 10] }] }, then: "Rank 6-10" },
              ],
              default: "Rank Beyond 10"
            }
          }
        }
      },

      {
        $group: {
          _id: { day: "$day", rankGroup: "$rankGroup" },
          keywords: { $addToSet: "$meta.keyword_lc" },
          keywordCount: { $sum: 1 },
          rankSum: { $sum: "$effectiveRank" },
          searchVolume: { $sum: { $ifNull: ["$search_metrics.search_volume", 0] } }
        }
      }
    ];

    const agg = await KeywordDailyTS.aggregate(pipeline).allowDiskUse(true);

    /* ============================================================
       6. BUILD BASE STRUCTURE
    ============================================================ */
    const rankGroups = {
      "Rank 1": {},
      "Rank 2-3": {},
      "Rank 4-5": {},
      "Rank 6-10": {},
      "Rank Beyond 10": {},
      "Total": {}
    };

    const dateKeywordMap = {}; // date → Set of keywords seen in ranking
    const svMap = {};

    agg.forEach(row => {
      const { day, rankGroup } = row._id;
      const { keywordCount, rankSum, searchVolume, keywords } = row;

      if (!dateKeywordMap[day]) dateKeywordMap[day] = new Set();
      keywords.forEach(k => dateKeywordMap[day].add(k));

      rankGroups[rankGroup][`${day}_keywordCount`] = keywordCount;
      rankGroups[rankGroup][`${day}_rankSum`] = rankSum;
      rankGroups[rankGroup][`${day}_searchVolume`] = searchVolume;

      rankGroups.Total[`${day}_keywordCount`] = (rankGroups.Total[`${day}_keywordCount`] || 0) + keywordCount;
      rankGroups.Total[`${day}_rankSum`] = (rankGroups.Total[`${day}_rankSum`] || 0) + rankSum;
      rankGroups.Total[`${day}_searchVolume`] = (rankGroups.Total[`${day}_searchVolume`] || 0) + searchVolume;
    });

    /* ============================================================
       7. PATCH MISSING KEYWORDS → Rank Beyond 10
       Keywords in excel but not crawled on that date
    ============================================================ */
    days.forEach(date => {
      if (!dateKeywordMap[date]) dateKeywordMap[date] = new Set();

      const present = dateKeywordMap[date];
      const missing = ALL_KEYWORDS.filter(k => !present.has(k));
      if (!missing.length) return;

      // Get search volume for missing keywords from docs on any date
      // (already in search_metrics — just use svMap built from aggregation)
      const missingCount = missing.length;
      const missingSV = missing.reduce((sum, kw) => sum + (svMap[kw] || 0), 0);

      rankGroups["Rank Beyond 10"][`${date}_keywordCount`] =
        (rankGroups["Rank Beyond 10"][`${date}_keywordCount`] || 0) + missingCount;
      rankGroups["Rank Beyond 10"][`${date}_rankSum`] =
        (rankGroups["Rank Beyond 10"][`${date}_rankSum`] || 0) + (missingCount * 101);
      rankGroups["Rank Beyond 10"][`${date}_searchVolume`] =
        (rankGroups["Rank Beyond 10"][`${date}_searchVolume`] || 0) + missingSV;

      rankGroups.Total[`${date}_keywordCount`] =
        (rankGroups.Total[`${date}_keywordCount`] || 0) + missingCount;
      rankGroups.Total[`${date}_rankSum`] =
        (rankGroups.Total[`${date}_rankSum`] || 0) + (missingCount * 101);
      rankGroups.Total[`${date}_searchVolume`] =
        (rankGroups.Total[`${date}_searchVolume`] || 0) + missingSV;
    });

    /* ============================================================
       8. BUILD svMap FROM keyword_daily_ts FOR MISSING KEYWORDS
       (replaces SearchVolume collection lookup)
    ============================================================ */
    // Build svMap from the collection itself — search_metrics is embedded
    const svDocs = await KeywordDailyTS.aggregate([
      { $match: baseDateMatch },
      {
        $group: {
          _id: "$meta.keyword_lc",
          search_volume: { $max: "$search_metrics.search_volume" }
        }
      }
    ]);

    svDocs.forEach(d => {
      if (d._id) svMap[d._id] = d.search_volume || 0;
    });

    /* ============================================================
       9. SOV + AVG RANK
    ============================================================ */
    const finalDates = days.sort((a, b) => new Date(b) - new Date(a));

    finalDates.forEach(date => {
      const totalSV = rankGroups.Total[`${date}_searchVolume`] || 0;

      Object.values(rankGroups).forEach(group => {
        const sv = group[`${date}_searchVolume`] || 0;
        const kw = group[`${date}_keywordCount`] || 0;
        const rs = group[`${date}_rankSum`] || 0;

        group[`${date}_sov`] = totalSV > 0
          ? `${((sv / totalSV) * 100).toFixed(2)}%`
          : "0%";
        group[`${date}_avgRank`] = kw > 0 ? Math.round(rs / kw) : 0;
      });
    });

    /* ============================================================
       10. RESPONSE
    ============================================================ */
    return res.json({
      data: Object.entries(rankGroups).map(([rankGroup, data]) => ({
        rankGroup,
        ...data
      })),
      uniqueDates: finalDates,
      domainInfo: { yourDomain: cleanDomain },
      totalTasks: ALL_KEYWORDS.length * finalDates.length
    });

  } catch (err) {
    console.error("getSovDashboardV2 error:", err);
    return res.status(500).json({ error: err.message || "Server error" });
  }
};

module.exports = exports;
