// Ready-made sheets for the other departments, in the same live-formula style
// as the finance models:
//
//   headcount         HR: monthly headcount, hires, leavers, attrition and its cost
//   payroll           HR: payroll register with overtime, deductions, net pay and employer cost
//   salesPipeline     Sales: deals by stage, weighted forecast, quota attainment and coverage
//   commission        Sales: tiered commission with accelerators above quota
//   marketingRoi      Marketing: campaign funnel, CPL, CAC, ROAS, ROI and LTV to CAC
//   saasMetrics       Sales / finance: MRR bridge, churn, net revenue retention, quick ratio
//   inventoryPlanning Operations: EOQ, safety stock, reorder points and ABC classes
//   vendorScorecard   Procurement: weighted supplier scores, ratings and spend at risk
//   projectTracker    Projects (PMO): earned value with SPI, CPI and forecast cost at completion
////
// Each department is an add-on with its own file under departments/, split into its own chunk of the build and
// loaded only once that add-on is installed (see addonRegistry.ts). This file gathers them for the tests and
// for type imports; the app itself never imports it.

export * from './departments/shared';
export * from './departments/hr';
export * from './departments/sales';
export * from './departments/marketing';
export * from './departments/operations';
export * from './departments/projects';
