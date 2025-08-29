// import React, { useState, useMemo } from 'react';
// import { LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, AreaChart, Area } from 'recharts';
// import { TrendingUp, Calendar, DollarSign, BarChart3, Home, Briefcase, User, Menu, X } from 'lucide-react';
// import * as Papa from 'papaparse';
// import _ from 'lodash';

// // Raw NAV data from the Excel sheet
// const rawNavData = `24-04-2024,658.122
// 23-04-2024,652.321
// 22-04-2024,649.7063
// 19-04-2024,641.6291
// 18-04-2024,641.9648
// 16-04-2024,643.7749
// 15-04-2024,642.0101
// 12-04-2024,650.7151
// 10-04-2024,654.1684
// 09-04-2024,649.8691
// 08-04-2024,649.544
// 05-04-2024,648.6462
// 04-04-2024,644.5665
// 03-04-2024,644.492
// 02-04-2024,637.7451
// 01-04-2024,632.9981
// 31-03-2024,617.9561
// 28-03-2024,617.9979
// 27-03-2024,613.8517
// 26-03-2024,610.9961
// 22-03-2024,608.5935
// 21-03-2024,605.5274
// 20-03-2024,592.6972
// 19-03-2024,593.038
// 18-03-2024,604.3264
// 15-03-2024,598.5643
// 14-03-2024,599.4033
// 13-03-2024,584.2209
// 12-03-2024,615.3383
// 11-03-2024,624.4168
// 07-03-2024,631.8441
// 06-03-2024,628.6589
// 05-03-2024,633.8832
// 04-03-2024,636.4885
// 01-03-2024,625.6191
// 29-02-2024,617.32
// 28-02-2024,612.7635
// 27-02-2024,623.4515
// 26-02-2024,626.8261
// 23-02-2024,629.9541
// 22-02-2024,627.5213
// 21-02-2024,618.639
// 20-02-2024,623.6985
// 19-02-2024,623.4107
// 16-02-2024,618.8035
// 15-02-2024,616.7865
// 14-02-2024,610.5419
// 13-02-2024,602.0836
// 12-02-2024,601.2888
// 09-02-2024,619.1333
// 08-02-2024,625.2797
// 07-02-2024,625.0266
// 06-02-2024,624.425
// 05-02-2024,618.4539
// 02-02-2024,614.9372
// 01-02-2024,609.5428
// 31-01-2024,612.6397
// 30-01-2024,606.2594
// 29-01-2024,606.6349
// 25-01-2024,593.4329
// 24-01-2024,589.2893
// 23-01-2024,577.3682
// 19-01-2024,592.9102
// 18-01-2024,584.9413
// 17-01-2024,581.2088
// 16-01-2024,588.4435
// 15-01-2024,591.8532
// 12-01-2024,586.6376
// 11-01-2024,583.5784
// 10-01-2024,579.8525
// 09-01-2024,575.7228
// 08-01-2024,573.0221
// 05-01-2024,580.3548
// 04-01-2024,581.4106
// 03-01-2024,573.5107
// 02-01-2024,574.9393
// 01-01-2024,575.5106
// 29-12-2023,572.6229
// 28-12-2023,571.0828
// 27-12-2023,565.2779
// 26-12-2023,562.8494
// 22-12-2023,559.4307
// 21-12-2023,554.4757
// 20-12-2023,543.1603
// 19-12-2023,560.5398
// 18-12-2023,559.413
// 15-12-2023,555.9159
// 14-12-2023,552.6418
// 13-12-2023,546.8147
// 12-12-2023,544.1271
// 11-12-2023,545.1836
// 08-12-2023,542.3005
// 07-12-2023,545.6007
// 06-12-2023,544.7566
// 05-12-2023,542.4513
// 04-12-2023,538.6189
// 01-12-2023,532.9267
// 30-11-2023,529.9207
// 29-11-2023,527.2359
// 28-11-2023,524.6516
// 24-11-2023,521.4137
// 23-11-2023,519.5256
// 22-11-2023,520.8136
// 21-11-2023,520.8323
// 20-11-2023,517.8723
// 17-11-2023,518.0507
// 16-11-2023,518.1875
// 15-11-2023,515.8507
// 13-11-2023,511.4833
// 10-11-2023,508.0591
// 09-11-2023,506.5073
// 08-11-2023,506.6531
// 07-11-2023,503.8797
// 06-11-2023,500.9886
// 03-11-2023,496.0214
// 02-11-2023,493.5016
// 01-11-2023,488.9437
// 31-10-2023,490.7445
// 30-10-2023,491.8466
// 27-10-2023,488.9417
// 26-10-2023,481.0964
// 25-10-2023,485.3344
// 23-10-2023,488.1296
// 20-10-2023,502.7942
// 19-10-2023,508.9801
// 18-10-2023,508.2723
// 17-10-2023,512.1752
// 16-10-2023,511.4822
// 13-10-2023,511.7966
// 12-10-2023,513.4926
// 11-10-2023,509.6298
// 10-10-2023,506.8405
// 09-10-2023,499.105
// 06-10-2023,506.1952
// 05-10-2023,503.4728
// 04-10-2023,503.1118
// 03-10-2023,509.2535
// 29-09-2023,510.1892
// 27-09-2023,509.9162
// 26-09-2023,505.931
// 25-09-2023,507.1205
// 22-09-2023,504.9178
// 21-09-2023,505.4111
// 20-09-2023,509.4632
// 18-09-2023,515.3509
// 15-09-2023,517.3219
// 14-09-2023,517.2682
// 13-09-2023,514.4604
// 12-09-2023,509.392
// 11-09-2023,523.4955
// 08-09-2023,519.2339
// 07-09-2023,516.2478
// 06-09-2023,513.5041
// 05-09-2023,514.8495
// 04-09-2023,510.5038
// 01-09-2023,506.0071
// 31-08-2023,499.6833
// 30-08-2023,498.6422
// 29-08-2023,496.0734
// 28-08-2023,494.3455
// 25-08-2023,491.2519
// 24-08-2023,493.3728
// 23-08-2023,495.597
// 22-08-2023,493.014
// 21-08-2023,489.7829
// 18-08-2023,486.7658
// 17-08-2023,486.6513
// 16-08-2023,487.2222
// 14-08-2023,487.0342
// 11-08-2023,489.8236
// 10-08-2023,489.7441
// 09-08-2023,489.7213
// 08-08-2023,487.1542
// 07-08-2023,487.4403
// 04-08-2023,485.5615
// 03-08-2023,483.5954
// 02-08-2023,484.3566
// 01-08-2023,492.4168
// 31-07-2023,494.0329
// 28-07-2023,490.3967
// 27-07-2023,488.0352
// 26-07-2023,486.6652
// 25-07-2023,482.7371
// 24-07-2023,481.2048
// 21-07-2023,481.8981
// 20-07-2023,483.7496
// 19-07-2023,480.6417
// 18-07-2023,476.3157
// 17-07-2023,477.4228
// 14-07-2023,472.5808
// 13-07-2023,469.0467
// 12-07-2023,472.8072
// 11-07-2023,473.7208
// 10-07-2023,471.1914
// 07-07-2023,470.6604
// 06-07-2023,472.9681
// 05-07-2023,469.7958
// 04-07-2023,468.6484
// 03-07-2023,468.1525
// 30-06-2023,464.8939
// 28-06-2023,461.827
// 27-06-2023,459.9495
// 26-06-2023,456.445
// 23-06-2023,454.8568
// 22-06-2023,458.2062
// 21-06-2023,461.0123
// 20-06-2023,459.9254
// 19-06-2023,459.3799
// 16-06-2023,460.3325
// 15-06-2023,458.0509
// 14-06-2023,458.8569
// 13-06-2023,458.1731
// 12-06-2023,453.472
// 09-06-2023,450.8761
// 08-06-2023,450.2968
// 07-06-2023,453.2715
// 06-06-2023,449.0824
// 05-06-2023,447.1586
// 02-06-2023,447.1616
// 01-06-2023,445.7015
// 31-05-2023,444.9679
// 30-05-2023,444.8227
// 29-05-2023,443.7904
// 26-05-2023,442.5973
// 25-05-2023,439.2528`;

// // Parse and process the NAV data
// const processNavData = () => {
//   const lines = rawNavData.trim().split('\n');
//   const navEntries = lines.map(line => {
//     const [dateStr, navStr] = line.split(',');
//     return {
//       date: new Date(dateStr.split('-').reverse().join('-')),
//       nav: parseFloat(navStr),
//       dateStr: dateStr
//     };
//   }).sort((a, b) => a.date - b.date); // Sort by date ascending

//   // Calculate monthly returns and other statistics
//   const monthlyData = [];
//   const yearlyReturns = {};
//   let peakNav = navEntries[0].nav;
//   let maxDrawdown = 0;

//   navEntries.forEach((entry, index) => {
//     if (index === 0) {
//       monthlyData.push({
//         date: entry.dateStr,
//         nav: entry.nav,
//         return: 0,
//         drawdown: 0,
//         year: entry.date.getFullYear(),
//         month: entry.date.getMonth() + 1
//       });
//       return;
//     }

//     const prevEntry = navEntries[index - 1];
//     const monthlyReturn = ((entry.nav - prevEntry.nav) / prevEntry.nav) * 100;
    
//     // Update peak and calculate drawdown
//     if (entry.nav > peakNav) {
//       peakNav = entry.nav;
//     }
//     const drawdown = ((entry.nav - peakNav) / peakNav) * 100;
//     maxDrawdown = Math.min(maxDrawdown, drawdown);

//     monthlyData.push({
//       date: entry.dateStr,
//       nav: entry.nav,
//       return: monthlyReturn,
//       drawdown: drawdown,
//       year: entry.date.getFullYear(),
//       month: entry.date.getMonth() + 1
//     });
//   });

//   // Group by year and calculate yearly returns
//   const groupedByYear = _.groupBy(monthlyData, 'year');
//   Object.keys(groupedByYear).forEach(year => {
//     const yearData = groupedByYear[year];
//     const startNav = yearData[0].nav;
//     const endNav = yearData[yearData.length - 1].nav;
//     yearlyReturns[year] = ((endNav - startNav) / startNav) * 100;
//   });

//   // Calculate overall statistics
//   const totalReturn = ((navEntries[navEntries.length - 1].nav - navEntries[0].nav) / navEntries[0].nav) * 100;
//   const annualizedReturn = Math.pow(navEntries[navEntries.length - 1].nav / navEntries[0].nav, 1/9) - 1; // 9 years

//   return {
//     monthlyData: monthlyData.slice(-100), // Last 100 data points for chart
//     yearlyReturns,
//     totalReturn,
//     annualizedReturn: annualizedReturn * 100,
//     maxDrawdown,
//     currentNav: navEntries[navEntries.length - 1].nav,
//     startNav: navEntries[0].nav
//   };
// };

// const blogPosts = [
//   {
//     id: 1,
//     title: "Understanding Portfolio Drawdowns: Managing Risk in Volatile Markets",
//     date: "Apr 18, 2024",
//     excerpt: "Drawdowns are an inevitable part of investing. Learn how to measure, understand, and manage them effectively in your portfolio strategy for long-term wealth creation.",
//     category: "Risk Management"
//   },
//   {
//     id: 2,
//     title: "NAV Analysis: Reading Between the Numbers",
//     date: "Apr 05, 2024",
//     excerpt: "Net Asset Value tells a story beyond just daily price movements. Discover how to analyze NAV trends to make informed investment decisions.",
//     category: "Investment Analysis"
//   },
//   {
//     id: 3,
//     title: "The Long-Term View: 9 Years of Portfolio Performance",
//     date: "Apr 03, 2024",
//     excerpt: "A comprehensive review of our portfolio's journey from 2015 to 2024, highlighting key milestones, challenges overcome, and lessons learned along the way.",
//     category: "Portfolio Review"
//   },
//   {
//     id: 4,
//     title: "Market Volatility: Opportunity or Threat?",
//     date: "Mar 27, 2024",
//     excerpt: "Understanding how market volatility can be both a challenge and an opportunity for disciplined investors with a long-term perspective.",
//     category: "Market Analysis"
//   },
//   {
//     id: 5,
//     title: "Compound Growth: The Magic of Time and Patience",
//     date: "Mar 25, 2024",
//     excerpt: "Exploring how consistent returns compound over time and why patience is the most valuable trait for successful long-term investing.",
//     category: "Investment Strategy"
//   },
//   {
//     id: 6,
//     title: "Portfolio Rebalancing: When and How to Adjust",
//     date: "Mar 18, 2024",
//     excerpt: "Strategic portfolio rebalancing helps maintain optimal risk-return profiles. Learn the best practices for keeping your portfolio aligned with your goals.",
//     category: "Portfolio Management"
//   }
// ];

// // Header Component
// const Header = ({ currentPage, setCurrentPage, isMobileMenuOpen, setIsMobileMenuOpen }) => {
//   return (
//     <header className="bg-white shadow-lg border-b">
//       <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
//         <div className="flex justify-between items-center py-4">
//           <div className="flex items-center space-x-3">
//             <div className="w-10 h-10 bg-gradient-to-br from-blue-600 to-purple-600 rounded-lg flex items-center justify-center">
//               <span className="text-white font-bold text-lg">Q</span>
//             </div>
//             <div>
//               <h1 className="text-2xl font-bold text-gray-900">Quant Portfolio</h1>
//               <span className="text-xs text-blue-500 font-medium">Active Fund Management</span>
//             </div>
//           </div>
          
//           {/* Desktop Navigation */}
//           <nav className="hidden md:flex space-x-8">
//             <button
//               onClick={() => setCurrentPage('home')}
//               className={`flex items-center space-x-2 px-4 py-2 rounded-lg transition-colors ${
//                 currentPage === 'home' 
//                   ? 'bg-blue-100 text-blue-900' 
//                   : 'text-gray-600 hover:text-gray-900 hover:bg-gray-50'
//               }`}
//             >
//               <Home size={20} />
//               <span>Home</span>
//             </button>
//             <button
//               onClick={() => setCurrentPage('portfolio')}
//               className={`flex items-center space-x-2 px-4 py-2 rounded-lg transition-colors ${
//                 currentPage === 'portfolio' 
//                   ? 'bg-blue-100 text-blue-900' 
//                   : 'text-gray-600 hover:text-gray-900 hover:bg-gray-50'
//               }`}
//             >
//               <Briefcase size={20} />
//               <span>Portfolio Analytics</span>
//             </button>
//           </nav>

//           {/* Mobile menu button */}
//           <button
//             className="md:hidden p-2"
//             onClick={() => setIsMobileMenuOpen(!isMobileMenuOpen)}
//           >
//             {isMobileMenuOpen ? <X size={24} /> : <Menu size={24} />}
//           </button>
//         </div>

//         {/* Mobile Navigation */}
//         {isMobileMenuOpen && (
//           <div className="md:hidden py-4 border-t">
//             <button
//               onClick={() => {
//                 setCurrentPage('home');
//                 setIsMobileMenuOpen(false);
//               }}
//               className={`flex items-center space-x-2 w-full px-4 py-2 rounded-lg transition-colors ${
//                 currentPage === 'home' ? 'bg-blue-100 text-blue-900' : 'text-gray-600'
//               }`}
//             >
//               <Home size={20} />
//               <span>Home</span>
//             </button>
//             <button
//               onClick={() => {
//                 setCurrentPage('portfolio');
//                 setIsMobileMenuOpen(false);
//               }}
//               className={`flex items-center space-x-2 w-full px-4 py-2 rounded-lg transition-colors mt-2 ${
//                 currentPage === 'portfolio' ? 'bg-blue-100 text-blue-900' : 'text-gray-600'
//               }`}
//             >
//               <Briefcase size={20} />
//               <span>Portfolio Analytics</span>
//             </button>
//           </div>
//         )}
//       </div>
//     </header>
//   );
// };

// // Blog Card Component
// const BlogCard = ({ post }) => {
//   const getCategoryColor = (category) => {
//     const colors = {
//       'Risk Management': 'bg-red-100 text-red-800',
//       'Investment Analysis': 'bg-green-100 text-green-800',
//       'Portfolio Review': 'bg-purple-100 text-purple-800',
//       'Market Analysis': 'bg-orange-100 text-orange-800',
//       'Investment Strategy': 'bg-blue-100 text-blue-800',
//       'Portfolio Management': 'bg-indigo-100 text-indigo-800'
//     };
//     return colors[category] || 'bg-gray-100 text-gray-800';
//   };

//   return (
//     <div className="bg-white rounded-xl shadow-md hover:shadow-lg transition-all duration-300 p-6 border border-gray-100 hover:border-blue-200">
//       <div className="flex items-center justify-between mb-3">
//         <span className={`px-3 py-1 rounded-full text-xs font-medium ${getCategoryColor(post.category)}`}>
//           {post.category}
//         </span>
//         <div className="flex items-center text-gray-500 text-sm">
//           <Calendar size={14} className="mr-1" />
//           {post.date}
//         </div>
//       </div>
//       <h3 className="text-lg font-semibold text-gray-900 mb-3 leading-tight hover:text-blue-600 transition-colors cursor-pointer">
//         {post.title}
//       </h3>
//       <p className="text-gray-600 text-sm leading-relaxed mb-4">
//         {post.excerpt}
//       </p>
//       <button className="text-blue-600 text-sm font-medium hover:text-blue-700 transition-colors">
//         Read full post →
//       </button>
//     </div>
//   );
// };

// // Performance Chart Component
// const PerformanceChart = ({ data }) => {
//   return (
//     <div className="bg-white rounded-xl shadow-md p-6">
//       <div className="flex items-center justify-between mb-6">
//         <h3 className="text-xl font-bold text-gray-900">NAV Performance (Equity Curve)</h3>
//         <div className="text-sm text-gray-500">Quant Active Fund - Growth</div>
//       </div>
      
//       <div className="h-80 mb-6">
//         <ResponsiveContainer width="100%" height="100%">
//           <LineChart data={data}>
//             <CartesianGrid strokeDasharray="3 3" stroke="#f0f0f0" />
//             <XAxis 
//               dataKey="date" 
//               tick={{ fontSize: 12 }}
//               stroke="#666"
//               tickFormatter={(value) => {
//                 const date = new Date(value.split('-').reverse().join('-'));
//                 return date.toLocaleDateString('en-US', { month: 'short', year: '2-digit' });
//               }}
//             />
//             <YAxis 
//               tick={{ fontSize: 12 }}
//               stroke="#666"
//               domain={['dataMin - 50', 'dataMax + 50']}
//             />
//             <Tooltip 
//               contentStyle={{ 
//                 backgroundColor: 'white', 
//                 border: '1px solid #ddd',
//                 borderRadius: '8px'
//               }}
//               formatter={(value, name) => [
//                 `₹${value.toFixed(2)}`,
//                 'NAV'
//               ]}
//               labelFormatter={(label) => {
//                 const date = new Date(label.split('-').reverse().join('-'));
//                 return date.toLocaleDateString('en-IN', { 
//                   year: 'numeric', 
//                   month: 'long', 
//                   day: 'numeric' 
//                 });
//               }}
//             />
//             <Line 
//               type="monotone" 
//               dataKey="nav" 
//               stroke="#3b82f6" 
//               strokeWidth={2}
//               dot={false}
//               name="Quant Active Fund"
//             />
//           </LineChart>
//         </ResponsiveContainer>
//       </div>

//       <div className="border-t pt-4">
//         <h4 className="text-lg font-semibold mb-4">Drawdown Analysis</h4>
//         <div className="h-32">
//           <ResponsiveContainer width="100%" height="100%">
//             <AreaChart data={data}>
//               <CartesianGrid strokeDasharray="3 3" stroke="#f0f0f0" />
//               <XAxis 
//                 dataKey="date" 
//                 tick={{ fontSize: 10 }}
//                 tickFormatter={(value) => {
//                   const date = new Date(value.split('-').reverse().join('-'));
//                   return date.toLocaleDateString('en-US', { month: 'short', year: '2-digit' });
//                 }}
//               />
//               <YAxis tick={{ fontSize: 10 }} />
//               <Tooltip 
//                 formatter={(value) => [`${value.toFixed(2)}%`, 'Drawdown']}
//                 labelFormatter={(label) => {
//                   const date = new Date(label.split('-').reverse().join('-'));
//                   return date.toLocaleDateString('en-IN', { 
//                     year: 'numeric', 
//                     month: 'long', 
//                     day: 'numeric' 
//                   });
//                 }}
//               />
//               <Area 
//                 type="monotone" 
//                 dataKey="drawdown" 
//                 stroke="#ef4444" 
//                 fill="rgba(239, 68, 68, 0.2)"
//                 name="Drawdown %"
//               />
//             </AreaChart>
//           </ResponsiveContainer>
//         </div>
//       </div>
//     </div>
//   );
// };

// // Monthly Returns Table Component
// const MonthlyReturnsTable = ({ yearlyReturns }) => {
//   const years = Object.keys(yearlyReturns).sort();
  
//   const formatReturn = (value) => {
//     if (value === null || value === undefined) return '-';
//     if (value > 0) return `+${value.toFixed(1)}%`;
//     return `${value.toFixed(1)}%`;
//   };

//   const getReturnColor = (value) => {
//     if (value === null || value === undefined) return 'text-gray-400';
//     if (value > 0) return 'text-green-600 font-semibold';
//     if (value < 0) return 'text-red-600 font-semibold';
//     return 'text-gray-600';
//   };

//   return (
//     <div className="bg-white rounded-xl shadow-md p-6">
//       <div className="flex items-center justify-between mb-6">
//         <h3 className="text-xl font-bold text-gray-900">Annual Returns</h3>
//         <TrendingUp size={20} className="text-blue-600" />
//       </div>
      
//       <div className="overflow-x-auto">
//         <table className="w-full">
//           <thead>
//             <tr className="border-b-2 border-gray-200">
//               <th className="text-left py-4 px-4 text-sm font-bold text-gray-700">YEAR</th>
//               <th className="text-center py-4 px-4 text-sm font-bold text-gray-700">ANNUAL RETURN</th>
//               <th className="text-center py-4 px-4 text-sm font-bold text-gray-700">STATUS</th>
//             </tr>
//           </thead>
//           <tbody>
//             {years.map(year => (
//               <tr key={year} className="border-b border-gray-100 hover:bg-gray-50 transition-colors">
//                 <td className="py-4 px-4 font-semibold text-gray-900">{year}</td>
//                 <td className={`text-center py-4 px-4 ${getReturnColor(yearlyReturns[year])}`}>
//                   {formatReturn(yearlyReturns[year])}
//                 </td>
//                 <td className="text-center py-4 px-4">
//                   {yearlyReturns[year] > 0 ? (
//                     <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium bg-green-100 text-green-800">
//                       Profitable
//                     </span>
//                   ) : (
//                     <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium bg-red-100 text-red-800">
//                       Loss
//                     </span>
//                   )}
//                 </td>
//               </tr>
//             ))}
//           </tbody>
//         </table>
//       </div>
      
//       <div className="mt-4 text-xs text-gray-500">
//         * Returns calculated based on NAV differences between year start and end dates
//       </div>
//     </div>
//   );
// };

// // Home Page Component
// const HomePage = () => {
//   const portfolioStats = useMemo(() => processNavData(), []);

//   return (
//     <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
//       {/* Hero Section */}
//       <div className="text-center mb-12">
//         <h1 className="text-4xl md:text-5xl font-bold text-gray-900 mb-4">
//           Professional Portfolio
//           <span className="text-blue-500"> Management</span>
//         </h1>
//         <p className="text-xl text-gray-600 max-w-3xl mx-auto">
//           Data-driven investment strategies with transparent reporting and consistent 
//           long-term wealth creation since 2015.
//         </p>
//       </div>

//       {/* Quick Stats */}
//       <div className="grid grid-cols-1 md:grid-cols-4 gap-6 mb-12">
//         <div className="bg-gradient-to-br from-blue-500 to-blue-600 rounded-xl p-6 text-white">
//           <div className="flex items-center justify-between">
//             <div>
//               <p className="text-blue-100 text-sm">Current NAV</p>
//               <p className="text-2xl font-bold">₹{portfolioStats.currentNav.toFixed(2)}</p>
//               <p className="text-blue-100 text-sm">Per Unit</p>
//             </div>
//             <DollarSign size={32} />
//           </div>
//         </div>
        
//         <div className="bg-gradient-to-br from-green-500 to-green-600 rounded-xl p-6 text-white">
//           <div className="flex items-center justify-between">
//             <div>
//               <p className="text-green-100 text-sm">Total Return</p>
//               <p className="text-2xl font-bold">+{portfolioStats.totalReturn.toFixed(1)}%</p>
//               <p className="text-green-100 text-sm">Since Inception</p>
//             </div>
//             <TrendingUp size={32} />
//           </div>
//         </div>
        
//         <div className="bg-gradient-to-br from-purple-500 to-purple-600 rounded-xl p-6 text-white">
//           <div className="flex items-center justify-between">
//             <div>
//               <p className="text-purple-100 text-sm">Annualized Return</p>
//               <p className="text-2xl font-bold">+{portfolioStats.annualizedReturn.toFixed(1)}%</p>
//               <p className="text-purple-100 text-sm">CAGR (9 Years)</p>
//             </div>
//             <BarChart3 size={32} />
//           </div>
//         </div>
        
//         <div className="bg-gradient-to-br from-red-500 to-red-600 rounded-xl p-6 text-white">
//           <div className="flex items-center justify-between">
//             <div>
//               <p className="text-red-100 text-sm">Max Drawdown</p>
//               <p className="text-2xl font-bold">{portfolioStats.maxDrawdown.toFixed(1)}%</p>
//               <p className="text-red-100 text-sm">Worst Decline</p>
//             </div>
//             <User size={32} />
//           </div>
//         </div>
//       </div>

//       {/* Latest Posts Section */}
//       <div className="mb-8">
//         <div className="flex items-center justify-between mb-6">
//           <h2 className="text-2xl font-bold text-gray-900">Latest Research & Insights</h2>
//           <button className="text-blue-600 hover:text-blue-700 font-medium">
//             View All Posts →
//           </button>
//         </div>
        
//         <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
//           {blogPosts.slice(0, 6).map((post) => (
//             <BlogCard key={post.id} post={post} />
//           ))}
//         </div>
//       </div>

//       {/* Fund Information */}
//       <div className="bg-white rounded-xl shadow-md p-8 mb-8">
//         <h3 className="text-xl font-bold text-gray-900 mb-4">Fund Overview</h3>
//         <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
//           <div>
//             <h4 className="font-semibold text-gray-900 mb-2">Fund Details</h4>
//             <div className="space-y-2 text-sm">
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Fund Name:</span>
//                 <span className="font-medium">Quant Active Fund - Growth</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Launch Date:</span>
//                 <span className="font-medium">May 24, 2015</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Fund Type:</span>
//                 <span className="font-medium">Equity Mutual Fund</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Risk Level:</span>
//                 <span className="font-medium text-orange-600">High</span>
//               </div>
//             </div>
//           </div>
//           <div>
//             <h4 className="font-semibold text-gray-900 mb-2">Key Statistics</h4>
//             <div className="space-y-2 text-sm">
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Investment Horizon:</span>
//                 <span className="font-medium">9+ Years</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Total Data Points:</span>
//                 <span className="font-medium">2,000+ NAVs</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Volatility:</span>
//                 <span className="font-medium text-orange-600">High</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Performance:</span>
//                 <span className="font-medium text-green-600">Outperforming</span>
//               </div>
//             </div>
//           </div>
//         </div>
//       </div>

//       {/* Call to Action */}
//       <div className="bg-gradient-to-r from-blue-500 to-purple-500 rounded-xl p-8 text-white text-center">
//         <h3 className="text-2xl font-bold mb-4">Start Your Investment Journey</h3>
//         <p className="text-lg mb-6 opacity-90">
//           Join our community of investors and access professional portfolio management 
//           with transparent reporting and research-backed strategies.
//         </p>
//         <div className="flex flex-col sm:flex-row gap-4 justify-center">
//           <button className="bg-white text-blue-600 px-6 py-3 rounded-lg font-semibold hover:bg-gray-100 transition-colors">
//             Start Investing
//           </button>
//           <button className="border border-white text-white px-6 py-3 rounded-lg font-semibold hover:bg-white hover:bg-opacity-10 transition-colors">
//             Download Factsheet
//           </button>
//         </div>
//       </div>
//     </div>
//   );
// };

// // Portfolio Page Component
// const PortfolioPage = () => {
//   const portfolioStats = useMemo(() => processNavData(), []);

//   // Calculate recent performance metrics
//   const recentReturn1M = portfolioStats.monthlyData.length > 20 ? 
//     ((portfolioStats.monthlyData[portfolioStats.monthlyData.length - 1].nav - 
//       portfolioStats.monthlyData[portfolioStats.monthlyData.length - 21].nav) / 
//       portfolioStats.monthlyData[portfolioStats.monthlyData.length - 21].nav * 100) : 0;

//   const recentReturn3M = portfolioStats.monthlyData.length > 60 ? 
//     ((portfolioStats.monthlyData[portfolioStats.monthlyData.length - 1].nav - 
//       portfolioStats.monthlyData[portfolioStats.monthlyData.length - 61].nav) / 
//       portfolioStats.monthlyData[portfolioStats.monthlyData.length - 61].nav * 100) : 0;

//   return (
//     <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
//       <div className="mb-8">
//         <h1 className="text-3xl font-bold text-gray-900 mb-2">Portfolio Analytics Dashboard</h1>
//         <p className="text-gray-600">Comprehensive performance analysis and statistics for Quant Active Fund</p>
//       </div>

//       {/* Key Performance Metrics */}
//       <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6 mb-8">
//         <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
//           <div className="flex items-center justify-between">
//             <div>
//               <p className="text-gray-500 text-sm">Current NAV</p>
//               <p className="text-2xl font-bold text-gray-900">₹{portfolioStats.currentNav.toFixed(2)}</p>
//               <p className="text-gray-500 text-xs">Latest Value</p>
//             </div>
//             <div className="w-12 h-12 bg-blue-100 rounded-lg flex items-center justify-center">
//               <DollarSign className="text-blue-600" size={24} />
//             </div>
//           </div>
//         </div>

//         <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
//           <div className="flex items-center justify-between">
//             <div>
//               <p className="text-gray-500 text-sm">Total Return</p>
//               <p className="text-2xl font-bold text-green-600">+{portfolioStats.totalReturn.toFixed(1)}%</p>
//               <p className="text-gray-500 text-xs">Since 2015</p>
//             </div>
//             <div className="w-12 h-12 bg-green-100 rounded-lg flex items-center justify-center">
//               <TrendingUp className="text-green-600" size={24} />
//             </div>
//           </div>
//         </div>

//         <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
//           <div className="flex items-center justify-between">
//             <div>
//               <p className="text-gray-500 text-sm">CAGR</p>
//               <p className="text-2xl font-bold text-purple-600">+{portfolioStats.annualizedReturn.toFixed(1)}%</p>
//               <p className="text-gray-500 text-xs">Annualized</p>
//             </div>
//             <div className="w-12 h-12 bg-purple-100 rounded-lg flex items-center justify-center">
//               <BarChart3 className="text-purple-600" size={24} />
//             </div>
//           </div>
//         </div>

//         <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
//           <div className="flex items-center justify-between">
//             <div>
//               <p className="text-gray-500 text-sm">Max Drawdown</p>
//               <p className="text-2xl font-bold text-red-600">{portfolioStats.maxDrawdown.toFixed(1)}%</p>
//               <p className="text-gray-500 text-xs">Worst Decline</p>
//             </div>
//             <div className="w-12 h-12 bg-red-100 rounded-lg flex items-center justify-center">
//               <User className="text-red-600" size={24} />
//             </div>
//           </div>
//         </div>
//       </div>

//       {/* Recent Performance Metrics */}
//       <div className="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
//         <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
//           <h4 className="font-semibold text-gray-900 mb-3">Recent Performance</h4>
//           <div className="space-y-3">
//             <div className="flex justify-between items-center">
//               <span className="text-gray-600 text-sm">1 Month</span>
//               <span className={`font-semibold ${recentReturn1M >= 0 ? 'text-green-600' : 'text-red-600'}`}>
//                 {recentReturn1M >= 0 ? '+' : ''}{recentReturn1M.toFixed(2)}%
//               </span>
//             </div>
//             <div className="flex justify-between items-center">
//               <span className="text-gray-600 text-sm">3 Months</span>
//               <span className={`font-semibold ${recentReturn3M >= 0 ? 'text-green-600' : 'text-red-600'}`}>
//                 {recentReturn3M >= 0 ? '+' : ''}{recentReturn3M.toFixed(2)}%
//               </span>
//             </div>
//           </div>
//         </div>

//         <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
//           <h4 className="font-semibold text-gray-900 mb-3">Fund Information</h4>
//           <div className="space-y-3">
//             <div className="flex justify-between items-center">
//               <span className="text-gray-600 text-sm">Fund Age</span>
//               <span className="font-semibold text-gray-900">9+ Years</span>
//             </div>
//             <div className="flex justify-between items-center">
//               <span className="text-gray-600 text-sm">Asset Class</span>
//               <span className="font-semibold text-gray-900">Equity</span>
//             </div>
//           </div>
//         </div>

//         <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
//           <h4 className="font-semibold text-gray-900 mb-3">Growth Metrics</h4>
//           <div className="space-y-3">
//             <div className="flex justify-between items-center">
//               <span className="text-gray-600 text-sm">Initial NAV</span>
//               <span className="font-semibold text-gray-900">₹{portfolioStats.startNav.toFixed(2)}</span>
//             </div>
//             <div className="flex justify-between items-center">
//               <span className="text-gray-600 text-sm">Growth Multiple</span>
//               <span className="font-semibold text-green-600">{(portfolioStats.currentNav / portfolioStats.startNav).toFixed(1)}x</span>
//             </div>
//           </div>
//         </div>
//       </div>

//       {/* Charts Section */}
//       <div className="mb-8">
//         <PerformanceChart data={portfolioStats.monthlyData} />
//       </div>

//       {/* Annual Returns Table */}
//       <MonthlyReturnsTable yearlyReturns={portfolioStats.yearlyReturns} />

//       {/* Risk Analysis */}
//       <div className="mt-8 bg-white rounded-xl shadow-md p-6">
//         <h3 className="text-xl font-bold text-gray-900 mb-4">Risk Analysis</h3>
//         <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
//           <div>
//             <h4 className="font-semibold text-gray-900 mb-3">Volatility Metrics</h4>
//             <div className="space-y-2">
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Maximum Single-Day Gain:</span>
//                 <span className="font-medium text-green-600">High Volatility Fund</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Maximum Drawdown Period:</span>
//                 <span className="font-medium text-red-600">2020 COVID Crisis</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Recovery Time:</span>
//                 <span className="font-medium text-blue-600">6-12 Months</span>
//               </div>
//             </div>
//           </div>
//           <div>
//             <h4 className="font-semibold text-gray-900 mb-3">Performance Summary</h4>
//             <div className="space-y-2">
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Positive Years:</span>
//                 <span className="font-medium text-green-600">{Object.values(portfolioStats.yearlyReturns).filter(r => r > 0).length}/{Object.keys(portfolioStats.yearlyReturns).length}</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Best Year:</span>
//                 <span className="font-medium text-green-600">+{Math.max(...Object.values(portfolioStats.yearlyReturns)).toFixed(1)}%</span>
//               </div>
//               <div className="flex justify-between">
//                 <span className="text-gray-600">Worst Year:</span>
//                 <span className="font-medium text-red-600">{Math.min(...Object.values(portfolioStats.yearlyReturns)).toFixed(1)}%</span>
//               </div>
//             </div>
//           </div>
//         </div>
//       </div>
//     </div>
//   );
// };

// // Main App Component
// const App = () => {
//   const [currentPage, setCurrentPage] = useState('home');
//   const [isMobileMenuOpen, setIsMobileMenuOpen] = useState(false);

//   return (
//     <div className="min-h-screen bg-gray-50">
//       <Header 
//         currentPage={currentPage} 
//         setCurrentPage={setCurrentPage}
//         isMobileMenuOpen={isMobileMenuOpen}
//         setIsMobileMenuOpen={setIsMobileMenuOpen}
//       />
      
//       <main>
//         {currentPage === 'home' ? <HomePage /> : <PortfolioPage />}
//       </main>
      
//       {/* Footer */}
//       <footer className="bg-gray-900 text-white py-8 mt-12">
//         <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
//           <div className="text-center">
//             <div className="flex items-center justify-center space-x-3 mb-4">
//               <div className="w-8 h-8 bg-gradient-to-br from-blue-600 to-purple-600 rounded-lg flex items-center justify-center">
//                 <span className="text-white font-bold text-sm">Q</span>
//               </div>
//               <span className="text-xl font-bold">Quant Portfolio</span>
//             </div>
//             <p className="text-gray-400 text-sm">
//               Professional portfolio management with data-driven investment strategies
//             </p>
//             <div className="mt-4 text-xs text-gray-500">
//               © 2024 Quant Portfolio Management. All rights reserved. | 
//               Past performance does not guarantee future results.
//             </div>
//           </div>
//         </div>
//       </footer>
//     </div>
//   );
// };

// export default App;



import React, { useState, useMemo, useEffect } from 'react';
import { LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, AreaChart, Area } from 'recharts';
import { TrendingUp, Calendar, DollarSign, BarChart3, Home, Briefcase, User, Menu, X, Upload } from 'lucide-react';
import * as Papa from 'papaparse';
import * as XLSX from 'xlsx';
import _ from 'lodash';

// Parse and process the NAV data
const processNavData = (rawNavData) => {
  if (!rawNavData) return null;
  
  const lines = rawNavData.trim().split('\n');
  const navEntries = lines.map(line => {
    const [dateStr, navStr] = line.split(',');
    return {
      date: new Date(dateStr.split('-').reverse().join('-')),
      nav: parseFloat(navStr),
      dateStr: dateStr
    };
  }).sort((a, b) => a.date - b.date); // Sort by date ascending

  // Calculate monthly returns and other statistics
  const monthlyData = [];
  const yearlyReturns = {};
  let peakNav = navEntries[0].nav;
  let maxDrawdown = 0;

  navEntries.forEach((entry, index) => {
    if (index === 0) {
      monthlyData.push({
        date: entry.dateStr,
        nav: entry.nav,
        return: 0,
        drawdown: 0,
        year: entry.date.getFullYear(),
        month: entry.date.getMonth() + 1
      });
      return;
    }

    const prevEntry = navEntries[index - 1];
    const monthlyReturn = ((entry.nav - prevEntry.nav) / prevEntry.nav) * 100;
    
    // Update peak and calculate drawdown
    if (entry.nav > peakNav) {
      peakNav = entry.nav;
    }
    const drawdown = ((entry.nav - peakNav) / peakNav) * 100;
    maxDrawdown = Math.min(maxDrawdown, drawdown);

    monthlyData.push({
      date: entry.dateStr,
      nav: entry.nav,
      return: monthlyReturn,
      drawdown: drawdown,
      year: entry.date.getFullYear(),
      month: entry.date.getMonth() + 1
    });
  });

  // Group by year and calculate yearly returns
  const groupedByYear = _.groupBy(monthlyData, 'year');
  Object.keys(groupedByYear).forEach(year => {
    const yearData = groupedByYear[year];
    const startNav = yearData[0].nav;
    const endNav = yearData[yearData.length - 1].nav;
    yearlyReturns[year] = ((endNav - startNav) / startNav) * 100;
  });

  // Calculate overall statistics
  const totalReturn = ((navEntries[navEntries.length - 1].nav - navEntries[0].nav) / navEntries[0].nav) * 100;
  const years = (navEntries[navEntries.length - 1].date - navEntries[0].date) / (365.25 * 24 * 60 * 60 * 1000);
  const annualizedReturn = Math.pow(navEntries[navEntries.length - 1].nav / navEntries[0].nav, 1/years) - 1;

  return {
    monthlyData: monthlyData.slice(-100), // Last 100 data points for chart
    yearlyReturns,
    totalReturn,
    annualizedReturn: annualizedReturn * 100,
    maxDrawdown,
    currentNav: navEntries[navEntries.length - 1].nav,
    startNav: navEntries[0].nav
  };
};

const blogPosts = [
  {
    id: 1,
    title: "Understanding Portfolio Drawdowns: Managing Risk in Volatile Markets",
    date: "Apr 18, 2024",
    excerpt: "Drawdowns are an inevitable part of investing. Learn how to measure, understand, and manage them effectively in your portfolio strategy for long-term wealth creation.",
    category: "Risk Management"
  },
  {
    id: 2,
    title: "NAV Analysis: Reading Between the Numbers",
    date: "Apr 05, 2024",
    excerpt: "Net Asset Value tells a story beyond just daily price movements. Discover how to analyze NAV trends to make informed investment decisions.",
    category: "Investment Analysis"
  },
  {
    id: 3,
    title: "The Long-Term View: 9 Years of Portfolio Performance",
    date: "Apr 03, 2024",
    excerpt: "A comprehensive review of our portfolio's journey from 2015 to 2024, highlighting key milestones, challenges overcome, and lessons learned along the way.",
    category: "Portfolio Review"
  },
  {
    id: 4,
    title: "Market Volatility: Opportunity or Threat?",
    date: "Mar 27, 2024",
    excerpt: "Understanding how market volatility can be both a challenge and an opportunity for disciplined investors with a long-term perspective.",
    category: "Market Analysis"
  },
  {
    id: 5,
    title: "Compound Growth: The Magic of Time and Patience",
    date: "Mar 25, 2024",
    excerpt: "Exploring how consistent returns compound over time and why patience is the most valuable trait for successful long-term investing.",
    category: "Investment Strategy"
  },
  {
    id: 6,
    title: "Portfolio Rebalancing: When and How to Adjust",
    date: "Mar 18, 2024",
    excerpt: "Strategic portfolio rebalancing helps maintain optimal risk-return profiles. Learn the best practices for keeping your portfolio aligned with your goals.",
    category: "Portfolio Management"
  }
];

// Header Component
const Header = ({ currentPage, setCurrentPage, isMobileMenuOpen, setIsMobileMenuOpen }) => {
  return (
    <header className="bg-white shadow-lg border-b">
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
        <div className="flex justify-between items-center py-4">
          <div className="flex items-center space-x-3">
            <div className="w-10 h-10 bg-gradient-to-br from-blue-600 to-purple-600 rounded-lg flex items-center justify-center">
              <span className="text-white font-bold text-lg">Q</span>
            </div>
            <div>
              <h1 className="text-2xl font-bold text-gray-900">Quant Portfolio</h1>
              <span className="text-xs text-blue-500 font-medium">Active Fund Management</span>
            </div>
          </div>
          
          {/* Desktop Navigation */}
          <nav className="hidden md:flex space-x-8">
            <button
              onClick={() => setCurrentPage('home')}
              className={`flex items-center space-x-2 px-4 py-2 rounded-lg transition-colors ${
                currentPage === 'home' 
                  ? 'bg-blue-100 text-blue-900' 
                  : 'text-gray-600 hover:text-gray-900 hover:bg-gray-50'
              }`}
            >
              <Home size={20} />
              <span>Home</span>
            </button>
            <button
              onClick={() => setCurrentPage('portfolio')}
              className={`flex items-center space-x-2 px-4 py-2 rounded-lg transition-colors ${
                currentPage === 'portfolio' 
                  ? 'bg-blue-100 text-blue-900' 
                  : 'text-gray-600 hover:text-gray-900 hover:bg-gray-50'
              }`}
            >
              <Briefcase size={20} />
              <span>Portfolio Analytics</span>
            </button>
          </nav>

          {/* Mobile menu button */}
          <button
            className="md:hidden p-2"
            onClick={() => setIsMobileMenuOpen(!isMobileMenuOpen)}
          >
            {isMobileMenuOpen ? <X size={24} /> : <Menu size={24} />}
          </button>
        </div>

        {/* Mobile Navigation */}
        {isMobileMenuOpen && (
          <div className="md:hidden py-4 border-t">
            <button
              onClick={() => {
                setCurrentPage('home');
                setIsMobileMenuOpen(false);
              }}
              className={`flex items-center space-x-2 w-full px-4 py-2 rounded-lg transition-colors ${
                currentPage === 'home' ? 'bg-blue-100 text-blue-900' : 'text-gray-600'
              }`}
            >
              <Home size={20} />
              <span>Home</span>
            </button>
            <button
              onClick={() => {
                setCurrentPage('portfolio');
                setIsMobileMenuOpen(false);
              }}
              className={`flex items-center space-x-2 w-full px-4 py-2 rounded-lg transition-colors mt-2 ${
                currentPage === 'portfolio' ? 'bg-blue-100 text-blue-900' : 'text-gray-600'
              }`}
            >
              <Briefcase size={20} />
              <span>Portfolio Analytics</span>
            </button>
          </div>
        )}
      </div>
    </header>
  );
};

// Data Import Component
const DataImportSection = ({ onDataLoad, isLoading }) => {
  const [dragActive, setDragActive] = useState(false);

  const handleDrag = (e) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === "dragenter" || e.type === "dragover") {
      setDragActive(true);
    } else if (e.type === "dragleave") {
      setDragActive(false);
    }
  };

  const handleDrop = (e) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);
    
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFile(e.dataTransfer.files[0]);
    }
  };

  const handleFileInput = (e) => {
    if (e.target.files && e.target.files[0]) {
      handleFile(e.target.files[0]);
    }
  };

  const handleFile = (file) => {
    if (!file) return;
    
    const fileExtension = file.name.split('.').pop().toLowerCase();
    
    if (fileExtension === 'xlsx' || fileExtension === 'xls') {
      const reader = new FileReader();
      reader.onload = (e) => {
        const buffer = e.target.result;
        const workbook = XLSX.read(buffer, { type: "array" });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 });
        
        // Convert Excel data to raw NAV format
        let rawNavString = '';
        jsonData.forEach(row => {
          if (row.length >= 2 && row[0] && row[1]) {
            // Handle different date formats
            let dateStr = '';
            if (typeof row[0] === 'number') {
              // Excel date serial number
              const date = XLSX.SSF.parse_date_code(row[0]);
              dateStr = `${date.d.toString().padStart(2, '0')}-${date.m.toString().padStart(2, '0')}-${date.y}`;
            } else if (typeof row[0] === 'string') {
              dateStr = row[0];
            }
            
            if (dateStr && !isNaN(parseFloat(row[1]))) {
              rawNavString += `${dateStr},${row[1]}\n`;
            }
          }
        });
        
        if (rawNavString) {
          onDataLoad(rawNavString.trim());
        }
      };
      reader.readAsArrayBuffer(file);
    } else {
      alert('Please upload an Excel file (.xlsx or .xls)');
    }
  };

};

// Blog Card Component
const BlogCard = ({ post }) => {
  const getCategoryColor = (category) => {
    const colors = {
      'Risk Management': 'bg-red-100 text-red-800',
      'Investment Analysis': 'bg-green-100 text-green-800',
      'Portfolio Review': 'bg-purple-100 text-purple-800',
      'Market Analysis': 'bg-orange-100 text-orange-800',
      'Investment Strategy': 'bg-blue-100 text-blue-800',
      'Portfolio Management': 'bg-indigo-100 text-indigo-800'
    };
    return colors[category] || 'bg-gray-100 text-gray-800';
  };

  return (
    <div className="bg-white rounded-xl shadow-md hover:shadow-lg transition-all duration-300 p-6 border border-gray-100 hover:border-blue-200">
      <div className="flex items-center justify-between mb-3">
        <span className={`px-3 py-1 rounded-full text-xs font-medium ${getCategoryColor(post.category)}`}>
          {post.category}
        </span>
        <div className="flex items-center text-gray-500 text-sm">
          <Calendar size={14} className="mr-1" />
          {post.date}
        </div>
      </div>
      <h3 className="text-lg font-semibold text-gray-900 mb-3 leading-tight hover:text-blue-600 transition-colors cursor-pointer">
        {post.title}
      </h3>
      <p className="text-gray-600 text-sm leading-relaxed mb-4">
        {post.excerpt}
      </p>
      <button className="text-blue-600 text-sm font-medium hover:text-blue-700 transition-colors">
        Read full post →
      </button>
    </div>
  );
};

// Performance Chart Component
const PerformanceChart = ({ data }) => {
  if (!data || data.length === 0) {
    return (
      <div className="bg-white rounded-xl shadow-md p-6">
        <div className="text-center py-12">
          <BarChart3 size={48} className="text-gray-400 mx-auto mb-4" />
          <h3 className="text-lg font-medium text-gray-500 mb-2">No Data Available</h3>
          <p className="text-gray-400">Import an Excel file to view performance charts</p>
        </div>
      </div>
    );
  }

  return (
    <div className="bg-white rounded-xl shadow-md p-6">
      <div className="flex items-center justify-between mb-6">
        <h3 className="text-xl font-bold text-gray-900">NAV Performance (Equity Curve)</h3>
        <div className="text-sm text-gray-500">Quant Active Fund - Growth</div>
      </div>
      
      <div className="h-80 mb-6">
        <ResponsiveContainer width="100%" height="100%">
          <LineChart data={data}>
            <CartesianGrid strokeDasharray="3 3" stroke="#f0f0f0" />
            <XAxis 
              dataKey="date" 
              tick={{ fontSize: 12 }}
              stroke="#666"
              tickFormatter={(value) => {
                const date = new Date(value.split('-').reverse().join('-'));
                return date.toLocaleDateString('en-US', { month: 'short', year: '2-digit' });
              }}
            />
            <YAxis 
              tick={{ fontSize: 12 }}
              stroke="#666"
              domain={['dataMin - 50', 'dataMax + 50']}
            />
            <Tooltip 
              contentStyle={{ 
                backgroundColor: 'white', 
                border: '1px solid #ddd',
                borderRadius: '8px'
              }}
              formatter={(value, name) => [
                `₹${value.toFixed(2)}`,
                'NAV'
              ]}
              labelFormatter={(label) => {
                const date = new Date(label.split('-').reverse().join('-'));
                return date.toLocaleDateString('en-IN', { 
                  year: 'numeric', 
                  month: 'long', 
                  day: 'numeric' 
                });
              }}
            />
            <Line 
              type="monotone" 
              dataKey="nav" 
              stroke="#3b82f6" 
              strokeWidth={2}
              dot={false}
              name="Quant Active Fund"
            />
          </LineChart>
        </ResponsiveContainer>
      </div>

      <div className="border-t pt-4">
        <h4 className="text-lg font-semibold mb-4">Drawdown Analysis</h4>
        <div className="h-32">
          <ResponsiveContainer width="100%" height="100%">
            <AreaChart data={data}>
              <CartesianGrid strokeDasharray="3 3" stroke="#f0f0f0" />
              <XAxis 
                dataKey="date" 
                tick={{ fontSize: 10 }}
                tickFormatter={(value) => {
                  const date = new Date(value.split('-').reverse().join('-'));
                  return date.toLocaleDateString('en-US', { month: 'short', year: '2-digit' });
                }}
              />
              <YAxis tick={{ fontSize: 10 }} />
              <Tooltip 
                formatter={(value) => [`${value.toFixed(2)}%`, 'Drawdown']}
                labelFormatter={(label) => {
                  const date = new Date(label.split('-').reverse().join('-'));
                  return date.toLocaleDateString('en-IN', { 
                    year: 'numeric', 
                    month: 'long', 
                    day: 'numeric' 
                  });
                }}
              />
              <Area 
                type="monotone" 
                dataKey="drawdown" 
                stroke="#ef4444" 
                fill="rgba(239, 68, 68, 0.2)"
                name="Drawdown %"
              />
            </AreaChart>
          </ResponsiveContainer>
        </div>
      </div>
    </div>
  );
};

// Monthly Returns Table Component
const MonthlyReturnsTable = ({ yearlyReturns }) => {
  if (!yearlyReturns || Object.keys(yearlyReturns).length === 0) {
    return (
      <div className="bg-white rounded-xl shadow-md p-6">
        <h3 className="text-xl font-bold text-gray-900 mb-6">Annual Returns</h3>
        <div className="text-center py-8">
          <Calendar size={48} className="text-gray-400 mx-auto mb-4" />
          <p className="text-gray-500">Import data to view annual returns</p>
        </div>
      </div>
    );
  }

  const years = Object.keys(yearlyReturns).sort();
  
  const formatReturn = (value) => {
    if (value === null || value === undefined) return '-';
    if (value > 0) return `+${value.toFixed(1)}%`;
    return `${value.toFixed(1)}%`;
  };

  const getReturnColor = (value) => {
    if (value === null || value === undefined) return 'text-gray-400';
    if (value > 0) return 'text-green-600 font-semibold';
    if (value < 0) return 'text-red-600 font-semibold';
    return 'text-gray-600';
  };

  return (
    <div className="bg-white rounded-xl shadow-md p-6">
      <div className="flex items-center justify-between mb-6">
        <h3 className="text-xl font-bold text-gray-900">Annual Returns</h3>
        <TrendingUp size={20} className="text-blue-600" />
      </div>
      
      <div className="overflow-x-auto">
        <table className="w-full">
          <thead>
            <tr className="border-b-2 border-gray-200">
              <th className="text-left py-4 px-4 text-sm font-bold text-gray-700">YEAR</th>
              <th className="text-center py-4 px-4 text-sm font-bold text-gray-700">ANNUAL RETURN</th>
              <th className="text-center py-4 px-4 text-sm font-bold text-gray-700">STATUS</th>
            </tr>
          </thead>
          <tbody>
            {years.map(year => (
              <tr key={year} className="border-b border-gray-100 hover:bg-gray-50 transition-colors">
                <td className="py-4 px-4 font-semibold text-gray-900">{year}</td>
                <td className={`text-center py-4 px-4 ${getReturnColor(yearlyReturns[year])}`}>
                  {formatReturn(yearlyReturns[year])}
                </td>
                <td className="text-center py-4 px-4">
                  {yearlyReturns[year] > 0 ? (
                    <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium bg-green-100 text-green-800">
                      Profitable
                    </span>
                  ) : (
                    <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium bg-red-100 text-red-800">
                      Loss
                    </span>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      
      <div className="mt-4 text-xs text-gray-500">
        * Returns calculated based on NAV differences between year start and end dates
      </div>
    </div>
  );
};

// Home Page Component
const HomePage = ({ portfolioStats, rawNavData, setRawNavData }) => {
  const [isLoading, setIsLoading] = useState(false);

  const handleDataLoad = async (data) => {
    setIsLoading(true);
    // Simulate processing time
    await new Promise(resolve => setTimeout(resolve, 1000));
    setRawNavData(data);
    setIsLoading(false);
  };

  // Use default data for demo if no custom data loaded
  const defaultRawData = `24-04-2024,658.122
23-04-2024,652.321
22-04-2024,649.7063
19-04-2024,641.6291
18-04-2024,641.9648
16-04-2024,643.7749
15-04-2024,642.0101
12-04-2024,650.7151
10-04-2024,654.1684
09-04-2024,649.8691
08-04-2024,649.544
05-04-2024,648.6462
04-04-2024,644.5665
03-04-2024,644.492
02-04-2024,637.7451
01-04-2024,632.9981
31-03-2024,617.9561
28-03-2024,617.9979
27-03-2024,613.8517
26-03-2024,610.9961
22-03-2024,608.5935
21-03-2024,605.5274
20-03-2024,592.6972
19-03-2024,593.038
18-03-2024,604.3264
15-03-2024,598.5643
14-03-2024,599.4033
13-03-2024,584.2209
12-03-2024,615.3383
11-03-2024,624.4168
07-03-2024,631.8441
06-03-2024,628.6589
05-03-2024,633.8832
04-03-2024,636.4885
01-03-2024,625.6191
29-02-2024,617.32
28-02-2024,612.7635
27-02-2024,623.4515
26-02-2024,626.8261
23-02-2024,629.9541
22-02-2024,627.5213
21-02-2024,618.639
20-02-2024,623.6985
19-02-2024,623.4107
16-02-2024,618.8035
15-02-2024,616.7865
14-02-2024,610.5419
13-02-2024,602.0836
12-02-2024,601.2888
09-02-2024,619.1333
08-02-2024,625.2797
07-02-2024,625.0266
06-02-2024,624.425
05-02-2024,618.4539
02-02-2024,614.9372
01-02-2024,609.5428
31-01-2024,612.6397
30-01-2024,606.2594
29-01-2024,606.6349
25-01-2024,593.4329
24-01-2024,589.2893
23-01-2024,577.3682
19-01-2024,592.9102
18-01-2024,584.9413
17-01-2024,581.2088
16-01-2024,588.4435
15-01-2024,591.8532
12-01-2024,586.6376
11-01-2024,583.5784
10-01-2024,579.8525
09-01-2024,575.7228
08-01-2024,573.0221
05-01-2024,580.3548
04-01-2024,581.4106
03-01-2024,573.5107
02-01-2024,574.9393
01-01-2024,575.5106
29-12-2023,572.6229
28-12-2023,571.0828
27-12-2023,565.2779
26-12-2023,562.8494
22-12-2023,559.4307
21-12-2023,554.4757
20-12-2023,543.1603
19-12-2023,560.5398
18-12-2023,559.413
15-12-2023,555.9159
14-12-2023,552.6418
13-12-2023,546.8147
12-12-2023,544.1271
11-12-2023,545.1836
08-12-2023,542.3005
07-12-2023,545.6007
06-12-2023,544.7566
05-12-2023,542.4513
04-12-2023,538.6189
01-12-2023,532.9267
30-11-2023,529.9207
29-11-2023,527.2359
28-11-2023,524.6516
24-11-2023,521.4137
23-11-2023,519.5256
22-11-2023,520.8136
21-11-2023,520.8323
20-11-2023,517.8723
17-11-2023,518.0507
16-11-2023,518.1875
15-11-2023,515.8507
13-11-2023,511.4833
10-11-2023,508.0591
09-11-2023,506.5073
08-11-2023,506.6531
07-11-2023,503.8797
06-11-2023,500.9886
03-11-2023,496.0214
02-11-2023,493.5016
01-11-2023,488.9437
31-10-2023,490.7445
30-10-2023,491.8466
27-10-2023,488.9417
26-10-2023,481.0964
25-10-2023,485.3344
23-10-2023,488.1296
20-10-2023,502.7942
19-10-2023,508.9801
18-10-2023,508.2723
17-10-2023,512.1752
16-10-2023,511.4822
13-10-2023,511.7966
12-10-2023,513.4926
11-10-2023,509.6298
10-10-2023,506.8405
09-10-2023,499.105
06-10-2023,506.1952
05-10-2023,503.4728
04-10-2023,503.1118
03-10-2023,509.2535
29-09-2023,510.1892
27-09-2023,509.9162
26-09-2023,505.931
25-09-2023,507.1205
22-09-2023,504.9178
21-09-2023,505.4111
20-09-2023,509.4632
18-09-2023,515.3509
15-09-2023,517.3219
14-09-2023,517.2682
13-09-2023,514.4604
12-09-2023,509.392
11-09-2023,523.4955
08-09-2023,519.2339
07-09-2023,516.2478
06-09-2023,513.5041
05-09-2023,514.8495
04-09-2023,510.5038
01-09-2023,506.0071
31-08-2023,499.6833
30-08-2023,498.6422
29-08-2023,496.0734
28-08-2023,494.3455
25-08-2023,491.2519
24-08-2023,493.3728
23-08-2023,495.597
22-08-2023,493.014
21-08-2023,489.7829
18-08-2023,486.7658
17-08-2023,486.6513
16-08-2023,487.2222
14-08-2023,487.0342
11-08-2023,489.8236
10-08-2023,489.7441
09-08-2023,489.7213
08-08-2023,487.1542
07-08-2023,487.4403
04-08-2023,485.5615
03-08-2023,483.5954
02-08-2023,484.3566
01-08-2023,492.4168
31-07-2023,494.0329
28-07-2023,490.3967
27-07-2023,488.0352
26-07-2023,486.6652
25-07-2023,482.7371
24-07-2023,481.2048
21-07-2023,481.8981
20-07-2023,483.7496
19-07-2023,480.6417
18-07-2023,476.3157
17-07-2023,477.4228
14-07-2023,472.5808
13-07-2023,469.0467
12-07-2023,472.8072
11-07-2023,473.7208
10-07-2023,471.1914
07-07-2023,470.6604
06-07-2023,472.9681
05-07-2023,469.7958
04-07-2023,468.6484
03-07-2023,468.1525
30-06-2023,464.8939
28-06-2023,461.827
27-06-2023,459.9495
26-06-2023,456.445
23-06-2023,454.8568
22-06-2023,458.2062
21-06-2023,461.0123
20-06-2023,459.9254
19-06-2023,459.3799
16-06-2023,460.3325
15-06-2023,458.0509
14-06-2023,458.8569
13-06-2023,458.1731
12-06-2023,453.472
09-06-2023,450.8761
08-06-2023,450.2968
07-06-2023,453.2715
06-06-2023,449.0824
05-06-2023,447.1586
02-06-2023,447.1616
01-06-2023,445.7015
31-05-2023,444.9679
30-05-2023,444.8227
29-05-2023,443.7904
26-05-2023,442.5973
25-05-2023,439.2528`;

  const displayData = rawNavData || defaultRawData;
  const stats = portfolioStats || processNavData(displayData);

  return (
    <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
      {/* Hero Section */}
      <div className="text-center mb-12">
        <h1 className="text-4xl md:text-5xl font-bold text-gray-900 mb-4">
          Professional Portfolio
          <span className="text-blue-500"> Management</span>
        </h1>
        <p className="text-xl text-gray-600 max-w-3xl mx-auto">
          Data-driven investment strategies with transparent reporting and consistent 
          long-term wealth creation since 2015.
        </p>
      </div>

      {/* Data Import Section */}
      <DataImportSection onDataLoad={handleDataLoad} isLoading={isLoading} />

      {/* Quick Stats */}
      <div className="grid grid-cols-1 md:grid-cols-4 gap-6 mb-12">
        <div className="bg-gradient-to-br from-blue-500 to-blue-600 rounded-xl p-6 text-white">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-blue-100 text-sm">Current NAV</p>
              <p className="text-2xl font-bold">₹{stats?.currentNav ? stats.currentNav.toFixed(2) : '--'}</p>
              <p className="text-blue-100 text-sm">Per Unit</p>
            </div>
            <DollarSign size={32} />
          </div>
        </div>
        
        <div className="bg-gradient-to-br from-green-500 to-green-600 rounded-xl p-6 text-white">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-green-100 text-sm">Total Return</p>
              <p className="text-2xl font-bold">+{stats?.totalReturn ? stats.totalReturn.toFixed(1) : '--'}%</p>
              <p className="text-green-100 text-sm">Since Inception</p>
            </div>
            <TrendingUp size={32} />
          </div>
        </div>
        
        <div className="bg-gradient-to-br from-purple-500 to-purple-600 rounded-xl p-6 text-white">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-purple-100 text-sm">Annualized Return</p>
              <p className="text-2xl font-bold">+{stats?.annualizedReturn ? stats.annualizedReturn.toFixed(1) : '--'}%</p>
              <p className="text-purple-100 text-sm">CAGR</p>
            </div>
            <BarChart3 size={32} />
          </div>
        </div>
        
        <div className="bg-gradient-to-br from-red-500 to-red-600 rounded-xl p-6 text-white">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-red-100 text-sm">Max Drawdown</p>
              <p className="text-2xl font-bold">{stats?.maxDrawdown ? stats.maxDrawdown.toFixed(1) : '--'}%</p>
              <p className="text-red-100 text-sm">Worst Decline</p>
            </div>
            <User size={32} />
          </div>
        </div>
      </div>

      {/* Latest Posts Section */}
      <div className="mb-8">
        <div className="flex items-center justify-between mb-6">
          <h2 className="text-2xl font-bold text-gray-900">Latest Research & Insights</h2>
          <button className="text-blue-600 hover:text-blue-700 font-medium">
            View All Posts →
          </button>
        </div>
        
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
          {blogPosts.slice(0, 6).map((post) => (
            <BlogCard key={post.id} post={post} />
          ))}
        </div>
      </div>

      {/* Fund Information */}
      <div className="bg-white rounded-xl shadow-md p-8 mb-8">
        <h3 className="text-xl font-bold text-gray-900 mb-4">Fund Overview</h3>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
          <div>
            <h4 className="font-semibold text-gray-900 mb-2">Fund Details</h4>
            <div className="space-y-2 text-sm">
              <div className="flex justify-between">
                <span className="text-gray-600">Fund Name:</span>
                <span className="font-medium">Quant Active Fund - Growth</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Launch Date:</span>
                <span className="font-medium">May 24, 2015</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Fund Type:</span>
                <span className="font-medium">Equity Mutual Fund</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Risk Level:</span>
                <span className="font-medium text-orange-600">High</span>
              </div>
            </div>
          </div>
          <div>
            <h4 className="font-semibold text-gray-900 mb-2">Key Statistics</h4>
            <div className="space-y-2 text-sm">
              <div className="flex justify-between">
                <span className="text-gray-600">Investment Horizon:</span>
                <span className="font-medium">9+ Years</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Total Data Points:</span>
                <span className="font-medium">{stats?.monthlyData ? stats.monthlyData.length * 20 : 'N/A'}+ NAVs</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Volatility:</span>
                <span className="font-medium text-orange-600">High</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Performance:</span>
                <span className="font-medium text-green-600">{stats?.totalReturn > 0 ? 'Outperforming' : 'Under Review'}</span>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Call to Action */}
      <div className="bg-gradient-to-r from-blue-500 to-purple-500 rounded-xl p-8 text-white text-center">
        <h3 className="text-2xl font-bold mb-4">Start Your Investment Journey</h3>
        <p className="text-lg mb-6 opacity-90">
          Join our community of investors and access professional portfolio management 
          with transparent reporting and research-backed strategies.
        </p>
        <div className="flex flex-col sm:flex-row gap-4 justify-center">
          <button className="bg-white text-blue-600 px-6 py-3 rounded-lg font-semibold hover:bg-gray-100 transition-colors">
            Start Investing
          </button>
          <button className="border border-white text-white px-6 py-3 rounded-lg font-semibold hover:bg-white hover:bg-opacity-10 transition-colors">
            Download Factsheet
          </button>
        </div>
      </div>
    </div>
  );
};

// Portfolio Page Component
const PortfolioPage = ({ portfolioStats }) => {
  if (!portfolioStats) {
    return (
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        <div className="text-center py-12">
          <Upload size={64} className="text-gray-400 mx-auto mb-4" />
          <h2 className="text-2xl font-bold text-gray-500 mb-2">No Portfolio Data</h2>
          <p className="text-gray-400 mb-6">Please import an Excel file on the Home page to view analytics</p>
          <button 
            onClick={() => window.location.reload()} 
            className="bg-blue-600 text-white px-6 py-3 rounded-lg hover:bg-blue-700 transition-colors"
          >
            Go to Home
          </button>
        </div>
      </div>
    );
  }

  // Calculate recent performance metrics
  const recentReturn1M = portfolioStats.monthlyData.length > 20 ? 
    ((portfolioStats.monthlyData[portfolioStats.monthlyData.length - 1].nav - 
      portfolioStats.monthlyData[portfolioStats.monthlyData.length - 21].nav) / 
      portfolioStats.monthlyData[portfolioStats.monthlyData.length - 21].nav * 100) : 0;

  const recentReturn3M = portfolioStats.monthlyData.length > 60 ? 
    ((portfolioStats.monthlyData[portfolioStats.monthlyData.length - 1].nav - 
      portfolioStats.monthlyData[portfolioStats.monthlyData.length - 61].nav) / 
      portfolioStats.monthlyData[portfolioStats.monthlyData.length - 61].nav * 100) : 0;

  return (
    <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
      <div className="mb-8">
        <h1 className="text-3xl font-bold text-gray-900 mb-2">Portfolio Analytics Dashboard</h1>
        <p className="text-gray-600">Comprehensive performance analysis and statistics for Quant Active Fund</p>
      </div>

      {/* Key Performance Metrics */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6 mb-8">
        <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-gray-500 text-sm">Current NAV</p>
              <p className="text-2xl font-bold text-gray-900">₹{portfolioStats.currentNav.toFixed(2)}</p>
              <p className="text-gray-500 text-xs">Latest Value</p>
            </div>
            <div className="w-12 h-12 bg-blue-100 rounded-lg flex items-center justify-center">
              <DollarSign className="text-blue-600" size={24} />
            </div>
          </div>
        </div>

        <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-gray-500 text-sm">Total Return</p>
              <p className="text-2xl font-bold text-green-600">+{portfolioStats.totalReturn.toFixed(1)}%</p>
              <p className="text-gray-500 text-xs">Since Inception</p>
            </div>
            <div className="w-12 h-12 bg-green-100 rounded-lg flex items-center justify-center">
              <TrendingUp className="text-green-600" size={24} />
            </div>
          </div>
        </div>

        <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-gray-500 text-sm">CAGR</p>
              <p className="text-2xl font-bold text-purple-600">+{portfolioStats.annualizedReturn.toFixed(1)}%</p>
              <p className="text-gray-500 text-xs">Annualized</p>
            </div>
            <div className="w-12 h-12 bg-purple-100 rounded-lg flex items-center justify-center">
              <BarChart3 className="text-purple-600" size={24} />
            </div>
          </div>
        </div>

        <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-gray-500 text-sm">Max Drawdown</p>
              <p className="text-2xl font-bold text-red-600">{portfolioStats.maxDrawdown.toFixed(1)}%</p>
              <p className="text-gray-500 text-xs">Worst Decline</p>
            </div>
            <div className="w-12 h-12 bg-red-100 rounded-lg flex items-center justify-center">
              <User className="text-red-600" size={24} />
            </div>
          </div>
        </div>
      </div>

      {/* Recent Performance Metrics */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
        <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
          <h4 className="font-semibold text-gray-900 mb-3">Recent Performance</h4>
          <div className="space-y-3">
            <div className="flex justify-between items-center">
              <span className="text-gray-600 text-sm">1 Month</span>
              <span className={`font-semibold ${recentReturn1M >= 0 ? 'text-green-600' : 'text-red-600'}`}>
                {recentReturn1M >= 0 ? '+' : ''}{recentReturn1M.toFixed(2)}%
              </span>
            </div>
            <div className="flex justify-between items-center">
              <span className="text-gray-600 text-sm">3 Months</span>
              <span className={`font-semibold ${recentReturn3M >= 0 ? 'text-green-600' : 'text-red-600'}`}>
                {recentReturn3M >= 0 ? '+' : ''}{recentReturn3M.toFixed(2)}%
              </span>
            </div>
          </div>
        </div>

        <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
          <h4 className="font-semibold text-gray-900 mb-3">Fund Information</h4>
          <div className="space-y-3">
            <div className="flex justify-between items-center">
              <span className="text-gray-600 text-sm">Fund Age</span>
              <span className="font-semibold text-gray-900">9+ Years</span>
            </div>
            <div className="flex justify-between items-center">
              <span className="text-gray-600 text-sm">Asset Class</span>
              <span className="font-semibold text-gray-900">Equity</span>
            </div>
          </div>
        </div>

        <div className="bg-white rounded-xl shadow-md p-6 border border-gray-100">
          <h4 className="font-semibold text-gray-900 mb-3">Growth Metrics</h4>
          <div className="space-y-3">
            <div className="flex justify-between items-center">
              <span className="text-gray-600 text-sm">Initial NAV</span>
              <span className="font-semibold text-gray-900">₹{portfolioStats.startNav.toFixed(2)}</span>
            </div>
            <div className="flex justify-between items-center">
              <span className="text-gray-600 text-sm">Growth Multiple</span>
              <span className="font-semibold text-green-600">{(portfolioStats.currentNav / portfolioStats.startNav).toFixed(1)}x</span>
            </div>
          </div>
        </div>
      </div>

      {/* Charts Section */}
      <div className="mb-8">
        <PerformanceChart data={portfolioStats.monthlyData} />
      </div>

      {/* Annual Returns Table */}
      <MonthlyReturnsTable yearlyReturns={portfolioStats.yearlyReturns} />

      {/* Risk Analysis */}
      <div className="mt-8 bg-white rounded-xl shadow-md p-6">
        <h3 className="text-xl font-bold text-gray-900 mb-4">Risk Analysis</h3>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
          <div>
            <h4 className="font-semibold text-gray-900 mb-3">Volatility Metrics</h4>
            <div className="space-y-2">
              <div className="flex justify-between">
                <span className="text-gray-600">Maximum Single-Day Gain:</span>
                <span className="font-medium text-green-600">High Volatility Fund</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Maximum Drawdown Period:</span>
                <span className="font-medium text-red-600">Market Crisis</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Recovery Time:</span>
                <span className="font-medium text-blue-600">6-12 Months</span>
              </div>
            </div>
          </div>
          <div>
            <h4 className="font-semibold text-gray-900 mb-3">Performance Summary</h4>
            <div className="space-y-2">
              <div className="flex justify-between">
                <span className="text-gray-600">Positive Years:</span>
                <span className="font-medium text-green-600">{Object.values(portfolioStats.yearlyReturns).filter(r => r > 0).length}/{Object.keys(portfolioStats.yearlyReturns).length}</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Best Year:</span>
                <span className="font-medium text-green-600">+{Math.max(...Object.values(portfolioStats.yearlyReturns)).toFixed(1)}%</span>
              </div>
              <div className="flex justify-between">
                <span className="text-gray-600">Worst Year:</span>
                <span className="font-medium text-red-600">{Math.min(...Object.values(portfolioStats.yearlyReturns)).toFixed(1)}%</span>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

// Main App Component
const App = () => {
  const [currentPage, setCurrentPage] = useState('home');
  const [isMobileMenuOpen, setIsMobileMenuOpen] = useState(false);
  const [rawNavData, setRawNavData] = useState(null);
  
  const portfolioStats = useMemo(() => {
    if (!rawNavData) return null;
    return processNavData(rawNavData);
  }, [rawNavData]);

  // Auto-load from public folder on mount (fallback)
  useEffect(() => {
    // Attempt to load from public folder
    fetch("/data/portfolio.xlsx")
      .then((res) => {
        if (!res.ok) throw new Error('File not found');
        return res.arrayBuffer();
      })
      .then((buffer) => {
        const workbook = XLSX.read(buffer, { type: "array" });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 });
        
        // Convert Excel data to raw NAV format
        let rawNavString = '';
        jsonData.forEach(row => {
          if (row.length >= 2 && row[0] && row[1]) {
            // Handle different date formats
            let dateStr = '';
            if (typeof row[0] === 'number') {
              // Excel date serial number
              const date = XLSX.SSF.parse_date_code(row[0]);
              dateStr = `${date.d.toString().padStart(2, '0')}-${date.m.toString().padStart(2, '0')}-${date.y}`;
            } else if (typeof row[0] === 'string') {
              dateStr = row[0];
            }
            
            if (dateStr && !isNaN(parseFloat(row[1]))) {
              rawNavString += `${dateStr},${row[1]}\n`;
            }
          }
        });
        
        if (rawNavString) {
          setRawNavData(rawNavString.trim());
        }
      })
      .catch((error) => {
        console.log('No Excel file found in public/data/, using manual import');
        // Don't set any default data - let user import manually
      });
  }, []);

  return (
    <div className="min-h-screen bg-gray-50">
      <Header 
        currentPage={currentPage} 
        setCurrentPage={setCurrentPage}
        isMobileMenuOpen={isMobileMenuOpen}
        setIsMobileMenuOpen={setIsMobileMenuOpen}
      />
      
      <main>
        {currentPage === 'home' ? (
          <HomePage 
            portfolioStats={portfolioStats} 
            rawNavData={rawNavData}
            setRawNavData={setRawNavData}
          />
        ) : (
          <PortfolioPage portfolioStats={portfolioStats} />
        )}
      </main>
      
      {/* Footer */}
      <footer className="bg-gray-900 text-white py-8 mt-12">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
          <div className="text-center">
            <div className="flex items-center justify-center space-x-3 mb-4">
              <div className="w-8 h-8 bg-gradient-to-br from-blue-600 to-purple-600 rounded-lg flex items-center justify-center">
                <span className="text-white font-bold text-sm">Q</span>
              </div>
              <span className="text-xl font-bold">Quant Portfolio</span>
            </div>
            <p className="text-gray-400 text-sm">
              Professional portfolio management with data-driven investment strategies
            </p>
            <div className="mt-4 text-xs text-gray-500">
              © 2024 Quant Portfolio Management. All rights reserved. | 
              Past performance does not guarantee future results.
            </div>
          </div>
        </div>
      </footer>
    </div>
  );
};

export default App;