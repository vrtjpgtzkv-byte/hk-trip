D = {d['no']: d for d in DAYS}
def dl(n): return f"{D[n]['date']} {D[n]['dow']}"
zlabel(Z['1b'], DAYC[1], 1, dl(1), 'Wan Chai · Tsim Sha Tsui · Jordan', 182, 36, [mid(Z['1b'], 0.6, 0.1), mid(Z['1a'], 0.5, 0.1)])
zlabel(Z['2a'], DAYC[2], 2, dl(2), 'Lantau · Disneyland', 100, 50, [mid(Z['2a'], 0.4, 0.05)])
zlabel(Z['2b'], DAYC[2], 2, dl(2), 'Central Harbourfront', 130, 75, [mid(Z['2b'], 0.1, 0.3)])
zlabel(Z['2c'], DAYC[2], 2, dl(2), 'Prince Edward (원딤섬 아점)', ZL2C[0], ZL2C[1], [mid(Z['2c'], 0.0, 0.5)])
zlabel(Z['3a'], DAYC[3], 3, dl(3), 'Peak · Central · Kennedy Town', 150, 120, [mid(Z['3a'], 0.1, 0.9), mid(Z['3a'], 0.6, 0.95)])
zlabel(Z['3b'], DAYC[3], 3, dl(3), 'Tsim Sha Tsui (Azure 80)', 150, 63, [mid(Z['3b'], 0.2, 0.1)])
zlabel(Z['4a'], DAYC[4], 4, dl(4), 'North Point · Quarry Bay', 250, 72, [mid(Z['4a'], 0.7, 0.1)])
zlabel(Z['4b'], DAYC[4], 4, dl(4), 'Causeway Bay (휴식 · 저녁)', 240, 120, [mid(Z['4b'], 0.9, 0.9)])
