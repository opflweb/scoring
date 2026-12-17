        let data = null;
        let currentWeek = 1;
        let currentTeam = null;
        let activeRoute = '#home';
        let compareTeamA = null;
        let compareTeamB = null;
        let compareScope = 'season';
        let selectedHistorySeason = null;

        // Team numbers used by the printed OPFL schedule. Overridden by
        // data.team_number_map when the export provides one.
        const DEFAULT_TEAM_NUMBER_MAP = {
            1: 'AND', 2: 'JOH', 3: 'W/B', 4: 'STL', 5: 'G/G', 6: 'J/M',
            7: 'KEV', 8: 'KAM', 9: 'K/D', 10: 'E/J', 11: 'ADA', 12: 'D/J'
        };

        function teamNumberMap() {
            return data?.team_number_map || DEFAULT_TEAM_NUMBER_MAP;
        }

        // Weekly pairings come straight from the workbook (data.schedule maps
        // a week number to a list of [abbrev, abbrev] pairs). Weeks that have
        // not been published yet simply return null.
        function getWeekMatchups(weekNum) {
            const schedule = data?.schedule || {};
            const pairs = schedule[String(weekNum)] || schedule[weekNum];
            if (!pairs || !pairs.length) return null;

            const numberMap = teamNumberMap();
            return pairs.map(pair => pair.map(entry => numberMap[entry] || numberMap[String(entry)] || entry));
        }

        // Greg/Griffin's team, given the sibling QPFL site's logged-in
        // "my team" treatment: floated to the top of unranked lists (matchups,
        // schedule, team picker) and highlighted everywhere else, while ranked
        // lists (standings, leaders, odds) keep their real order.
        const MY_TEAM = 'G/G';

        function myTeamClass(abbrev) {
            return abbrev === MY_TEAM ? 'is-my-team' : '';
        }

        function floatMyTeam(items, getAbbrev) {
            const isMine = item => [].concat(getAbbrev(item)).includes(MY_TEAM);
            const mine = items.filter(isMine);
            if (!mine.length || mine.length === items.length) return items;
            return [...mine, ...items.filter(item => !isMine(item))];
        }

        // Matchup pairs are [abbrev, abbrev]; MY_TEAM always takes the left side.
        function myTeamFirstPairs(pairs) {
            const ordered = pairs.map(([a, b]) => (b === MY_TEAM ? [b, a] : [a, b]));
            return floatMyTeam(ordered, pair => pair);
        }

        function escapeHtml(value) {
            return String(value ?? '').replace(/[&<>"']/g, ch => ({
                '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
            })[ch]);
        }

        const NFL_TEAM_ALIASES = { LAR: 'LA', JAC: 'JAX', WSH: 'WAS' };
        const NFL_TEAM_REVERSE_ALIASES = { LA: 'LAR', JAX: 'JAC', WAS: 'WSH' };

        function resolveNflTeamKey(lookup, team) {
            if (!lookup) return null;
            if (lookup[team] !== undefined) return team;
            const alias = NFL_TEAM_ALIASES[team];
            if (alias && lookup[alias] !== undefined) return alias;
            const reverse = NFL_TEAM_REVERSE_ALIASES[team];
            if (reverse && lookup[reverse] !== undefined) return reverse;
            return null;
        }

        function getWeekOpponent(nflTeam, weekNum) {
            const weekOpponents = data?.game_opponents?.[String(weekNum)] || data?.game_opponents?.[weekNum];
            if (!weekOpponents) return null;
            const key = resolveNflTeamKey(weekOpponents, nflTeam);
            return key ? weekOpponents[key] : { bye: true };
        }

        function getPlayerKickoff(player, weekNum) {
            const weekTimes = data?.game_times?.[String(weekNum)] || data?.game_times?.[weekNum];
            const key = resolveNflTeamKey(weekTimes, player.nfl_team);
            return key ? weekTimes[key] : null;
        }

        function playerGameHasStarted(player, weekNum) {
            const opponent = getWeekOpponent(player.nfl_team, weekNum);
            if (opponent?.final) return true;
            if (opponent?.bye) return false;

            const kickoff = getPlayerKickoff(player, weekNum);
            if (!kickoff) return opponent === null;

            const kickoffTime = Date.parse(kickoff);
            return Number.isNaN(kickoffTime) || kickoffTime <= Date.now();
        }

        function formatPlayerKickoff(kickoffValue) {
            const kickoff = new Date(kickoffValue);
            if (Number.isNaN(kickoff.getTime())) return { label: '', colorClass: '' };

            const days = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
            let hours = kickoff.getHours();
            const minutes = kickoff.getMinutes();
            const ampm = hours >= 12 ? 'p' : 'a';
            hours = hours % 12 || 12;
            const time = minutes === 0 ? `${hours}${ampm}` : `${hours}:${String(minutes).padStart(2, '0')}${ampm}`;

            let colorClass = 'game-time-default';
            const day = kickoff.getDay();
            if (day === 4) colorClass = 'game-time-thursday';
            else if (day === 5 || day === 6) colorClass = 'game-time-frisat';
            else if (day === 0 && kickoff.getHours() < 16) colorClass = 'game-time-sun-morning';
            else if (day === 0 && kickoff.getHours() < 19) colorClass = 'game-time-sun-afternoon';
            else if (day === 0) colorClass = 'game-time-sun-night';
            else if (day === 1) colorClass = 'game-time-monday';

            return { label: `${days[day]} ${time}`, colorClass };
        }

        function getPlayerGameDetails(player, weekNum) {
            const opponent = getWeekOpponent(player.nfl_team, weekNum);
            if (opponent?.bye) return { matchup: 'BYE', gameTime: '', colorClass: '' };

            const matchup = opponent
                ? (opponent.is_home === false ? `@${opponent.opponent}` : `vs ${opponent.opponent}`)
                : '';
            const kickoff = getPlayerKickoff(player, weekNum);
            if (!kickoff) {
                return { matchup, gameTime: opponent?.final ? 'Final' : '', colorClass: '' };
            }

            if (!playerGameHasStarted(player, weekNum)) {
                const formatted = formatPlayerKickoff(kickoff);
                return { matchup, gameTime: formatted.label, colorClass: formatted.colorClass };
            }

            return {
                matchup,
                gameTime: opponent?.final ? 'Final' : 'In progress',
                colorClass: ''
            };
        }

        function playerScoreText(player, weekNum) {
            if (weekNum !== undefined && !playerGameHasStarted(player, weekNum)) return '-';
            return player.score ?? 0;
        }

        // Historical championship data
        const CHAMPIONSHIPS = [
            { year: 2024, first: "Kemp/A/M", second: "Wes", third: "John", fourth: "Jarrett/Matt", score: "88-57", jamboree: "Steve L. (157)" },
            { year: 2023, first: "Kemp/A/M", second: "Greg/Griffin", third: "Jarrett/Matt", fourth: "Kevin", score: "43-31", jamboree: "John (120)" },
            { year: 2022, first: "Jarrett/Matt & Wes", second: "Jarrett/Matt & Wes", third: "John & Kemp/A/M", fourth: "John & Kemp/A/M", score: "53-45", jamboree: "Kirk/David (122)", comment: "Historic tie declared" },
            { year: 2021, first: "Kemp/A/M", second: "Greg/Griffin", third: "Kevin", fourth: "Eric/Jeff", score: "41-40", jamboree: "Wes/Bill (149)" },
            { year: 2020, first: "Kemp/A/M", second: "Jarrett/Matt", third: "Kirk/David", fourth: "Steve M.", score: "67-57", jamboree: "Kevin (125)" },
            { year: 2019, first: "Andrew", second: "Kirk/David", third: "Jarrett/Matt", fourth: "Steve L.", score: "76-61", jamboree: "Adam (141)" },
            { year: 2018, first: "Adam", second: "Jarrett/Matt", third: "Steve L.", fourth: "Kirk/David", score: "63-35", jamboree: "Steve M. (117)" },
            { year: 2017, first: "Kirk/David", second: "Steve L./Wes", third: "Greg/Griffin", fourth: "Andrew", score: "52-51", jamboree: "Eric/Jeff (115)" },
            { year: 2016, first: "Kemp/A/M", second: "Steve L.", third: "Steve/Wes", fourth: "Eric/Jeff", score: "61-33", jamboree: "Bill/Jill (115)" },
            { year: 2015, first: "Steve L.", second: "Adam", third: "Greg/Griffin", fourth: "Kirk/David", score: "65-32", jamboree: "Jarrett (126)" },
            { year: 2014, first: "Steve L.", second: "Kirk/David", third: "Steve/Wes", fourth: "John", score: "57-31", jamboree: "Greg/Griffin (111)" },
            { year: 2013, first: "Jarrett", second: "Steve L.", third: "Adam", fourth: "Steve/Wes", score: "48-42", jamboree: "Greg (124)" },
            { year: 2012, first: "Kevin", second: "Kirk/David", third: "John", fourth: "Steve/Wes", score: "67-62", jamboree: "Adam (147)" },
            { year: 2011, first: "Bill/Jill", second: "Kirk/David", third: "Greg", fourth: "Steve L.", score: "89-48", jamboree: "Kevin (124)" },
            { year: 2010, first: "Kirk/David", second: "John", third: "Steve L.", fourth: "Kevin", score: "62-43", jamboree: "Jarrett (145)" },
            { year: 2009, first: "Steve L.", second: "Bill", third: "Greg", fourth: "John", score: "57-57*", jamboree: "Jarrett (129)", comment: "Won on better record" },
            { year: 2008, first: "Steve L.", second: "Greg", third: "John", fourth: "Jarrett", score: "67-28", jamboree: "Eric S. (109)" },
            { year: 2007, first: "Eric S.", second: "Kevin", third: "Mike", fourth: "Kirk", score: "55-23", jamboree: "Jarrett (121)" },
            { year: 2006, first: "Kirk", second: "John", third: "Kevin", fourth: "Jarrett", score: "52-52*", jamboree: "Kemp (147)", comment: "Won on better record" },
            { year: 2005, first: "Jarrett", second: "Eric/Bret/Joe", third: "Kirk", fourth: "Steve/Wes", score: "48-34", jamboree: "Eric S. (132)" },
            { year: 2004, first: "Kreg", second: "John", third: "Adam/Nick/Bill", fourth: "Steve L.", score: "69-57", jamboree: "Eric H. (165)" },
            { year: 2003, first: "Kirk", second: "Steve/Wes", third: "John", fourth: "Steve L.", score: "55-46", jamboree: "Jarrett (139)" },
            { year: 2002, first: "Adam/Nick", second: "Greg", third: "Eric S.", fourth: "John", score: "28-28*", jamboree: "Kemp/Rams (115)", comment: "Won on better record" },
            { year: 2001, first: "Kemp/Rams", second: "John", third: "Kirk", fourth: "Steve L.", score: "65-59", jamboree: "" },
            { year: 2000, first: "John", second: "Steve/J", third: "Kemp/Rams", fourth: "Steve L.", score: "84-55", jamboree: "" },
            { year: 1999, first: "Eric S.", second: "Steve L.", third: "Steve/J", fourth: "Kemp/Rams", score: "86-51", jamboree: "" },
            { year: 1998, first: "Eric S.", second: "John", third: "Steve L.", fourth: "Eric H.", score: "47-41", jamboree: "" },
            { year: 1997, first: "Kemp", second: "Bill", third: "Chris", fourth: "Kreg/J", score: "27-24", jamboree: "" },
            { year: 1996, first: "Steve/J", second: "Eric S.", third: "John", fourth: "Chris", score: "39-16", jamboree: "" },
            { year: 1995, first: "Chris", second: "Steve L.", third: "Kemp", fourth: "John", score: "67-36", jamboree: "" },
            { year: 1994, first: "Bill", second: "John", third: "Eric H.", fourth: "Steve L.", score: "68-47", jamboree: "" },
            { year: 1993, first: "Bill", second: "Steve L.", third: "John", fourth: "Eric H.", score: "67-41", jamboree: "" },
            { year: 1992, first: "Steve L.", second: "Steve M.", third: "Kirk", fourth: "Bill", score: "38-35", jamboree: "" },
            { year: 1991, first: "Steve M.", second: "John", third: "Chris", fourth: "Nan/Kemp", score: "74-17", jamboree: "" },
            { year: 1990, first: "Bill", second: "Chris", third: "Kreg", fourth: "John", score: "25-22", jamboree: "" },
            { year: 1989, first: "Chris", second: "Eric H.", third: "Eric S.", fourth: "Nan/Kemp", score: "66-42", jamboree: "" },
            { year: 1988, first: "Bill", second: "Steve M.", third: "Eric H.", fourth: "Kreg", score: "45-34", jamboree: "" }
        ];

        // All-time records
        const ALL_TIME_RECORDS = [
            { owner: "Kemp", first: 7, second: 0, third: 2.5, fourth: 3.5 },
            { owner: "Steve L.", first: 5, second: 6, third: 3, fourth: 7 },
            { owner: "Bill/Wes", first: 5, second: 2, third: 0, fourth: 1 },
            { owner: "Kirk/David", first: 4, second: 4, third: 4, fourth: 3 },
            { owner: "Eric S.", first: 3, second: 1, third: 2, fourth: 2 },
            { owner: "Jarrett/Matt", first: 2.5, second: 2.5, third: 2, fourth: 3 },
            { owner: "Chris", first: 2, second: 1, third: 2, fourth: 1 },
            { owner: "Steve M.", first: 2, second: 4, third: 3, fourth: 4 },
            { owner: "Adam", first: 2, second: 1, third: 2, fourth: 0 },
            { owner: "John", first: 1, second: 7, third: 6.5, fourth: 5.5 },
            { owner: "Kevin", first: 1, second: 1, third: 2, fourth: 2 },
            { owner: "Kreg", first: 1, second: 0, third: 1, fourth: 2 },
            { owner: "Andrew", first: 1, second: 0, third: 0, fourth: 1 },
            { owner: "Wes", first: 0.5, second: 1.5, third: 0, fourth: 0 },
            { owner: "Greg/Griffin", first: 0, second: 4, third: 4, fourth: 0 },
            { owner: "Eric H.", first: 0, second: 2, third: 2, fourth: 2 }
        ];

        // Load data
        async function loadData() {
            try {
                const response = await fetch('data.json');
                data = await response.json();
                const availableWeeks = (data.weeks || []).map(w => w.week);
                currentWeek = data.current_week || (availableWeeks.length > 0 ? Math.max(...availableWeeks) : 1);
                initApp();
            } catch (error) {
                console.error('Error loading data:', error);
                const spinner = document.getElementById('app-spinner');
                if (spinner) spinner.innerHTML = '<strong>Couldn’t load league data.</strong><span>Refresh to try again.</span>';
            }
        }

        function initApp() {
            if (data.season) {
                document.getElementById('season-badge').textContent = `${data.season} Season`;
                document.getElementById('schedule-title').textContent = `${data.season} Season Schedule & Playoffs`;
                document.getElementById('rules-title').textContent = `${data.season} OPFL Scoring and Rules`;
            }

            if (data.updated_at) {
                const date = new Date(data.updated_at);
                document.getElementById('updated-time').textContent = 
                    `Updated ${date.toLocaleDateString()} ${date.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })}`;
            }

            initRouter();
            initPlayerModal();
            initSeasonSelector();

            renderWeekSelector();
            renderMatchups();
            renderSchedule();
            renderStandings();
            renderPlayoffOdds();
            renderStatsLeaders();
            renderTeamStats();
            renderTeamSelector();
            renderHistory();
            renderBanners();
            renderHomeDashboard();
            renderAllRosters();
            renderCompareTeams();
            renderLineups();
            renderDrafts();
            renderPlayoffMachine();
            document.getElementById('app-container')?.setAttribute('aria-busy', 'false');
            document.getElementById('app-spinner')?.classList.add('loaded');
            applyRoute(window.location.hash || '#home');
        }

        function initRouter() {
            const navMore = document.getElementById('nav-more');
            const navMoreToggle = document.getElementById('nav-more-toggle');
            navMoreToggle?.addEventListener('click', () => {
                const open = navMore.classList.toggle('open');
                navMoreToggle.setAttribute('aria-expanded', String(open));
            });

            document.addEventListener('click', event => {
                const routeLink = event.target.closest('[data-route]');
                if (routeLink) {
                    const route = routeLink.dataset.route;
                    if (route && route !== window.location.hash) {
                        event.preventDefault();
                        window.location.hash = route;
                    }
                    navMore?.classList.remove('open');
                    navMoreToggle?.setAttribute('aria-expanded', 'false');
                }
            });
            window.addEventListener('hashchange', () => applyRoute(window.location.hash || '#home'));
            document.addEventListener('keydown', event => {
                if (event.key === 'Escape') {
                    navMore?.classList.remove('open');
                    navMoreToggle?.setAttribute('aria-expanded', 'false');
                }
            });
        }

        function routeParts(hash) {
            return String(hash || '#home').replace(/^#/, '').split('/').filter(Boolean);
        }

        function applyRoute(hash) {
            const parts = routeParts(hash);
            activeRoute = hash || '#home';
            const root = parts[0] || 'home';
            const section = root === 'league' ? 'history' : root;
            document.querySelectorAll('.section').forEach(item => item.classList.toggle('active', item.id === section));
            document.querySelectorAll('.nav-btn[data-section]').forEach(btn => {
                const isActive = btn.dataset.section === section;
                btn.classList.toggle('active', isActive);
                if (isActive && btn.tagName === 'A') btn.setAttribute('aria-current', 'page');
                else btn.removeAttribute('aria-current');
            });

            const subview = parts[1] || defaultSubview(root);
            document.querySelectorAll('.subnav-btn').forEach(btn => {
                btn.classList.toggle('active', btn.dataset.route === hash || btn.dataset.route === `#${root}/${subview}`);
            });
            document.querySelectorAll('.subview-panel').forEach(panel => { panel.hidden = true; });

            if (root === 'home') {
                renderHomeDashboard();
            } else if (root === 'matchups') {
                if (subview === 'schedule') {
                    showSectionOnly('schedule');
                    renderSchedule();
                } else if (subview === 'preview') {
                    renderMatchupPreview();
                } else {
                    showSectionOnly('matchups');
                    renderMatchups();
                }
            } else if (root === 'standings') {
                showSectionOnly('standings');
                if (subview === 'machine') {
                    document.getElementById('standings-container').style.display = 'none';
                    document.getElementById('playoff-odds-card').style.display = 'none';
                    document.getElementById('playoff-machine-container').hidden = false;
                    renderPlayoffMachine();
                } else {
                    document.getElementById('standings-container').style.display = '';
                    document.getElementById('playoff-machine-container').hidden = true;
                    renderStandings();
                    renderPlayoffOdds();
                }
            } else if (root === 'teams') {
                showSectionOnly('teams');
                document.getElementById('team-roster-container').style.display = subview === 'roster' ? '' : 'none';
                document.getElementById('team-selector').style.display = subview === 'roster' ? '' : 'none';
                document.getElementById('all-rosters-container').hidden = subview !== 'all-rosters';
                document.getElementById('compare-container').hidden = subview !== 'compare';
                document.getElementById('team-history-container').hidden = subview !== 'history';
                if (subview === 'all-rosters') renderAllRosters();
                else if (subview === 'compare') renderCompareTeams();
                else if (subview === 'history') renderTeamHistory(currentTeam || MY_TEAM);
                else renderTeamPage();
            } else if (root === 'stats') {
                showSectionOnly('stats');
                document.getElementById('stats-position-selector').style.display = subview === 'leaders' ? '' : 'none';
                document.getElementById('stats-leaders-container').style.display = subview === 'leaders' ? '' : 'none';
                document.getElementById('team-stats-container').style.display = subview === 'team' ? '' : 'none';
                document.getElementById('lineups-container').hidden = subview !== 'lineups';
                if (subview === 'lineups') renderLineups();
                else if (subview === 'team') renderTeamStats();
                else renderStatsLeaders();
            } else if (root === 'league') {
                showSectionOnly('history');
                if (subview === 'banners') {
                    showSectionOnly('banners');
                    renderBanners();
                } else if (subview === 'rules') {
                    showSectionOnly('rules');
                } else {
                    showSectionOnly('history');
                    activateHistoryTab(subview === 'champions' ? 'championships' : subview === 'records' ? 'records' : subview === 'past-seasons' ? 'past-seasons' : 'season-records');
                }
            } else if (root === 'drafts') {
                showSectionOnly('drafts');
                renderDrafts();
            } else if (root === 'schedule') {
                showSectionOnly('schedule');
                renderSchedule();
            } else if (root === 'rules') {
                showSectionOnly('rules');
            } else if (root === 'banners') {
                showSectionOnly('banners');
                renderBanners();
            }
        }

        function defaultSubview(root) {
            return { matchups: 'week', standings: 'table', teams: 'roster', stats: 'leaders', league: 'records', drafts: 'picks' }[root] || '';
        }

        function showSectionOnly(sectionId) {
            document.querySelectorAll('.section').forEach(section => section.classList.toggle('active', section.id === sectionId));
        }

        function activateHistoryTab(tabName) {
            document.querySelectorAll('.history-tab').forEach(tab => tab.classList.toggle('active', tab.dataset.tab === tabName));
            document.querySelectorAll('.history-content').forEach(content => content.classList.toggle('hidden', content.id !== `${tabName}-tab`));
        }

        function initSeasonSelector() {
            const selector = document.querySelector('.season-selector');
            const button = document.getElementById('season-badge');
            const dropdown = document.getElementById('season-dropdown');
            if (!selector || !button || !dropdown) return;
            const years = [data.season, ...Object.keys(data.previous_seasons || {}).map(Number)].filter(Boolean).sort((a, b) => b - a);
            dropdown.innerHTML = years.map(year => `<button class="season-option ${year === data.season ? 'active' : ''}" type="button" data-season="${year}">${year} Season${year === data.season ? ' · current' : ''}</button>`).join('');
            button.addEventListener('click', () => {
                const open = selector.classList.toggle('open');
                button.setAttribute('aria-expanded', String(open));
            });
            dropdown.querySelectorAll('[data-season]').forEach(option => option.addEventListener('click', () => {
                const year = Number(option.dataset.season);
                selector.classList.remove('open');
                button.setAttribute('aria-expanded', 'false');
                if (year === data.season) {
                    selectedHistorySeason = null;
                    window.location.hash = '#home';
                } else {
                    selectedHistorySeason = String(year);
                    renderPastSeason(year);
                    window.location.hash = '#league/past-seasons';
                }
            }));
        }

        function renderWeekSelector() {
            const container = document.getElementById('week-selector');
            const weeks = data.weeks || [];
            const regularSeasonWeeks = data.regular_season_weeks || 15;
            const scheduledWeeks = Object.keys(data.schedule || {}).map(Number).filter(Number.isFinite);
            const maxWeek = Math.max(data.current_week || 1, ...scheduledWeeks, ...weeks.map(w => w.week));
            
            const regSeasonWeeks = Array.from({ length: Math.max(regularSeasonWeeks, maxWeek > regularSeasonWeeks ? regularSeasonWeeks : 0) }, (_, index) => index + 1);
            const playoffWeeks = weeks.filter(w => w.week > regularSeasonWeeks);
            
            let html = `<span class="week-label">WEEK</span>`;
            
            // Regular season weeks
            html += regSeasonWeeks.map(week => `
                <button class="week-btn ${week === currentWeek ? 'active' : ''}"
                        data-week="${week}">${week}</button>
            `).join('');
            
            // Show playoff weeks after regular season is complete
            if (data.playoffs || playoffWeeks.length > 0) {
                html += `<span class="week-label" style="margin-left: 1rem;">PLAYOFFS</span>`;
                
                // Week 16
                html += `<button class="week-btn ${currentWeek === 16 ? 'active' : ''}" 
                        data-week="16" style="background: rgba(255, 215, 0, 0.1); border-color: var(--accent-gold);">16</button>`;
                
                // Week 17
                html += `<button class="week-btn ${currentWeek === 17 ? 'active' : ''}" 
                        data-week="17" style="background: rgba(255, 215, 0, 0.1); border-color: var(--accent-gold);">17</button>`;
            }
            
            container.innerHTML = html;

            container.querySelectorAll('.week-btn').forEach(btn => {
                btn.addEventListener('click', () => {
                    currentWeek = parseInt(btn.dataset.week);
                    container.querySelectorAll('.week-btn').forEach(b => b.classList.remove('active'));
                    btn.classList.add('active');
                    renderMatchups();
                });
            });
        }

        function renderSchedule() {
            const container = document.getElementById('schedule-container');
            const currentWeekNum = data.current_week || 1;
            const weeks = data.weeks || [];
            const regularSeasonWeeks = data.regular_season_weeks || 15;
            const playoffs = data.playoffs;
            
            // Create lookup for week data
            const weekDataMap = {};
            weeks.forEach(w => {
                weekDataMap[w.week] = w;
            });

            // Build schedule for regular season (weeks 1-15)
            let html = '';
            for (let weekNum = 1; weekNum <= regularSeasonWeeks; weekNum++) {
                const schedule = getWeekMatchups(weekNum);
                const weekData = weekDataMap[weekNum];
                const isCurrent = weekNum === currentWeekNum;
                const isComplete = weekNum < currentWeekNum;
                const isUpcoming = weekNum > currentWeekNum;
                
                // Get team data for this week
                const teamsByAbbrev = {};
                if (weekData?.teams) {
                    weekData.teams.forEach(t => {
                        teamsByAbbrev[t.abbrev] = t;
                    });
                }

                // Determine badge
                let badgeClass = 'upcoming';
                let badgeText = 'Upcoming';
                if (isCurrent) {
                    badgeClass = 'current';
                    badgeText = 'Current';
                } else if (isComplete) {
                    badgeClass = 'complete';
                    badgeText = 'Complete';
                }

                // Weeks whose pairings have not been published yet are shown
                // as a placeholder rather than skipped entirely.
                if (!schedule) {
                    html += `
                        <div class="schedule-week ${isCurrent ? 'current' : ''}">
                            <div class="schedule-week-header">
                                <span class="schedule-week-title">Week ${weekNum}</span>
                                <span class="schedule-week-badge upcoming">Not yet set</span>
                            </div>
                            <div class="schedule-matchups">
                                <div class="schedule-matchup">
                                    <span class="schedule-no-score">Matchups not posted yet</span>
                                </div>
                            </div>
                        </div>
                    `;
                    continue;
                }

                // Build matchups HTML
                const matchupsHtml = myTeamFirstPairs(schedule).map(([abbrev1, abbrev2]) => {
                    const team1 = teamsByAbbrev[abbrev1];
                    const team2 = teamsByAbbrev[abbrev2];
                    
                    const hasScores = team1 && team2 && (team1.total_score > 0 || team2.total_score > 0);
                    const score1 = team1?.total_score || 0;
                    const score2 = team2?.total_score || 0;
                    const team1Winning = score1 > score2;
                    const team2Winning = score2 > score1;
                    
                    // Get team names from standings if not in week data
                    const team1Name = team1?.name || data.standings?.find(s => s.abbrev === abbrev1)?.name || abbrev1;
                    const team2Name = team2?.name || data.standings?.find(s => s.abbrev === abbrev2)?.name || abbrev2;

                    if (hasScores || isComplete) {
                        return `
                            <div class="schedule-matchup">
                                <div class="schedule-team ${team1Winning ? 'winner' : team2Winning ? 'loser' : ''}">
                                    <span class="schedule-team-name ${myTeamClass(abbrev1)}">${team1Name}</span>
                                </div>
                                <div class="schedule-score-box">
                                    <span class="schedule-score ${team1Winning ? 'winning' : ''}">${score1}</span>
                                    <span class="schedule-vs">-</span>
                                    <span class="schedule-score ${team2Winning ? 'winning' : ''}">${score2}</span>
                                </div>
                                <div class="schedule-team away ${team2Winning ? 'winner' : team1Winning ? 'loser' : ''}">
                                    <span class="schedule-team-name ${myTeamClass(abbrev2)}">${team2Name}</span>
                                </div>
                            </div>
                        `;
                    } else {
                        return `
                            <div class="schedule-matchup">
                                <div class="schedule-team">
                                    <span class="schedule-team-name ${myTeamClass(abbrev1)}">${team1Name}</span>
                                </div>
                                <div class="schedule-score-box">
                                    <span class="schedule-no-score">vs</span>
                                </div>
                                <div class="schedule-team away">
                                    <span class="schedule-team-name ${myTeamClass(abbrev2)}">${team2Name}</span>
                                </div>
                            </div>
                        `;
                    }
                }).join('');

                html += `
                    <div class="schedule-week ${isCurrent ? 'current' : ''}">
                        <div class="schedule-week-header">
                            <span class="schedule-week-title">Week ${weekNum}</span>
                            <span class="schedule-week-badge ${badgeClass}">${badgeText}</span>
                        </div>
                        <div class="schedule-matchups">
                            ${matchupsHtml}
                        </div>
                    </div>
                `;
            }
            
            // Add playoff weeks (16-17) - show projected matchups from current standings
            if (playoffs) {
                html += renderPlayoffScheduleWeeks(playoffs, weekDataMap, currentWeekNum);
            }

            container.innerHTML = html;
        }
        
        function renderPlayoffScheduleWeeks(playoffs, weekDataMap, currentWeekNum) {
            const standings = data.standings || [];
            
            const getTeamName = (abbrev) => {
                if (!abbrev) return 'TBD';
                const team = standings.find(s => s.abbrev === abbrev);
                return team ? team.name : abbrev;
            };
            
            let html = '';
            
            // Week 16 - Semifinals
            const sf1 = playoffs?.week_16?.semifinal_1 || {};
            const sf2 = playoffs?.week_16?.semifinal_2 || {};
            const jamboreeTeams = playoffs?.jamboree_teams || [];
            const week16Data = weekDataMap[16];
            
            const isCurrent16 = currentWeekNum === 16;
            const isComplete16 = currentWeekNum > 16;
            let badge16Class = 'upcoming';
            let badge16Text = 'Upcoming';
            if (isCurrent16) { badge16Class = 'current'; badge16Text = 'Current'; }
            else if (isComplete16) { badge16Class = 'complete'; badge16Text = 'Complete'; }
            
            // Build semifinal matchups
            const renderPlayoffMatchup = (game, label) => {
                if (!game.higher_seed && !game.lower_seed) {
                    return `
                        <div class="schedule-matchup">
                            <div class="schedule-team"><span class="schedule-team-name">TBD</span></div>
                            <div class="schedule-score-box"><span class="schedule-no-score">vs</span></div>
                            <div class="schedule-team away"><span class="schedule-team-name">TBD</span></div>
                        </div>
                    `;
                }
                const team1Name = getTeamName(game.higher_seed);
                const team2Name = getTeamName(game.lower_seed);
                const score1 = game.higher_score || 0;
                const score2 = game.lower_score || 0;
                const hasScores = score1 > 0 || score2 > 0;
                const team1Winning = score1 > score2;
                const team2Winning = score2 > score1;
                
                if (hasScores || isComplete16) {
                    return `
                        <div class="schedule-matchup">
                            <div class="schedule-team ${team1Winning ? 'winner' : team2Winning ? 'loser' : ''}">
                                <span class="schedule-team-name">${team1Name}</span>
                                <span class="schedule-playoff-label">${label}</span>
                            </div>
                            <div class="schedule-score-box">
                                <span class="schedule-score ${team1Winning ? 'winning' : ''}">${score1}</span>
                                <span class="schedule-vs">-</span>
                                <span class="schedule-score ${team2Winning ? 'winning' : ''}">${score2}</span>
                            </div>
                            <div class="schedule-team away ${team2Winning ? 'winner' : team1Winning ? 'loser' : ''}">
                                <span class="schedule-team-name">${team2Name}</span>
                            </div>
                        </div>
                    `;
                }
                return `
                    <div class="schedule-matchup">
                        <div class="schedule-team">
                            <span class="schedule-team-name">${team1Name}</span>
                            <span class="schedule-playoff-label">${label}</span>
                        </div>
                        <div class="schedule-score-box"><span class="schedule-no-score">vs</span></div>
                        <div class="schedule-team away"><span class="schedule-team-name">${team2Name}</span></div>
                    </div>
                `;
            };
            
            html += `
                <div class="schedule-week playoff ${isCurrent16 ? 'current' : ''}">
                    <div class="schedule-week-header">
                        <span class="schedule-week-title">Week 16 - Semifinals</span>
                        <span class="schedule-week-badge ${badge16Class}">${badge16Text}</span>
                    </div>
                    <div class="schedule-matchups">
                        ${renderPlayoffMatchup(sf1, '(1) vs (4)')}
                        ${renderPlayoffMatchup(sf2, '(2) vs (3)')}
                        <div class="schedule-matchup" style="opacity: 0.7; border-top: 1px dashed var(--border); margin-top: 0.5rem; padding-top: 0.5rem;">
                            <div class="schedule-team"><span class="schedule-team-name" style="color: var(--accent-tertiary);">🎪 Jamboree: Seeds 5-12</span></div>
                        </div>
                    </div>
                </div>
            `;
            
            // Week 17 - Finals
            const champ = playoffs?.week_17?.championship || {};
            const third = playoffs?.week_17?.third_place || {};
            
            const isCurrent17 = currentWeekNum === 17;
            const isComplete17 = currentWeekNum > 17;
            let badge17Class = 'upcoming';
            let badge17Text = 'Upcoming';
            if (isCurrent17) { badge17Class = 'current'; badge17Text = 'Current'; }
            else if (isComplete17) { badge17Class = 'complete'; badge17Text = 'Complete'; }
            
            const renderFinalMatchup = (game, label, isChampionship = false) => {
                if (!game.team1 && !game.team2) {
                    return `
                        <div class="schedule-matchup">
                            <div class="schedule-team"><span class="schedule-team-name">TBD</span></div>
                            <div class="schedule-score-box"><span class="schedule-no-score">vs</span></div>
                            <div class="schedule-team away"><span class="schedule-team-name">TBD</span></div>
                        </div>
                    `;
                }
                const team1Name = getTeamName(game.team1);
                const team2Name = getTeamName(game.team2);
                const score1 = game.score1 || 0;
                const score2 = game.score2 || 0;
                const hasScores = score1 > 0 || score2 > 0;
                const team1Winning = score1 > score2;
                const team2Winning = score2 > score1;
                
                const labelStyle = isChampionship ? 'color: var(--accent-gold);' : '';
                
                if (hasScores || isComplete17) {
                    return `
                        <div class="schedule-matchup">
                            <div class="schedule-team ${team1Winning ? 'winner' : team2Winning ? 'loser' : ''}">
                                <span class="schedule-team-name">${team1Name}</span>
                                <span class="schedule-playoff-label" style="${labelStyle}">${label}</span>
                            </div>
                            <div class="schedule-score-box">
                                <span class="schedule-score ${team1Winning ? 'winning' : ''}">${score1}</span>
                                <span class="schedule-vs">-</span>
                                <span class="schedule-score ${team2Winning ? 'winning' : ''}">${score2}</span>
                            </div>
                            <div class="schedule-team away ${team2Winning ? 'winner' : team1Winning ? 'loser' : ''}">
                                <span class="schedule-team-name">${team2Name}</span>
                            </div>
                        </div>
                    `;
                }
                return `
                    <div class="schedule-matchup">
                        <div class="schedule-team">
                            <span class="schedule-team-name">${team1Name}</span>
                            <span class="schedule-playoff-label" style="${labelStyle}">${label}</span>
                        </div>
                        <div class="schedule-score-box"><span class="schedule-no-score">vs</span></div>
                        <div class="schedule-team away"><span class="schedule-team-name">${team2Name}</span></div>
                    </div>
                `;
            };
            
            html += `
                <div class="schedule-week playoff ${isCurrent17 ? 'current' : ''}">
                    <div class="schedule-week-header">
                        <span class="schedule-week-title">Week 17 - Finals</span>
                        <span class="schedule-week-badge ${badge17Class}">${badge17Text}</span>
                    </div>
                    <div class="schedule-matchups">
                        ${renderFinalMatchup(champ, '🏆 Oakland Bowl', true)}
                        ${renderFinalMatchup(third, '3rd Place')}
                        <div class="schedule-matchup" style="opacity: 0.7; border-top: 1px dashed var(--border); margin-top: 0.5rem; padding-top: 0.5rem;">
                            <div class="schedule-team"><span class="schedule-team-name" style="color: var(--accent-tertiary);">🎪 Jamboree continues</span></div>
                        </div>
                    </div>
                </div>
            `;
            
            return html;
        }

        const TOP_SCORERS_CUTOFF = 6;

        // A team is done once every starter's NFL game is final (or on bye),
        // so its score can no longer move. A finished week settles everyone.
        function startersRemaining(team, weekData) {
            if (weekData.final) return 0;
            return (team.roster || []).filter(player => {
                if (!player.starter) return false;
                const opponent = getWeekOpponent(player.nfl_team, weekData.week);
                return !(opponent?.final || opponent?.bye);
            }).length;
        }

        function teamStartersDone(team, weekData) {
            return startersRemaining(team, weekData) === 0;
        }

        function ordinalPlace(n) {
            const mod100 = n % 100;
            if (mod100 >= 11 && mod100 <= 13) return `${n}th`;
            return `${n}${{ 1: 'st', 2: 'nd', 3: 'rd' }[n % 10] || 'th'}`;
        }

        // Mirrors the Top 6 bonus in export_for_web.py: teams tied on
        // total_score share whichever top-6 slots their tie group spans, so a
        // team counts as top 6 if its group claims any of them. Returns a Map
        // of abbrev -> { rank, tied, total, topSix, secured }. `secured` means no remaining
        // game can push the team out: its own score is final, and the teams
        // above it plus every team at or below it that is still playing (each
        // of which could pass it) don't fill the top 6.
        function computeTopSixRanks(weekData) {
            const teams = weekData.teams.map(team => ({
                abbrev: team.abbrev,
                score: team.total_score || 0,
                done: teamStartersDone(team, weekData),
            }));
            teams.sort((a, b) => b.score - a.score);

            const ranks = new Map();
            let rank = 0;
            let i = 0;
            while (i < teams.length) {
                const score = teams[i].score;
                const group = [];
                while (i < teams.length && teams[i].score === score) {
                    group.push(teams[i]);
                    i++;
                }
                const topSix = rank < TOP_SCORERS_CUTOFF;
                group.forEach(t => {
                    const canPass = teams.filter(other => other !== t && other.score <= t.score && !other.done).length;
                    ranks.set(t.abbrev, {
                        rank: rank + 1,
                        tied: group.length > 1,
                        total: teams.length,
                        topSix,
                        secured: topSix && t.done && rank + canPass < TOP_SCORERS_CUTOFF,
                    });
                });
                rank += group.length;
            }
            return ranks;
        }

        // "Top 6" once the spot is locked in, "Currently Top 6" while games
        // still to be played could knock the team out.
        function renderTopSixBadge(abbrev, topSixRanks) {
            const entry = topSixRanks?.get(abbrev);
            if (!entry?.topSix) return '';
            return `<div class="top-six-badge ${entry.secured ? 'final' : 'live'}">${entry.secured ? 'Top 6' : 'Currently Top 6'} - ${entry.rank}</div>`;
        }

        // Every team's scoring rank for the week ("T-5th of 12 in points") and,
        // while the week is in progress, how many of its starters have yet to play.
        function renderScoreRankLine(team, weekData, topSixRanks) {
            const entry = topSixRanks?.get(team.abbrev);
            const parts = [];
            if (entry) {
                parts.push(`${entry.tied ? 'T-' : ''}${ordinalPlace(entry.rank)} of ${entry.total} in points`);
            }
            if (!weekData.final) {
                const remaining = startersRemaining(team, weekData);
                parts.push(remaining === 0
                    ? 'all starters done'
                    : `${remaining} starter${remaining === 1 ? '' : 's'} left`);
            }
            if (!parts.length) return '';
            return `<div class="score-rank-line">${parts.join(' · ')}</div>`;
        }

        function renderMatchups() {
            const container = document.getElementById('matchups-container');
            const playoffContainer = document.getElementById('playoff-container');
            const regularSeasonWeeks = data.regular_season_weeks || 15;
            document.getElementById('week-selector').style.display = '';
            document.getElementById('matchups-preview-container').hidden = true;
            
            // Check if this is a playoff week
            const isPlayoffWeek = currentWeek > regularSeasonWeeks;
            
            if (isPlayoffWeek) {
                // Show playoff bracket and Jamboree
                playoffContainer.style.display = 'block';
                container.style.display = 'none';
                renderPlayoffBracket();
                renderJamboree();
                return;
            }
            
            // Regular season - hide playoff container
            playoffContainer.style.display = 'none';
            container.style.display = 'block';
            
            const weekData = data.weeks?.find(w => w.week === currentWeek);
            const schedule = getWeekMatchups(currentWeek);
            
            if (!schedule) {
                container.innerHTML = '<div class="loading">No matchup data for this week</div>';
                return;
            }

            if (!weekData || !weekData.teams) {
                const teamsByAbbrev = Object.fromEntries((data.standings || []).map(team => [team.abbrev, team]));
                container.innerHTML = myTeamFirstPairs(schedule).map(([a, b]) => {
                    const t1 = teamsByAbbrev[a] || { abbrev: a, name: a };
                    const t2 = teamsByAbbrev[b] || { abbrev: b, name: b };
                    return `
                        <div class="matchup-card upcoming-matchup">
                            <div class="matchup-header">
                                <div class="team ${myTeamClass(a)}"><div class="team-name">${escapeHtml(t1.name)}</div><div class="team-owner">${escapeHtml(t1.owner || '')}</div></div>
                                <div class="vs-container"><div class="score-display"><span class="score">—</span><span class="score-divider">vs</span><span class="score">—</span></div><div class="matchup-status">Week ${currentWeek} · Upcoming</div></div>
                                <div class="team right ${myTeamClass(b)}"><div class="team-name">${escapeHtml(t2.name)}</div><div class="team-owner">${escapeHtml(t2.owner || '')}</div></div>
                            </div>
                        </div>
                    `;
                }).join('');
                return;
            }

            // Create a lookup map for team data by abbreviation
            const teamsByAbbrev = {};
            weekData.teams.forEach(t => {
                teamsByAbbrev[t.abbrev] = t;
            });

            // Build matchups from schedule, G/G's game first
            const matchups = myTeamFirstPairs(schedule).map(([abbrev1, abbrev2]) => {
                return {
                    team1: teamsByAbbrev[abbrev1],
                    team2: teamsByAbbrev[abbrev2]
                };
            }).filter(m => m.team1 && m.team2);

            const projections = weekData.projections || null;

            // Only tag Top 6 once someone has points on the board.
            const topSixRanks = weekData.teams.some(t => (t.total_score || 0) > 0)
                ? computeTopSixRanks(weekData)
                : null;

            container.innerHTML = matchups.map((matchup, idx) => {
                const t1 = matchup.team1;
                const t2 = matchup.team2;
                const t1Winning = t1.total_score > t2.total_score;
                const t2Winning = t2.total_score > t1.total_score;

                const p1 = projections?.[t1.abbrev];
                const p2 = projections?.[t2.abbrev];
                const projectionHtml = (p1 && p2) ? `
                    <div class="projection-display">
                        <span class="projected-score">Proj ${p1.projected_total}</span>
                        <span class="win-probability">${Math.round(p1.win_probability * 100)}% - ${Math.round(p2.win_probability * 100)}%</span>
                        <span class="projected-score">${p2.projected_total} Proj</span>
                    </div>
                ` : '';

                return `
                    <div class="matchup-card">
                        <div class="matchup-header">
                            <div class="team ${myTeamClass(t1.abbrev)}">
                                <div class="team-name">${t1.name}</div>
                                <div class="team-owner">${t1.owner}</div>
                                ${renderTopSixBadge(t1.abbrev, topSixRanks)}
                                ${renderScoreRankLine(t1, weekData, topSixRanks)}
                                ${renderTeamOptimal(t1.roster)}
                            </div>
                            <div class="vs-container">
                                <div class="score-display">
                                    <span class="score ${t1Winning ? 'winning' : t2Winning ? 'losing' : ''}">${t1.total_score}</span>
                                    <span class="score-divider">-</span>
                                    <span class="score ${t2Winning ? 'winning' : t1Winning ? 'losing' : ''}">${t2.total_score}</span>
                                </div>
                                ${projectionHtml}
                                ${renderH2HBadge(t1.abbrev, t2.abbrev)}
                            </div>
                            <div class="team right ${myTeamClass(t2.abbrev)}">
                                <div class="team-name">${t2.name}</div>
                                <div class="team-owner">${t2.owner}</div>
                                ${renderTopSixBadge(t2.abbrev, topSixRanks)}
                                ${renderScoreRankLine(t2, weekData, topSixRanks)}
                                ${renderTeamOptimal(t2.roster)}
                            </div>
                        </div>
                        <button class="expand-btn" onclick="toggleRoster(${idx})">View Rosters</button>
                        <div class="roster-panel" id="roster-${idx}">
                            <div class="roster-grid">
                                <div class="roster-column ${myTeamClass(t1.abbrev)}">
                                    <h4>${t1.name}</h4>
                                    ${renderOptimalSummary(t1.roster)}
                                    ${renderRosterList(t1.roster, currentWeek)}
                                </div>
                                <div class="roster-column ${myTeamClass(t2.abbrev)}">
                                    <h4>${t2.name}</h4>
                                    ${renderOptimalSummary(t2.roster)}
                                    ${renderRosterList(t2.roster, currentWeek)}
                                </div>
                            </div>
                        </div>
                    </div>
                `;
            }).join('');
        }

        // Optimal lineup and bench mistakes, ported from the sibling QPFL
        // site's computeOptimalLineup. Slot counts come from the submitted
        // lineup, same as the exporter's calculate_lineup_efficiency, so this
        // agrees with team_stats.points_left_on_table.
        function computeOptimalLineup(roster) {
            if (!Array.isArray(roster)) return null;

            const slotCounts = {};
            const byPos = {};
            for (const p of roster) {
                if (!Number.isFinite(p.score)) continue;
                if (!byPos[p.position]) byPos[p.position] = [];
                byPos[p.position].push(p);
                if (p.starter) slotCounts[p.position] = (slotCounts[p.position] || 0) + 1;
            }
            if (Object.keys(slotCounts).length === 0) return null;

            let optimalTotal = 0;
            let actualStarterTotal = 0;
            const mistakes = [];

            for (const [pos, count] of Object.entries(slotCounts)) {
                const players = byPos[pos] || [];
                const sorted = [...players].sort((a, b) => b.score - a.score);
                // An empty slot scores 0, so a negative scorer never belongs
                // in the optimal lineup.
                const best = sorted.slice(0, count).filter(p => p.score >= 0);
                for (const p of best) optimalTotal += p.score;

                const starters = players.filter(p => p.starter);
                for (const p of starters) actualStarterTotal += p.score;

                // Pair each benched player who belonged in the lineup with the
                // starter whose slot they'd have taken, best with best, so
                // the margins add up to the points left at this position.
                const bestPlayers = new Set(best);
                const shouldHaveStarted = best.filter(p => !p.starter);
                const shouldNotHaveStarted = starters
                    .filter(p => !bestPlayers.has(p))
                    .sort((a, b) => b.score - a.score);
                shouldNotHaveStarted.forEach((started, i) => {
                    const benched = shouldHaveStarted[i] || null;
                    const margin = (benched ? benched.score : 0) - started.score;
                    // Ties (e.g. both 0 before kickoff) aren't real mistakes.
                    if (margin > 0) mistakes.push({ benched, started, margin });
                });
            }

            return {
                optimalTotal,
                actualStarterTotal,
                leftOnBench: Math.max(0, optimalTotal - actualStarterTotal),
                mistakes: mistakes.sort((a, b) => b.margin - a.margin),
            };
        }

        // Compact "Opt 61 +7" under the team name on a matchup card.
        function renderTeamOptimal(roster) {
            const opt = computeOptimalLineup(roster);
            if (!opt || opt.optimalTotal <= 0) return '';
            const leftPoints = opt.leftOnBench >= 0.5;
            return `
                <div class="team-optimal" title="Best possible lineup from this roster">
                    <span>Opt ${opt.optimalTotal.toFixed(0)}</span>
                    ${leftPoints
                        ? `<span class="team-optimal-delta">+${opt.leftOnBench.toFixed(0)}</span>`
                        : '<span class="team-optimal-delta perfect">✓</span>'}
                </div>
            `;
        }

        // Full version above the expanded roster: optimal total plus each
        // bench player who should have started, and who they should have
        // replaced.
        function renderOptimalSummary(roster) {
            const opt = computeOptimalLineup(roster);
            if (!opt || opt.optimalTotal <= 0) return '';
            const leftPoints = opt.leftOnBench >= 0.5;
            const mistakeLines = !leftPoints ? '' : opt.mistakes.map(m => `
                <span class="bench-mistake-item">${m.benched
                    ? `${escapeHtml(m.benched.name)} (${m.benched.position})`
                    : `Empty ${m.started.position} slot`} over ${escapeHtml(m.started.name)} <strong>+${m.margin.toFixed(0)}</strong></span>
            `).join('');
            return `
                <div class="optimal-summary">
                    <div class="optimal-row">
                        <span class="optimal-label">Optimal</span>
                        <span class="optimal-score">${opt.optimalTotal.toFixed(0)} pts</span>
                        <span class="optimal-delta${leftPoints ? '' : ' perfect'}">${leftPoints
                            ? `+${opt.leftOnBench.toFixed(0)} left on bench`
                            : 'Perfect lineup'}</span>
                    </div>
                    ${mistakeLines ? `<div class="bench-mistakes-list">${mistakeLines}</div>` : ''}
                </div>
            `;
        }

        // Series record between two teams, from abbrev1's side. All-time comes
        // from hall_of_fame.head_to_head (every archived season, this one's
        // completed weeks included); this season is recounted from final weeks.
        function getH2HRecord(abbrev1, abbrev2) {
            const rec = (data.hall_of_fame?.head_to_head || []).find(r =>
                (r.team1 === abbrev1 && r.team2 === abbrev2) || (r.team1 === abbrev2 && r.team2 === abbrev1));
            if (!rec) return null;
            const flipped = rec.team1 !== abbrev1;
            return {
                wins1: flipped ? rec.team2_wins : rec.team1_wins,
                wins2: flipped ? rec.team1_wins : rec.team2_wins,
                ties: rec.ties,
            };
        }

        function getSeasonH2H(abbrev1, abbrev2) {
            let wins1 = 0, wins2 = 0, ties = 0;
            for (const week of data.weeks || []) {
                if (!week.final) continue;
                const pairs = getWeekMatchups(week.week) || [];
                const met = pairs.some(([a, b]) => (a === abbrev1 && b === abbrev2) || (a === abbrev2 && b === abbrev1));
                if (!met) continue;
                const s1 = week.teams.find(t => t.abbrev === abbrev1)?.total_score || 0;
                const s2 = week.teams.find(t => t.abbrev === abbrev2)?.total_score || 0;
                if (s1 > s2) wins1++;
                else if (s2 > s1) wins2++;
                else ties++;
            }
            return { wins1, wins2, ties };
        }

        function renderH2HBadge(abbrev1, abbrev2) {
            const allTime = getH2HRecord(abbrev1, abbrev2);
            const season = getSeasonH2H(abbrev1, abbrev2);
            const record = r => `${r.wins1}–${r.wins2}${r.ties ? `–${r.ties}` : ''}`;
            const parts = [];
            if (allTime) {
                const firstSeason = Math.min(...(data.hall_of_fame?.seasons || [data.season]));
                parts.push(`Since ${firstSeason}: ${record(allTime)}`);
            }
            if (season.wins1 + season.wins2 + season.ties > 0) parts.push(`${data.season}: ${record(season)}`);
            if (!parts.length) return '';
            return `<div class="h2h-badge">${parts.join('<span class="h2h-sep">·</span>')}</div>`;
        }

        const BREAKDOWN_LABELS = {
            passing_yards: 'Pass Yds',
            rushing_yards: 'Rush Yds',
            receiving_yards: 'Rec Yds',
            combined_rush_rec_yards: 'Rush + Rec',
            touchdowns: 'TD',
            two_point_conversions: '2PT',
            interceptions: 'INT',
            pick_sixes: 'Pick 6',
            fumbles_lost: 'Fum Lost',
            fumble_sixes: 'Fum TD',
            pat_made: 'PAT',
            pat_missed: 'PAT Miss',
            fg_1_29: 'FG 1–29',
            fg_30_39: 'FG 30–39',
            fg_40_49: 'FG 40–49',
            'fg_50+': 'FG 50+',
            fg_missed: 'FG Miss',
            points_allowed: 'Pts Allow',
            fumble_recoveries: 'Fum Rec',
            sacks: 'Sacks',
            safeties: 'Safety',
            blocked_kicks: 'Blk Kick',
            blocked_pats: 'Blk PAT',
            defensive_tds: 'Def TD',
            home_underdog_win: 'Home Dog Win',
            home_favorite_win: 'Home Fav Win',
            road_underdog_win: 'Road Dog Win',
            road_favorite_win: 'Road Fav Win',
            loss: 'Loss'
        };

        function renderBreakdown(breakdown) {
            if (!breakdown) return '';
            const parts = Object.entries(breakdown)
                .filter(([key, value]) => key !== 'floor_applied' && value !== 0)
                .map(([key, value]) => {
                    const label = BREAKDOWN_LABELS[key] || key.replace(/_/g, ' ');
                    const points = value > 0 ? `+${value}` : String(value);
                    return `<span class="bd-item"><span class="bd-label">${label}</span><span class="bd-pts">${points}</span></span>`;
                });
            if (breakdown.floor_applied) {
                parts.push('<span class="bd-item"><span class="bd-label">Minimum score</span><span class="bd-pts">0</span></span>');
            }
            return parts.length ? `<div class="breakdown-content">${parts.join('')}</div>` : '';
        }

        function renderRosterList(roster, weekNum, season) {
            if (!roster) return '<div class="player-row">No roster data</div>';
            
            const starters = roster.filter(p => p.starter);
            const bench = roster.filter(p => !p.starter);
            
            return [...starters, ...bench].map(p => {
                const game = weekNum === undefined
                    ? { matchup: '', gameTime: '', colorClass: '' }
                    : getPlayerGameDetails(p, weekNum);
                const gameContext = game.matchup || game.gameTime
                    ? `<span class="player-game-context">
                        ${game.matchup ? `<span class="player-matchup">${game.matchup}</span>` : ''}
                        ${game.gameTime && game.matchup !== 'BYE'
                            ? `<span class="player-game-time ${game.colorClass}">${game.gameTime}</span>`
                            : ''}
                    </span>`
                    : '';
                const score = playerScoreText(p, weekNum);
                const breakdown = score === '-' ? '' : renderBreakdown(p.breakdown);
                const scoreDisplay = breakdown
                    ? `<details class="score-breakdown"><summary class="player-score has-breakdown">${score}</summary>${breakdown}</details>`
                    : `<span class="player-score">${score}</span>`;
                const projection = Number.isFinite(p.projected_points)
                    ? `<span class="player-projection">Proj ${p.projected_points.toFixed(1)}</span>`
                    : '';

                return `
                    <div class="player-row ${p.starter ? '' : 'bench'}">
                        <div class="player-info">
                            <span class="position-tag">${p.position}</span>
                            <span class="player-identity">
                                <span class="player-name-line">
                                    ${playerProfileButton(p, season)}
                                    <span class="player-team">${p.nfl_team}</span>
                                    ${positionRankTag(p, season)}
                                </span>
                                ${gameContext}
                            </span>
                        </div>
                        <div class="player-points">${scoreDisplay}${projection}</div>
                    </div>
                `;
            }).join('');
        }

        function toggleRoster(idx) {
            const panel = document.getElementById(`roster-${idx}`);
            panel.classList.toggle('expanded');
        }

        function renderPlayoffBracket() {
            const playoffs = data.playoffs;
            if (!playoffs) {
                document.getElementById('playoff-bracket').innerHTML = '<div class="loading">Playoff seeding not yet determined</div>';
                return;
            }
            
            const standings = data.standings || [];
            
            const getTeamName = (abbrev) => {
                const team = standings.find(s => s.abbrev === abbrev);
                return team ? team.name : abbrev;
            };
            
            const seeds = playoffs.seeds || {};
            const sf1 = playoffs.week_16?.semifinal_1 || {};
            const sf2 = playoffs.week_16?.semifinal_2 || {};
            const champ = playoffs.week_17?.championship || {};
            const third = playoffs.week_17?.third_place || {};
            
            const renderBracketTeam = (abbrev, score, isWinner, isLoser, showSeed = true) => {
                if (!abbrev) {
                    return `<div class="bracket-tbd">TBD</div>`;
                }
                const seed = seeds[abbrev] || '?';
                const winClass = isWinner ? 'winner' : (isLoser ? 'loser' : '');
                return `
                    <div class="bracket-team ${winClass} ${myTeamClass(abbrev)}">
                        <div class="bracket-team-info">
                            ${showSeed ? `<span class="bracket-seed">${seed}</span>` : ''}
                            <span class="bracket-team-name">${getTeamName(abbrev)}</span>
                        </div>
                        <span class="bracket-score">${score || 0}</span>
                    </div>
                `;
            };
            
            const html = `
                <!-- Left: Semifinals -->
                <div class="bracket-round">
                    <div class="bracket-game">
                        <div class="bracket-game-header">Semifinal 1 • Week 16</div>
                        ${renderBracketTeam(sf1.higher_seed, sf1.higher_score, sf1.winner === sf1.higher_seed, sf1.loser === sf1.higher_seed)}
                        ${renderBracketTeam(sf1.lower_seed, sf1.lower_score, sf1.winner === sf1.lower_seed, sf1.loser === sf1.lower_seed)}
                    </div>
                    <div class="bracket-game">
                        <div class="bracket-game-header">Semifinal 2 • Week 16</div>
                        ${renderBracketTeam(sf2.higher_seed, sf2.higher_score, sf2.winner === sf2.higher_seed, sf2.loser === sf2.higher_seed)}
                        ${renderBracketTeam(sf2.lower_seed, sf2.lower_score, sf2.winner === sf2.lower_seed, sf2.loser === sf2.lower_seed)}
                    </div>
                </div>
                
                <!-- Center: Finals -->
                <div class="bracket-finals">
                    <div class="bracket-game championship">
                        <div class="bracket-game-header">🏆 Oakland Bowl • Week 17</div>
                        ${renderBracketTeam(champ.team1, champ.score1, champ.winner === champ.team1, champ.loser === champ.team1, false)}
                        ${renderBracketTeam(champ.team2, champ.score2, champ.winner === champ.team2, champ.loser === champ.team2, false)}
                    </div>
                    <div class="bracket-game third-place">
                        <div class="bracket-game-header">3rd Place Game • Week 17</div>
                        ${renderBracketTeam(third.team1, third.score1, third.winner === third.team1, third.loser === third.team1, false)}
                        ${renderBracketTeam(third.team2, third.score2, third.winner === third.team2, third.loser === third.team2, false)}
                    </div>
                </div>
                
                <!-- Right: Results summary -->
                <div class="bracket-round">
                    <div class="bracket-game">
                        <div class="bracket-game-header">Final Standings</div>
                        <div class="bracket-team ${champ.winner ? 'winner' : ''}">
                            <div class="bracket-team-info">
                                <span class="bracket-seed">1st</span>
                                <span class="bracket-team-name">${champ.winner ? getTeamName(champ.winner) : 'TBD'}</span>
                            </div>
                        </div>
                        <div class="bracket-team ${champ.loser ? 'loser' : ''}">
                            <div class="bracket-team-info">
                                <span class="bracket-seed">2nd</span>
                                <span class="bracket-team-name">${champ.loser ? getTeamName(champ.loser) : 'TBD'}</span>
                            </div>
                        </div>
                        <div class="bracket-team ${third.winner ? '' : ''}">
                            <div class="bracket-team-info">
                                <span class="bracket-seed">3rd</span>
                                <span class="bracket-team-name">${third.winner ? getTeamName(third.winner) : 'TBD'}</span>
                            </div>
                        </div>
                        <div class="bracket-team ${third.loser ? 'loser' : ''}">
                            <div class="bracket-team-info">
                                <span class="bracket-seed">4th</span>
                                <span class="bracket-team-name">${third.loser ? getTeamName(third.loser) : 'TBD'}</span>
                            </div>
                        </div>
                    </div>
                </div>
            `;
            
            document.getElementById('playoff-bracket').innerHTML = html;
        }

        function renderJamboree() {
            const playoffs = data.playoffs;
            const container = document.getElementById('jamboree-standings');
            
            if (!playoffs || !playoffs.jamboree || !playoffs.jamboree.standings) {
                container.innerHTML = '<div class="loading">Jamboree standings will appear once playoffs begin</div>';
                return;
            }
            
            const standings = playoffs.jamboree.standings;
            const winner = playoffs.jamboree.winner;
            
            if (standings.length === 0) {
                container.innerHTML = '<div class="loading">No Jamboree teams</div>';
                return;
            }
            
            container.innerHTML = `
                <table class="jamboree-table">
                    <thead>
                        <tr>
                            <th>Rank</th>
                            <th>Team</th>
                            <th class="num">Week 16</th>
                            <th class="num">Week 17</th>
                            <th class="num">Total</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${standings.map((team, idx) => {
                            const isWinner = winner && team.abbrev === winner;
                            return `
                                <tr class="${isWinner ? 'winner' : ''} ${myTeamClass(team.abbrev)}">
                                    <td><span class="jamboree-rank">${idx + 1}</span></td>
                                    <td>
                                        ${team.name}
                                        ${isWinner ? '<span class="jamboree-winner-badge">CHAMPION</span>' : ''}
                                    </td>
                                    <td class="num">${team.week_16_score}</td>
                                    <td class="num">${team.week_17_score}</td>
                                    <td class="num total-col">${team.total}</td>
                                </tr>
                            `;
                        }).join('')}
                    </tbody>
                </table>
            `;
        }

        // Expected wins / luck rating: ported from the sibling QPFL site's
        // computeExpectedWins. Each week a team earns the fraction of the rest
        // of the field it outscored (0..1), so xWins is on the same scale as
        // actual wins (one matchup per week). "Luck" is actual wins minus
        // expected wins - a team that keeps winning close games it "should"
        // lose on points shows positive luck.
        function computeExpectedWins() {
            const result = {};
            for (const week of data.weeks || []) {
                // An in-progress week's scores are still moving and standings
                // don't count it either - skip it here for the same reason.
                if (!week.final) continue;

                const teams = week.teams || [];
                const n = teams.length;
                if (n < 2) continue;

                for (const team of teams) {
                    if (!result[team.abbrev]) result[team.abbrev] = { xWins: 0, xLosses: 0 };
                    let beats = 0, ties = 0;
                    for (const other of teams) {
                        if (other.abbrev === team.abbrev) continue;
                        if (team.total_score > other.total_score) beats++;
                        else if (team.total_score === other.total_score) ties++;
                    }
                    const opponents = n - 1;
                    // One game per week: the fraction of the field beaten.
                    const expected = (beats + ties * 0.5) / opponents;
                    result[team.abbrev].xWins += expected;
                    result[team.abbrev].xLosses += 1 - expected;
                }
            }
            return result;
        }

        // Remaining strength of schedule: average PPG of each team's
        // not-yet-played regular-season opponents. Ported from the sibling
        // QPFL site's computeRemainingSOS, adapted to OPFL's schedule shape
        // (data.schedule is {"1": [[abbrev, abbrev], ...]}, not a list of
        // week objects with nested team1/team2).
        function computeRemainingSOS(standings) {
            const schedule = data.schedule || {};
            const completedThrough = data.standings_through_week || 0;
            const regularSeasonWeeks = data.regular_season_weeks || 15;

            const teamPpg = {};
            for (const team of standings) {
                const games = (team.wins || 0) + (team.losses || 0) + (team.ties || 0);
                teamPpg[team.abbrev] = games ? (team.points_for || 0) / games : null;
            }

            const remaining = {};
            for (const [weekStr, pairings] of Object.entries(schedule)) {
                const week = parseInt(weekStr, 10);
                if (week > regularSeasonWeeks || week <= completedThrough) continue;
                for (const [a1, a2] of pairings) {
                    if (!remaining[a1]) remaining[a1] = [];
                    if (!remaining[a2]) remaining[a2] = [];
                    remaining[a1].push(a2);
                    remaining[a2].push(a1);
                }
            }

            if (Object.keys(remaining).length === 0) return null;

            const result = {};
            for (const [abbrev, opponents] of Object.entries(remaining)) {
                if (!opponents.length) continue;
                const ppgs = opponents.map(opp => teamPpg[opp]).filter(v => v != null);
                if (ppgs.length) result[abbrev] = ppgs.reduce((s, v) => s + v, 0) / ppgs.length;
            }
            return Object.keys(result).length ? result : null;
        }

        // Playoff odds: Monte Carlo simulation of the remaining regular
        // season, adapted from the sibling QPFL site's simulatePlayoffOdds.
        // Two simplifications versus that version: team scoring distributions
        // come straight from team_stats' ppg/std_dev (Phase 5 already computed
        // them) rather than being re-derived from raw weeks here, and this
        // only reports playoff-berth odds - no mathematical clinch/elimination
        // tracking, which QPFL needs for its toilet-bowl bracket and OPFL's
        // simpler top-4 bracket doesn't.
        const PLAYOFF_TRIALS = 20000;
        const PLAYOFF_SLOTS = 4;
        const PLAYOFF_MEAN_PRIOR_GAMES = 3;

        function createSeededRandom(seed) {
            let state = seed >>> 0;
            return () => {
                state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
                return state / 4294967296;
            };
        }

        function gaussianSample(mean, std, random = Math.random) {
            // Box-Muller. std is clamped to a small positive number to avoid 0-variance.
            const s = Math.max(std, 1);
            let u = 0, v = 0;
            while (u === 0) u = random();
            while (v === 0) v = random();
            const z = Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * v);
            return mean + z * s;
        }

        function getRemainingRegularSeasonMatchups() {
            const regularSeasonWeeks = data.regular_season_weeks || 15;
            const completedThrough = data.standings_through_week || 0;
            const schedule = data.schedule || {};

            const out = [];
            for (const [weekStr, pairings] of Object.entries(schedule)) {
                const week = parseInt(weekStr, 10);
                if (week > regularSeasonWeeks || week <= completedThrough) continue;
                for (const [team1, team2] of pairings) {
                    out.push({ week, team1, team2 });
                }
            }
            return out;
        }

        function simulatePlayoffOdds() {
            const standings = data.standings || [];
            if (standings.length === 0) return null;

            const remaining = getRemainingRegularSeasonMatchups();
            if (remaining.length === 0) return null;

            const teamStats = data.team_stats || {};
            const allPpg = standings
                .map(t => teamStats[t.abbrev]?.ppg)
                .filter(v => typeof v === 'number');
            const leagueMean = allPpg.length ? allPpg.reduce((s, v) => s + v, 0) / allPpg.length : 50;
            const allStd = standings
                .map(t => teamStats[t.abbrev]?.std_dev)
                .filter(v => typeof v === 'number');
            const leagueStd = allStd.length ? allStd.reduce((s, v) => s + v, 0) / allStd.length : 15;

            // Shrink each team's mean toward the league average, weighted as if
            // the league mean were three extra prior games - so a hot or cold
            // week 1 doesn't dominate the whole rest-of-season forecast.
            const teamMean = {};
            for (const t of standings) {
                const stats = teamStats[t.abbrev];
                const games = (t.wins || 0) + (t.losses || 0) + (t.ties || 0);
                teamMean[t.abbrev] = (typeof stats?.ppg === 'number' && games > 0)
                    ? (stats.ppg * games + leagueMean * PLAYOFF_MEAN_PRIOR_GAMES) / (games + PLAYOFF_MEAN_PRIOR_GAMES)
                    : leagueMean;
            }

            const weeksRemaining = {};
            for (const m of remaining) {
                if (!weeksRemaining[m.week]) weeksRemaining[m.week] = [];
                weeksRemaining[m.week].push(m);
            }
            const remainingWeekNums = Object.keys(weeksRemaining).map(Number).sort((a, b) => a - b);

            const initialRP = {}, initialWins = {}, initialPF = {}, teamLabel = {};
            for (const t of standings) {
                initialRP[t.abbrev] = t.rank_points || 0;
                initialWins[t.abbrev] = t.wins || 0;
                initialPF[t.abbrev] = t.points_for || 0;
                teamLabel[t.abbrev] = t.name || t.abbrev;
            }

            const playoffCount = {};
            for (const t of standings) playoffCount[t.abbrev] = 0;

            const random = createSeededRandom(Number(data.season || 1) * 1009 + 17);

            for (let trial = 0; trial < PLAYOFF_TRIALS; trial++) {
                const rp = { ...initialRP };
                const wins = { ...initialWins };
                const pf = { ...initialPF };

                for (const wk of remainingWeekNums) {
                    const matchups = weeksRemaining[wk];
                    const weekScores = {};
                    const teamsThisWeek = new Set();
                    for (const m of matchups) {
                        teamsThisWeek.add(m.team1);
                        teamsThisWeek.add(m.team2);
                    }
                    for (const abbrev of teamsThisWeek) {
                        weekScores[abbrev] = gaussianSample(teamMean[abbrev] ?? leagueMean, leagueStd, random);
                        pf[abbrev] = (pf[abbrev] || 0) + weekScores[abbrev];
                    }
                    for (const m of matchups) {
                        const s1 = weekScores[m.team1];
                        const s2 = weekScores[m.team2];
                        if (s1 > s2) { rp[m.team1] += 1; wins[m.team1] += 1; }
                        else if (s2 > s1) { rp[m.team2] += 1; wins[m.team2] += 1; }
                        else { rp[m.team1] += 0.5; rp[m.team2] += 0.5; }
                    }
                    // Top-6 scoring bonus (1 full rank point), matching build_standings' rule.
                    // Exact score ties are effectively impossible with continuous
                    // samples, so this skips the real rule's tie-splitting.
                    const sortedThisWeek = Array.from(teamsThisWeek).sort((a, b) => weekScores[b] - weekScores[a]);
                    const topHalfCount = Math.min(6, sortedThisWeek.length);
                    for (let i = 0; i < topHalfCount; i++) rp[sortedThisWeek[i]] += 1;
                }

                // Final order follows the real tiebreak: rank_points, then wins, then points_for.
                const finalOrder = standings.map(t => t.abbrev).sort((a, b) => {
                    if (rp[b] !== rp[a]) return rp[b] - rp[a];
                    if (wins[b] !== wins[a]) return wins[b] - wins[a];
                    return pf[b] - pf[a];
                });
                for (let i = 0; i < PLAYOFF_SLOTS && i < finalOrder.length; i++) {
                    playoffCount[finalOrder[i]] += 1;
                }
            }

            const byTeam = {};
            for (const t of standings) {
                byTeam[t.abbrev] = {
                    abbrev: t.abbrev,
                    name: teamLabel[t.abbrev],
                    odds: playoffCount[t.abbrev] / PLAYOFF_TRIALS,
                };
            }
            return { byTeam, weeksRemaining: remainingWeekNums.length };
        }

        // Whole-percent rounding turned a live long shot (e.g. 3 of 2000
        // trials) into "0%", reading as eliminated. Only show 0%/100% when
        // no trial went the other way.
        function formatPlayoffOdds(odds) {
            const pct = odds * 100;
            if (pct > 0 && pct < 0.5) return '<1%';
            if (pct < 100 && pct >= 99.5) return '>99%';
            return `${pct.toFixed(0)}%`;
        }

        function renderPlayoffOdds() {
            const card = document.getElementById('playoff-odds-card');
            if (!card) return;

            const sim = simulatePlayoffOdds();
            if (!sim) {
                card.style.display = 'none';
                return;
            }

            const teams = Object.values(sim.byTeam).sort((a, b) => b.odds - a.odds);
            card.style.display = '';
            card.innerHTML = `
                <div class="stats-position-card">
                    <div class="stats-position-header">
                        Playoff Odds
                        <span class="playoff-odds-meta">${sim.weeksRemaining} week${sim.weeksRemaining === 1 ? '' : 's'} remaining &middot; ${PLAYOFF_TRIALS.toLocaleString()} simulations</span>
                    </div>
                    ${teams.map(t => `
                        <div class="playoff-odds-row ${myTeamClass(t.abbrev)}">
                            <span class="playoff-odds-name">${t.name}</span>
                            <div class="playoff-odds-bar-track">
                                <div class="playoff-odds-bar" style="width: ${(t.odds * 100).toFixed(1)}%"></div>
                            </div>
                            <span class="playoff-odds-pct">${formatPlayoffOdds(t.odds)}</span>
                        </div>
                    `).join('')}
                </div>
            `;
        }

        function renderStandings() {
            const container = document.getElementById('standings-container');
            let standings = data.standings || [];

            if (standings.length === 0) {
                container.innerHTML = '<div class="loading">No standings data yet</div>';
                return;
            }

            // Sort standings by: 1) rank_points (wins + top6), 2) wins, 3) points_for
            standings = [...standings].sort((a, b) => {
                // First by rank_points (descending)
                const rpDiff = (b.rank_points || 0) - (a.rank_points || 0);
                if (rpDiff !== 0) return rpDiff;
                // Then by wins (descending)
                const winsDiff = (b.wins || 0) - (a.wins || 0);
                if (winsDiff !== 0) return winsDiff;
                // Then by points_for (descending)
                return (b.points_for || 0) - (a.points_for || 0);
            });

            const through = data.standings_through_week || 0;
            const note = through
                ? `<div class="standings-note">Through Week ${through}${data.standings_in_progress ? ' &middot; week in progress' : ''}</div>`
                : '';

            const expectedWins = computeExpectedWins();
            const sos = computeRemainingSOS(standings);

            container.innerHTML = note + `
                <table class="standings-table">
                    <thead>
                        <tr>
                            <th>Rank</th>
                            <th>Team</th>
                            <th class="num">Pts</th>
                            <th class="num">W-L-T</th>
                            <th class="num">Top 6</th>
                            <th class="num">PF</th>
                            <th class="num">PA</th>
                            <th class="num">xW-xL</th>
                            <th class="num">Luck</th>
                            ${sos ? '<th class="num">Rem. SOS</th>' : ''}
                        </tr>
                    </thead>
                    <tbody>
                        ${standings.map((team, idx) => {
                            const rank = idx + 1;
                            const isPlayoff = rank <= 4;
                            const isToilet = rank >= standings.length - 1;
                            const record = `${team.wins || 0}-${team.losses || 0}-${team.ties || 0}`;

                            const xw = expectedWins[team.abbrev];
                            let xwCell = '<td class="num xwl">—</td><td class="num luck">—</td>';
                            if (xw) {
                                const luck = (team.wins || 0) - xw.xWins;
                                const luckStr = (luck >= 0 ? '+' : '') + luck.toFixed(1);
                                const luckClass = luck > 0.5 ? 'luck-pos' : (luck < -0.5 ? 'luck-neg' : '');
                                xwCell = `<td class="num xwl">${xw.xWins.toFixed(1)}-${xw.xLosses.toFixed(1)}</td>` +
                                         `<td class="num luck ${luckClass}">${luckStr}</td>`;
                            }
                            const sosValue = sos && sos[team.abbrev] != null
                                ? `<td class="num sos">${sos[team.abbrev].toFixed(1)}</td>`
                                : (sos ? '<td class="num sos">—</td>' : '');

                            return `
                                <tr class="${myTeamClass(team.abbrev)}">
                                    <td>
                                        <span class="rank ${isPlayoff ? 'playoffs' : isToilet ? 'toilet-bowl' : ''}">${rank}</span>
                                    </td>
                                    <td>
                                        <span class="team-name">${team.name}</span>
                                        <span class="team-code">${team.abbrev}</span>
                                        ${isPlayoff ? '<span class="playoff-label playoffs">PLAYOFF</span>' : ''}
                                        ${isToilet ? '<span class="playoff-label toilet">TOILET</span>' : ''}
                                    </td>
                                    <td class="num rank-points">${team.rank_points?.toFixed(1) || 0}</td>
                                    <td class="num record">${record}</td>
                                    <td class="num top-half">${team.top_half || 0}</td>
                                    <td class="num points-for">${team.points_for?.toFixed(1) || 0}</td>
                                    <td class="num points-against">${team.points_against?.toFixed(1) || 0}</td>
                                    ${xwCell}
                                    ${sosValue}
                                </tr>
                            `;
                        }).join('')}
                    </tbody>
                </table>
            `;
        }

        // Points Leaders
        //
        // Ported from the sibling QPFL site's getStatsLeaders/renderStatsLeaders.
        // OPFL's weeks[] is flatter than QPFL's (week.teams[] rather than
        // week.matchups[].team1/team2), which simplifies the aggregation loop;
        // everything else - the composite key, the per-position grouping, the
        // "top 5 unless a position is expanded" UI - carries over unchanged.
        const STATS_POSITIONS = ['QB', 'RB', 'WR', 'TE', 'K', 'DF', 'HC'];
        const STATS_POSITION_NAMES = {
            QB: 'Quarterbacks',
            RB: 'Running Backs',
            WR: 'Wide Receivers',
            TE: 'Tight Ends',
            K: 'Kickers',
            DF: 'Defenses',
            HC: 'Head Coaches',
        };

        let currentStatsPosition = 'ALL';
        let _statsLeadersCache = { dataRef: null, value: null };

        function getStatsLeaders() {
            if (!data) return {};

            // Memoized: leaders depend only on the current data object, and
            // recomputing means re-walking every week's every roster.
            if (_statsLeadersCache.dataRef === data) {
                return _statsLeadersCache.value;
            }

            // key: "name|nflTeam|position" -> aggregate. Position is part of the
            // key (not just name+team) because a head coach and a defense can
            // share an NFL team abbreviation.
            const playerStats = {};

            for (const week of data.weeks || []) {
                // An in-progress week's scores are still moving; counting it
                // would make the leaderboard jump around mid-Sunday.
                if (week.final === false) continue;

                for (const team of week.teams || []) {
                    for (const player of team.roster || []) {
                        if (!player.name || !player.position) continue;

                        const key = `${player.name}|${player.nfl_team || ''}|${player.position}`;
                        if (!playerStats[key]) {
                            playerStats[key] = {
                                name: player.name,
                                nfl_team: player.nfl_team || '',
                                position: player.position,
                                fantasy_team: team.abbrev,
                                total_points: 0,
                                weeks_played: 0,
                            };
                        }

                        playerStats[key].fantasy_team = team.abbrev;
                        if (player.score !== undefined && player.score !== null) {
                            playerStats[key].total_points += player.score;
                            if (player.score !== 0) {
                                playerStats[key].weeks_played++;
                            }
                        }
                    }
                }
            }

            const byPosition = {};
            for (const player of Object.values(playerStats)) {
                if (!byPosition[player.position]) byPosition[player.position] = [];
                byPosition[player.position].push(player);
            }
            for (const pos of Object.keys(byPosition)) {
                byPosition[pos].sort((a, b) => b.total_points - a.total_points);
            }

            _statsLeadersCache = { dataRef: data, value: byPosition };
            return byPosition;
        }

        function renderStatsLeaders() {
            const leaders = getStatsLeaders();

            const selector = document.getElementById('stats-position-selector');
            selector.innerHTML = `
                <button class="stats-pos-btn ${currentStatsPosition === 'ALL' ? 'active' : ''}"
                        role="tab" aria-selected="${currentStatsPosition === 'ALL'}" data-pos="ALL">All</button>
                ${STATS_POSITIONS.map(pos => `
                    <button class="stats-pos-btn ${currentStatsPosition === pos ? 'active' : ''}"
                            role="tab" aria-selected="${currentStatsPosition === pos}" data-pos="${pos}">${pos}</button>
                `).join('')}
            `;

            selector.querySelectorAll('.stats-pos-btn').forEach(btn => {
                btn.addEventListener('click', () => {
                    currentStatsPosition = btn.dataset.pos;
                    renderStatsLeaders();
                });
            });

            const container = document.getElementById('stats-leaders-container');
            const positionsToShow = currentStatsPosition === 'ALL' ? STATS_POSITIONS : [currentStatsPosition];
            container.classList.toggle('single-position', currentStatsPosition !== 'ALL');

            const anyLeaders = positionsToShow.some(pos => (leaders[pos] || []).length > 0);
            if (!anyLeaders) {
                container.innerHTML = '<div class="loading">No completed weeks yet</div>';
                return;
            }

            container.innerHTML = positionsToShow.map(pos => {
                const posLeaders = currentStatsPosition === 'ALL'
                    ? (leaders[pos] || []).slice(0, 5)
                    : (leaders[pos] || []);
                if (posLeaders.length === 0) return '';

                return `
                    <div class="stats-position-card">
                        <div class="stats-position-header">${STATS_POSITION_NAMES[pos] || pos}</div>
                        ${posLeaders.map((player, idx) => {
                            const rank = idx + 1;
                            const rankClass = rank <= 3 ? `rank-${rank}` : '';
                            return `
                                <div class="stats-leader-row ${rankClass} ${myTeamClass(player.fantasy_team)}">
                                    <div class="stats-rank">${rank}</div>
                                    <div class="stats-player-info">
                                        <span class="stats-player-name">${playerProfileButton(player)}</span>
                                        <div class="stats-player-meta">
                                            <span class="stats-nfl-team">${player.nfl_team}</span>
                                            <span class="stats-fantasy-team">• ${player.fantasy_team}</span>
                                        </div>
                                    </div>
                                    <div class="stats-points">${player.total_points.toFixed(1)}</div>
                                </div>
                            `;
                        }).join('')}
                        ${currentStatsPosition === 'ALL' && (leaders[pos] || []).length > 5 ? `
                            <button class="stats-view-all" data-pos="${pos}">View all ${STATS_POSITION_NAMES[pos]}</button>
                        ` : ''}
                    </div>
                `;
            }).join('');

            container.querySelectorAll('.stats-view-all').forEach(btn => {
                btn.addEventListener('click', () => {
                    currentStatsPosition = btn.dataset.pos;
                    renderStatsLeaders();
                });
            });
        }

        // Player profiles and position ranks, ported from the sibling QPFL
        // site's getPlayerSeasonMetrics/showPlayerModal. A rank (e.g. RB12) is
        // by season points among every rostered player at that position -
        // starters and bench - counting only final weeks, so it doesn't jump
        // around mid-Sunday. `season` is a previous_seasons year, or empty for
        // the current season.
        const _playerMetricsCache = new Map();

        function seasonWeeks(season) {
            if (!season) return data?.weeks || [];
            return data?.previous_seasons?.[season]?.weeks || [];
        }

        function playerKey(name, position) {
            return `${position}|${name}`;
        }

        function getPlayerSeasonMetrics(season) {
            const cacheKey = season || 'current';
            const cached = _playerMetricsCache.get(cacheKey);
            if (cached && cached.dataRef === data) return cached.value;

            const metrics = {};
            for (const week of seasonWeeks(season)) {
                if (week.final === false) continue;
                for (const team of week.teams || []) {
                    for (const player of team.roster || []) {
                        if (!player.name || !player.position) continue;
                        const key = playerKey(player.name, player.position);
                        if (!metrics[key]) {
                            metrics[key] = { name: player.name, position: player.position, total_points: 0 };
                        }
                        metrics[key].total_points += player.score ?? 0;
                    }
                }
            }

            const byPosition = {};
            for (const entry of Object.values(metrics)) {
                if (!byPosition[entry.position]) byPosition[entry.position] = [];
                byPosition[entry.position].push(entry);
            }
            for (const entries of Object.values(byPosition)) {
                entries.sort((a, b) => b.total_points - a.total_points || a.name.localeCompare(b.name));
                entries.forEach((entry, idx) => {
                    entry.position_rank = idx + 1;
                    entry.pool_size = entries.length;
                });
            }

            _playerMetricsCache.set(cacheKey, { dataRef: data, value: metrics });
            return metrics;
        }

        function getPositionRank(player, season) {
            return getPlayerSeasonMetrics(season)[playerKey(player.name, player.position)] || null;
        }

        function positionRankTitle(player, rank) {
            return `#${rank.position_rank} of ${rank.pool_size} rostered ${player.position}s by season points`;
        }

        function positionRankTag(player, season) {
            const rank = getPositionRank(player, season);
            if (!rank) return '';
            return `<span class="player-pos-rank" title="${positionRankTitle(player, rank)}">${player.position}${rank.position_rank}</span>`;
        }

        function positionRankCell(player, season) {
            const rank = getPositionRank(player, season);
            if (!rank) return '<td class="pos-rank">-</td>';
            return `<td class="pos-rank" title="${positionRankTitle(player, rank)}">${player.position}${rank.position_rank}</td>`;
        }

        function playerProfileButton(player, season) {
            const seasonAttr = season ? ` data-season="${escapeHtml(season)}"` : '';
            return `<button type="button" class="player-name player-profile-trigger" data-player-name="${escapeHtml(player.name)}" data-player-position="${escapeHtml(player.position)}"${seasonAttr}>${escapeHtml(player.name)}</button>`;
        }

        // One row per week of the season; weeks the player wasn't on any
        // OPFL roster come back with team/player null.
        function getPlayerGameLog(name, position, season) {
            return [...seasonWeeks(season)]
                .sort((a, b) => a.week - b.week)
                .map(week => {
                    for (const team of week.teams || []) {
                        const player = (team.roster || []).find(p => p.name === name && p.position === position);
                        if (player) return { week: week.week, final: week.final !== false, team, player };
                    }
                    return { week: week.week, final: week.final !== false, team: null, player: null };
                });
        }

        function showPlayerModal(name, position, season) {
            const isCurrentSeason = !season;
            const log = getPlayerGameLog(name, position, season);
            const rostered = log.filter(w => w.player);
            const latest = rostered[rostered.length - 1];
            const rank = getPositionRank({ name, position }, season);

            const counted = rostered.filter(w => w.final);
            const total = counted.reduce((sum, w) => sum + (w.player.score ?? 0), 0);
            const games = counted.filter(w => (w.player.score ?? 0) !== 0).length;
            const starts = counted.filter(w => w.player.starter).length;
            const best = counted.reduce((top, w) => (!top || w.player.score > top.player.score ? w : top), null);

            document.getElementById('player-modal-name').textContent = name;

            const pills = [`<span class="pm-pill">${escapeHtml(position)}</span>`];
            if (latest?.player.nfl_team) pills.push(`<span class="pm-pill">${escapeHtml(latest.player.nfl_team)}</span>`);
            if (latest?.team) {
                pills.push(`<span class="pm-pill ${myTeamClass(latest.team.abbrev)}">${escapeHtml(latest.team.name)}</span>`);
            }
            if (rank) {
                pills.push(`<span class="pm-pill pm-rank" title="${positionRankTitle({ position }, rank)}">${escapeHtml(position)}${rank.position_rank} of ${rank.pool_size}</span>`);
            }
            if (season) pills.push(`<span class="pm-pill">${escapeHtml(season)} season</span>`);
            document.getElementById('player-modal-meta').innerHTML = pills.join('');

            const stat = (label, value) => `<div class="pm-stat"><div class="pm-stat-value">${value}</div><div class="pm-stat-label">${label}</div></div>`;
            document.getElementById('player-modal-stats').innerHTML = `
                <div class="pm-summary">
                    ${stat('Season Pts', Number(total.toFixed(1)))}
                    ${stat('PPG', games ? (total / games).toFixed(1) : '-')}
                    ${stat('Starts / Wks', `${starts}/${counted.length}`)}
                    ${stat('Best Week', best ? `${best.player.score} <span class="pm-stat-sub">W${best.week}</span>` : '-')}
                </div>
            `;

            const columns = isCurrentSeason ? 5 : 4;
            const rows = log.map(w => {
                if (!w.player) {
                    return `<tr class="pm-not-rostered"><td>W${w.week}</td><td colspan="${columns - 1}">Not rostered</td></tr>`;
                }
                const p = w.player;
                const weekNum = isCurrentSeason ? w.week : undefined;
                const score = playerScoreText(p, weekNum);
                const breakdown = score === '-' ? '' : renderBreakdown(p.breakdown);
                const scoreCell = breakdown
                    ? `<details class="score-breakdown"><summary class="player-score has-breakdown">${score}</summary>${breakdown}</details>`
                    : `<span class="player-score">${score}</span>`;
                const opponentCell = isCurrentSeason
                    ? `<td>${escapeHtml(getPlayerGameDetails(p, w.week).matchup)}</td>`
                    : '';
                return `
                    <tr class="${myTeamClass(w.team.abbrev)}">
                        <td>W${w.week}</td>
                        <td>${escapeHtml(w.team.abbrev)}</td>
                        ${opponentCell}
                        <td class="num">${scoreCell}</td>
                        <td class="num"><span class="${p.starter ? 'pm-starter' : 'pm-bench'}">${p.starter ? 'Start' : 'Bench'}</span></td>
                    </tr>
                `;
            }).join('');

            document.getElementById('player-modal-weeks').innerHTML = log.length ? `
                <table class="pm-table">
                    <thead>
                        <tr>
                            <th>Week</th>
                            <th>Team</th>
                            ${isCurrentSeason ? '<th>Opp</th>' : ''}
                            <th class="num">Score</th>
                            <th class="num">Role</th>
                        </tr>
                    </thead>
                    <tbody>${rows}</tbody>
                </table>
            ` : '<div class="loading">No weeks scored yet</div>';

            const overlay = document.getElementById('player-modal-overlay');
            overlay.classList.add('active');
            overlay.setAttribute('aria-hidden', 'false');
            document.body.classList.add('modal-open');
            overlay.querySelector('.player-modal-close').focus();
        }

        function closePlayerModal() {
            const overlay = document.getElementById('player-modal-overlay');
            if (!overlay.classList.contains('active')) return;
            overlay.classList.remove('active');
            overlay.setAttribute('aria-hidden', 'true');
            document.body.classList.remove('modal-open');
        }

        function initPlayerModal() {
            // Delegated, so every render path that uses playerProfileButton
            // gets the click without wiring its own listener.
            document.body.addEventListener('click', e => {
                const trigger = e.target.closest('.player-profile-trigger');
                if (trigger) {
                    showPlayerModal(trigger.dataset.playerName, trigger.dataset.playerPosition, trigger.dataset.season);
                    return;
                }
                if (e.target.id === 'player-modal-overlay' || e.target.closest('.player-modal-close')) {
                    closePlayerModal();
                }
            });
            document.addEventListener('keydown', e => {
                if (e.key === 'Escape') closePlayerModal();
            });
        }

        // Team Stats, ported from the sibling QPFL site's renderTeamStats.
        // data.team_stats has the same shape as QPFL's (see
        // scripts/export_for_web.py); until now it only fed playoff odds.
        // Rows follow standings order - a ranked list, so G/G is highlighted
        // in place rather than floated.
        function renderTeamStats() {
            const container = document.getElementById('team-stats-container');
            if (!container) return;

            const teamStats = data.team_stats || {};
            if (Object.keys(teamStats).length === 0) {
                container.innerHTML = '';
                return;
            }

            const standingsOrder = (data.standings || []).map(t => t.abbrev);
            const teams = Object.values(teamStats).sort((a, b) => {
                const ai = standingsOrder.indexOf(a.abbrev);
                const bi = standingsOrder.indexOf(b.abbrev);
                if (ai !== -1 && bi !== -1) return ai - bi;
                if (ai !== -1) return -1;
                if (bi !== -1) return 1;
                return (b.total_points_for || 0) - (a.total_points_for || 0);
            });

            const fixed = (value, digits) => (Number.isFinite(value) ? value.toFixed(digits) : '—');
            const rows = teams.map(team => {
                const diff = team.point_differential || 0;
                const streak = team.streak || {};
                const streakClass = streak.type === 'W' ? 'streak-win' : streak.type === 'L' ? 'streak-loss' : '';
                const leftTitle = `${fixed(team.points_left_on_table, 0)} pts (${fixed(team.points_left_on_table_pct, 1)}%) left on the bench`;
                return `
                    <tr class="${myTeamClass(team.abbrev)}">
                        <td>
                            <span class="team-name">${escapeHtml(team.name)}</span>
                            <span class="team-code">${escapeHtml(team.abbrev)}</span>
                        </td>
                        <td class="num">${team.record || '-'}</td>
                        <td class="num">${fixed(team.ppg, 1)}</td>
                        <td class="num">${fixed(team.ppg_against, 1)}</td>
                        <td class="num ${diff > 0 ? 'positive' : diff < 0 ? 'negative' : ''}">${diff > 0 ? '+' : ''}${fixed(diff, 0)}</td>
                        <td class="num">${fixed(team.std_dev, 1)}</td>
                        <td class="num">${fixed(team.avg_rank, 1)}</td>
                        <td class="num">${fixed(team.best_week, 0)}<span class="week-ref">W${team.best_week_num || '—'}</span></td>
                        <td class="num">${fixed(team.worst_week, 0)}<span class="week-ref">W${team.worst_week_num || '—'}</span></td>
                        <td class="num ${streakClass}">${streak.count ? `${streak.count}${streak.type}` : '-'}</td>
                        <td class="num">${fixed(team.opr, 1)}</td>
                        <td class="num ${(team.adjusted_opr || 0) >= 1 ? 'positive' : 'negative'}">${fixed(team.adjusted_opr, 2)}</td>
                        <td class="num" title="${leftTitle}">${Number.isFinite(team.owner_success_rate) ? `${team.owner_success_rate.toFixed(1)}%` : '—'}</td>
                        <td class="num">${fixed(team.points_left_on_table, 0)}</td>
                    </tr>
                `;
            }).join('');

            const leaderCard = (title, sorted, value, context = () => '') => `
                <div class="stats-position-card">
                    <div class="stats-position-header">${title}</div>
                    ${sorted.slice(0, 5).map((t, idx) => `
                        <div class="stats-leader-row ${myTeamClass(t.abbrev)}">
                            <div class="stats-rank">${idx + 1}</div>
                            <div class="stats-player-info"><span class="stats-player-name">${escapeHtml(t.name)}</span></div>
                            <div class="stats-points">${value(t)}${context(t)}</div>
                        </div>
                    `).join('')}
                </div>
            `;
            const by = (key, dir = -1) => teams.filter(t => Number.isFinite(t[key])).sort((a, b) => dir * (a[key] - b[key]));

            container.innerHTML = `
                <h2 class="team-stats-title">Team Stats</h2>
                <div class="team-stats-wrapper">
                    <table class="standings-table team-stats-table">
                        <thead>
                            <tr>
                                <th>Team</th>
                                <th class="num">W-L-T</th>
                                <th class="num">PPG</th>
                                <th class="num">PPG A</th>
                                <th class="num">Diff</th>
                                <th class="num" title="Week-to-week standard deviation of points scored">Std Dev</th>
                                <th class="num" title="Average weekly points rank">Avg Rank</th>
                                <th class="num">Best</th>
                                <th class="num">Worst</th>
                                <th class="num">Streak</th>
                                <th class="num" title="Oberon Power Rating">OPR</th>
                                <th class="num" title="OPR relative to the league average (1.00 = average)">Adj OPR</th>
                                <th class="num" title="Starter points divided by optimal lineup points">Lineup %</th>
                                <th class="num" title="Points left on the bench all season">Bench Pts</th>
                            </tr>
                        </thead>
                        <tbody>${rows}</tbody>
                    </table>
                </div>
                <div class="team-stats-cards">
                    ${leaderCard('Best Single Week', by('best_week'), t => fixed(t.best_week, 0), t => `<span class="week-ref">W${t.best_week_num}</span>`)}
                    ${leaderCard('Most Consistent', by('std_dev', 1), t => fixed(t.std_dev, 1))}
                    ${leaderCard('Best Lineup Setter', by('owner_success_rate'), t => `${fixed(t.owner_success_rate, 1)}%`)}
                    ${leaderCard('Most Left on Bench', by('points_left_on_table'), t => fixed(t.points_left_on_table, 0))}
                </div>
            `;
        }

        function renderTeamSelector() {
            const container = document.getElementById('team-selector');
            const teams = floatMyTeam(data.standings || [], team => team.abbrev);

            if (teams.length === 0) return;

            container.innerHTML = teams.map(team => `
                <button class="team-btn ${myTeamClass(team.abbrev)}" data-abbrev="${team.abbrev}">${team.name}</button>
            `).join('');
            
            container.querySelectorAll('.team-btn').forEach(btn => {
                btn.addEventListener('click', () => {
                    container.querySelectorAll('.team-btn').forEach(b => b.classList.remove('active'));
                    btn.classList.add('active');
                    currentTeam = btn.dataset.abbrev;
                    renderTeamPage();
                });
            });
            
            // Open on the user's team while keeping the standings order intact.
            if (teams.length > 0) {
                currentTeam = teams.some(team => team.abbrev === MY_TEAM) ? MY_TEAM : teams[0].abbrev;
                container.querySelector(`[data-abbrev="${currentTeam}"]`)?.classList.add('active');
                renderTeamPage();
            }
        }

        function renderTeamPage() {
            const container = document.getElementById('team-roster-container');
            const teamInfo = data.standings?.find(t => t.abbrev === currentTeam);
            
            if (!teamInfo) {
                container.innerHTML = '<div class="loading">Select a team</div>';
                return;
            }

            // Get roster across all weeks
            const weeks = data.weeks || [];
            const rosterByPlayer = {};

            weeks.forEach(week => {
                const teamData = week.teams?.find(t => t.abbrev === currentTeam);
                if (teamData?.roster) {
                teamData.roster.forEach(player => {
                    const key = `${player.position}-${player.name}`;
                        if (!rosterByPlayer[key]) {
                            rosterByPlayer[key] = {
                            name: player.name,
                            nfl_team: player.nfl_team,
                            position: player.position,
                            weeks: {}
                            };
                    }
                        rosterByPlayer[key].weeks[week.week] = {
                            score: player.score ?? 0,
                            starter: player.starter,
                            gameStarted: playerGameHasStarted(player, week.week)
                        };
                });
                }
            });
            
            // Group by position
            const positions = ['QB', 'RB', 'WR', 'TE', 'K', 'DF', 'HC'];
            const weekNums = weeks.map(w => w.week).sort((a, b) => a - b);
            
            let tableRows = '';
            positions.forEach(pos => {
                const playersInPos = Object.values(rosterByPlayer).filter(p => p.position === pos);
                if (playersInPos.length === 0) return;

                tableRows += `<tr class="position-group"><td colspan="${weekNums.length + 4}">${pos}</td></tr>`;
                
                playersInPos.forEach(player => {
                    // Calculate season total for this player (all weeks, regardless of starter status)
                    const seasonTotal = Object.values(player.weeks).reduce((sum, w) => sum + (w.score || 0), 0);
                    
                    tableRows += `
                        <tr>
                            <td>${playerProfileButton(player)}</td>
                            <td><span class="player-team">${player.nfl_team}</span></td>
                            ${positionRankCell(player)}
                            ${weekNums.map(w => {
                                const weekData = player.weeks[w];
                                if (!weekData) return '<td class="week-score">-</td>';
                                const cls = weekData.starter ? 'starter' : 'bench';
                                const score = weekData.gameStarted ? weekData.score : '-';
                                return `<td class="week-score ${cls}">${score}</td>`;
                            }).join('')}
                            <td class="week-score season-total">${seasonTotal}</td>
                        </tr>
                    `;
                });
            });
            
            // Calculate totals
            const totals = weekNums.map(w => {
                const weekData = weeks.find(wk => wk.week === w);
                const teamData = weekData?.teams?.find(t => t.abbrev === currentTeam);
                return teamData?.total_score || 0;
            });
            const seasonGrandTotal = totals.reduce((sum, t) => sum + t, 0);

            tableRows += `
                <tr class="total-row">
                    <td colspan="3"><strong>TOTAL</strong></td>
                    ${totals.map(t => `<td class="week-score">${t}</td>`).join('')}
                    <td class="week-score season-total">${seasonGrandTotal}</td>
                </tr>
            `;
            
            // Taxi Squad section
            const taxiSquad = data.taxi_squads?.[currentTeam] || [];
            let taxiHtml = `
                <div class="taxi-section">
                    <h3>Taxi Squad (${taxiSquad.length}/3)</h3>
                    ${taxiSquad.length === 0 
                        ? '<div class="taxi-empty">No players on taxi squad</div>'
                        : taxiSquad.map(p => `
                            <div class="player-row">
                                <div class="player-info">
                                    <span class="position-tag">${p.position}</span>
                                    ${playerProfileButton(p)}
                                    <span class="player-team">${p.nfl_team}</span>
                                    </div>
                            </div>
                        `).join('')
                    }
                        </div>
                    `;
            
            // Draft Picks section
            let picksHtml = '';
            if (data.draft_picks && data.draft_picks[currentTeam]) {
                const teamPicks = data.draft_picks[currentTeam];
                const seasons = Object.keys(teamPicks).sort();
                
                picksHtml = `
                    <div class="draft-picks-section">
                        <h3>Future Draft Picks</h3>
                        <div class="picks-grid">
                            ${seasons.map(season => `
                                <div class="picks-season">
                                    <div class="picks-season-header">${season}</div>
                                    ${Object.entries(teamPicks[season]).map(([draftType, picks]) => {
                                        if (!picks || picks.length === 0) return '';
                                        const typeLabel = draftType.replace('_', ' ').replace(/\b\w/g, c => c.toUpperCase());
                                        return `
                                            <div class="picks-draft-type">
                                                <div class="picks-type-label">${typeLabel}</div>
                                                <div class="picks-list">
                                                    ${picks.map(p => {
                                                        const fromLabel = p.own ? '' : ` <span class="pick-from">(${p.from})</span>`;
                                                        return `<span class="pick-item ${p.own ? 'own' : 'acquired'}">R${p.round}${fromLabel}</span>`;
                                                    }).join('')}
                                                </div>
                                            </div>
                                        `;
                                    }).join('')}
                                </div>
                            `).join('')}
                        </div>
                    </div>
                `;
            }
            
            container.innerHTML = `
                <div class="team-header">
                    <h2>${teamInfo.name}</h2>
                    <div class="owner">${teamInfo.owner}</div>
                </div>
                <div style="overflow-x: auto;">
                    <table class="roster-table">
                        <thead>
                            <tr>
                                <th>Player</th>
                                <th>Team</th>
                                <th>Rank</th>
                                ${weekNums.map(w => `<th class="week-col">W${w}</th>`).join('')}
                                <th class="week-col total-col">Total</th>
                            </tr>
                        </thead>
                        <tbody>
                            ${tableRows}
                        </tbody>
                    </table>
                </div>
                ${taxiHtml}
                ${picksHtml}
            `;
        }

        function renderHistory() {
            const history = data.history || {};
            const championships = history.championships || CHAMPIONSHIPS;
            const ownerRecords = history.owner_records || ALL_TIME_RECORDS;
            // Render championships table
            const champBody = document.getElementById('championships-body');
            champBody.innerHTML = championships.map(c => `
                <tr>
                    <td class="year-cell">${c.year}</td>
                    <td class="champion">${c.first}</td>
                    <td>${c.second}</td>
                    <td>${c.third}</td>
                    <td>${c.fourth}</td>
                    <td class="score-cell">${c.score}</td>
                    <td class="jamboree-cell">${c.jamboree || '-'}</td>
                </tr>
            `).join('');

            // Render all-time records
            const recordsBody = document.getElementById('records-body');
            recordsBody.innerHTML = ownerRecords.map(r => {
                const playoffs = r.first + r.second + r.third + r.fourth;
                // Approximate seasons (based on data)
                const seasons = getSeasonsForOwner(r.owner);
                const pct = seasons > 0 ? ((playoffs / seasons) * 100).toFixed(1) : 'N/A';
                return `
                    <tr>
                        <td><strong>${r.owner}</strong></td>
                        <td class="num champion">${r.first}</td>
                        <td class="num">${r.second}</td>
                        <td class="num">${r.third}</td>
                        <td class="num">${r.fourth}</td>
                        <td class="num">${playoffs}</td>
                        <td class="num">${pct}%</td>
                    </tr>
                `;
            }).join('');

            renderSeasonRecords();
            initPastSeasons();

            // Tab switching
            document.querySelectorAll('.history-tab').forEach(tab => {
                tab.addEventListener('click', () => {
                    document.querySelectorAll('.history-tab').forEach(t => t.classList.remove('active'));
                    document.querySelectorAll('.history-content').forEach(c => c.classList.add('hidden'));
                    tab.classList.add('active');
                    document.getElementById(`${tab.dataset.tab}-tab`).classList.remove('hidden');
                });
            });
        }

        // Past Seasons: archived years (data.previous_seasons, built from
        // data/weeks/ + data/schedules/ - see scripts/export_for_web.py's
        // build_previous_seasons) with no live features (drafts, trades).
        function initPastSeasons() {
            const seasons = data.previous_seasons || {};
            const years = Object.keys(seasons).sort((a, b) => b - a);
            const seasonSelect = document.getElementById('past-season-select');

            if (years.length === 0) {
                seasonSelect.innerHTML = '';
                document.getElementById('past-season-standings').innerHTML =
                    '<div class="loading">No archived seasons yet</div>';
                document.getElementById('past-season-matchups').innerHTML = '';
                document.getElementById('past-season-week-select').innerHTML = '';
                return;
            }

            seasonSelect.innerHTML = years.map(y => `<option value="${y}">${y}</option>`).join('');
            seasonSelect.onchange = () => renderPastSeason(seasonSelect.value);
            renderPastSeason(years[0]);
        }

        function renderPastSeason(year) {
            const season = (data.previous_seasons || {})[year];
            const seasonSelect = document.getElementById('past-season-select');
            const weekSelect = document.getElementById('past-season-week-select');
            if (seasonSelect) seasonSelect.value = String(year);
            if (!season) {
                document.getElementById('past-season-standings').innerHTML = '';
                document.getElementById('past-season-matchups').innerHTML = '';
                weekSelect.innerHTML = '';
                return;
            }

            const standings = [...season.standings].sort((a, b) => {
                const rpDiff = (b.rank_points || 0) - (a.rank_points || 0);
                if (rpDiff !== 0) return rpDiff;
                return (b.points_for || 0) - (a.points_for || 0);
            });

            document.getElementById('past-season-standings').innerHTML = `
                <table class="standings-table">
                    <thead>
                        <tr>
                            <th>Rank</th>
                            <th>Team</th>
                            <th class="num">W-L-T</th>
                            <th class="num">Top 6</th>
                            <th class="num">PF</th>
                            <th class="num">PA</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${standings.map((team, idx) => `
                            <tr class="${myTeamClass(team.abbrev)}">
                                <td><span class="rank ${idx < 4 ? 'playoffs' : ''}">${idx + 1}</span></td>
                                <td>
                                    <span class="team-name">${team.name}</span>
                                    <span class="team-code">${team.abbrev}</span>
                                </td>
                                <td class="num record">${team.wins || 0}-${team.losses || 0}-${team.ties || 0}</td>
                                <td class="num top-half">${team.top_half || 0}</td>
                                <td class="num points-for">${(team.points_for || 0).toFixed(1)}</td>
                                <td class="num">${(team.points_against || 0).toFixed(1)}</td>
                            </tr>
                        `).join('')}
                    </tbody>
                </table>
            `;

            const weekNumbers = season.weeks.map(w => w.week).sort((a, b) => a - b);
            weekSelect.innerHTML = weekNumbers.map(w => `<option value="${w}">Week ${w}</option>`).join('');
            weekSelect.onchange = () => renderPastSeasonWeek(year, Number(weekSelect.value));
            renderPastSeasonWeek(year, weekNumbers[0]);
        }

        function renderPastSeasonWeek(year, weekNum) {
            const season = (data.previous_seasons || {})[year];
            const container = document.getElementById('past-season-matchups');
            const weekData = season?.weeks.find(w => w.week === weekNum);
            const pairings = season?.schedule?.[String(weekNum)] || [];
            if (!weekData || pairings.length === 0) {
                container.innerHTML = '<div class="loading">No matchup data for this week</div>';
                return;
            }

            const teamsByAbbrev = {};
            weekData.teams.forEach(t => { teamsByAbbrev[t.abbrev] = t; });

            const matchups = myTeamFirstPairs(pairings)
                .map(([a, b]) => ({ team1: teamsByAbbrev[a], team2: teamsByAbbrev[b] }))
                .filter(m => m.team1 && m.team2);

            container.innerHTML = matchups.map((m, idx) => {
                const t1 = m.team1, t2 = m.team2;
                const t1Winning = t1.total_score > t2.total_score;
                const t2Winning = t2.total_score > t1.total_score;
                return `
                    <div class="matchup-card">
                        <div class="matchup-header">
                            <div class="team ${myTeamClass(t1.abbrev)}">
                                <div class="team-name">${t1.name}</div>
                            </div>
                            <div class="vs-container">
                                <div class="score-display">
                                    <span class="score ${t1Winning ? 'winning' : t2Winning ? 'losing' : ''}">${t1.total_score}</span>
                                    <span class="score-divider">-</span>
                                    <span class="score ${t2Winning ? 'winning' : t1Winning ? 'losing' : ''}">${t2.total_score}</span>
                                </div>
                            </div>
                            <div class="team right ${myTeamClass(t2.abbrev)}">
                                <div class="team-name">${t2.name}</div>
                            </div>
                        </div>
                        <button class="expand-btn" onclick="togglePastRoster(${idx})">View Rosters</button>
                        <div class="roster-panel" id="past-roster-${idx}">
                            <div class="roster-grid">
                                <div class="roster-column ${myTeamClass(t1.abbrev)}">
                                    <h4>${t1.name}</h4>
                                    ${renderRosterList(t1.roster, undefined, year)}
                                </div>
                                <div class="roster-column ${myTeamClass(t2.abbrev)}">
                                    <h4>${t2.name}</h4>
                                    ${renderRosterList(t2.roster, undefined, year)}
                                </div>
                            </div>
                        </div>
                    </div>
                `;
            }).join('');
        }

        function togglePastRoster(idx) {
            document.getElementById(`past-roster-${idx}`).classList.toggle('expanded');
        }

        // Season Records: computed player/team records, fun stats, and
        // head-to-head history from data.hall_of_fame (scripts/export_hall_of_fame.py).
        // Unlike the Championships and All-Time Records tabs above, this data is
        // derived from the archived weeks, not hand-maintained.
        function renderSeasonRecordCard(title, records) {
            if (!records || records.length === 0) return '';
            return `
                <div class="stats-position-card">
                    <div class="stats-position-header">${title}</div>
                    ${records.map((text, idx) => `
                        <div class="record-row">
                            <span class="record-rank">${idx + 1}</span>
                            <span class="record-text">${text}</span>
                        </div>
                    `).join('')}
                </div>
            `;
        }

        function renderSeasonRecords() {
            const hallOfFame = data.hall_of_fame;
            const container = document.getElementById('season-records-container');
            const through = document.getElementById('season-records-through');
            if (!container) return;

            if (!hallOfFame || !hallOfFame.seasons || hallOfFame.seasons.length === 0) {
                container.innerHTML = '<div class="loading">No completed weeks yet</div>';
                if (through) through.textContent = '';
                return;
            }

            if (through) {
                const seasonList = hallOfFame.seasons
                    .map(s => `${s} (through Week ${hallOfFame.completed_through[s] || 0})`)
                    .join(' · ');
                through.textContent = seasonList;
            }

            const player = hallOfFame.player_records || {};
            const team = hallOfFame.team_records || {};
            const fun = hallOfFame.fun_stats || [];
            const h2h = hallOfFame.head_to_head || [];

            const cards = [
                renderSeasonRecordCard('Most Points (Player)', player.most_points),
                renderSeasonRecordCard('Most Points, Non-QB', player.most_points_non_qb),
                renderSeasonRecordCard('Fewest Points, Offensive Starter', player.least_points_offensive),
                renderSeasonRecordCard('Fewest Points, Kicker', player.least_points_kicker),
                renderSeasonRecordCard('Most Points (Team Week)', team.most_points),
                renderSeasonRecordCard('Fewest Points (Team Week)', team.least_points),
                renderSeasonRecordCard('Largest Margin of Victory', team.largest_margin),
                ...fun.map(f => renderSeasonRecordCard(f.title, f.records)),
            ].filter(Boolean);

            container.innerHTML = cards.join('') + renderHeadToHead(h2h);
        }

        function renderHeadToHead(h2h) {
            if (!h2h || h2h.length === 0) return '';
            // Standings are empty until a week completes (Phase 1's rule), so
            // fall back to any archived week's roster data for the name -
            // head-to-head history should read with real names all season,
            // not just once the current season has a finished week.
            const teamName = abbrev => {
                const fromStandings = data.standings?.find(s => s.abbrev === abbrev)?.name;
                if (fromStandings) return fromStandings;
                for (const week of data.weeks || []) {
                    const team = week.teams?.find(t => t.abbrev === abbrev);
                    if (team) return team.name;
                }
                return abbrev;
            };

            const rows = floatMyTeam(h2h, rec => [rec.team1, rec.team2]).map(rec => {
                const leaderName = rec.leader ? teamName(rec.leader) : 'Tied';
                return `
                    <tr>
                        <td><span class="${myTeamClass(rec.team1)}">${teamName(rec.team1)}</span></td>
                        <td><span class="${myTeamClass(rec.team2)}">${teamName(rec.team2)}</span></td>
                        <td class="num">${rec.team1_wins}-${rec.team2_wins}-${rec.ties}</td>
                        <td class="num">${rec.team1_pf.toFixed(1)}-${rec.team2_pf.toFixed(1)}</td>
                        <td>${leaderName}</td>
                    </tr>
                `;
            }).join('');

            return `
                <div class="stats-position-card h2h-card">
                    <div class="stats-position-header">Head-to-Head</div>
                    <table class="history-table h2h-table">
                        <thead>
                            <tr>
                                <th>Team</th>
                                <th>Team</th>
                                <th class="num">W-L-T</th>
                                <th class="num">PF-PF</th>
                                <th>Leader</th>
                            </tr>
                        </thead>
                        <tbody>${rows}</tbody>
                    </table>
                </div>
            `;
        }

        // Helper function to estimate seasons for playoff percentage
        function getSeasonsForOwner(owner) {
            const seasonMap = {
                'Kemp': 37, 'Steve L.': 37, 'Bill/Wes': 26, 'Kirk/David': 35,
                'Eric S.': 21, 'Jarrett/Matt': 23, 'Chris': 12, 'Steve M.': 27,
                'Adam': 23, 'John': 37, 'Kevin': 16, 'Kreg': 17,
                'Andrew': 16, 'Wes': 6, 'Greg/Griffin': 23, 'Eric H.': 17
            };
            return seasonMap[owner] || 0;
        }

        function renderBanners() {
            const container = document.getElementById('banners-container');
            const bannerImages = data.banners || [];
            
            if (bannerImages.length === 0) {
                container.innerHTML = '<div class="loading">No banners available</div>';
                return;
            }
            
            // Banners are sorted by year descending (most recent first)
            // Filename format: 2024.png, 2023.png, etc.
            container.innerHTML = bannerImages.map(img => {
                const year = img.replace('.png', '');
                return `
                    <div class="banner-item">
                        <img src="images/banners/${img}" alt="OPFL ${year} Champion" loading="lazy">
                    </div>
                `;
            }).join('');
        }

        function seasonBundle(season = data.season) {
            if (Number(season) === Number(data.season)) return data;
            return data.previous_seasons?.[String(season)] || null;
        }

        function bundleWeeks(bundle) {
            return [...(bundle?.weeks || [])].sort((a, b) => a.week - b.week);
        }

        function bundleTeams(bundle) {
            const weeks = bundleWeeks(bundle);
            const latest = weeks[weeks.length - 1];
            return latest?.teams || bundle?.standings || [];
        }

        function teamName(abbrev, bundle = data) {
            const standing = (bundle?.standings || []).find(team => team.abbrev === abbrev);
            if (standing?.name) return standing.name;
            for (const week of bundleWeeks(bundle).reverse()) {
                const team = (week.teams || []).find(item => item.abbrev === abbrev);
                if (team?.name) return team.name;
            }
            return abbrev;
        }

        function completedWeeks(bundle = data) {
            return bundleWeeks(bundle).filter(week => week.final !== false);
        }

        function renderHomeDashboard() {
            const week = data.weeks?.find(item => item.week === currentWeek);
            const schedule = getWeekMatchups(currentWeek) || [];
            const teams = Object.fromEntries((week?.teams || data.standings || []).map(team => [team.abbrev, team]));
            const homeMatchups = document.getElementById('home-matchups');
            const status = document.getElementById('home-week-status');
            const subtitle = document.getElementById('home-subtitle');
            if (!homeMatchups) return;

            status.textContent = week?.final ? `Week ${currentWeek} final` : `Week ${currentWeek} ${week ? 'in progress' : 'upcoming'}`;
            subtitle.textContent = week?.final
                ? `Week ${currentWeek} is complete. Browse the latest scores, standings, and roster performances.`
                : `Week ${currentWeek} is ${week ? 'in progress' : 'on deck'}. Follow every roster and matchup from the matchup center.`;

            homeMatchups.innerHTML = schedule.slice(0, 6).map(([a, b]) => {
                const t1 = teams[a] || { name: teamName(a) };
                const t2 = teams[b] || { name: teamName(b) };
                const score1 = Number.isFinite(t1.total_score) ? t1.total_score : '—';
                const score2 = Number.isFinite(t2.total_score) ? t2.total_score : '—';
                const t1Win = Number.isFinite(t1.total_score) && t1.total_score > t2.total_score;
                const t2Win = Number.isFinite(t2.total_score) && t2.total_score > t1.total_score;
                return `
                    <div class="home-matchup-row ${myTeamClass(a) || myTeamClass(b)}">
                        <div class="home-team">${escapeHtml(t1.name)}<small>${escapeHtml(a)}</small></div>
                        <div class="home-score ${t1Win ? 'winner' : score1 === '—' ? 'pending' : ''}">${score1} <span class="muted">–</span> ${score2}</div>
                        <div class="home-team right">${escapeHtml(t2.name)}<small>${escapeHtml(b)}</small></div>
                    </div>
                `;
            }).join('') || '<div class="empty-state">No matchup schedule is available yet.</div>';

            const standings = [...(data.standings || [])].slice(0, 6);
            document.getElementById('home-standings').innerHTML = standings.map((team, index) => `
                <div class="home-standing-row ${myTeamClass(team.abbrev)}">
                    <span class="rank">${index + 1}</span>
                    <span class="home-team">${escapeHtml(team.name)}<small>${team.wins}-${team.losses}${team.ties ? `-${team.ties}` : ''}</small></span>
                    <strong>${Number(team.rank_points || 0).toFixed(1)}</strong>
                </div>
            `).join('') || '<div class="empty-state">Standings will appear after the first completed week.</div>';
            document.getElementById('home-standings-as-of').textContent = data.standings_through_week ? `Through W${data.standings_through_week}` : '';

            const stats = Object.values(data.team_stats || {});
            const highest = stats.slice().sort((a, b) => (b.best_week || 0) - (a.best_week || 0))[0];
            const lowest = stats.slice().sort((a, b) => (a.worst_week || Infinity) - (b.worst_week || Infinity))[0];
            const leader = completedWeeks(data).flatMap(item => item.teams || []).flatMap(team => (team.roster || []).filter(player => player.starter).map(player => ({ ...player, team: team.name }))).sort((a, b) => (b.score || 0) - (a.score || 0))[0];
            document.getElementById('home-pulse').innerHTML = [
                ['Top weekly score', highest ? `${Number(highest.best_week).toFixed(0)} · W${highest.best_week_num}` : '—', highest?.name || ''],
                ['Best single player', leader ? Number(leader.score).toFixed(1) : '—', leader ? `${leader.name} · ${leader.team}` : ''],
                ['Lowest weekly score', lowest ? `${Number(lowest.worst_week).toFixed(0)} · W${lowest.worst_week_num}` : '—', lowest?.name || ''],
                ['Trade deadline', data.trade_deadline_week ? `Week ${data.trade_deadline_week}` : '—', 'OPFL calendar'],
            ].map(([label, value, detail]) => `<div class="metric-card"><strong>${escapeHtml(value)}</strong><span>${escapeHtml(label)}</span><small>${escapeHtml(detail)}</small></div>`).join('');

            const last = completedWeeks(data).filter(item => item.week < currentWeek).at(-1) || completedWeeks(data).at(-1);
            const recapContainer = document.getElementById('home-recap');
            document.getElementById('home-recap-week').textContent = last ? `Week ${last.week}` : '';
            if (!last) {
                recapContainer.innerHTML = '<div class="empty-state">No completed week is available yet.</div>';
                return;
            }
            const recapTeams = Object.fromEntries((last.teams || []).map(team => [team.abbrev, team]));
            const recapPairs = getWeekMatchups(last.week) || [];
            recapContainer.innerHTML = recapPairs.map(([a, b]) => {
                const t1 = recapTeams[a], t2 = recapTeams[b];
                if (!t1 || !t2) return '';
                const winner = t1.total_score === t2.total_score ? 'Tie' : t1.total_score > t2.total_score ? t1.name : t2.name;
                return `<div class="home-recap-row"><span class="home-team">${escapeHtml(t1.name)}</span><strong>${t1.total_score}–${t2.total_score}</strong><span class="home-team right">${escapeHtml(t2.name)}<small>${escapeHtml(winner)}</small></span></div>`;
            }).join('');
        }

        function matchupAnalysis(team1, team2, weekData) {
            const s1 = data.standings?.find(team => team.abbrev === team1.abbrev) || {};
            const s2 = data.standings?.find(team => team.abbrev === team2.abbrev) || {};
            const ts1 = data.team_stats?.[team1.abbrev] || {};
            const ts2 = data.team_stats?.[team2.abbrev] || {};
            const h2h = getSeasonH2H(team1.abbrev, team2.abbrev);
            const allTime = getH2HRecord(team1.abbrev, team2.abbrev);
            const rows = [
                ['Record', `${s1.wins || 0}-${s1.losses || 0}`, `${s2.wins || 0}-${s2.losses || 0}`],
                ['Rank points', Number(s1.rank_points || 0).toFixed(1), Number(s2.rank_points || 0).toFixed(1)],
                ['Points / game', Number(ts1.ppg || 0).toFixed(1), Number(ts2.ppg || 0).toFixed(1)],
                ['Points left on bench', Number(ts1.points_left_on_table || 0).toFixed(0), Number(ts2.points_left_on_table || 0).toFixed(0)],
                ['This season H2H', `${h2h.wins1}-${h2h.wins2}-${h2h.ties}`, ''],
            ];
            const projection1 = weekData?.projections?.[team1.abbrev];
            const projection2 = weekData?.projections?.[team2.abbrev];
            return { rows, allTime, projection1, projection2 };
        }

        function renderMatchupPreview() {
            showSectionOnly('matchups');
            document.getElementById('week-selector').style.display = 'none';
            document.getElementById('matchups-container').style.display = 'none';
            document.getElementById('playoff-container').style.display = 'none';
            const container = document.getElementById('matchups-preview-container');
            container.hidden = false;
            const weekData = data.weeks?.find(week => week.week === currentWeek);
            const schedule = getWeekMatchups(currentWeek) || [];
            const teams = Object.fromEntries((weekData?.teams || data.standings || []).map(team => [team.abbrev, team]));
            container.innerHTML = `<div class="preview-header"><span class="eyebrow">Week ${currentWeek}</span><h2>${weekData?.final ? 'Week recap' : 'Tale of the tape'}</h2><p>${weekData?.final ? 'How the teams got there, including efficiency and head-to-head context.' : 'A data-only preview based on standings and completed OPFL scoring.'}</p></div>` + schedule.map(([a, b]) => {
                const t1 = teams[a], t2 = teams[b];
                if (!t1 || !t2) return '';
                const analysis = matchupAnalysis(t1, t2, weekData);
                const table = analysis.rows.map(([label, value1, value2]) => `<div class="tape-row"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value1)}</strong><strong>${escapeHtml(value2)}</strong></div>`).join('');
                const projections = analysis.projection1 && analysis.projection2 ? `<div class="preview-projection">Projected ${analysis.projection1.projected_total}–${analysis.projection2.projected_total} · ${Math.round((analysis.projection1.win_probability || 0) * 100)}%–${Math.round((analysis.projection2.win_probability || 0) * 100)}% win probability</div>` : '';
                return `<article class="compare-card matchup-preview-card"><div class="preview-teams"><h3>${escapeHtml(t1.name)}</h3><span>vs</span><h3>${escapeHtml(t2.name)}</h3></div>${projections}<div class="tape-table"><div class="tape-row tape-heading"><span>Metric</span><strong>${escapeHtml(t1.abbrev)}</strong><strong>${escapeHtml(t2.abbrev)}</strong></div>${table}</div><div class="h2h-badge">${analysis.allTime ? `All-time series: ${analysis.allTime.wins1}–${analysis.allTime.wins2}–${analysis.allTime.ties}` : 'No prior head-to-head record in the archive'}</div></article>`;
            }).join('') || '<div class="empty-state">No matchup preview is available for this week.</div>';
        }

        function latestTeamRoster(bundle, abbrev) {
            const week = bundleWeeks(bundle).at(-1);
            return week?.teams?.find(team => team.abbrev === abbrev)?.roster || [];
        }

        function renderAllRosters() {
            const container = document.getElementById('all-rosters-container');
            if (!container) return;
            const teams = floatMyTeam(data.standings || bundleTeams(data), team => team.abbrev);
            container.innerHTML = `<div class="roster-toolbar"><label>Find a player<input type="search" id="all-rosters-search" placeholder="Player, position, NFL team, or OPFL team" autocomplete="off"></label><span class="muted">${teams.length} teams · current roster snapshot</span></div><div class="all-rosters-grid">${teams.map(team => `<section class="compare-card all-roster-card"><h3>${escapeHtml(team.name)} <span class="team-code">${escapeHtml(team.abbrev)}</span></h3><div class="all-roster-list">${latestTeamRoster(data, team.abbrev).map(player => `<div class="all-roster-player" data-search="${escapeHtml(`${player.name} ${player.position} ${player.nfl_team} ${team.name}`.toLowerCase())}"><span class="position-tag">${escapeHtml(player.position)}</span>${playerProfileButton(player)}<span class="muted">${escapeHtml(player.nfl_team || '')}</span><span class="role-tag">${player.starter ? 'Starter' : 'Bench'}</span></div>`).join('') || '<div class="empty-state">No roster data.</div>'}</div></section>`).join('')}</div>`;
            const search = document.getElementById('all-rosters-search');
            search?.addEventListener('input', () => {
                const term = search.value.trim().toLowerCase();
                container.querySelectorAll('.all-roster-player').forEach(row => { row.hidden = term && !row.dataset.search.includes(term); });
            });
        }

        function comparePlayerRows(bundle, abbrev, scope) {
            const week = typeof scope === 'number' ? bundleWeeks(bundle).find(item => item.week === scope) : null;
            const roster = week?.teams?.find(team => team.abbrev === abbrev)?.roster || latestTeamRoster(bundle, abbrev);
            const totals = {};
            if (typeof scope === 'number') {
                return roster.map(player => ({ ...player, total_points: player.score || 0 }));
            }
            for (const scoredWeek of completedWeeks(bundle)) {
                const team = scoredWeek.teams?.find(item => item.abbrev === abbrev);
                for (const player of team?.roster || []) {
                    const key = `${player.position}|${player.name}`;
                    totals[key] = (totals[key] || 0) + (player.score || 0);
                }
            }
            return roster.map(player => ({ ...player, total_points: totals[`${player.position}|${player.name}`] || 0 }));
        }

        function compareTeamCard(bundle, abbrev, scope) {
            const standing = (bundle.standings || []).find(team => team.abbrev === abbrev) || {};
            const teamStats = bundle === data ? data.team_stats?.[abbrev] || {} : {};
            const players = comparePlayerRows(bundle, abbrev, scope);
            const positions = ['QB', 'RB', 'WR', 'TE', 'K', 'DF', 'HC'];
            const total = players.filter(player => player.starter).reduce((sum, player) => sum + (player.total_points || 0), 0);
            return `<article class="compare-card ${myTeamClass(abbrev)}"><h3>${escapeHtml(teamName(abbrev, bundle))} <span class="team-code">${escapeHtml(abbrev)}</span></h3><div class="team-compare-summary"><strong>${typeof scope === 'number' ? total.toFixed(1) : Number(standing.points_for || 0).toFixed(1)} pts</strong><span>${standing.wins || 0}-${standing.losses || 0}${standing.ties ? `-${standing.ties}` : ''}${teamStats.ppg ? ` · ${Number(teamStats.ppg).toFixed(1)} PPG` : ''}</span></div>${positions.map(position => {
                const group = players.filter(player => player.position === position);
                if (!group.length) return '';
                return `<h4>${position}</h4>${group.map(player => `<div class="player-row"><div class="player-info"><span class="position-tag">${position}</span><span class="player-identity"><span class="player-name-line">${playerProfileButton(player, bundle === data ? undefined : bundle.season)} <span class="player-team">${escapeHtml(player.nfl_team || '')}</span></span></span></div><div class="player-points">${Number(player.total_points || 0).toFixed(1)}<small>${player.starter ? 'Started' : 'Bench'}</small></div></div>`).join('')}`;
            }).join('')}</article>`;
        }

        function renderCompareTeams() {
            const container = document.getElementById('compare-container');
            if (!container) return;
            const teams = data.standings || bundleTeams(data);
            if (!compareTeamA || !teams.some(team => team.abbrev === compareTeamA)) compareTeamA = teams.some(team => team.abbrev === MY_TEAM) ? MY_TEAM : teams[0]?.abbrev;
            if (!compareTeamB || compareTeamB === compareTeamA || !teams.some(team => team.abbrev === compareTeamB)) compareTeamB = teams.find(team => team.abbrev !== compareTeamA)?.abbrev;
            const maxWeek = Math.max(...(data.weeks || []).map(week => week.week), 1);
            container.innerHTML = `<div class="compare-toolbar"><label>Team 1<select id="compare-team-a">${teams.map(team => `<option value="${escapeHtml(team.abbrev)}" ${team.abbrev === compareTeamA ? 'selected' : ''}>${escapeHtml(team.name)}</option>`).join('')}</select></label><span class="compare-vs">VS</span><label>Team 2<select id="compare-team-b">${teams.map(team => `<option value="${escapeHtml(team.abbrev)}" ${team.abbrev === compareTeamB ? 'selected' : ''}>${escapeHtml(team.name)}</option>`).join('')}</select></label><label>Scope<select id="compare-scope"><option value="season" ${compareScope === 'season' ? 'selected' : ''}>Season</option>${Array.from({ length: maxWeek }, (_, index) => index + 1).map(week => `<option value="${week}" ${String(compareScope) === String(week) ? 'selected' : ''}>Week ${week}</option>`).join('')}</select></label></div><div class="compare-grid">${compareTeamCard(data, compareTeamA, compareScope === 'season' ? 'season' : Number(compareScope))}${compareTeamCard(data, compareTeamB, compareScope === 'season' ? 'season' : Number(compareScope))}</div>`;
            document.getElementById('compare-team-a').addEventListener('change', event => { compareTeamA = event.target.value; renderCompareTeams(); });
            document.getElementById('compare-team-b').addEventListener('change', event => { compareTeamB = event.target.value; renderCompareTeams(); });
            document.getElementById('compare-scope').addEventListener('change', event => { compareScope = event.target.value === 'season' ? 'season' : Number(event.target.value); renderCompareTeams(); });
        }

        function renderLineups() {
            const container = document.getElementById('lineups-container');
            if (!container) return;
            const rows = (data.standings || []).map(team => ({ ...team, stats: data.team_stats?.[team.abbrev] || {} }));
            container.innerHTML = `<div class="stats-card-intro"><span class="eyebrow">Lineup efficiency</span><h2>How much was left on the bench?</h2><p>Actual starter points compared with the best legal lineup from the same roster and slot counts.</p></div><div class="table-scroll"><table class="team-stats-table"><thead><tr><th>Team</th><th>Record</th><th>Actual</th><th>Optimal</th><th>Bench pts</th><th>Lineup %</th></tr></thead><tbody>${rows.map(team => { const stats = team.stats; const efficiency = stats.lineup_optimal_points ? (stats.lineup_actual_points / stats.lineup_optimal_points) * 100 : null; return `<tr class="${myTeamClass(team.abbrev)}"><td>${escapeHtml(team.name)} <span class="team-code">${escapeHtml(team.abbrev)}</span></td><td>${team.wins}-${team.losses}${team.ties ? `-${team.ties}` : ''}</td><td>${Number(stats.lineup_actual_points || 0).toFixed(1)}</td><td>${Number(stats.lineup_optimal_points || 0).toFixed(1)}</td><td>${Number(stats.points_left_on_table || 0).toFixed(1)}</td><td>${efficiency === null ? '—' : `${efficiency.toFixed(1)}%`}</td></tr>`; }).join('')}</tbody></table></div>`;
        }

        function renderDrafts() {
            const container = document.getElementById('drafts-container');
            if (!container) return;
            const entries = Object.entries(data.draft_picks || {}).sort(([a], [b]) => a.localeCompare(b));
            if (!entries.length) {
                container.innerHTML = '<div class="empty-state">No draft-pick data is published yet.</div>';
                return;
            }
            container.innerHTML = entries.map(([team, seasons]) => `<section class="drafts-card"><h2>${escapeHtml(teamName(team))} <span class="team-code">${escapeHtml(team)}</span></h2>${Object.entries(seasons || {}).sort(([a], [b]) => Number(a) - Number(b)).map(([year, types]) => `<div class="draft-year"><h3>${escapeHtml(year)}</h3>${Object.entries(types || {}).map(([kind, picks]) => `<div class="draft-pick-group"><h4>${escapeHtml(kind)}</h4><div>${(picks || []).map(pick => `<span class="pick-chip ${pick.own === false ? 'traded' : ''}">${escapeHtml(`${year}.${pick.round}`)}${pick.own === false ? ` · from ${escapeHtml(pick.from || '?')}` : ''}</span>`).join('')}</div></div>`).join('')}</div>`).join('')}</section>`).join('');
        }

        const playoffScenario = {};

        function renderPlayoffMachine() {
            const container = document.getElementById('playoff-machine-container');
            if (!container) return;
            const remaining = getRemainingRegularSeasonMatchups();
            const standings = data.standings || [];
            if (!standings.length || !remaining.length) {
                container.innerHTML = '<div class="playoff-machine-card"><h2>Playoff machine</h2><p class="empty-state">The scenario machine will appear while regular-season games remain.</p></div>';
                return;
            }
            const projected = Object.fromEntries(standings.map(team => [team.abbrev, { ...team }]));
            remaining.forEach(matchup => {
                const key = `${matchup.week}:${matchup.team1}:${matchup.team2}`;
                const choice = playoffScenario[key] || (standings.findIndex(team => team.abbrev === matchup.team1) <= standings.findIndex(team => team.abbrev === matchup.team2) ? 'a' : 'b');
                const first = projected[matchup.team1], second = projected[matchup.team2];
                if (!first || !second) return;
                if (choice === 'a') { first.wins++; first.rank_points++; second.losses++; }
                else if (choice === 'b') { second.wins++; second.rank_points++; first.losses++; }
                else { first.ties++; second.ties++; first.rank_points += .5; second.rank_points += .5; }
            });
            const ordered = Object.values(projected).sort((a, b) => (b.rank_points - a.rank_points) || (b.wins - a.wins) || (b.points_for - a.points_for));
            const rows = remaining.map(matchup => {
                const key = `${matchup.week}:${matchup.team1}:${matchup.team2}`;
                const choice = playoffScenario[key] || (standings.findIndex(team => team.abbrev === matchup.team1) <= standings.findIndex(team => team.abbrev === matchup.team2) ? 'a' : 'b');
                return `<div class="scenario-row"><span>W${matchup.week} · ${escapeHtml(teamName(matchup.team1))} vs ${escapeHtml(teamName(matchup.team2))}</span><button class="${choice === 'a' ? 'active' : ''}" data-scenario="${key}" data-choice="a">${escapeHtml(matchup.team1)} win</button><button class="${choice === 't' ? 'active' : ''}" data-scenario="${key}" data-choice="t">Tie</button><button class="${choice === 'b' ? 'active' : ''}" data-scenario="${key}" data-choice="b">${escapeHtml(matchup.team2)} win</button></div>`;
            }).join('');
            container.innerHTML = `<div class="playoff-machine-card"><div class="page-heading"><div><span class="eyebrow">Top four advance</span><h2>Playoff machine</h2><p>Set the remaining regular-season outcomes and see the projected Oakland Bowl field.</p></div></div><div class="machine-result"><h3>Projected seeds</h3><div class="seed-list">${ordered.map((team, index) => `<div class="home-standing-row ${index < 4 ? 'playoff-seed' : ''} ${myTeamClass(team.abbrev)}"><span>${index + 1}</span><span class="home-team">${escapeHtml(team.name)}<small>${team.wins}-${team.losses}${team.ties ? `-${team.ties}` : ''}</small></span><strong>${Number(team.rank_points).toFixed(1)}</strong></div>`).join('')}</div></div><div class="scenario-list"><h3>Remaining games</h3>${rows}</div></div>`;
            container.querySelectorAll('[data-scenario]').forEach(button => button.addEventListener('click', () => { playoffScenario[button.dataset.scenario] = button.dataset.choice; renderPlayoffMachine(); }));
        }

        function renderTeamHistory(abbrev) {
            const container = document.getElementById('team-history-container');
            if (!container) return;
            const h2h = (data.hall_of_fame?.head_to_head || []).filter(record => record.team1 === abbrev || record.team2 === abbrev);
            const seasons = Object.values(data.previous_seasons || {}).map(bundle => ({ season: bundle.season, standing: bundle.standings?.find(team => team.abbrev === abbrev) })).filter(item => item.standing);
            const current = data.standings?.find(team => team.abbrev === abbrev);
            container.innerHTML = `<div class="team-history-hero"><span class="eyebrow">Franchise history</span><h2>${escapeHtml(teamName(abbrev))}</h2><p>${escapeHtml(abbrev)} · ${current ? `${current.wins}-${current.losses}${current.ties ? `-${current.ties}` : ''} in ${data.season}` : 'Archived franchise record'}</p></div><div class="history-card-grid"><section class="compare-card"><h3>Season finishes</h3><div class="table-scroll"><table class="history-table"><thead><tr><th>Season</th><th>Record</th><th>PF</th><th>Rank pts</th></tr></thead><tbody>${[...(current ? [{ season: data.season, standing: current }] : []), ...seasons.sort((a, b) => b.season - a.season)].map(item => `<tr><td>${item.season}</td><td>${item.standing.wins}-${item.standing.losses}${item.standing.ties ? `-${item.standing.ties}` : ''}</td><td>${Number(item.standing.points_for || 0).toFixed(1)}</td><td>${Number(item.standing.rank_points || 0).toFixed(1)}</td></tr>`).join('')}</tbody></table></div></section><section class="compare-card"><h3>Head-to-head archive</h3>${h2h.slice(0, 12).map(record => { const other = record.team1 === abbrev ? record.team2 : record.team1; const wins = record.team1 === abbrev ? record.team1_wins : record.team2_wins; const losses = record.team1 === abbrev ? record.team2_wins : record.team1_wins; return `<div class="home-standing-row"><span class="home-team">vs ${escapeHtml(teamName(other))}<small>${record.games} games</small></span><strong>${wins}-${losses}-${record.ties}</strong></div>`; }).join('') || '<div class="empty-state">No head-to-head history is available.</div>'}</section></div>`;
        }

        // Initialize
                    loadData();
