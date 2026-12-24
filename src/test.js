function testLeaderSigns() {
    var leaders = [
        { key: normKey_('goat Tanvir'), name: 'Team A', tag: 'A', leader: 'goat Tanvir' },
        { key: normKey_('goat'), name: 'Team B', tag: 'B', leader: 'goat' },
        { key: normKey_('BW AHEDUL7'), name: 'Team C', tag: 'C', leader: 'BW AHEDUL7' }
    ];
    // "goat.slash Tanvir" should give Team A (both words found)
    var a = matchTeamForRow_(['xx', 'goat.slash Tanvir', '', ''], [leaders[0]]);
    // "goat.slash Tanvir" should give Team B when the sheet only has "goat"
    var b = matchTeamForRow_(['goat.slash Tanvir', '', '', ''], [leaders[1]]);
    // an unrelated name must NOT match
    var c = matchTeamForRow_(['BW NUR99', '', '', ''], [leaders[0], leaders[1]]);
    Logger.log('a: ' + (a ? a.name : 'NO MATCH') + ' (expected Team A)');
    Logger.log('b: ' + (b ? b.name : 'NO MATCH') + ' (expected Team B)');
    Logger.log('c: ' + (c ? c.name : 'NO MATCH') + ' (expected NO MATCH)');
}
